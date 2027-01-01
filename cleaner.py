#!/usr/bin/env python3
"""Excel/CSV Cleaner UMKM - clean messy Indonesian UMKM order & customer data.

What it does
  * Reads CSV (auto-detects delimiter , ; or tab, UTF-8/UTF-8 BOM/Latin-1) and .xlsx (via openpyxl if installed)
  * Auto-detects columns (nama, telepon/wa/hp, email, harga/total, tanggal, kota, ...) or use --map
  * Trims whitespace, collapses double spaces, fixes casing (names -> Title Case, emails -> lowercase)
  * Normalizes Indonesian phone numbers: 08..., +62 8..., 0812-3456-7890, 628... -> 628...
  * Parses messy Rupiah strings: "Rp. 75.000,-", "75k", "75,000", "1,5jt" -> integer 75000
  * Parses dates in common Indonesian formats -> YYYY-MM-DD
  * Removes duplicate rows (full row or by key columns such as phone)
  * Flags invalid rows into an error report CSV with reasons
  * Exports a clean CSV + summary JSON

Bahasa Indonesia: pembersih data pesanan/pelanggan UMKM yang berantakan.

Author: Alfin Nafiis Nasrullah - https://github.com/seventeen2007
License: MIT
"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import io
import json
import os
import re
import sys
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP

__version__ = "1.0.0"

COLUMN_ALIASES = {
    "name": ["nama", "nama pelanggan", "nama customer", "customer", "pelanggan", "name", "customer name", "nama pembeli"],
    "phone": ["telepon", "telp", "telpon", "no hp", "no. hp", "nohp", "hp", "whatsapp", "wa", "no wa", "no. wa",
              "nomor whatsapp", "phone", "nomor hp", "kontak", "no telepon", "handphone"],
    "email": ["email", "e-mail", "surel", "alamat email"],
    "price": ["harga", "total", "total harga", "nominal", "price", "amount", "jumlah bayar", "omzet", "harga satuan",
              "total bayar", "nilai"],
    "qty": ["qty", "jumlah", "kuantitas", "quantity", "banyak"],
    "date": ["tanggal", "tgl", "date", "tanggal order", "tanggal pesanan", "order date", "waktu"],
    "city": ["kota", "city", "kabupaten", "kota/kabupaten"],
    "address": ["alamat", "address", "alamat lengkap"],
    "product": ["produk", "product", "barang", "item", "nama produk", "pesanan"],
}

NAME_KEEP_UPPER = {"PT", "CV", "UD", "TBK", "UMKM"}
MONTHS_ID = {
    "januari": 1, "jan": 1, "februari": 2, "feb": 2, "maret": 3, "mar": 3, "april": 4, "apr": 4, "mei": 5,
    "juni": 6, "jun": 6, "juli": 7, "jul": 7, "agustus": 8, "agu": 8, "agt": 8, "september": 9, "sep": 9,
    "oktober": 10, "okt": 10, "november": 11, "nov": 11, "desember": 12, "des": 12,
}


class CleanerError(Exception):
    pass


# ------------------------------------------------------------------ readers
def read_table(path: str, sheet: str | None = None) -> tuple[list[str], list[dict]]:
    if path.lower().endswith((".xlsx", ".xlsm")):
        try:
            import openpyxl  # type: ignore
        except ImportError as exc:  # pragma: no cover
            raise CleanerError("File .xlsx membutuhkan openpyxl (pip install openpyxl), atau simpan sebagai CSV") from exc
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb[sheet] if sheet else wb.active
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            return [], []
        headers = [str(h).strip() if h is not None else f"kolom_{i+1}" for i, h in enumerate(rows[0])]
        data = []
        for r in rows[1:]:
            if all(v is None or str(v).strip() == "" for v in r):
                continue
            data.append({h: ("" if v is None else (v.isoformat() if isinstance(v, (dt.date, dt.datetime)) else str(v)))
                         for h, v in zip(headers, r)})
        return headers, data

    with open(path, "rb") as fh:
        raw = fh.read()
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    sample = text[:4096]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        delim = dialect.delimiter
    except csv.Error:
        delim = max(",;\t|", key=sample.count)
    reader = csv.reader(io.StringIO(text), delimiter=delim)
    rows = [r for r in reader if any(c.strip() for c in r)]
    if not rows:
        return [], []
    headers = [h.strip() or f"kolom_{i+1}" for i, h in enumerate(rows[0])]
    data = []
    for r in rows[1:]:
        r = r + [""] * (len(headers) - len(r))
        data.append({h: r[i] for i, h in enumerate(headers)})
    return headers, data


def detect_columns(headers: list[str]) -> dict[str, str]:
    """Map semantic field -> header name."""
    mapping: dict[str, str] = {}
    norm = {h: re.sub(r"\s+", " ", h.strip().lower().replace("_", " ")) for h in headers}
    for field, aliases in COLUMN_ALIASES.items():
        for h, n in norm.items():
            if n in aliases and h not in mapping.values():
                mapping[field] = h
                break
    # loose contains match for remaining fields
    for field, aliases in COLUMN_ALIASES.items():
        if field in mapping:
            continue
        for h, n in norm.items():
            if h in mapping.values():
                continue
            if any(len(a) >= 4 and a in n for a in aliases):
                mapping[field] = h
                break
    return mapping


# ------------------------------------------------------------------ normalizers
def clean_text(value: str) -> str:
    return re.sub(r"\s+", " ", str(value or "").replace("\u00a0", " ")).strip()


def title_name(value: str) -> str:
    s = clean_text(value)
    words = []
    for w in s.split(" "):
        bare = w.strip(".,").upper()
        if bare in NAME_KEEP_UPPER:
            words.append(w.upper())
        elif w.lower() in ("bin", "binti") :
            words.append(w.lower())
        else:
            words.append("-".join(p[:1].upper() + p[1:].lower() for p in w.split("-")))
    return " ".join(words)


def normalize_phone(value: str) -> tuple[str, str | None]:
    """Return (normalized, error). Empty input returns ('', None)."""
    s = clean_text(value)
    if not s:
        return "", None
    if re.search(r"[A-Za-z]", s.replace("+", "")):
        return s, "nomor telepon mengandung huruf"
    digits = re.sub(r"\D", "", s)
    if digits.startswith("620"):
        digits = "62" + digits[3:]
    elif digits.startswith("0"):
        digits = "62" + digits[1:]
    elif digits.startswith("8"):
        digits = "62" + digits
    if not digits.startswith("62"):
        return s, "nomor telepon bukan nomor Indonesia"
    if not digits.startswith("628"):
        return s, "nomor bukan nomor HP (tidak diawali 08/628)"
    if not (10 <= len(digits) <= 15):
        return s, f"panjang nomor telepon tidak valid ({len(digits)} digit)"
    return digits, None


def parse_rupiah(value: str) -> tuple[int | None, str | None]:
    """Parse messy Indonesian price strings to integer Rupiah."""
    s = clean_text(value).lower()
    if s == "":
        return None, None
    neg = s.startswith("-") or (s.startswith("(") and s.endswith(")"))
    s = re.sub(r"^(rp|idr)\.?\s*", "", s).replace(",-", "").strip()
    s = s.strip("()").lstrip("-").strip()
    mult = Decimal(1)
    m = re.fullmatch(r"([\d.,]+)\s*(rb|ribu|k|jt|juta|m)?", s)
    if not m:
        return None, f"harga tidak dapat dibaca: '{value}'"
    num, suffix = m.group(1), m.group(2)
    if suffix in ("rb", "ribu", "k"):
        mult = Decimal(1000)
    elif suffix in ("jt", "juta", "m"):
        mult = Decimal(1_000_000)

    if mult != 1:
        # With a multiplier, a single separator is decimal: 1,5jt / 1.5jt
        num = num.replace(",", ".")
        if num.count(".") > 1:
            return None, f"harga tidak dapat dibaca: '{value}'"
        try:
            val = Decimal(num) * mult
        except InvalidOperation:
            return None, f"harga tidak dapat dibaca: '{value}'"
    else:
        seps = [c for c in num if c in ".,"]
        if not seps:
            val = Decimal(num)
        else:
            last = max(num.rfind("."), num.rfind(","))
            tail = num[last + 1:]
            distinct = set(seps)
            if len(distinct) == 2:
                # last separator is decimal separator
                intpart = re.sub(r"[.,]", "", num[:last])
                val = Decimal(intpart + "." + tail) if len(tail) != 3 or True else Decimal(intpart + tail)
                if len(tail) == 3:
                    # e.g. "1.234,567" unlikely for rupiah; treat last as thousands if 3 digits
                    val = Decimal(re.sub(r"[.,]", "", num))
            else:
                groups = re.split(r"[.,]", num)
                if len(groups) > 2:
                    if all(len(g) == 3 for g in groups[1:]):
                        val = Decimal("".join(groups))
                    else:
                        return None, f"harga tidak dapat dibaca: '{value}'"
                elif len(tail) == 3:
                    # thousands separator: 75.000 / 75,000
                    val = Decimal("".join(groups))
                elif len(tail) in (1, 2) and len(groups[0]) <= 3 and groups[0] != "":
                    # decimal: 75,5 / 75.50 -> rounded
                    val = Decimal(groups[0] + "." + tail)
                else:
                    val = Decimal("".join(groups))
    result = int(val.quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    if neg:
        result = -result
    return result, None


def parse_date(value: str) -> tuple[str, str | None]:
    s = clean_text(value)
    if not s:
        return "", None
    s2 = s.split(" ")[0] if re.match(r"^\d{4}-\d{2}-\d{2}[ T]", s) else s
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%Y/%m/%d", "%d/%m/%y", "%d-%m-%y"):
        try:
            return dt.datetime.strptime(s2, fmt).date().isoformat(), None
        except ValueError:
            pass
    m = re.fullmatch(r"(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})", s)
    if m and m.group(2).lower() in MONTHS_ID:
        try:
            return dt.date(int(m.group(3)), MONTHS_ID[m.group(2).lower()], int(m.group(1))).isoformat(), None
        except ValueError:
            pass
    return s, f"tanggal tidak dikenali: '{value}'"


EMAIL_RE = re.compile(r"^[A-Za-z0-9._%+\-]+@[A-Za-z0-9\-]+(\.[A-Za-z0-9\-]+)*\.[A-Za-z]{2,}$")


def normalize_email(value: str) -> tuple[str, str | None]:
    s = clean_text(value).lower().replace(" ", "")
    if not s:
        return "", None
    if not EMAIL_RE.match(s):
        return s, f"email tidak valid: '{value}'"
    return s, None


# ------------------------------------------------------------------ main cleaning
def clean_rows(headers: list[str], rows: list[dict], mapping: dict[str, str] | None = None,
               dedupe_by: list[str] | None = None, required: list[str] | None = None,
               keep_invalid: bool = False) -> dict:
    mapping = dict(mapping) if mapping else detect_columns(headers)
    required = required or []
    out_headers = list(headers)
    extra = []
    if "phone" in mapping:
        extra.append("telepon_asli")
    if "price" in mapping:
        extra.append("harga_asli")

    cleaned: list[dict] = []
    errors: list[dict] = []
    seen: dict[tuple, int] = {}
    duplicates = 0
    changes = {"nama_dirapikan": 0, "telepon_dinormalisasi": 0, "harga_diparse": 0, "tanggal_dinormalisasi": 0,
               "email_dinormalisasi": 0}

    for idx, row in enumerate(rows, start=2):  # line number in file (header = 1)
        new = {h: clean_text(row.get(h, "")) for h in headers}
        problems: list[str] = []

        if "name" in mapping:
            h = mapping["name"]
            fixed = title_name(new[h])
            if fixed != row.get(h, ""):
                changes["nama_dirapikan"] += 1
            new[h] = fixed
        if "city" in mapping:
            h = mapping["city"]
            new[h] = title_name(new[h])
        if "phone" in mapping:
            h = mapping["phone"]
            new["telepon_asli"] = clean_text(row.get(h, ""))
            norm, err = normalize_phone(new[h])
            if err:
                problems.append(err)
            elif norm and norm != new["telepon_asli"]:
                changes["telepon_dinormalisasi"] += 1
            new[h] = norm
        if "email" in mapping:
            h = mapping["email"]
            norm, err = normalize_email(new[h])
            if err:
                problems.append(err)
            elif norm != row.get(h, ""):
                changes["email_dinormalisasi"] += 1
            new[h] = norm
        if "price" in mapping:
            h = mapping["price"]
            new["harga_asli"] = clean_text(row.get(h, ""))
            val, err = parse_rupiah(new[h])
            if err:
                problems.append(err)
            elif val is not None:
                if str(val) != new["harga_asli"]:
                    changes["harga_diparse"] += 1
                if val < 0:
                    problems.append("harga negatif")
            new[h] = "" if val is None else str(val)
        if "qty" in mapping:
            h = mapping["qty"]
            if new[h]:
                if re.fullmatch(r"\d+", new[h]) and int(new[h]) > 0:
                    new[h] = str(int(new[h]))
                else:
                    problems.append(f"jumlah tidak valid: '{new[h]}'")
        if "date" in mapping:
            h = mapping["date"]
            norm, err = parse_date(new[h])
            if err:
                problems.append(err)
            elif norm and norm != clean_text(row.get(h, "")):
                changes["tanggal_dinormalisasi"] += 1
            new[h] = norm

        for field in required:
            h = mapping.get(field, field)
            if not new.get(h):
                problems.append(f"kolom wajib '{h}' kosong")
        if "name" in mapping and not new[mapping["name"]] and "name" not in required:
            problems.append("nama kosong")

        if problems and not keep_invalid:
            errors.append({"baris": idx, "alasan": "; ".join(problems), **{h: row.get(h, "") for h in headers}})
            continue

        if dedupe_by:
            key = tuple(new.get(mapping.get(f, f), "").lower() for f in dedupe_by)
            if all(k == "" for k in key):
                key = tuple(new[h].lower() for h in headers)
        else:
            key = tuple(new[h].lower() for h in headers)
        if key in seen:
            duplicates += 1
            errors.append({"baris": idx, "alasan": f"duplikat dari baris {seen[key]}",
                           **{h: row.get(h, "") for h in headers}})
            continue
        seen[key] = idx
        if problems:
            new["_masalah"] = "; ".join(problems)
        cleaned.append(new)

    final_headers = out_headers + [e for e in extra if e not in out_headers]
    if keep_invalid:
        final_headers.append("_masalah")
    return {
        "headers": final_headers,
        "rows": cleaned,
        "errors": errors,
        "mapping": mapping,
        "summary": {
            "rows_input": len(rows),
            "rows_clean": len(cleaned),
            "rows_invalid": sum(1 for e in errors if not e["alasan"].startswith("duplikat")),
            "rows_duplicate": duplicates,
            "columns_detected": mapping,
            "changes": changes,
        },
    }


def write_csv(path: str, headers: list[str], rows: list[dict]) -> None:
    with open(path, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.DictWriter(fh, fieldnames=headers, extrasaction="ignore")
        w.writeheader()
        for r in rows:
            w.writerow({h: r.get(h, "") for h in headers})


def parse_map(spec: str | None) -> dict[str, str] | None:
    if not spec:
        return None
    mapping = {}
    for part in spec.split(","):
        if "=" not in part:
            raise CleanerError(f"Format --map salah: '{part}' (gunakan field=Kolom)")
        k, v = part.split("=", 1)
        mapping[k.strip()] = v.strip()
    return mapping


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="cleaner.py",
        description="Bersihkan data pesanan/pelanggan UMKM dari CSV/XLSX.",
        epilog="Contoh: python cleaner.py samples/pesanan-berantakan.csv --outdir output --dedupe-by phone")
    p.add_argument("input", help="File CSV atau XLSX")
    p.add_argument("--outdir", default="output", help="Folder hasil (default: output)")
    p.add_argument("--sheet", help="Nama sheet untuk .xlsx")
    p.add_argument("--map", help="Pemetaan kolom manual, mis. 'name=Nama Pembeli,phone=Kontak,price=Total'")
    p.add_argument("--dedupe-by", help="Hapus duplikat berdasarkan field, mis. 'phone' atau 'phone,name' (default: seluruh baris)")
    p.add_argument("--required", help="Field wajib yang tidak boleh kosong, mis. 'name,phone'")
    p.add_argument("--keep-invalid", action="store_true", help="Tetap simpan baris bermasalah di file bersih dengan kolom _masalah")
    p.add_argument("--prefix", help="Awalan nama file hasil (default: nama file input)")
    p.add_argument("--quiet", action="store_true")
    p.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return p


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        headers, rows = read_table(args.input, args.sheet)
        if not headers:
            raise CleanerError("File kosong atau tidak memiliki header")
        mapping = parse_map(args.map)
        if mapping:
            missing = [v for v in mapping.values() if v not in headers]
            if missing:
                raise CleanerError(f"Kolom tidak ditemukan: {', '.join(missing)}. Kolom tersedia: {', '.join(headers)}")
        dedupe_by = [s.strip() for s in args.dedupe_by.split(",")] if args.dedupe_by else None
        required = [s.strip() for s in args.required.split(",")] if args.required else None
        result = clean_rows(headers, rows, mapping, dedupe_by, required, args.keep_invalid)
    except (CleanerError, OSError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    os.makedirs(args.outdir, exist_ok=True)
    prefix = args.prefix or os.path.splitext(os.path.basename(args.input))[0]
    clean_path = os.path.join(args.outdir, f"{prefix}-bersih.csv")
    err_path = os.path.join(args.outdir, f"{prefix}-error.csv")
    sum_path = os.path.join(args.outdir, f"{prefix}-ringkasan.json")
    write_csv(clean_path, result["headers"], result["rows"])
    write_csv(err_path, ["baris", "alasan"] + headers, result["errors"])
    summary = dict(result["summary"])
    summary.update({"input": os.path.abspath(args.input), "clean_csv": os.path.abspath(clean_path),
                    "error_csv": os.path.abspath(err_path), "generated_at": dt.datetime.now().astimezone().isoformat(timespec="seconds"),
                    "tool": f"excel-csv-cleaner-umkm {__version__}"})
    with open(sum_path, "w", encoding="utf-8") as fh:
        json.dump(summary, fh, ensure_ascii=False, indent=2)
    if not args.quiet:
        s = result["summary"]
        print(f"Excel/CSV Cleaner UMKM v{__version__}")
        print(f"Input            : {args.input} ({s['rows_input']} baris)")
        print(f"Kolom terdeteksi : " + ", ".join(f"{k}={v}" for k, v in s["columns_detected"].items()))
        print(f"Baris bersih     : {s['rows_clean']}")
        print(f"Baris tidak valid: {s['rows_invalid']}")
        print(f"Duplikat dihapus : {s['rows_duplicate']}")
        for k, v in s["changes"].items():
            print(f"  - {k.replace('_', ' ')}: {v}")
        print(f"Hasil bersih     : {clean_path}")
        print(f"Laporan error    : {err_path}")
        print(f"Ringkasan JSON   : {sum_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
