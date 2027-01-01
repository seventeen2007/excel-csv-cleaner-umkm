# Excel/CSV Cleaner UMKM

**Pembersih data pesanan dan pelanggan UMKM yang berantakan: duplikat, nomor HP, format Rupiah, huruf besar/kecil, dan baris tidak valid.**
Cleaner for messy Indonesian UMKM order and customer data: duplicates, phone numbers, Rupiah formats, casing, and invalid rows.

![Python](https://img.shields.io/badge/python-3.9%2B-blue) ![Dependencies](https://img.shields.io/badge/dependencies-stdlib%20(openpyxl%20optional)-green) ![License](https://img.shields.io/badge/license-MIT-lightgrey)

## Fitur / Features

| Bahasa Indonesia | English |
|---|---|
| Membaca CSV dengan pemisah `,`, `;`, tab, atau `|` (UTF-8, BOM, Latin-1) dan `.xlsx` bila openpyxl terpasang | Reads CSV with `,`, `;`, tab or `|` delimiters and `.xlsx` if openpyxl is installed |
| Mendeteksi kolom otomatis (nama, telepon/WA/HP, email, harga/total, jumlah, tanggal, kota) atau manual lewat `--map` | Auto-detects columns or maps them manually with `--map` |
| Menghapus spasi berlebih dan merapikan huruf: `  budi   santoso ` → `Budi Santoso`, `PT maju jaya` → `PT Maju Jaya` | Trims whitespace and fixes casing |
| Normalisasi nomor HP: `08...`, `+62 8...`, `0812-3456-7890`, `85733...` → `628...` | Normalizes Indonesian phone numbers to `628...` |
| Membaca harga berantakan: `Rp. 75.000,-`, `75k`, `75,000`, `1,5jt`, `12,5rb` → `75000` | Parses messy Rupiah strings into integers |
| Menyeragamkan tanggal: `01/01/2027`, `2 Januari 2027`, `03-01-2027` → `2027-01-01` | Normalizes dates to `YYYY-MM-DD` |
| Menghapus duplikat (seluruh baris atau berdasarkan kolom seperti nomor HP) | Removes duplicates (whole row or by key columns such as phone) |
| Memisahkan baris tidak valid ke laporan error CSV lengkap dengan alasan | Flags invalid rows into an error report CSV with reasons |
| Menghasilkan CSV bersih + ringkasan JSON; nilai asli disimpan di kolom `telepon_asli` dan `harga_asli` | Exports clean CSV + summary JSON; original values kept for traceability |

## Instalasi / Install

```bash
git clone https://github.com/seventeen2007/excel-csv-cleaner-umkm.git
cd excel-csv-cleaner-umkm
pip install openpyxl   # opsional, hanya untuk file .xlsx / optional, only for .xlsx
```

## Penggunaan / CLI usage

```bash
# Bersihkan file contoh / Clean the sample file
python3 cleaner.py samples/pesanan-berantakan.csv --outdir output

# Hapus duplikat berdasarkan nomor HP / Deduplicate by phone number
python3 cleaner.py samples/pesanan-berantakan.csv --outdir output --dedupe-by phone

# Pemetaan kolom manual / Manual column mapping
python3 cleaner.py data.csv --map "name=Nama Pembeli,phone=Kontak,price=Total Bayar"

# Kolom wajib / Required fields
python3 cleaner.py data.csv --required name,phone

# Tetap simpan baris bermasalah dengan kolom _masalah / Keep invalid rows flagged
python3 cleaner.py data.csv --keep-invalid

# File Excel / Excel file
python3 cleaner.py data.xlsx --sheet Sheet1
```

Hasil / Outputs (prefix = nama file input):

- `<prefix>-bersih.csv` - data bersih / clean data
- `<prefix>-error.csv` - baris tidak valid & duplikat + alasan / invalid & duplicate rows + reasons
- `<prefix>-ringkasan.json` - statistik pembersihan / cleaning statistics

## Contoh output / Sample output

```text
Excel/CSV Cleaner UMKM v1.0.0
Input            : samples/pesanan-berantakan.csv (13 baris)
Kolom terdeteksi : name=Nama Pelanggan, email=Email, price=Total Harga, qty=Jumlah, date=Tanggal, city=Kota, product=Produk, phone=No. WhatsApp
Baris bersih     : 7
Baris tidak valid: 5
Duplikat dihapus : 1
```

Data bersih / Clean data ([examples/pesanan-berantakan-bersih.csv](examples/pesanan-berantakan-bersih.csv)):

```csv
Nama Pelanggan,No. WhatsApp,Email,Produk,Jumlah,Total Harga,Tanggal,Kota,telepon_asli,harga_asli
Budi Santoso,6281234567890,budi.santoso@email.com,Kebab Original,2,30000,2027-01-01,Gresik,0812-3456-7890,"Rp. 30.000,-"
Sari Wulandari,6285711112222,sari@example.com,Kebab Jumbo,1,75000,2027-01-01,Surabaya,+62 857 1111 2222,75k
Andi Pratama,6285733344455,andi@example.com,Es Teh Manis,3,15000,2027-01-02,Sidoarjo,85733344455,"15,000"
```

Laporan error / Error report ([examples/pesanan-berantakan-error.csv](examples/pesanan-berantakan-error.csv)):

```csv
baris,alasan,Nama Pelanggan,...
5,email tidak valid: 'dewi@@example',Dewi Lestari,...
6,panjang nomor telepon tidak valid (8 digit),Rudi Hartono,...
7,duplikat dari baris 2,  budi   santoso ,...
9,nama kosong,,...
10,harga tidak dapat dibaca: 'tiga puluh ribu'; jumlah tidak valid: 'dua',Agus Salim,...
11,tanggal tidak dikenali: '32/01/2027',Rina Marlina,...
```

## Tes / Tests

```bash
python3 -m unittest discover -s tests -v
```

14 tes mencakup normalisasi nomor HP, parsing Rupiah, tanggal, deteksi kolom, deduplikasi, laporan error, XLSX, dan CLI.
14 tests covering phone normalization, Rupiah parsing, dates, column detection, deduplication, error reports, XLSX, and the CLI.

## Lisensi / License

MIT - lihat [LICENSE](LICENSE).

---

Dibuat oleh / Built by **Alfin Nafiis Nasrullah** · [GitHub @seventeen2007](https://github.com/seventeen2007) · [Katalog & Jasa / Services](https://katalog-digital.apps.grok.bot)
