# Aplikasi Konverter

Aplikasi kecil buat Windows 11: pencet **Ctrl+Alt+K**, seret file ke format yang dimau, lalu pilih lokasi simpannya. Semua proses jalan di laptop, nggak ada file yang diunggah.

## Konversi yang didukung

| Dari | Ke |
|---|---|
| Word (.docx, .doc, .rtf) | PDF |
| Excel (.xlsx, .xls, .xlsm, .csv) | PDF |
| JPG | PNG, PDF |
| PNG | JPG, PDF |
| PDF | Word, JPG, PNG |

Beberapa gambar bisa digabung jadi satu PDF. File asli nggak diubah.

## Yang dibutuhin

- Windows 11
- Python 3.12
- Microsoft Word dan Excel (cuma buat Word/Excel ke PDF)

## Cara pasang

Jalanin di PowerShell, dari folder ini:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
powershell -ExecutionPolicy Bypass -File .\pasang.ps1
```

`pasang.ps1` bikin shortcut di Start Menu dan Startup (nyala otomatis pas Windows start), lalu langsung nyalain aplikasinya. Nyala otomatis bisa dimatiin di Setelan.

## Isi folder

| File | Isi |
|---|---|
| `app.pyw` | Jendela, Setelan, shortcut, alur file |
| `tampilan.py` | Efek Liquid Glass |
| `konversi.py` | Mesin konversi |
| `pasang.ps1` | Pemasangan shortcut |
| `tes_konversi.py` | Tes semua konversi |
| `tes_tampilan.py` | Tes jendela, animasi, dan Setelan (jendelanya bakal muncul dan tombol ditekan otomatis) |

Pilihan di Setelan disimpan di `setelan.json` (nggak ikut di repo).

## Batasan

- PDF ke Word bisa berantakan, terutama tabel dan layout rumit. PDF hasil scan jadi gambar.
- File yang dikunci password ditolak.
- Efek kaca pakai foto layar di belakang jendela (cuma di memori), jadi nggak ikut gerak kalau di belakangnya ada video.
