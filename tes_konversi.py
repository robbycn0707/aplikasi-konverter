"""Tes semua konversi pakai file contoh. Jalanin: .venv\\Scripts\\python.exe tes_konversi.py"""
import hashlib
import shutil
import sys
import time
from pathlib import Path

import pymupdf
from docx import Document
from openpyxl import Workbook
from PIL import Image, ImageDraw

import konversi as k

T = Path(__file__).resolve().parent / "_tes"
shutil.rmtree(T, ignore_errors=True)
T.mkdir()

d = Document()
d.add_heading("Judul Contoh", 0)
d.add_paragraph("Paragraf pertama buat tes konversi.")
t = d.add_table(2, 2)
t.style = "Table Grid"
for i, c in enumerate(("Nama", "Kota", "Budi", "Medan")):
    t.cell(i // 2, i % 2).text = c
d.add_page_break()
d.add_paragraph("Isi halaman dua.")
d.save(T / "contoh.docx")

wb = Workbook()
ws = wb.active
for r in range(1, 31):
    ws.append([f"K{c}-{r}" for c in range(1, 16)])
wb.create_sheet("Dua")["A1"] = "SheetKedua"
wb.save(T / "lebar.xlsx")
(T / "data.csv").write_text("nama,nilai\nAni,90\n")

im = Image.new("RGBA", (600, 400), (0, 0, 0, 0))
ImageDraw.Draw(im).rectangle((100, 100, 300, 300), fill=(220, 40, 40, 255))
im.save(T / "transparan.png")
ex = Image.Exif()
ex[274] = 6
Image.new("RGB", (800, 500), (30, 120, 200)).save(T / "foto miring.jpg", exif=ex)
Image.new("CMYK", (200, 100), (0, 200, 200, 0)).save(T / "cmyk.jpg")
Image.new("I;16", (50, 50), 32896).save(T / "bit16.png")

p = pymupdf.open()
p.new_page().insert_text((72, 72), "rahasia")
p.save(T / "kunci.pdf", encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="x", owner_pw="x")
(T / "palsu.pdf").write_text("bukan pdf")
(T / "palsu.png").write_text("bukan gambar")

asli = {f: hashlib.md5(f.read_bytes()).hexdigest() for f in T.iterdir()}
out = T / "hasil"
out.mkdir()
gagal = 0


def tes(nama, fn):
    global gagal
    m = time.time()
    try:
        info = fn()
        print(f"OK    {nama} ({time.time() - m:.1f}s) {info or ''}")
    except Exception as e:
        gagal += 1
        print(f"GAGAL {nama}: {type(e).__name__}: {e}")


def teks(f):
    with pymupdf.open(f) as x:
        return x.page_count, "".join(h.get_text() for h in x)


def word_pdf():
    k.konversi([T / "contoh.docx"], "pdf", out / "word.pdf")
    n, s = teks(out / "word.pdf")
    assert n == 2 and "Medan" in s and "halaman dua" in s, (n, s)


def excel_pdf():
    k.konversi([T / "lebar.xlsx"], "pdf", out / "excel.pdf")
    n, s = teks(out / "excel.pdf")
    assert n == 2 and "K15-30" in s and "SheetKedua" in s, n
    return f"{n} halaman"


def csv_pdf():
    k.konversi([T / "data.csv"], "pdf", out / "csv.pdf")
    assert "Ani" in teks(out / "csv.pdf")[1]


def png_jpg():
    k.konversi([T / "transparan.png"], "jpg", out / "a.jpg")
    x = Image.open(out / "a.jpg")
    assert x.format == "JPEG" and min(x.getpixel((5, 5))) > 250 and x.getpixel((200, 200))[0] > 200


def jpg_png():
    k.konversi([T / "foto miring.jpg"], "png", out / "b.png")
    x = Image.open(out / "b.png")
    assert x.format == "PNG" and x.size == (500, 800), x.size


def cmyk_16():
    k.konversi([T / "cmyk.jpg"], "png", out / "c.png")
    assert Image.open(out / "c.png").mode == "RGB"
    k.konversi([T / "bit16.png"], "jpg", out / "d.jpg")
    v = Image.open(out / "d.jpg").getpixel((20, 20))[0]
    assert 120 < v < 136, v


def gambar_pdf():
    k.konversi([T / "foto miring.jpg"], "pdf", out / "satu.pdf")
    k.konversi([T / "foto miring.jpg", T / "transparan.png"], "pdf", out / "gabung.pdf")
    assert teks(out / "satu.pdf")[0] == 1 and teks(out / "gabung.pdf")[0] == 2


def pdf_gambar():
    for f in ("jpg", "png"):
        h, _ = k.konversi([out / "word.pdf"], f, out / f"hal.{f}")
        assert len(h) == 2 and all(Image.open(x).width > 1500 for x in h), h
    h, _ = k.konversi([out / "satu.pdf"], "png", out / "tunggal.png")
    assert h == [out / "tunggal.png"]
    h, _ = k.konversi([out / "word.pdf"], "jpg", out / "hal.jpg")
    assert "(2)" in h[0].name, "halaman lama ketimpa"


def pdf_word():
    _, c = k.konversi([out / "word.pdf"], "word", out / "balik.docx")
    x = Document(out / "balik.docx")
    s = "\n".join(q.text for q in x.paragraphs)
    assert "Paragraf pertama" in s and "halaman dua" in s, s
    assert any("Medan" in c.text for tb in x.tables for r in tb.rows for c in r.cells), "tabel hilang"
    _, c2 = k.konversi([out / "satu.pdf"], "word", out / "scan.docx")
    assert "scan" in c2
    return f"{len(x.tables)} tabel kebaca"


def salah(f, target):
    def fn():
        try:
            k.konversi([f], target, out / ("x" + k.EKSTENSI[target]))
        except k.GagalKonversi as e:
            return f"-> {e}"
        raise AssertionError("harusnya ditolak")
    return fn


def word_kunci():
    import win32com.client
    a = win32com.client.DispatchEx("Word.Application")
    try:
        a.DisplayAlerts = 0
        dd = a.Documents.Add()
        dd.Password = "abc"
        dd.SaveAs2(str(T / "kunci.docx"), 16)
        dd.Close(False)
    finally:
        a.Quit()
    return salah(T / "kunci.docx", "pdf")()


def excel_kunci():
    import win32com.client
    a = win32com.client.DispatchEx("Excel.Application")
    try:
        a.DisplayAlerts = False
        b = a.Workbooks.Add()
        b.SaveAs(str(T / "kunci.xlsx"), 51, Password="abc")
        b.Close(False)
    finally:
        a.Quit()
    return salah(T / "kunci.xlsx", "pdf")()


def asli_utuh():
    for f, h in asli.items():
        assert hashlib.md5(f.read_bytes()).hexdigest() == h, f
    assert not any(q.is_dir() and q.name.startswith("tmp") for q in k.TMP_ROOT.iterdir())


for n, f in [("Word -> PDF", word_pdf), ("Excel -> PDF", excel_pdf), ("CSV -> PDF", csv_pdf),
             ("PNG -> JPG", png_jpg), ("JPG -> PNG", jpg_png), ("CMYK dan PNG 16-bit", cmyk_16),
             ("Gambar -> PDF", gambar_pdf), ("PDF -> JPG/PNG", pdf_gambar), ("PDF -> Word", pdf_word),
             ("PDF terkunci", salah(T / "kunci.pdf", "png")), ("PDF palsu", salah(T / "palsu.pdf", "png")),
             ("PNG palsu", salah(T / "palsu.png", "jpg")), ("Word -> PNG ditolak", salah(T / "contoh.docx", "png")),
             ("Word terkunci", word_kunci), ("Excel terkunci", excel_kunci), ("File asli utuh", asli_utuh)]:
    tes(n, f)
print("GAGAL:", gagal)
sys.exit(bool(gagal))
