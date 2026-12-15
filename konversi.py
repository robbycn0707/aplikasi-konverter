"""Mesin konversi. Semua jalan lokal di laptop, file asli nggak pernah diubah."""
import os
import shutil
import tempfile
from pathlib import Path

WORD = {".doc", ".docx", ".rtf"}
EXCEL = {".xls", ".xlsx", ".xlsm", ".csv"}
GAMBAR = {".jpg", ".jpeg", ".png"}
PDF = {".pdf"}

EKSTENSI = {"pdf": ".pdf", "word": ".docx", "jpg": ".jpg", "png": ".png"}
NAMA = {"pdf": "PDF", "word": "Word", "jpg": "JPG", "png": "PNG"}
DPI = 200
TMP_ROOT = Path(__file__).resolve().parent / "_tmp"


class GagalKonversi(Exception):
    """Pesannya langsung ditampilin ke user."""


def target_untuk(path):
    """Format tujuan yang bisa dipilih buat satu file."""
    ext = Path(path).suffix.lower()
    if ext in WORD or ext in EXCEL:
        return {"pdf"}
    if ext in PDF:
        return {"word", "jpg", "png"}
    if ext in (".jpg", ".jpeg"):
        return {"png", "pdf"}
    if ext == ".png":
        return {"jpg", "pdf"}
    return set()


def nama_kosong(path):
    """Nama file yang belum dipakai: 'a.pdf' -> 'a (2).pdf'."""
    path = Path(path)
    calon, n = path, 2
    while calon.exists():
        calon = path.with_name(f"{path.stem} ({n}){path.suffix}")
        n += 1
    return calon


def _taruh(sementara, tujuan):
    try:
        shutil.copyfile(sementara, tujuan)
    except PermissionError:
        raise GagalKonversi(
            f"Nggak bisa nyimpen {Path(tujuan).name}. Filenya lagi kebuka, "
            "atau foldernya nggak boleh ditulis.")


# ---------- Office ----------

def _office_ke_pdf(asal, hasil, kerja):
    import pythoncom
    import pywintypes
    import win32com.client

    # docx/xlsx yang dikunci isinya dibungkus "EncryptedPackage". Dicek duluan
    # karena Office bisa mikir puluhan detik sebelum nolak passwordnya.
    if asal.suffix.lower() in (".docx", ".xlsx", ".xlsm"):
        isi = asal.read_bytes()
        if isi[:4] == b"\xd0\xcf\x11\xe0" and "EncryptedPackage".encode("utf-16-le") in isi:
            raise GagalKonversi(f"{asal.name} dikunci password. Buka kuncinya dulu.")

    # Yang dibuka salinannya, jadi file asli aman walaupun lagi kebuka.
    salinan = kerja / ("sumber" + asal.suffix.lower())
    shutil.copyfile(asal, salinan)
    pythoncom.CoInitialize()
    app = dok = None
    try:
        # DispatchEx = proses Office sendiri, nggak ganggu yang lagi dibuka user.
        if asal.suffix.lower() in WORD:
            app = win32com.client.DispatchEx("Word.Application")
            app.Visible = False
            app.DisplayAlerts = 0
            app.AutomationSecurity = 3  # makro dimatiin
            # Password asal-asalan: file terkunci jadi error, bukan popup ngegantung.
            dok = app.Documents.Open(str(salinan), ConfirmConversions=False,
                                     ReadOnly=True, AddToRecentFiles=False,
                                     PasswordDocument="?")
            dok.ExportAsFixedFormat(str(hasil), 17)
        else:
            app = win32com.client.DispatchEx("Excel.Application")
            app.Visible = False
            app.DisplayAlerts = False
            app.AutomationSecurity = 3
            dok = app.Workbooks.Open(str(salinan), UpdateLinks=0, ReadOnly=True,
                                     Password="?", AddToMru=False, Local=True)
            for sheet in dok.Worksheets:
                try:
                    ps = sheet.PageSetup
                    if ps.Zoom == 100:  # setelan bawaan: pasin lebar ke 1 halaman
                        ps.Zoom = False
                        ps.FitToPagesWide = 1
                        ps.FitToPagesTall = False
                except pywintypes.com_error:
                    pass  # nggak ada printer: pakai setelan apa adanya
            dok.ExportAsFixedFormat(0, str(hasil))
    except pywintypes.com_error as e:
        rinci = (e.excepinfo[2] if e.excepinfo and e.excepinfo[2] else e.strerror) or ""
        if "password" in rinci.lower() or "kata sandi" in rinci.lower():
            raise GagalKonversi(f"{asal.name} dikunci password. Buka kuncinya dulu.")
        raise GagalKonversi(f"Office gagal buka atau ekspor {asal.name}. {rinci.strip()}")
    finally:
        try:
            if dok is not None:
                dok.Close(False)
        except Exception:
            pass
        try:
            if app is not None:
                app.Quit()
        except Exception:
            pass
        dok = app = None
        pythoncom.CoUninitialize()


# ---------- Gambar ----------

def _buka_gambar(path):
    from PIL import Image, ImageOps
    try:
        im = Image.open(path)
        im.load()
    except Exception:
        raise GagalKonversi(f"{Path(path).name} rusak atau bukan gambar beneran.")
    icc = im.info.get("icc_profile") if im.mode in ("RGB", "RGBA") else None
    im = ImageOps.exif_transpose(im)  # foto HP yang miring dilurusin
    if im.mode.startswith("I"):  # PNG 16-bit
        im = im.convert("I").point(lambda v: v / 257).convert("L")
    return im, icc


def _rata_putih(im):
    """Bagian transparan jadi putih (JPG dan PDF nggak punya transparansi)."""
    from PIL import Image
    if im.mode in ("RGBA", "LA", "PA") or "transparency" in im.info:
        im = im.convert("RGBA")
        latar = Image.new("RGB", im.size, "white")
        latar.paste(im, mask=im.getchannel("A"))
        return latar
    return im.convert("RGB")


def _gambar_ke_gambar(asal, target, hasil):
    im, icc = _buka_gambar(asal)
    opsi = {"icc_profile": icc} if icc else {}
    if target == "jpg":
        _rata_putih(im).save(hasil, "JPEG", quality=95, subsampling=0, **opsi)
    else:
        if im.mode not in ("RGB", "RGBA", "L", "LA", "P", "1"):
            im = im.convert("RGB")
        im.save(hasil, "PNG", **opsi)


def _gambar_ke_pdf(daftar, hasil):
    import pymupdf
    import io
    dok = pymupdf.open()
    for path in daftar:
        im, _ = _buka_gambar(path)
        im = _rata_putih(im)
        buf = io.BytesIO()
        if Path(path).suffix.lower() == ".png":
            im.save(buf, "PNG")  # tulisan / screenshot tetap tajam
        else:
            im.save(buf, "JPEG", quality=95, subsampling=0)
        # Sisi terpanjang disamain sama A4 (842 pt) biar ukuran halamannya wajar.
        skala = 842 / max(im.size)
        hal = dok.new_page(width=im.width * skala, height=im.height * skala)
        hal.insert_image(hal.rect, stream=buf.getvalue())
    dok.save(hasil, deflate=True)
    dok.close()


# ---------- PDF ----------

def _buka_pdf(asal):
    import pymupdf
    try:
        dok = pymupdf.open(asal)
    except Exception:
        raise GagalKonversi(f"{asal.name} rusak atau bukan PDF beneran.")
    if dok.needs_pass:
        dok.close()
        raise GagalKonversi(f"{asal.name} dikunci password. Buka kuncinya dulu.")
    if dok.page_count == 0:
        dok.close()
        raise GagalKonversi(f"{asal.name} nggak ada halamannya.")
    return dok


def _pdf_ke_gambar(asal, target, kerja):
    dok = _buka_pdf(asal)
    keluar = []
    for i, hal in enumerate(dok):
        f = kerja / f"hal{i + 1}{EKSTENSI[target]}"
        pix = hal.get_pixmap(dpi=DPI, alpha=False)
        if target == "jpg":
            pix.save(f, jpg_quality=95)
        else:
            pix.save(f)
        keluar.append(f)
    dok.close()
    return keluar


def _pdf_ke_word(asal, hasil):
    """Balikin catatan buat user, atau None."""
    dok = _buka_pdf(asal)
    ada_teks = any(hal.get_text().strip() for hal in dok)
    dok.close()
    from pdf2docx import Converter
    cv = Converter(str(asal))
    try:
        cv.convert(str(hasil))
    except Exception as e:
        raise GagalKonversi(f"{asal.name} gagal diubah ke Word. {e}")
    finally:
        cv.close()
    if not hasil.exists():
        raise GagalKonversi(f"{asal.name} gagal diubah ke Word.")
    if not ada_teks:
        return "PDF-nya hasil scan, jadi di Word isinya gambar dan teksnya nggak bisa diedit."
    return "Cek lagi tata letaknya, PDF ke Word kadang geser."


# ---------- Pintu masuk ----------

def konversi(daftar, target, tujuan):
    """Ubah `daftar` file ke `target`, simpan ke path `tujuan`.

    Lebih dari satu file cuma boleh buat gambar -> satu PDF.
    Balikin (list file hasil, catatan atau None).
    """
    daftar = [Path(p) for p in daftar]
    tujuan = Path(tujuan)
    for p in daftar:
        if not p.is_file():
            raise GagalKonversi(f"{p.name} nggak ketemu.")
        if target not in target_untuk(p):
            raise GagalKonversi(f"{p.name} nggak bisa diubah ke {NAMA[target]}.")
    if len(daftar) > 1 and not (
            target == "pdf" and all(p.suffix.lower() in GAMBAR for p in daftar)):
        raise GagalKonversi("Yang bisa digabung cuma gambar ke PDF.")

    TMP_ROOT.mkdir(exist_ok=True)
    kerja = Path(tempfile.mkdtemp(dir=TMP_ROOT))
    try:
        asal, catatan = daftar[0], None
        hasil = kerja / ("hasil" + EKSTENSI[target])
        ext = asal.suffix.lower()
        if ext in WORD | EXCEL:
            _office_ke_pdf(asal, hasil, kerja)
        elif ext in GAMBAR:
            if target == "pdf":
                _gambar_ke_pdf(daftar, hasil)
            else:
                _gambar_ke_gambar(asal, target, hasil)
        elif target == "word":
            catatan = _pdf_ke_word(asal, hasil)
        else:
            halaman = _pdf_ke_gambar(asal, target, kerja)
            if len(halaman) > 1:
                lebar = len(str(len(halaman)))
                keluar = []
                for i, f in enumerate(halaman, 1):
                    t = nama_kosong(tujuan.with_name(
                        f"{tujuan.stem} - hal {i:0{lebar}d}{tujuan.suffix}"))
                    _taruh(f, t)
                    keluar.append(t)
                return keluar, f"{len(keluar)} halaman jadi {len(keluar)} gambar."
            hasil = halaman[0]
        _taruh(hasil, tujuan)
        return [tujuan], catatan
    finally:
        shutil.rmtree(kerja, ignore_errors=True)
