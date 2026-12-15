"""File Converter: shortcut (bawaan Ctrl+Alt+K) -> seret file ke kotak format -> pilih lokasi simpan."""
import ctypes
import json
import logging
import os
import queue
import subprocess
import sys
import threading
import time
import tkinter as tk
import types
from ctypes import wintypes
from pathlib import Path
from tkinter import filedialog, messagebox

SINI = Path(__file__).resolve().parent
sys.path.insert(0, str(SINI))
# pythonw nggak punya konsol, sedangkan pdf2docx suka nulis ke situ.
if sys.stdout is None:
    sys.stdout = open(os.devnull, "w")
if sys.stderr is None:
    sys.stderr = open(os.devnull, "w")

from PIL import ImageTk  # noqa: E402

import konversi as k  # noqa: E402
import tampilan as ui  # noqa: E402
from tampilan import campur  # noqa: E402

user32 = ctypes.WinDLL("user32", use_last_error=True)
kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
kernel32.CreateEventW.restype = wintypes.HANDLE
kernel32.WaitForSingleObject.argtypes = [wintypes.HANDLE, wintypes.DWORD]
kernel32.SetEvent.argtypes = [wintypes.HANDLE]

LEBAR, TINGGI, ATAS, SUDUT = 440, 590, 52, 30
KOTAK = [("pdf", "Word, Excel, JPG, PNG"), ("word", "PDF"), ("jpg", "PNG, PDF"), ("png", "JPG, PDF")]
POLA = {"pdf": "*.docx *.doc *.rtf *.xlsx *.xls *.xlsm *.csv *.jpg *.jpeg *.png",
        "word": "*.pdf", "jpg": "*.png *.pdf", "png": "*.jpg *.jpeg *.pdf"}


def halus(t):
    """Cepat di awal, ngerem pelan di akhir."""
    return 1 - (1 - t) ** 3


BERKAS = SINI / "setelan.json"
BAWAAN = {"gerakan": 1.0, "dpi": 200, "tema": "auto", "kaca": "bening", "mod": 3, "vk": ord("K")}  # mod: 1 Alt, 2 Ctrl, 4 Shift
GERAKAN = [("Mati", 0.0), ("Cepat", 0.6), ("Normal", 1.0), ("Santai", 1.8)]
TEMA = [("Otomatis", "auto"), ("Terang", "terang"), ("Gelap", "gelap")]
KACA = [("Bening", "bening"), ("Sedang", "sedang"), ("Buram", "buram")]
TAJAM = [("Ringan", 150), ("Tajam", 200), ("Paling tajam", 300)]


def sah(mod, vk):
    """Minimal dua tombol bantu, biar nggak ngerebut Ctrl+C dan kawan-kawan."""
    return (mod in (3, 5, 6, 7)
            and (0x30 <= vk <= 0x39 or 0x41 <= vk <= 0x5A or 0x70 <= vk <= 0x7A))


def baca_setelan():
    st = dict(BAWAAN)
    try:
        isi = json.loads(BERKAS.read_text(encoding="utf-8"))
        if isi.get("gerakan") in [v for _, v in GERAKAN]:
            st["gerakan"] = isi["gerakan"]
        if isi.get("dpi") in [v for _, v in TAJAM]:
            st["dpi"] = isi["dpi"]
        if isi.get("tema") in [v for _, v in TEMA]:
            st["tema"] = isi["tema"]
        if isi.get("kaca") in ui.KADAR:
            st["kaca"] = isi["kaca"]
        if sah(isi.get("mod"), isi.get("vk")):
            st["mod"], st["vk"] = isi["mod"], isi["vk"]
    except FileNotFoundError:
        pass
    except Exception:
        logging.exception("setelan.json rusak, pakai bawaan")
    return st


def nama_tombol(mod, vk):
    bagian = [n for b, n in ((2, "Ctrl"), (1, "Alt"), (4, "Shift")) if mod & b]
    return "+".join(bagian + [f"F{vk - 0x6F}" if vk >= 0x70 else chr(vk)])


def lnk_startup():
    from win32com.shell import shell, shellcon
    return Path(shell.SHGetFolderPath(0, shellcon.CSIDL_STARTUP, None, 0)) / "File Converter.lnk"


def atur_startup(nyala):
    lnk = lnk_startup()
    if not nyala:
        lnk.unlink(missing_ok=True)
        return
    import win32com.client
    x = win32com.client.Dispatch("WScript.Shell").CreateShortcut(str(lnk))
    x.TargetPath = str(SINI / ".venv" / "Scripts" / "pythonw.exe")
    x.Arguments = f'"{SINI / 'app.pyw'}" --diam'
    x.WorkingDirectory = str(SINI)
    x.Save()


def pegas(t):
    """Kelewat dikit terus balik, kayak tetesan air."""
    return 1 + 2.2 * (t - 1) ** 3 + 1.2 * (t - 1) ** 2


class App:
    def __init__(self, tampil, sinyal):
        from tkinterdnd2 import COPY, REFUSE_DROP, TkinterDnD
        self.COPY, self.TOLAK = COPY, REFUSE_DROP
        self.antrean = queue.Queue()
        self.sibuk = False
        self.terakhir = None
        self.st = baca_setelan()
        k.DPI = self.st["dpi"]
        self.panel = None
        self.rekam = False  # lagi nunggu kombinasi shortcut baru
        self.minta = None  # shortcut baru yang lagi dicoba didaftarin
        self.terbuka = False
        self.anim = {}  # nama animasi -> id after yang lagi jalan
        self.root = r = TkinterDnD.Tk()
        r.withdraw()
        r.title("File Converter")
        r.overrideredirect(True)  # bingkai Windows diganti bikinan sendiri
        r.attributes("-alpha", 0.0)
        r.attributes("-topmost", True)  # biar nggak ketutup File Explorer pas nyeret
        r.protocol("WM_DELETE_WINDOW", self.sembunyi)
        r.bind("<Escape>", self.escape)
        r.bind("<KeyPress>", self.tombol)
        self.s = r.winfo_fpixels("1i") / 96
        r.geometry(f"{self.p(LEBAR)}x{self.p(TINGGI)}")
        r.configure(bg="#%02x%02x%02x" % ui.KUNCI)
        r.attributes("-transparentcolor", "#%02x%02x%02x" % ui.KUNCI)
        self.x = self.y = 0
        self.kaca = ui.Kaca(self.s)
        self.latar_lihat = self.latar_nanti = None
        self.status_kini = (f"{self.tombolku()} buat buka dan nutup.", "redup")
        self.bangun()

        threading.Thread(target=self.dengar_hotkey, daemon=True).start()
        threading.Thread(target=self.dengar_sinyal, args=(sinyal,), daemon=True).start()
        r.after(25, self.cek)
        if tampil:
            self.tampil()

    def p(self, n):
        return round(n * self.s)

    def harus_gelap(self):
        t = self.st["tema"]
        return ui.windows_gelap() if t == "auto" else t == "gelap"

    def bangun(self):
        """Gambar semua isi jendela. Dipanggil lagi tiap ganti tema."""
        from tkinterdnd2 import DND_FILES
        r, s, p = self.root, self.s, self.p
        buka_panel, self.panel, self.rekam = bool(self.panel), False, False
        for nama in [n for n in self.anim if n != "jendela"]:
            r.after_cancel(self.anim.pop(nama))
        for w in r.winfo_children():
            w.destroy()
        self.gelap = self.harus_gelap()
        w0 = self.w0 = ui.GELAP if self.gelap else ui.TERANG
        w, h = p(LEBAR), p(TINGGI)
        self.c = c = tk.Canvas(r, width=w, height=h, highlightthickness=0, bd=0,
                               bg="#%02x%02x%02x" % ui.KUNCI)
        c.place(x=0, y=0)
        self.foto, self.gelas, self.kena, self.pegangan = [], [], None, None
        self.zona = {"kepala": [], "hal": [], "set": []}
        self.pos = {"hal": 0, "set": 0}
        self.kaca.setel(self.st["kaca"], w0, (self.x, self.y, w, h))
        self.dasar = ImageTk.PhotoImage(self.kaca.jendela(self.x, self.y, w, h, p(SUDUT)), master=c)
        c.create_image(0, 0, image=self.dasar, anchor="nw")

        d = p(13)
        self.gambar("kepala", 20, 20, ui.bentuk(d, d, d / 2, (255, 95, 87, 255), .6))
        silang = self.tulis("kepala", 26.5, 26, "\u00d7", ui.TEBAL, 12, "#7a0c06", state="hidden")
        for i in (1, 2):  # kuning dan hijau nggak dipakai, jadi abu kayak di Mac
            self.gambar("kepala", 20 + 20 * i, 20, ui.bentuk(d, d, d / 2, w0["mati"], .5))
        self.tulis("kepala", LEBAR / 2, 27, "File Converter", ui.TEBAL, 13, "teks")
        self.tambah_zona("kepala", 14, 14, 25, 25, lambda x: self.sembunyi(),
                         lambda n: c.itemconfig(silang, state="normal" if n else "hidden"))
        self.tombol_kaca("kepala", LEBAR - 16 - 34, 10, 34, 34, lambda x: (
            self.tutup_setelan() if self.panel else self.buka_setelan()))
        self.kanan = self.tulis("kepala", LEBAR - 33, 27, "\uE713", ui.IKON, 16, "teks")

        self.tulis("hal", 26, 78, "Ubah format file", ui.JUDUL, 25, "teks", anchor="w")
        self.tulis("hal", 26, 105, "Seret file ke format yang lu mau, atau klik kotaknya.",
                   ui.BIASA, 13, "redup", anchor="w")
        self.kartu = {}
        for i, (fmt, dari) in enumerate(KOTAK):
            x, y = 22 + 204 * (i % 2), 126 + 152 * (i // 2)
            g = self.kartu[fmt] = self.lempeng("hal", x, y, 192, 140, 26, ui.AKSEN[fmt][1])
            self.tambah_zona("hal", x, y, 192, 140, lambda x, t=fmt: self.pilih(t),
                             lambda n, g=g: self.nyalain(g, n * .5)).fmt = fmt
            self.gambar("hal", x + 73, y + 18, ui.ikon(fmt, p(46)))
            self.tulis("hal", x + 96, y + 84, k.NAMA[fmt], ui.JUDUL, 18, "teks")
            self.tulis("hal", x + 96, y + 108, "dari " + dari, ui.BIASA, 11.5, "redup")
        teks, warna = self.status_kini
        self.status = self.tulis("hal", LEBAR / 2, 452, teks, ui.BIASA, 13, warna,
                                 width=p(390), justify="center")
        self.garis_y = p(484)
        self.isi = c.create_line(0, 0, 0, 0, width=p(5), capstyle="round", fill=w0["biru"], tags="hal",
                                 state="normal" if self.sibuk else "hidden")
        self.kaki = self.tombol_kaca("hal", LEBAR / 2 - 80, 518, 160, 40, lambda x: self.buka_folder())
        self.kaki_teks = self.tulis("hal", LEBAR / 2, 538, "Buka foldernya", ui.TEBAL, 13, "biru")
        self.atur_kaki(bool(self.terakhir) and not self.sibuk)

        c.bind("<Motion>", self.mouse)
        c.bind("<Leave>", lambda e: self.arahkan(None))
        c.bind("<Button-1>", self.klik)
        c.bind("<B1-Motion>", self.bawa)
        c.bind("<ButtonRelease-1>", self.lepas)
        c.drop_target_register(DND_FILES)
        c.dnd_bind("<<DropEnter>>", self.seret)
        c.dnd_bind("<<DropPosition>>", self.seret)
        c.dnd_bind("<<DropLeave>>", lambda e: self.sorot(None))
        c.dnd_bind("<<Drop>>", self.jatuh)
        self.disorot = None
        if buka_panel:
            self.buka_setelan(langsung=True)

    # ---------- bahan gambar (ukuran dalam px desain, dikali skala layar) ----------
    def gambar(self, tag, x, y, im):
        f = ImageTk.PhotoImage(im, master=self.c)
        self.foto.append(f)
        return self.c.create_image(self.p(x), self.p(y), image=f, anchor="nw", tags=tag)

    def tulis(self, tag, x, y, teks, font, px, warna, **kw):
        return self.c.create_text(self.p(x), self.p(y), text=teks, font=(font, -self.p(px)),
                                  fill=self.w0.get(warna, warna), tags=tag, **kw)

    def lempeng(self, tag, x, y, w, h, r, aksen=None):
        p = self.p
        g = ui.Gelas(self, tag, p(x), p(y), p(w), p(h), p(r), aksen)
        self.gelas.append(g)
        return g

    def tambah_zona(self, tag, x, y, w, h, aksi, sentuh=None):
        z = types.SimpleNamespace(x=self.p(x), y=self.p(y), w=self.p(w), h=self.p(h), aksi=aksi,
                                  sentuh=sentuh or (lambda n: None), aktif=True, fmt=None)
        self.zona[tag].append(z)
        return z

    def tombol_kaca(self, tag, x, y, w, h, aksi):
        g = self.lempeng(tag, x, y, w, h, h / 2)
        g.zona = self.tambah_zona(tag, x, y, w, h, aksi, lambda n: self.nyalain(g, n))
        return g

    def atur_kaki(self, ada):
        for it in (self.kaki.im, self.kaki_teks):
            self.c.itemconfig(it, state="normal" if ada else "hidden")
        self.kaki.zona.aktif = ada

    # ---------- mouse ----------
    def cari(self, x, y):
        for z in self.zona["kepala"] + self.zona["set" if self.panel else "hal"]:
            if z.aktif and z.x <= x < z.x + z.w and z.y <= y < z.y + z.h:
                return z

    def arahkan(self, z):
        if z is not self.kena:
            if self.kena:
                self.kena.sentuh(0)
            self.kena = z
            if z:
                z.sentuh(1)
            self.c.config(cursor="hand2" if z else "")

    def mouse(self, e):
        self.arahkan(self.cari(e.x, e.y))

    def klik(self, e):
        self.pegangan = None
        z = self.cari(e.x, e.y)
        if z:
            z.aksi(e.x - z.x)
        else:  # bagian kosong buat mindahin jendela
            self.pegangan = (e.x_root - self.x, e.y_root - self.y)

    def bawa(self, e):
        if self.pegangan:
            baru = (e.x_root - self.pegangan[0], e.y_root - self.pegangan[1])
            if "geser" not in self.anim:
                self.anim["geser"] = self.root.after_idle(self.pindah)
            self.tujuan = baru

    def pindah(self):
        self.anim.pop("geser", None)
        self.x, self.y = self.tujuan
        self.root.geometry(f"+{self.x}+{self.y}")
        self.segarkan()  # kacanya ikut membiaskan latar yang baru dilewatin

    def lepas(self, e):
        self.pegangan = None

    def segarkan(self):
        w, h = self.p(LEBAR), self.p(TINGGI)
        self.kaca.setel(self.st["kaca"], self.w0, (self.x, self.y, w, h))
        self.dasar.paste(self.kaca.jendela(self.x, self.y, w, h, self.p(SUDUT)))
        for g in self.gelas:
            if g.tag != ("hal" if self.panel else "set"):
                g.segar()

    def cek_latar(self):
        """Foto ulang latar kalau jendela di belakang ganti atau pindah."""
        if not self.terbuka or self.anim or self.sibuk or self.pegangan:
            return
        hwnd, pid, kotak = user32.GetForegroundWindow(), wintypes.DWORD(), wintypes.RECT()
        user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
        if pid.value == os.getpid():
            lihat = self.latar_lihat
        else:
            user32.GetWindowRect(hwnd, ctypes.byref(kotak))
            lihat = (hwnd, kotak.left, kotak.top, kotak.right, kotak.bottom)
        if lihat != self.latar_lihat:
            self.latar_lihat, self.latar_nanti = lihat, time.perf_counter() + .3
        elif self.latar_nanti and time.perf_counter() > self.latar_nanti:
            self.latar_nanti = None
            self.kaca.hwnd = int(self.root.wm_frame(), 16)
            if self.kaca.ambil():
                self.segarkan()

    # ---------- gerakan ----------
    def gerak(self, nama, ms, langkah, beres=None, lengkung=halus):
        """Jalanin langkah(0..1) selama ms. Berdasar jam, jadi tempo tetap walau laptop berat."""
        if nama in self.anim:
            self.root.after_cancel(self.anim.pop(nama))
        mulai = time.perf_counter()
        ms *= self.st["gerakan"]

        def tik():
            t = min(1.0, (time.perf_counter() - mulai) * 1000 / ms) if ms else 1.0
            langkah(lengkung(t))
            if t < 1:
                self.anim[nama] = self.root.after(8, tik)
            else:
                self.anim.pop(nama, None)
                if beres:
                    beres()
        tik()

    def nyalain(self, kartu, ke):
        dari = kartu.n
        self.gerak(("kartu", kartu), 180, lambda t: kartu.atur(dari + (ke - dari) * t))

    def garis_jalan(self):
        """Garis proses: bolak-balik halus selama masih ngubah file."""
        if not self.sibuk:
            return
        kiri, lebar, panjang = self.p(120), self.p(200), self.p(60)
        x = (time.perf_counter() - self.mulai) / 1.1 % 2
        x = 2 - x if x > 1 else x
        x = kiri + x * x * (3 - 2 * x) * (lebar - panjang)
        self.c.coords(self.isi, x, self.garis_y, x + panjang, self.garis_y)
        self.root.after(8, self.garis_jalan)

    def garis_beres(self, warna):
        c, isi, y, w = self.c, self.isi, self.garis_y, self.w0[warna]
        x0, _, x1, _ = c.coords(isi)
        a, b = self.p(120), self.p(320)
        c.itemconfig(isi, fill=w)
        self.gerak("garis", 350, lambda t: c.coords(isi, x0 + (a - x0) * t, y, x1 + (b - x1) * t, y),
                   lambda: self.gerak(
                       "garis", 600, lambda t: c.itemconfig(isi, fill=campur(w, self.w0["pudar"], t)),
                       lambda: c.itemconfig(isi, state="hidden")))

    # ---------- setelan ----------
    def tombolku(self):
        return nama_tombol(self.st["mod"], self.st["vk"])

    def simpan(self, **ubah):
        self.st.update(ubah)
        k.DPI = self.st["dpi"]
        try:
            BERKAS.write_text(json.dumps(self.st), encoding="utf-8")
        except OSError as e:
            logging.exception("setelan gagal disimpan")
            self.info(f"Setelannya gagal disimpan. {e}", "merah")

    def buka_setelan(self, langsung=False):
        if self.panel:
            return
        if "panel" in self.anim:  # masih animasi nutup
            self.root.after_cancel(self.anim.pop("panel"))
        self.buang_setelan()
        self.arahkan(None)
        self.panel = True
        p, c, w0 = self.p, self.c, self.w0
        self.pos["set"] = 0
        c.itemconfig(self.kanan, text="\uE73E")
        self.tulis("set", 26, 72, "Setelan", ui.JUDUL, 25, "teks", anchor="w")
        self.lempeng("set", 16, 94, LEBAR - 32, 254, 26)
        self.kontrol = {}
        for i, (nama, judul, isi, aksi) in enumerate([
                ("tema", "Tampilan", TEMA, self.ganti_tema),
                ("kaca", "Kaca", KACA, self.ganti_kaca),
                ("gerakan", "Kecepatan gerakan", GERAKAN, lambda v: self.simpan(gerakan=v)),
                ("dpi", "Ketajaman gambar dari PDF", TAJAM, lambda v: self.simpan(dpi=v))]):
            y = 94 + 10 + i * 60
            self.tulis("set", 32, y + 9, judul, ui.BIASA, 13, "teks", anchor="w")
            self.kontrol[nama] = self.pilihan(30, y + 21, LEBAR - 60, 31, isi, self.st[nama], aksi)

        self.lempeng("set", 16, 360, LEBAR - 32, 96, 26)
        self.tulis("set", 32, 384, "Nyala otomatis pas Windows start", ui.BIASA, 13, "teks", anchor="w")
        self.kontrol["startup"] = self.saklar(LEBAR - 30 - 52, 369, 52, 30, lnk_startup().exists(),
                                              self.ganti_startup)
        c.create_line(p(32), p(408), p(LEBAR - 32), p(408), fill=w0["garis"], tags="set")
        self.tulis("set", 32, 432, "Shortcut", ui.BIASA, 13, "teks", anchor="w")
        self.gambar("set", LEBAR - 30 - 190, 416, ui.bentuk(p(190), p(32), p(16), w0["jalur"], .25))
        self.kunci = self.tulis("set", LEBAR - 30 - 95, 432, self.tombolku(), ui.TEBAL, 12.5, "teks")
        self.tambah_zona("set", LEBAR - 220, 416, 190, 32, lambda x: self.mulai_rekam())
        self.ket = self.tulis("set", LEBAR / 2, 482, "Klik shortcutnya kalau mau ganti.", ui.BIASA, 12,
                              "redup", width=p(390), justify="center")
        self.tombol_kaca("set", 16, 518, LEBAR - 32, 44, lambda x: self.keluar())
        self.tulis("set", LEBAR / 2, 540, "Matiin aplikasi", ui.TEBAL, 13, "merah")
        if langsung:
            self.halaman(1)
        else:
            self.halaman(0)
            self.gerak("panel", 340, self.halaman)

    def halaman(self, t):
        """0 = halaman utama, 1 = Setelan. Dua-duanya geser di atas kaca yang sama."""
        lebar = self.p(LEBAR)
        for tag, x in (("hal", -lebar * t), ("set", lebar * (1 - t))):
            x = round(x)
            self.c.move(tag, x - self.pos[tag], 0)
            self.pos[tag] = x

    def buang_setelan(self):
        self.c.delete("set")
        self.gelas = [g for g in self.gelas if g.tag != "set"]
        self.zona["set"] = []

    def tutup_setelan(self):
        if not self.panel:
            return
        self.panel = self.rekam = False
        self.arahkan(None)
        self.c.itemconfig(self.kanan, text="\uE713")
        for g in self.gelas:  # jendelanya bisa udah dipindah selama di Setelan
            if g.tag == "hal":
                g.segar()
        dari = -self.pos["hal"] / self.p(LEBAR)
        self.gerak("panel", 300, lambda t: self.halaman(dari * (1 - t)), self.buang_setelan)

    def pilihan(self, x, y, w, h, isi, kini, aksi):
        """Segmented control dengan jempol kaca yang melar pas geser."""
        p, nilai, lebar = self.p, [v for _, v in isi], w / len(isi)
        self.gambar("set", x, y, ui.bentuk(p(w), p(h), p(h / 2), self.w0["jalur"], .25))
        def kiri(v):
            return p(x + 2 + nilai.index(v) * lebar)
        jempol = ui.Jempol(self, "set", kiri(kini), p(y + 2), p(lebar - 4), p(h - 4), p(h / 2), self.w0["jempol"])
        for i, (nama, _) in enumerate(isi):
            self.tulis("set", x + (i + .5) * lebar, y + h / 2, nama, ui.TEBAL, 12.5, "teks")

        def pilih(v):
            aksi(v)
            jempol.ke(kiri(v), 320, pegas)
        self.tambah_zona("set", x, y, w, h,
                         lambda lx: pilih(nilai[max(0, min(len(nilai) - 1, int(lx / self.s / lebar)))]))
        return pilih

    def saklar(self, x, y, w, h, kini, aksi):
        p, c, w0 = self.p, self.c, self.w0
        mati = self.gambar("set", x, y, ui.bentuk(p(w), p(h), p(h / 2), w0["jalur"], .3))
        nyala = self.gambar("set", x, y, ui.bentuk(p(w), p(h), p(h / 2), ui.NYALA, .5))
        jw = h - 2
        jempol = ui.Jempol(self, "set", p(x + (w - jw - 3 if kini else 3)), p(y + 3), p(jw), p(h - 6),
                           p(h / 2), (255, 255, 255, 240))
        ini = [kini]

        def warnai():
            c.itemconfig(nyala, state="normal" if ini[0] else "hidden")
            c.itemconfig(mati, state="hidden" if ini[0] else "normal")
        warnai()

        def klik(lx=0):
            if aksi(not ini[0]) is False:
                return
            ini[0] = not ini[0]
            warnai()
            jempol.ke(p(x + (w - jw - 3 if ini[0] else 3)), 280, pegas)
        self.tambah_zona("set", x, y, w, h, klik)
        return klik

    def ganti_kaca(self, v):
        self.simpan(kaca=v)
        self.segarkan()

    def ganti_tema(self, v):
        self.simpan(tema=v)
        # Tunggu jempolnya selesai geser dulu.
        self.root.after(round(340 * self.st["gerakan"]) + 10, self.cek_tema)

    def cek_tema(self):
        if self.harus_gelap() != self.gelap:
            self.bangun()

    def info(self, teks, warna="redup"):
        if self.panel:
            self.c.itemconfig(self.ket, text=teks, fill=self.w0[warna])
        else:
            self.pesan(teks, warna)

    def ganti_startup(self, nyala):
        try:
            atur_startup(nyala)
        except Exception as e:
            logging.exception("startup gagal diubah")
            self.info(f"Gagal diubah. {e}", "merah")
            return False

    def mulai_rekam(self):
        self.rekam = True
        self.root.focus_force()
        self.c.itemconfig(self.kunci, text="Pencet kombinasi baru...", fill=self.w0["biru"])
        self.info("Contoh: Ctrl+Alt+J. Kalau nggak ada reaksi, berarti kombinasinya "
                  "udah dipakai aplikasi lain. Esc buat batal.")

    def beres_rekam(self, teks="", warna="redup"):
        self.rekam = False
        if self.panel:
            self.c.itemconfig(self.kunci, text=self.tombolku(), fill=self.w0["teks"])
        self.info(teks, warna)

    def tombol(self, e):
        if not self.rekam or e.keycode in (0x10, 0x11, 0x12, 0x5B, 0x5C):
            return
        tekan = [b for b, vk in ((1, 0x12), (2, 0x11), (4, 0x10)) if user32.GetKeyState(vk) & 0x8000]
        self.coba_tombol(sum(tekan), e.keycode)
        return "break"

    def coba_tombol(self, mod, vk):
        if not sah(mod, vk):
            return self.info("Harus dua dari Ctrl, Alt, Shift, ditambah huruf, angka, atau F1-F11.", "merah")
        if (mod, vk) == (self.st["mod"], self.st["vk"]):
            return self.beres_rekam()
        self.rekam = False
        self.minta = (mod, vk)
        user32.PostThreadMessageW(self.benang, 0x8000, 0, 0)  # WM_APP: coba daftarin

    def escape(self, e):
        if self.rekam:
            self.beres_rekam()
        elif self.panel:
            self.tutup_setelan()
        else:
            self.sembunyi()
        return "break"

    # ---------- jendela ----------
    def tampil(self):
        r = self.root
        if not self.terbuka:
            self.terbuka = True
            if r.state() != "normal":
                self.x = (r.winfo_screenwidth() - self.p(LEBAR)) // 2
                self.y = (r.winfo_screenheight() - self.p(TINGGI)) // 3
                self.kaca.hwnd = None
                self.kaca.ambil()
                self.segarkan()
            self.cek_tema()  # Windows bisa aja ganti mode pas aplikasinya ngumpet
            self.geser(1.0)
        r.lift()
        r.focus_force()

    def sembunyi(self):
        if self.terbuka:
            self.terbuka = False
            self.geser(0.0)

    def geser(self, ke):
        r = self.root
        dari = float(r.attributes("-alpha")) if r.state() == "normal" else 0.0

        def langkah(t):
            n = dari + (ke - dari) * t
            r.geometry(f"+{self.x}+{self.y + round((1 - n) * 28 * self.s)}")
            r.attributes("-alpha", n)
        if r.state() != "normal":
            langkah(0)
            r.deiconify()
            ui.jendela_polos(int(r.wm_frame(), 16))
        self.gerak("jendela", 220 if ke else 150, langkah, None if ke else r.withdraw)

    def keluar(self):
        if self.sibuk:
            return self.pesan("Tunggu, masih ngubah file.", "kuning")
        if messagebox.askyesno(
                "Matiin aplikasi?", f"{self.tombolku()} nggak akan jalan sampai aplikasinya "
                "dibuka lagi atau laptop dinyalain ulang. Matiin?", parent=self.root):
            self.root.destroy()

    def pesan(self, teks, warna="redup"):
        self.status_kini = (teks, warna)
        c, w, latar = self.c, self.w0[warna], self.w0["pudar"]
        c.itemconfig(self.status, text=teks, fill=latar)
        self.gerak("pesan", 220, lambda t: c.itemconfig(self.status, fill=campur(latar, w, t)))

    def sorot(self, fmt):
        if fmt != self.disorot:
            for f, ke in ((self.disorot, 0), (fmt, 1)):
                if f:
                    self.nyalain(self.kartu[f], ke)
            self.disorot = fmt

    def seret(self, e):
        """File lagi melayang di atas jendela: nyalain kartu yang ada di bawahnya."""
        z = self.cari(e.x_root - self.root.winfo_rootx(), e.y_root - self.root.winfo_rooty())
        self.sorot(z.fmt if z else None)
        return self.COPY if self.disorot else self.TOLAK

    # ---------- alur file ----------
    def jatuh(self, e):
        self.seret(e)
        target = self.disorot
        self.sorot(None)
        if not target:
            return self.TOLAK
        daftar = self.root.tk.splitlist(e.data)
        # Balikin kontrol ke Explorer dulu, dialognya nyusul.
        self.root.after(50, lambda: self.proses(daftar, target))
        return self.COPY

    def pilih(self, target):
        if self.sibuk:
            return self.pesan("Tunggu, masih ngubah file.", "kuning")
        daftar = filedialog.askopenfilenames(
            parent=self.root, title=f"Pilih file yang mau dijadiin {k.NAMA[target]}",
            filetypes=[("File yang bisa diubah", POLA[target])])
        if daftar:
            self.proses(daftar, target)

    def proses(self, daftar, target):
        if self.sibuk:
            return self.pesan("Tunggu, masih ngubah file.", "kuning")
        daftar = [Path(p) for p in daftar]
        for p in daftar:
            if target not in k.target_untuk(p):
                bisa = " / ".join(k.NAMA[t] for t in k.EKSTENSI if t in k.target_untuk(p))
                return self.pesan(
                    f"{p.name} nggak bisa jadi {k.NAMA[target]}. " +
                    (f"Bisanya ke {bisa}." if bisa else "Jenis file ini belum didukung."), "merah")

        gabung = False
        if len(daftar) > 1 and target == "pdf" and all(
                p.suffix.lower() in k.GAMBAR for p in daftar):
            jawab = messagebox.askyesnocancel(
                "Gabung?", f"{len(daftar)} gambar ini digabung jadi satu PDF?\n\n"
                "Yes = satu PDF\nNo = PDF terpisah", parent=self.root)
            if jawab is None:
                return
            gabung = jawab

        ext = k.EKSTENSI[target]
        if len(daftar) == 1 or gabung:
            t = filedialog.asksaveasfilename(
                parent=self.root, title="Simpan di mana?", initialdir=daftar[0].parent,
                initialfile=daftar[0].stem + ext, defaultextension=ext,
                filetypes=[(k.NAMA[target], "*" + ext)])
            if not t:
                return self.pesan("Batal, nggak ada yang disimpan.")
            t = Path(t)
            if t.suffix.lower() != ext:
                # Dialog cuma nanya timpa buat nama yang diketik, jadi nama baru harus kosong.
                t = k.nama_kosong(t.with_name(t.name + ext))
            kerja = [(daftar, t)]
        else:
            folder = filedialog.askdirectory(
                parent=self.root, title=f"Simpan {len(daftar)} file di folder mana?",
                initialdir=daftar[0].parent, mustexist=True)
            if not folder:
                return self.pesan("Batal, nggak ada yang disimpan.")
            kerja = [([p], Path(folder) / (p.stem + ext)) for p in daftar]

        self.sibuk = True
        self.atur_kaki(False)
        if "garis" in self.anim:
            self.root.after_cancel(self.anim.pop("garis"))
        self.mulai = time.perf_counter()
        self.c.itemconfig(self.isi, fill=self.w0["biru"], state="normal")
        self.garis_jalan()
        threading.Thread(target=self.kerjain, args=(kerja, target), daemon=True).start()

    def kerjain(self, kerja, target):
        hasil, catatan, gagal = [], [], []
        for i, (daftar, t) in enumerate(kerja, 1):
            nomor = f" ({i}/{len(kerja)})" if len(kerja) > 1 else ""
            self.antrean.put(("jalan", f"Ngubah {daftar[0].name}{nomor}..."))
            try:
                if len(kerja) > 1:
                    t = k.nama_kosong(t)
                h, c = k.konversi(daftar, target, t)
                hasil += h
                if c and c not in catatan:
                    catatan.append(c)
            except k.GagalKonversi as e:
                gagal.append(str(e))
            except Exception as e:
                logging.exception("gagal: %s -> %s", daftar, target)
                gagal.append(f"{daftar[0].name} gagal: {e}")
        self.antrean.put(("selesai", hasil, catatan, gagal))

    def selesai(self, hasil, catatan, gagal):
        self.sibuk = False
        self.garis_beres("merah" if gagal else "hijau")
        if hasil:
            self.terakhir = hasil[0]
        if gagal:
            awal = f"{len(hasil)} file jadi, {len(gagal)} gagal. " if hasil or len(gagal) > 1 else ""
            self.pesan(awal + gagal[0], "merah")
        else:
            nama = hasil[0].name if len(hasil) == 1 else f"{len(hasil)} file"
            self.pesan(f"Beres: {nama}. " + " ".join(catatan), "hijau")
        if self.terakhir:
            self.atur_kaki(True)
        self.root.bell()

    def buka_folder(self):
        if self.terakhir:
            subprocess.Popen(f'explorer /select,"{self.terakhir}"')

    # ---------- latar belakang ----------
    def cek(self):
        try:
            while True:
                m = self.antrean.get_nowait()
                if m[0] == "hotkey" and self.rekam:
                    self.beres_rekam()
                elif m[0] == "ganti":
                    if m[2]:
                        self.simpan(mod=m[1][0], vk=m[1][1])
                        self.beres_rekam(f"Shortcut sekarang {self.tombolku()}.", "hijau")
                        self.pesan(f"{self.tombolku()} buat buka dan nutup.")
                    else:
                        self.beres_rekam(f"{nama_tombol(*m[1])} lagi dipakai aplikasi lain. Coba yang lain.", "merah")
                elif m[0] == "hotkey":
                    self.sembunyi() if self.terbuka else self.tampil()
                elif m[0] == "tampil":
                    self.tampil()
                elif m[0] == "jalan":
                    self.pesan(m[1], "kuning")
                elif m[0] == "bentrok":
                    self.pesan(f"{self.tombolku()} lagi dipakai aplikasi lain. Ganti shortcutnya di Setelan.", "merah")
                    self.tampil()
                elif m[0] == "selesai":
                    self.selesai(*m[1:])
        except queue.Empty:
            pass
        self.cek_latar()
        self.root.after(25, self.cek)

    def dengar_hotkey(self):
        # Daftar dan lepas hotkey harus dari thread yang sama.
        msg = wintypes.MSG()
        user32.PeekMessageW(ctypes.byref(msg), None, 0, 0, 0)  # bikin antrean pesan thread ini
        self.benang = kernel32.GetCurrentThreadId()
        nomor = 1
        # 0x4000 = MOD_NOREPEAT
        if not user32.RegisterHotKey(None, nomor, self.st["mod"] | 0x4000, self.st["vk"]):
            logging.error("RegisterHotKey gagal: %s", ctypes.get_last_error())
            self.antrean.put(("bentrok",))
        while user32.GetMessageW(ctypes.byref(msg), None, 0, 0) > 0:
            if msg.message == 0x0312:
                self.antrean.put(("hotkey",))
            elif msg.message == 0x8000:
                # Yang baru didaftarin dulu, baru yang lama dilepas.
                baru = self.minta
                ok = bool(user32.RegisterHotKey(None, nomor + 1, baru[0] | 0x4000, baru[1]))
                if ok:
                    user32.UnregisterHotKey(None, nomor)
                    nomor += 1
                self.antrean.put(("ganti", baru, ok))

    def dengar_sinyal(self, sinyal):
        while True:
            kernel32.WaitForSingleObject(sinyal, 0xFFFFFFFF)
            self.antrean.put(("tampil",))


def main():
    logging.basicConfig(filename=SINI / "log.txt", level=logging.WARNING,
                        format="%(asctime)s %(message)s", encoding="utf-8")
    sinyal = kernel32.CreateEventW(None, False, False, "FileConverterRob")
    if ctypes.get_last_error() == 183:  # udah jalan: munculin yang itu aja
        kernel32.SetEvent(sinyal)
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except OSError:
        pass
    ctypes.windll.winmm.timeBeginPeriod(1)  # timer bawaan 15 ms bikin animasi patah-patah
    try:
        App("--diam" not in sys.argv, sinyal).root.mainloop()
    except Exception:
        logging.exception("aplikasi berhenti")
        raise


if __name__ == "__main__":
    main()
