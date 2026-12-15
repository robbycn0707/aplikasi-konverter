"""Gaya Liquid Glass. Layar di belakang jendela difoto (cuma di memori, nggak disimpan),
diburamin, lalu dibelokin di pinggiran kayak lensa kaca beneran."""
import ctypes
import winreg
from functools import lru_cache

import cv2
import numpy as np
from PIL import Image, ImageDraw, ImageFont, ImageGrab, ImageTk

JUDUL = "Segoe UI Variable Display Semib"
TEBAL = "Segoe UI Variable Text Semibold"
BIASA = "Segoe UI Variable Text"
IKON = "Segoe Fluent Icons"
KUNCI = (1, 2, 3)  # warna yang dibikin tembus total (pojok jendela)

TERANG = dict(teks="#141416", redup="#36363c", biru="#0048ad", merah="#93000c", hijau="#0a4f1f",
              kuning="#5c3200", garis="#8e8e93", pudar="#dcdce0",
              dasar=255, kartu=.34, rim=1.0, bayang=.20,
              jalur=(0, 0, 0, 26), jempol=(255, 255, 255, 205), mati=(0, 0, 0, 46))
GELAP = dict(teks="#ffffff", redup="#e6e6ec", biru="#a9d2ff", merah="#ffc2bd", hijau="#8df2ad",
             kuning="#ffd88f", garis="#8e8e93", pudar="#3a3a3e",
             dasar=18, kartu=.08, rim=.55, bayang=.34,
             jalur=(0, 0, 0, 74), jempol=(255, 255, 255, 74), mati=(255, 255, 255, 46))
NYALA = (52, 199, 89, 235)
AKSEN = {"pdf": ("#ff6a60", "#ff3b30"), "word": ("#45a1ff", "#007aff"),
         "jpg": ("#ffb83d", "#ff9500"), "png": ("#5fd87c", "#2fb950")}
# nama -> (buram px, kadar warna kaca)
KADAR = {"bening": (7, .44), "sedang": (14, .62), "buram": (28, .82)}
LANGKAH = 14


def rgb(w):
    return tuple(int(w[i:i + 2], 16) for i in (1, 3, 5))


def campur(a, b, t):
    return "#%02x%02x%02x" % tuple(round(p + (q - p) * t) for p, q in zip(rgb(a), rgb(b)))


def windows_gelap():
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                            r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize") as kunci:
            return winreg.QueryValueEx(kunci, "AppsUseLightTheme")[0] == 0
    except OSError:
        return False


def jendela_polos(hwnd):
    """Matiin sudut bulat bawaan Windows, sudutnya digambar sendiri."""
    v = ctypes.c_int(1)
    ctypes.windll.dwmapi.DwmSetWindowAttribute(ctypes.c_void_p(hwnd), 33, ctypes.byref(v), 4)


# ---------- bentuk ----------

def _jarak(w, h, kotak, r):
    """Jarak tiap piksel ke tepi (positif = di dalam) dan arah keluar tepinya."""
    x0, y0, x1, y1 = kotak
    r = min(r, (x1 - x0) / 2, (y1 - y0) / 2)
    x = np.arange(w, dtype=np.float32)[None, :] + .5 - (x0 + x1) / 2
    y = np.arange(h, dtype=np.float32)[:, None] + .5 - (y0 + y1) / 2
    qx = np.broadcast_to(np.abs(x) - ((x1 - x0) / 2 - r), (h, w))
    qy = np.broadcast_to(np.abs(y) - ((y1 - y0) / 2 - r), (h, w))
    ax, ay = np.maximum(qx, 0), np.maximum(qy, 0)
    pj = np.hypot(ax, ay)
    d = r - pj - np.minimum(np.maximum(qx, qy), 0)
    sudut = (qx > 0) & (qy > 0)
    aman = np.maximum(pj, 1e-3)
    nx = np.where(sudut, ax / aman, qx > qy) * np.sign(x)
    ny = np.where(sudut, ay / aman, qx <= qy) * np.sign(y)
    return d.astype(np.float32), nx.astype(np.float32), ny.astype(np.float32)


def _kilau(d, nx, ny):
    """Garis cahaya di tepi: paling terang di kiri atas dan kanan bawah."""
    arah = np.abs(nx * .55 + ny * .83) ** 1.6
    return np.exp(-((d - 1.1) / 1.0) ** 2) * (.28 + .72 * arah)


@lru_cache(maxsize=160)
def _peta(w, h, r, m, tahap, s):
    """Peta pembiasan satu lempeng kaca. `m` = ruang buat bayangan, `tahap` = seberapa kesorot."""
    t = tahap / LANGKAH
    g = m - 2.5 * s * t if m else 0
    d, nx, ny = _jarak(w, h, (g, g, w - g, h - g), r)
    tebal = min(20 * s, (h - 2 * g) * .42)
    f = np.clip(1 - d / tebal, 0, 1) ** 2
    kuat = (26 + 12 * t) * s * min(1, tebal / (20 * s))
    topeng = np.clip(d + .5, 0, 1)
    yy, xx = np.mgrid[0:h, 0:w].astype(np.float32)
    kilau = _kilau(d, nx, ny) + .10 * f + .10 * t
    if m:
        bd, _, _ = _jarak(w, h, (g, g + 2.5 * s, w - g, h - g + 2.5 * s), r)
        bayang = np.clip(1 + bd / (m * .95), 0, 1) ** 2
    else:
        bayang = np.zeros_like(d)
    return (xx - nx * kuat * f, yy - ny * kuat * f, f, kilau.astype(np.float32), topeng, bayang,
            int(np.ceil(m + tebal)) + 2, .10 * t)


@lru_cache(maxsize=8)
def _fringe(w, h, r, s):
    topeng = _peta(w, h, r, 0, 0, s)[4]
    yy, xx = np.nonzero(topeng < 1)
    return yy, xx, topeng[yy, xx, None]


@lru_cache(maxsize=200)
def _alfa(w, h, r, m, tahap, s, bayang):
    """Transparansi lempeng + bayangannya, dan piksel tepi yang warnanya harus digelapin."""
    topeng, by = _peta(w, h, r, m, tahap, s)[4:6]
    by = by * bayang * (1 + .6 * tahap / LANGKAH)
    al = topeng + by * (1 - topeng)
    yy, xx = np.nonzero(topeng < 1)
    bagi = topeng[yy, xx] / np.maximum(al[yy, xx], 1e-4)
    return (al * 255).astype(np.uint8), yy, xx, bagi[:, None].astype(np.float32)


def bentuk(w, h, r, warna, kilau=0.0):
    """Bentuk bulat tembus pandang yang nggak tergantung latar (jalur, jempol, titik)."""
    d, nx, ny = _jarak(w, h, (0, 0, w, h), r)
    k = np.clip(_kilau(d, nx, ny) * kilau, 0, 1)[..., None]
    a = np.empty((h, w, 4), np.float32)
    a[..., :3] = np.array(warna[:3], np.float32) * (1 - k) + 255 * k
    al = warna[3] / 255
    a[..., 3] = np.clip(d + .5, 0, 1) * (al + (1 - al) * k[..., 0]) * 255
    return Image.fromarray(a.astype(np.uint8), "RGBA")


@lru_cache(maxsize=8)
def ikon(fmt, sisi):
    atas, bawah = AKSEN[fmt]
    im = bentuk(sisi, sisi, sisi * .25, (*rgb(bawah), 255), .75)
    a = np.asarray(im).astype(np.float32)
    grad = np.linspace(0, 1, sisi, dtype=np.float32)[:, None, None]
    a[..., :3] += (np.array(rgb(atas), np.float32) - np.array(rgb(bawah), np.float32)) * (1 - grad)
    im = Image.fromarray(np.clip(a, 0, 255).astype(np.uint8), "RGBA")
    if fmt == "word":
        f, huruf = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", round(sisi * .6)), "W"
    else:
        f = ImageFont.truetype(r"C:\Windows\Fonts\SegoeIcons.ttf", round(sisi * .58))
        huruf = {"pdf": "\uE8A5", "jpg": "\uEB9F", "png": "\uE91B"}[fmt]
    ImageDraw.Draw(im).text((sisi / 2, sisi / 2), huruf, font=f, fill="white", anchor="mm")
    return im


# ---------- kaca ----------

class Kaca:
    """Foto layar + versi buramnya, siap dibiasin buat posisi mana pun."""

    def __init__(self, s):
        self.s = s
        self.hwnd = None
        self.ambil()

    def ambil(self):
        """Foto layar. Kalau jendelanya lagi kelihatan, dia disembunyiin dulu dari foto."""
        u = ctypes.windll.user32
        if self.hwnd:
            if not u.SetWindowDisplayAffinity(ctypes.c_void_p(self.hwnd), 0x11):
                return False
            ctypes.windll.dwmapi.DwmFlush()
            ctypes.windll.dwmapi.DwmFlush()
        try:
            self.layar = np.asarray(ImageGrab.grab(all_screens=True).convert("RGB"))
        except OSError:  # layar terkunci atau lagi UAC
            self.layar = getattr(self, "layar", np.full((64, 64, 3), 150, np.uint8))
        finally:
            if self.hwnd:
                u.SetWindowDisplayAffinity(ctypes.c_void_p(self.hwnd), 0)
        self.ox, self.oy = u.GetSystemMetrics(76), u.GetSystemMetrics(77)
        self.kecil = cv2.resize(self.layar, None, fx=.25, fy=.25, interpolation=cv2.INTER_AREA)
        self.kadar = None
        return True

    def setel(self, kadar, w0, kotak):
        """Siapin buramnya dan kadar warna, nyesuain terang-gelap latar biar teks kebaca."""
        blur, t = KADAR[kadar]
        if self.kadar != kadar:
            self.kadar = kadar
            b = cv2.GaussianBlur(self.kecil, (0, 0), blur * self.s / 4)
            abu = cv2.cvtColor(cv2.cvtColor(b, cv2.COLOR_RGB2GRAY), cv2.COLOR_GRAY2RGB)
            self.buram = cv2.addWeighted(b, 1.55, abu, -.55, 0)  # warna dikuatin kayak kaca Apple
            self.tajam = cv2.GaussianBlur(self.kecil, (0, 0), max(.6, blur * self.s / 14))
        x, y, w, h = kotak
        q = self.kecil[max(0, (y - self.oy) // 4):max(1, (y - self.oy + h) // 4),
                       max(0, (x - self.ox) // 4):max(1, (x - self.ox + w) // 4)]
        rata = float(q.mean()) / 255 if q.size else .5
        self.w0 = w0
        self.t = min(.93, t + ((1 - rata) if w0["dasar"] > 128 else rata) * .34)

    def _olah(self, X, Y, peta, alpha, beta):
        """Bengkokin latar, kasih warna kaca, terus kilaunya. Pembiasan cuma ada di pinggir,
        jadi bagian tengah dilewatin jalur cepat."""
        mx, my, f, kilau, _, _, e, rata = peta
        h, w = f.shape
        dx, dy, rim = X - self.ox, Y - self.oy, self.w0["rim"]
        hasil = np.empty((h, w, 3), np.uint8)
        if w > 2 * e and h > 2 * e:
            potong = [np.s_[:e, :], np.s_[h - e:, :], np.s_[e:h - e, :e], np.s_[e:h - e, w - e:]]
            geser = np.float32([[.25, 0, (dx + e) / 4 - .375], [0, .25, (dy + e) / 4 - .375]])
            im = cv2.warpAffine(self.buram, geser, (w - 2 * e, h - 2 * e),
                                flags=cv2.INTER_LINEAR | cv2.WARP_INVERSE_MAP, borderMode=cv2.BORDER_REPLICATE)
            k = rata * rim
            hasil[e:h - e, e:w - e] = cv2.convertScaleAbs(im, alpha=alpha * (1 - k), beta=beta * (1 - k) + 255 * k)
        else:
            potong = [np.s_[:, :]]
        for q in potong:
            x, y, t = (mx[q] + dx) / 4 - .375, (my[q] + dy) / 4 - .375, f[q]
            a = cv2.remap(self.buram, x, y, cv2.INTER_LINEAR, borderMode=cv2.BORDER_REPLICATE)
            b = cv2.remap(self.tajam, x, y, cv2.INTER_LINEAR, borderMode=cv2.BORDER_REPLICATE)
            im = cv2.convertScaleAbs(cv2.blendLinear(b, a, t.copy(), 1 - t), alpha=alpha, beta=beta)
            k = np.clip(kilau[q] * rim, 0, 1)
            hasil[q] = cv2.blendLinear(np.full_like(im, 255), im, k, 1 - k)
        return hasil

    def jendela(self, X, Y, w, h, r):
        peta = _peta(w, h, r, 0, 0, self.s)
        im = self._olah(X, Y, peta, 1 - self.t, self.w0["dasar"] * self.t)
        yy, xx, t = _fringe(w, h, r, self.s)
        asli = self.layar[np.clip(yy + Y - self.oy, 0, self.layar.shape[0] - 1),
                          np.clip(xx + X - self.ox, 0, self.layar.shape[1] - 1)]
        im[yy, xx] = np.where(t > 0, im[yy, xx] * t + asli * (1 - t), KUNCI).astype(np.uint8)
        return Image.fromarray(im)

    def lempeng(self, X, Y, w, h, r, m, n, aksen):
        tahap = round(n * LANGKAH)
        peta = _peta(w, h, r, m, tahap, self.s)
        # Lempeng numpang di atas kaca jendela, jadi kadar warnanya numpuk.
        k = self.w0["kartu"]
        im = self._olah(X, Y, peta, (1 - self.t) * (1 - k), self.w0["dasar"] * self.t * (1 - k) + 255 * k)
        tepi = max(0.0, n * 2 - 1)
        if aksen and tepi:
            im = cv2.addWeighted(im, 1 - .30 * tepi, np.full_like(im, rgb(aksen)), .30 * tepi, 0)
        al, yy, xx, bagi = _alfa(w, h, r, m, tahap, self.s, self.w0["bayang"])
        im[yy, xx] = (im[yy, xx] * bagi).astype(np.uint8)
        hasil = cv2.merge((im, al))
        return Image.fromarray(hasil, "RGBA")


class Gelas:
    """Satu lempeng kaca di atas canvas."""

    def __init__(self, app, tag, x, y, w, h, r, aksen=None):
        self.app, self.aksen, self.n, self.tag = app, aksen, 0.0, tag
        self.m = m = round(9 * app.s)
        self.x, self.y, self.w, self.h, self.r = x - m, y - m, w + 2 * m, h + 2 * m, r
        self.foto = ImageTk.PhotoImage(self._gambar(), master=app.c)
        self.im = app.c.create_image(self.x, self.y, image=self.foto, anchor="nw", tags=tag)

    def _gambar(self):
        a = self.app
        return a.kaca.lempeng(a.x + self.x, a.y + self.y, self.w, self.h, self.r, self.m, self.n, self.aksen)

    def segar(self):
        self.foto.paste(self._gambar())

    def atur(self, n):
        self.n = n
        self.segar()


class Jempol:
    """Tetesan yang geser dan melar pas lagi jalan."""

    def __init__(self, app, tag, x, y, w, h, r, warna):
        self.app, self.x, self.y, self.w, self.h = app, x, y, w, h
        self.tahap = [ImageTk.PhotoImage(
            bentuk(round(w * (1 + .30 * i / 8)), round(h * (1 - .10 * i / 8)), r, warna, 1.0), master=app.c)
            for i in range(9)]
        self.im = app.c.create_image(x + w / 2, y + h / 2, image=self.tahap[0], tags=tag)

    def ke(self, x, ms, lengkung):
        c, dari, jauh = self.app.c, self.x, abs(x - self.x)

        def langkah(t):
            # Halaman bisa lagi geser, jadi dipindah relatif, bukan ke titik mutlak.
            baru = dari + (x - dari) * t
            c.move(self.im, baru - self.x, 0)
            self.x = baru
            melar = min(1.0, jauh / self.w) * np.sin(np.pi * min(1.0, t))
            c.itemconfig(self.im, image=self.tahap[round(8 * max(0.0, float(melar)))])
        self.app.gerak(("jempol", self), ms, langkah, None, lengkung)
