import sys,ctypes,time,importlib.util,importlib.machinery
from pathlib import Path
from PIL import ImageGrab
SINI=Path(__file__).resolve().parent; sys.path.insert(0,str(SINI))
l=importlib.machinery.SourceFileLoader("appx",str(SINI/"app.pyw"))
sp=importlib.util.spec_from_loader("appx",l); A=importlib.util.module_from_spec(sp); l.exec_module(A)
ctypes.windll.shcore.SetProcessDpiAwareness(1); ctypes.windll.winmm.timeBeginPeriod(1)
T=SINI/"_tmp"; T.mkdir(exist_ok=True)
A.BERKAS=T/"setelan.json"; A.lnk_startup=lambda:T/"File Converter.lnk"
A.BERKAS.write_text('{"mod":3,"vk":118,"dpi":"ngaco","tema":"terang"}'); print("baca",A.baca_setelan())
m=time.perf_counter(); a=A.App(False,A.kernel32.CreateEventW(None,False,False,"TesSetelan")); print("nyala %.2fs"%(time.perf_counter()-m)); r=a.root; u=A.user32
def putar(d):
    t=time.time()+d
    while time.time()<t: r.update(); time.sleep(.0005)
def tekan(*v):
    for k in v: u.keybd_event(k,0,0,0)
    for k in v[::-1]: u.keybd_event(k,0,2,0)
    putar(.8)
def foto(n):
    r.update(); X,Y=r.winfo_rootx(),r.winfo_rooty(); ImageGrab.grab((X,Y,X+r.winfo_width(),Y+r.winfo_height())).save(T/n)
def ukur(nama,obj,attr,fn,d):
    asli=getattr(obj,attr); w=[]
    def b(*x,**k): w.append(time.perf_counter()); return asli(*x,**k)
    setattr(obj,attr,b); fn(); putar(d); setattr(obj,attr,asli)
    j=[(q-p)*1000 for p,q in zip(w,w[1:])]
    print(f"{nama}: {len(w)} frame, rata {sum(j)/len(j):.1f} ms, terlama {max(j):.1f} ms")
putar(.3)
for i in range(2):
    ukur("muncul",r,"geometry",a.tampil,.6); ukur("nutup",r,"geometry",a.sembunyi,.4); print(r.state())
a.tampil(); putar(.5); foto("terang.png")
f=a.kartu["pdf"]; c=r.tk.call; w=str(a.c); x,y=r.winfo_rootx()+a.p(60),r.winfo_rooty()+a.p(160)
ukur("sorot",f,"atur",lambda:print("enter",c("::tkdnd::olednd::HandleDragEnter",w,("CF_HDROP",),("copy",),(),x,y,(15,))),.4); foto("sorot.png")
print("leave"); c("::tkdnd::olednd::HandleDragLeave",w); putar(.4); print(f.n)
from docx import Document
d=Document(); d.add_paragraph("halo"); d.save(T/"a b.docx")
A.filedialog.asksaveasfilename=lambda **k:str(T/"a b.pdf")
c("::tkdnd::olednd::HandleDragEnter",w,("CF_HDROP",),("copy",),(),x,y,(15,)); c("::tkdnd::olednd::HandleDrop",w,(),x,y,"CF_HDROP",(str(T/"a b.docx"),))
putar(1.5); foto("jalan.png")
while a.sibuk: putar(.1)
putar(1.3); foto("beres.png"); print(a.status_kini,a.anim,(T/"a b.pdf").exists())
print("luar kartu",c("::tkdnd::olednd::HandleDragEnter",w,("CF_HDROP",),("copy",),(),x,r.winfo_rooty()+a.p(90),(15,))); c("::tkdnd::olednd::HandleDragLeave",w)
from types import SimpleNamespace as E
def pindah():
    a.klik(E(x=a.p(200),y=a.p(80),x_root=a.x+a.p(200),y_root=a.y+a.p(80)))
    for q in range(60):
        a.bawa(E(x_root=a.x+a.p(200)+4,y_root=a.y+a.p(80)+2)); r.update(); time.sleep(.002)
    a.lepas(None)
ukur("pindah jendela",a,"segarkan",pindah,.01); foto("pindah.png")
m=time.perf_counter(); a.kaca.hwnd=int(r.wm_frame(),16); print("foto ulang",a.kaca.ambil(),"%.0f ms"%((time.perf_counter()-m)*1000))
from PIL import Image; Image.fromarray(a.kaca.layar[a.y-a.kaca.oy:a.y-a.kaca.oy+400,a.x-a.kaca.ox:a.x-a.kaca.ox+500]).save(T/"belakang.png"); a.segarkan()
ukur("panel",a,"halaman",a.buka_setelan,.6); foto("set_terang.png")
K=a.kontrol; K["gerakan"](1.8); K["dpi"](300); K["startup"](); putar(.8); print(a.st,A.k.DPI,"lnk",A.lnk_startup().exists())
K["kaca"]("buram"); putar(.8); foto("set_buram.png"); K["kaca"]("bening"); putar(.8)
K["tema"]("gelap"); putar(1.4); print("gelap",a.gelap,bool(a.panel)); foto("set_gelap.png")
a.tutup_setelan(); putar(.9); foto("gelap.png"); a.buka_setelan(); putar(.9)
a.mulai_rekam(); tekan(0x11,0x43); print("Ctrl+C:",a.rekam,a.c.itemcget(a.ket,"text"))
assert u.RegisterHotKey(None,77,7,0x78); a.coba_tombol(7,0x78); putar(.5); u.UnregisterHotKey(None,77); print("dipakai lain:",a.c.itemcget(a.ket,"text"),a.tombolku())
a.mulai_rekam(); tekan(0x11,0x10,0x77); print(a.c.itemcget(a.ket,"text"))
tekan(0x1B); print("esc tutup panel",a.panel,a.terbuka)
tekan(0x11,0x10,0x77); print("hotkey baru nutup",a.terbuka); tekan(0x11,0x10,0x77); print("buka",a.terbuka)
tekan(0x11,0x12,0x76); print("hotkey lama mati",a.terbuka)
a.buka_setelan(langsung=True); a.kontrol["startup"](); putar(.5); print("lnk dihapus",not A.lnk_startup().exists())
a.simpan(gerakan=0.0); a.tutup_setelan(); a.sembunyi(); print("mati animasi:",r.state()); a.tampil(); print(r.state(),r.attributes("-alpha"),A.baca_setelan())
r.destroy()

