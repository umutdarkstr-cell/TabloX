import tkinter as tk
from tkinter import filedialog, messagebox, colorchooser, ttk
import openpyxl
import re, csv

SATIR = 50
SUTUN = 12

pencere = tk.Tk()
pencere.title("Gelişmiş Mini Excel")
pencere.geometry("1100x700")

dosya_yolu = [None]
hucreler = {}
secili = [None]
son_kopya = [""]

def harf(n):
    s = ""
    n += 1
    while n > 0:
        n, r = divmod(n-1, 26)
        s = chr(65+r) + s
    return s

def hucre_adi(r, c):
    return f"{harf(c)}{r+1}"

def ad_parcala(adi):
    m = re.match(r"([A-Z]+)([0-9]+)", adi)
    col = 0
    for ch in m.group(1):
        col = col*26 + (ord(ch)-64)
    return int(m.group(2))-1, col-1

def ham_deger(adi):
    if adi in hucreler:
        return hucreler[adi].get()
    return ""

def deger_al(adi):
    v = ham_deger(adi)
    if v.startswith("="):
        return hesapla(v)
    try:
        return float(v) if v != "" else 0
    except:
        return 0

def hesapla(formul):
    try:
        ifade = formul[1:].upper()
        # SUM, ORTALAMA, MAX, MIN
        def aralik_hesapla(m):
            fonk = m.group(1)
            bas, son = m.group(2), m.group(3)
            r1, c1 = ad_parcala(bas)
            r2, c2 = ad_parcala(son)
            vals = []
            for r in range(min(r1,r2), max(r1,r2)+1):
                for c in range(min(c1,c2), max(c1,c2)+1):
                    vals.append(deger_al(hucre_adi(r,c)))
            if fonk in ("SUM","TOPLA"):
                return str(sum(vals))
            if fonk in ("AVERAGE","ORTALAMA"):
                return str(sum(vals)/len(vals) if vals else 0)
            if fonk == "MAX":
                return str(max(vals) if vals else 0)
            if fonk == "MIN":
                return str(min(vals) if vals else 0)
            return "0"
        ifade = re.sub(r"(SUM|TOPLA|AVERAGE|ORTALAMA|MAX|MIN)\(([A-Z]+[0-9]+):([A-Z]+[0-9]+)\)", aralik_hesapla, ifade)
        ifade = re.sub(r"[A-Z]+[0-9]+", lambda m: str(deger_al(m.group(0))), ifade)
        return str(eval(ifade))
    except:
        return "#HATA!"

# ---- ÜST ARAÇ ÇUBUĞU ----
toolbar = tk.Frame(pencere, bg="#e0e0e0")
toolbar.pack(fill="x")

tk.Button(toolbar, text="📂 Aç", command=lambda: ac()).pack(side="left", padx=3, pady=4)
tk.Button(toolbar, text="💾 Kaydet", bg="lightgreen", command=lambda: kaydet()).pack(side="left", padx=3)
tk.Button(toolbar, text="📄 CSV Aktar", command=lambda: csv_aktar()).pack(side="left", padx=3)
tk.Button(toolbar, text="➕ Satır Ekle", command=lambda: satir_ekle()).pack(side="left", padx=3)
tk.Button(toolbar, text="🗑 Temizle", command=lambda: temizle()).pack(side="left", padx=3)

# Biçimlendirme
tk.Button(toolbar, text="B", font=("Arial", 10, "bold"), command=lambda: bicim("bold")).pack(side="left", padx=2)
tk.Button(toolbar, text="I", font=("Arial", 10, "italic"), command=lambda: bicim("italic")).pack(side="left", padx=2)
tk.Button(toolbar, text="🎨 Renk", command=lambda: renk_sec()).pack(side="left", padx=2)

# Formül çubuğu
formul_frame = tk.Frame(pencere)
formul_frame.pack(fill="x")
tk.Label(formul_frame, text="fx", font=("Arial", 10, "bold"), width=4, bg="#d0d0d0").pack(side="left")
formul_girdi = tk.Entry(formul_frame, font=("Arial", 11))
formul_girdi.pack(side="left", fill="x", expand=True)
tk.Label(formul_frame, text="  Seçili: ", font=("Arial", 9)).pack(side="left")
secili_label = tk.Label(formul_frame, text="A1", font=("Arial", 9, "bold"))
secili_label.pack(side="left")

def formul_guncelle(event=None):
    if secili[0]:
        v = formul_girdi.get()
        hucreler[secili[0]].delete(0, tk.END)
        hucreler[secili[0]].insert(0, v)
        if v.startswith("="):
            hucreler[secili[0]].delete(0, tk.END)
            hucreler[secili[0]].insert(0, hesapla(v))
        durum_label.config(text=f"{secili[0]} kaydedildi")

formul_girdi.bind("<Return>", formul_guncelle)

# ---- TABLO ----
canvas = tk.Canvas(pencere)
sy = tk.Scrollbar(pencere, orient="vertical", command=canvas.yview)
sx = tk.Scrollbar(pencere, orient="horizontal", command=canvas.xview)
canvas.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
sy.pack(side="right", fill="y")
sx.pack(side="bottom", fill="x")
canvas.pack(side="left", fill="both", expand=True)

cerceve = tk.Frame(canvas)
canvas.create_window((0,0), window=cerceve, anchor="nw")

tk.Label(cerceve, text="", width=4, bg="#a0a0a0", relief="raised").grid(row=0, column=0)
for c in range(SUTUN):
    tk.Label(cerceve, text=harf(c), width=14, bg="#a0a0a0", relief="raised").grid(row=0, column=c+1)

def hucre_sec(event, adi):
    secili[0] = adi
    secili_label.config(text=adi)
    formul_girdi.delete(0, tk.END)
    formul_girdi.insert(0, event.widget.get())
    # Tüm hücrelerin rengini sıfırla
    for h in hucreler.values():
        h.config(bg="white")
    event.widget.config(bg="#fff9a0")

for r in range(SATIR):
    tk.Label(cerceve, text=str(r+1), width=4, bg="#a0a0a0", relief="raised").grid(row=r+1, column=0)
    for c in range(SUTUN):
        adi = hucre_adi(r,c)
        e = tk.Entry(cerceve, width=14, relief="solid", borderwidth=1, font=("Arial", 10))
        e.grid(row=r+1, column=c+1)
        hucreler[adi] = e
        e.bind("<FocusIn>", lambda ev, a=adi: hucre_sec(ev, a))
        e.bind("<Return>", lambda ev: hesapla_enter(ev))

def hesapla_enter(event):
    v = event.widget.get()
    if v.startswith("="):
        event.widget.delete(0, tk.END)
        event.widget.insert(0, hesapla(v))
        formul_girdi.delete(0, tk.END)
        formul_girdi.insert(0, event.widget.get())

cerceve.update_idletasks()
canvas.config(scrollregion=canvas.bbox("all"))

# ---- ALT DURUM ÇUBUĞU ----
durum_label = tk.Label(pencere, text="Hazır | Formüller: =A1+B1 , =SUM(A1:A5) , =ORTALAMA(A1:A5) , =MAX(A1:A5)", anchor="w", bg="#eeeeee")
durum_label.pack(fill="x")

def bicim(tip):
    if not secili[0]: return
    e = hucreler[secili[0]]
    if tip == "bold":
        e.config(font=("Arial", 10, "bold"))
    if tip == "italic":
        e.config(font=("Arial", 10, "italic"))

def renk_sec():
    if not secili[0]: return
    renk = colorchooser.askcolor()[1]
    if renk:
        hucreler[secili[0]].config(bg=renk)

def satir_ekle():
    messagebox.showinfo("Bilgi", "50 satır zaten var, aşağı kaydırman yeterli!")

def temizle():
    for e in hucreler.values():
        e.delete(0, tk.END)

def kaydet():
    if not dosya_yolu[0]:
        dosya_yolu[0] = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if not dosya_yolu[0]: return
    kitap = openpyxl.Workbook()
    sayfa = kitap.active
    for r in range(SATIR):
        for c in range(SUTUN):
            v = hucreler[hucre_adi(r,c)].get()
            if v != "":
                try:
                    v = float(v) if "." in v else int(v)
                except: pass
                sayfa.cell(row=r+1, column=c+1, value=v)
    kitap.save(dosya_yolu[0])
    durum_label.config(text="Kaydedildi: " + dosya_yolu[0])

def ac():
    yol = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")])
    if not yol: return
    dosya_yolu[0] = yol
    kitap = openpyxl.load_workbook(yol)
    sayfa = kitap.active
    temizle()
    for r in range(SATIR):
        for c in range(SUTUN):
            v = sayfa.cell(row=r+1, column=c+1).value
            if v is not None:
                hucreler[hucre_adi(r,c)].insert(0, str(v))
    durum_label.config(text="Açıldı: " + yol)

def csv_aktar():
    yol = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV", "*.csv")])
    if not yol: return
    with open(yol, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        for r in range(SATIR):
            satir = [hucreler[hucre_adi(r,c)].get() for c in range(SUTUN)]
            if any(satir):
                w.writerow(satir)
    messagebox.showinfo("Oldu!", "CSV olarak kaydedildi!")

pencere.mainloop()