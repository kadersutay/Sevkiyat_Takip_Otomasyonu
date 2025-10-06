import tkinter as tk
from tkinter import ttk, messagebox
import datetime
from openpyxl import Workbook, load_workbook
import os

# Excel dosyası kontrolü
excel_dosya = "sevkiyat_kayitlari.xlsx"
if not os.path.exists(excel_dosya):
    wb = Workbook()
    ws = wb.active
    ws.title = "Kayıtlar"
    ws.append([
        "Tarih",
        "Araç Yanaşma Başlangıç",
        "Dolum Başlangıç",
        "Dolum Bitiş",
        "Rampa Bitiş",
        "Dolum Süresi (dk)",
        "Rampa Süresi (dk)",
        "Bekleme Süresi (dk)",
        "Personel Sayısı",
        "Bekleme Sebebi"
    ])
    wb.save(excel_dosya)

# Ana pencere
root = tk.Tk()
root.title("Sevkiyat Takip Otomasyonu")
root.geometry("600x400")

# Global değişkenler
veriler = {
    "tarih": "",
    "rampa_start": None,
    "dolum_start": None,
    "dolum_stop": None,
    "rampa_stop": None,
    "personel": 0,
    "bekleme": ""
}


# Frame değiştirme fonksiyonu
def frame_degistir(yeni_frame):
    for widget in root.winfo_children():
        widget.destroy()
    yeni_frame()


# 1️⃣ Araç Yanaşma Ekranı
def ekran1():
    def baslat():
        veriler["rampa_start"] = datetime.datetime.now()
        messagebox.showinfo("Başlatıldı", "Araç yanaşma süresi başlatıldı.")
        frame_degistir(ekran2)

    ttk.Label(root, text="1. Araç yanaştı mı?", font=("Arial", 14)).pack(pady=30)
    ttk.Button(root, text="Rampa START", command=baslat).pack(pady=20)


# 2️⃣ Tarih Girişi Ekranı
def ekran2():
    def devam_et():
        veriler["tarih"] = entry_tarih.get()
        if not veriler["tarih"]:
            messagebox.showwarning("Uyarı", "Lütfen tarih giriniz.")
            return
        frame_degistir(ekran3)

    ttk.Label(root, text="2. Tarih bilgisini giriniz (GG.AA.YYYY):", font=("Arial", 12)).pack(pady=20)
    entry_tarih = ttk.Entry(root)
    entry_tarih.insert(0, datetime.datetime.now().strftime("%d.%m.%Y"))
    entry_tarih.pack(pady=10)
    ttk.Button(root, text="Devam", command=devam_et).pack(pady=20)


# 3️⃣ Personel Sayısı Girişi
def ekran3():
    def devam_et():
        try:
            veriler["personel"] = int(entry_personel.get())
        except ValueError:
            messagebox.showerror("Hata", "Lütfen geçerli bir sayı giriniz.")
            return
        frame_degistir(ekran4)

    ttk.Label(root, text="3. Doluma katılan personel sayısı:", font=("Arial", 12)).pack(pady=20)
    entry_personel = ttk.Entry(root)
    entry_personel.pack(pady=10)
    ttk.Button(root, text="Devam", command=devam_et).pack(pady=20)


# 4️⃣ Dolum Süreci Ekranı
def ekran4():
    def dolum_baslat():
        veriler["dolum_start"] = datetime.datetime.now()
        lbl_durum.config(text=f"Dolum başladı: {veriler['dolum_start'].strftime('%H:%M:%S')}")

    def dolum_durdur():
        veriler["dolum_stop"] = datetime.datetime.now()
        lbl_durum.config(text=f"Dolum bitti: {veriler['dolum_stop'].strftime('%H:%M:%S')}")
        frame_degistir(ekran5)

    ttk.Label(root, text="4. Araç Dolum Süreci", font=("Arial", 14)).pack(pady=20)
    ttk.Button(root, text="Dolum START", command=dolum_baslat).pack(pady=10)
    ttk.Button(root, text="Dolum STOP", command=dolum_durdur).pack(pady=10)
    lbl_durum = ttk.Label(root, text="")
    lbl_durum.pack(pady=10)


# 5️⃣ Rampa Stop Ekranı
def ekran5():
    def rampa_durdur():
        veriler["rampa_stop"] = datetime.datetime.now()
        frame_degistir(ekran6)

    ttk.Label(root, text="5. Araç ayrıldı mı?", font=("Arial", 14)).pack(pady=30)
    ttk.Button(root, text="Rampa STOP", command=rampa_durdur).pack(pady=20)


# 6️⃣ Bekleme Sebebi Ekranı
def ekran6():
    ttk.Label(root, text="6. Bekleme Sebebini Seçiniz", font=("Arial", 14)).pack(pady=20)

    secenekler = [
        "Araç geç geldi",
        "Araç erken geldi",
        "Ürün hazır değildi",
        "Personel sayısı eksik",
        "Diğer"
    ]

    bekleme_var = tk.StringVar()
    bekleme_var.set(secenekler[0])

    for s in secenekler:
        ttk.Radiobutton(root, text=s, value=s, variable=bekleme_var).pack(anchor="w", padx=100)

    def kaydet():
        veriler["bekleme"] = bekleme_var.get()
        kayit_excel()
        messagebox.showinfo("Tamamlandı", "Tüm veriler kaydedildi.")
        frame_degistir(ekran1)

    ttk.Button(root, text="Kaydı Tamamla", command=kaydet).pack(pady=30)


# 📊 Excel'e kaydetme fonksiyonu
def kayit_excel():
    try:
        dolum_sure = (veriler["dolum_stop"] - veriler["dolum_start"]).total_seconds() / 60 if veriler["dolum_stop"] and \
                                                                                              veriler[
                                                                                                  "dolum_start"] else 0
        rampa_sure = (veriler["rampa_stop"] - veriler["rampa_start"]).total_seconds() / 60 if veriler["rampa_stop"] and \
                                                                                         veriler[
                                                                                           "rampa_start"] else 0

        bekleme_sure = rampa_sure - dolum_sure if rampa_sure > dolum_sure else 0

        wb = load_workbook(excel_dosya)
        ws = wb.active
        ws.append([
            veriler["tarih"],
            veriler["rampa_start"].strftime("%H:%M:%S") if veriler["rampa_start"] else "",
            veriler["dolum_start"].strftime("%H:%M:%S") if veriler["dolum_start"] else "",
            veriler["dolum_stop"].strftime("%H:%M:%S") if veriler["dolum_stop"] else "",
            veriler["rampa_stop"].strftime("%H:%M:%S") if veriler["rampa_stop"] else "",
            round(dolum_sure, 2),
            round(rampa_sure, 2),
            round(bekleme_sure, 2),
            veriler["personel"],
            veriler["bekleme"]
        ])
        wb.save(excel_dosya)
    except Exception as e:
        messagebox.showerror("Hata", f"Excel kaydedilemedi: {e}")


# Uygulamayı başlat
ekran1()
root.mainloop()
