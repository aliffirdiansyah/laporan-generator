"""Generator laporan kinerja bulanan. Jalankan: python laporan.py"""
import calendar
import datetime as dt
from copy import copy
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox

import openpyxl

TEMPLATE = Path(__file__).with_name("template.xlsx")
BULAN = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli",
         "Agustus", "September", "Oktober", "November", "Desember"]


def libur_nasional(tahun):
    # shortcut: cuti bersama tidak termasuk, klik manual di kalender
    try:
        import holidays
    except ImportError:
        return {}
    return dict(holidays.country_holidays("ID", years=tahun, language="id"))


def hari_kerja(tahun, bulan, kecuali):
    """Senin-Sabtu dalam bulan itu, tanpa tanggal di `kecuali`."""
    semua = (dt.date(tahun, bulan, d) for d in range(1, calendar.monthrange(tahun, bulan)[1] + 1))
    return [t for t in semua if t.weekday() != 6 and t not in kecuali]


def buat_laporan(tanggal, nama, tupoksi, keluar):
    wb = openpyxl.load_workbook(TEMPLATE)
    ws = wb.active
    ws.title = BULAN[tanggal[0].month - 1]
    ws._images = []  # foto geotag ditempel manual, satu foto asli per tanggal
    gaya = [copy(ws.cell(3, c)._style) for c in range(1, 9)]
    tinggi = ws.row_dimensions[3].height
    ws.delete_rows(3, ws.max_row)
    for r in [r for r in ws.row_dimensions if r > 2]:  # delete_rows tidak ikut hapus tinggi baris
        del ws.row_dimensions[r]
    for i, t in enumerate(tanggal):
        r = 3 + i
        nilai = [i + 1, nama, f'=TEXT(D{r},"[$-421]dddd")', t, tupoksi, 1, 1, None]
        for c, v in enumerate(nilai, 1):
            sel = ws.cell(r, c, v)
            sel._style = copy(gaya[c - 1])
        ws.row_dimensions[r].height = tinggi
    ws.print_area = f"A1:H{len(tanggal) + 2}"
    wb.save(keluar)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Laporan Bulanan")
        contoh = openpyxl.load_workbook(TEMPLATE).active
        hari_ini = dt.date.today()

        form = tk.Frame(self, padx=10, pady=10)
        form.pack(fill="x")
        self.nama = tk.StringVar(value=contoh["B3"].value)
        self.tupoksi = tk.StringVar(value=contoh["E3"].value)
        self.bulan = tk.IntVar(value=hari_ini.month)
        self.tahun = tk.IntVar(value=hari_ini.year)
        tk.Label(form, text="Nama").grid(row=0, column=0, sticky="w")
        tk.Entry(form, textvariable=self.nama, width=45).grid(row=0, column=1, columnspan=3, sticky="we")
        tk.Label(form, text="Tupoksi").grid(row=1, column=0, sticky="w")
        tk.Entry(form, textvariable=self.tupoksi, width=45).grid(row=1, column=1, columnspan=3, sticky="we")
        tk.Label(form, text="Bulan / Tahun").grid(row=2, column=0, sticky="w")
        tk.Spinbox(form, from_=1, to=12, textvariable=self.bulan, width=5, command=self.gambar).grid(row=2, column=1, sticky="w")
        tk.Spinbox(form, from_=2020, to=2100, textvariable=self.tahun, width=7, command=self.gambar).grid(row=2, column=2, sticky="w")

        tk.Label(self, text="Klik tanggal yang tidak masuk (merah). Abu-abu = libur nasional, bisa diklik juga.").pack()
        self.kal = tk.Frame(self, padx=10, pady=5)
        self.kal.pack()
        self.info = tk.Label(self)
        self.info.pack()
        tk.Button(self, text="Buat Laporan", command=self.simpan, padx=10, pady=5).pack(pady=10)
        self.gambar()

    def gambar(self):
        for w in self.kal.winfo_children():
            w.destroy()
        tahun, bulan = self.tahun.get(), self.bulan.get()
        nama_libur = libur_nasional(tahun)
        self.libur = {t for t in nama_libur if t.month == bulan}
        self.tidak_masuk = set()
        for c, h in enumerate(["Sen", "Sel", "Rab", "Kam", "Jum", "Sab", "Min"]):
            tk.Label(self.kal, text=h, width=5).grid(row=0, column=c)
        for r, minggu in enumerate(calendar.Calendar().monthdatescalendar(tahun, bulan), 1):
            for c, t in enumerate(minggu):
                if t.month != bulan:
                    continue
                b = tk.Button(self.kal, text=t.day, width=4)
                if t.weekday() == 6:
                    b.config(state="disabled")
                else:
                    b.config(command=lambda t=t, b=b: self.klik(t, b))
                    if t in self.libur:
                        b.config(bg="gray70")
                b.grid(row=r, column=c)
                if t in nama_libur:
                    b.bind("<Enter>", lambda e, n=nama_libur[t]: self.info.config(text=n))
                    b.bind("<Leave>", lambda e: self.hitung())
        self.hitung()

    def klik(self, t, b):
        if t in self.libur:
            self.libur.discard(t)
            b.config(bg="SystemButtonFace")
        elif t in self.tidak_masuk:
            self.tidak_masuk.discard(t)
            b.config(bg="SystemButtonFace")
        else:
            self.tidak_masuk.add(t)
            b.config(bg="tomato")
        self.hitung()

    def tanggal(self):
        return hari_kerja(self.tahun.get(), self.bulan.get(), self.libur | self.tidak_masuk)

    def hitung(self):
        self.info.config(text=f"{len(self.tanggal())} hari kerja")

    def simpan(self):
        tanggal = self.tanggal()
        if not tanggal:
            messagebox.showerror("Kosong", "Tidak ada hari kerja di bulan ini.")
            return
        nama = f"{self.nama.get()} {BULAN[self.bulan.get() - 1]} {self.tahun.get()}.xlsx"
        keluar = filedialog.asksaveasfilename(initialfile=nama, defaultextension=".xlsx",
                                              initialdir=Path.home() / "OneDrive" / "Desktop",
                                              filetypes=[("Excel", "*.xlsx")])
        if not keluar:
            return
        try:
            buat_laporan(tanggal, self.nama.get(), self.tupoksi.get(), keluar)
        except PermissionError:
            messagebox.showerror("Gagal", "File sedang dibuka di Excel. Tutup dulu, lalu coba lagi.")
            return
        messagebox.showinfo("Selesai", f"Tersimpan:\n{keluar}")


if __name__ == "__main__":
    App().mainloop()
