"""Jalankan: python test_laporan.py"""
import datetime as dt
import tempfile
from pathlib import Path

import openpyxl

from laporan import buat_laporan, hari_kerja

# Oktober 2026 tanpa pengecualian = 27 hari, sama dengan laporan manual Oktober
okt = hari_kerja(2026, 10, set())
assert len(okt) == 27 and okt[0] == dt.date(2026, 10, 1) and okt[-1] == dt.date(2026, 10, 31)
assert all(t.weekday() != 6 for t in okt)
assert len(hari_kerja(2026, 10, {dt.date(2026, 10, 1), dt.date(2026, 10, 4)})) == 26  # tgl 4 = Minggu

keluar = Path(tempfile.mkdtemp()) / "uji.xlsx"
buat_laporan(okt[:3], "Uji", "Tupoksi Uji", keluar)
ws = openpyxl.load_workbook(keluar).active
assert ws.title == "Oktober"
assert [ws.cell(r, 1).value for r in range(3, 6)] == [1, 2, 3]
assert ws["D5"].value.date() == dt.date(2026, 10, 3) and ws["E3"].value == "Tupoksi Uji"
assert ws.max_row == 5 and ws["F1"].value == "JUMLAH"
print("OK")
