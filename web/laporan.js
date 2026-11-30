// Skrip biasa (bukan modul) supaya jalan juga saat index.html dibuka langsung dari file://.
const BULAN = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli",
  "Agustus", "September", "Oktober", "November", "Desember"];
const HARI = ["Minggu", "Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu"];

const iso = (y, m, d) => `${y}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
const namaHari = (t) => HARI[new Date(t + "T00:00:00Z").getUTCDay()];
const formatTanggal = (t) => `${t.slice(8)}-${t.slice(5, 7)}-${t.slice(2, 4)}`; // dd-mm-yy seperti di Excel

/** Senin-Sabtu dalam bulan (1-12), tanpa tanggal ISO di `kecuali`. */
function hariKerja(tahun, bulan, kecuali) {
  const jumlah = new Date(Date.UTC(tahun, bulan, 0)).getUTCDate();
  const hasil = [];
  for (let d = 1; d <= jumlah; d++) {
    const t = iso(tahun, bulan, d);
    if (new Date(Date.UTC(tahun, bulan - 1, d)).getUTCDay() !== 0 && !kecuali.has(t)) hasil.push(t);
  }
  return hasil;
}

/** Baris tabel laporan, dipakai bersama oleh preview dan PDF. */
const barisLaporan = (tanggal, nama, tupoksi) =>
  tanggal.map((t, i) => [i + 1, nama, namaHari(t), formatTanggal(t), tupoksi, 1, 1]);

/** Indeks foto per baris: tiap foto dipakai sama rata (selisih maks 1), urutannya diacak. */
function acakFoto(jumlahBaris, jumlahFoto) {
  if (!jumlahFoto) return [];
  const urutan = Array.from({ length: jumlahBaris }, (_, i) => i % jumlahFoto);
  for (let i = urutan.length - 1; i > 0; i--) { // Fisher-Yates
    const j = Math.floor(Math.random() * (i + 1));
    [urutan[i], urutan[j]] = [urutan[j], urutan[i]];
  }
  return urutan;
}

/**
 * PDF A4 dengan layout laporan Oktober. `jsPDF` harus sudah memuat plugin autotable.
 * `urutan[i]` = indeks foto untuk baris i (lihat acakFoto); default bergiliran.
 */
function buatLaporan(jsPDF, tanggal, nama, tupoksi, fotos = [], urutan = tanggal.map((_, i) => i % fotos.length)) {
  const doc = new jsPDF({ unit: "mm", format: "a4" });
  const lebarExcel = [11.5, 20.83, 12.66, 16.16, 31.33, 11.5, 15.16, 20.83];
  const skala = 190 / lebarExcel.reduce((a, b) => a + b); // 210mm - margin 2x10mm
  const fotoH = 34, fotoW = fotoH * 0.75; // foto GPS Map Camera 3:4
  const sel = (content, extra) => ({ content, ...extra });

  doc.autoTable({
    margin: 10,
    theme: "grid",
    rowPageBreak: "avoid", // baris terpotong antar halaman memberi row.index -1 dan foto terbelah
    styles: { font: "helvetica", fontSize: 9, textColor: 0, lineColor: 0, lineWidth: 0.2,
      valign: "middle", halign: "center", cellPadding: 1.5 },
    headStyles: { fillColor: 255, fontStyle: "bold" },
    bodyStyles: { minCellHeight: fotos.length ? fotoH + 4 : 10 },
    columnStyles: Object.fromEntries(lebarExcel.map((w, i) =>
      [i, { cellWidth: w * skala, ...(i === 1 || i === 4 ? { halign: "left" } : {}) }])),
    head: [
      [sel("NO", { rowSpan: 2 }), sel("NAMA", { rowSpan: 2 }), sel("HARI", { rowSpan: 2 }),
        sel("TANGGAL", { rowSpan: 2 }), sel("TUPOKSI", { rowSpan: 2 }), sel("JUMLAH", { colSpan: 2 }),
        sel("HASIL FOTO GEOTAG", { rowSpan: 2 })],
      ["TARGET", "REALISASI"],
    ],
    body: barisLaporan(tanggal, nama, tupoksi).map((b) => [...b, ""]),
    didDrawCell: ({ section, column, row, cell }) => {
      if (section !== "body" || column.index !== 7 || !fotos.length) return;
      const k = urutan[row.index];
      // alias "foto-k" supaya foto yang sama hanya disimpan sekali di PDF
      doc.addImage(fotos[k], "JPEG", cell.x + (cell.width - fotoW) / 2, cell.y + (cell.height - fotoH) / 2,
        fotoW, fotoH, `foto-${k}`);
    },
  });
  return doc;
}

/** "2026-09-30" -> "30 September 2026" */
const tanggalPanjang = (t) => `${Number(t.slice(8))} ${BULAN[Number(t.slice(5, 7)) - 1]} ${t.slice(0, 4)}`;

/** Tanggal terakhir bulan sebelum laporan, seperti surat Oktober yang bertanggal 30 September. */
const akhirBulanLalu = (tahun, bulan) => new Date(Date.UTC(tahun, bulan - 1, 0)).toISOString().slice(0, 10);

/**
 * Halaman 1..jumlahHalaman dari berkas lamaran (tanggal surat diganti) + seluruh halaman laporan.
 * Laporan lama di akhir berkas dibuang karena tidak ikut diambil.
 */
async function gabungBerkas(PDFLib, berkas, jumlahHalaman, tanggalSurat, laporan, cariTeks) {
  const { PDFDocument, PDFArray, PDFName, StandardFonts, decodePDFRawStream, rgb } = PDFLib;
  const asal = await PDFDocument.load(berkas);
  const hasil = await PDFDocument.create();
  const n = Math.min(jumlahHalaman, asal.getPageCount());
  const halaman = await hasil.copyPages(asal, [...Array(n).keys()]);
  halaman.forEach((p) => hasil.addPage(p));

  // Ganti string tanggal langsung di content stream halaman 1 (bukan ditimpa), geser Td supaya
  // tetap rata kanan. Surat asli: "309.5653 0 Td (Surabaya, 30 September 2026) Tj T* -309.5653 0 Td", Times-Roman.
  const font = await hasil.embedFont(StandardFonts.TimesRoman);
  const lebar = (s) => font.widthOfTextAtSize(s, 11);
  const pola = /([\d.]+) 0 Td \((Surabaya, [^)]*)\) Tj T\* -[\d.]+ 0 Td/;
  const isi = halaman[0].node.get(PDFName.of("Contents"));
  const refs = !isi ? [] : isi instanceof PDFArray ? isi.asArray() : [isi]; // halaman kosong tidak punya Contents
  const ketemu = refs.some((ref) => {
    const teks = Array.from(decodePDFRawStream(hasil.context.lookup(ref)).decode(), (b) => String.fromCharCode(b)).join("");
    if (!pola.test(teks)) return false;
    const baru = teks.replace(pola, (_, x, lama) => {
      const isiBaru = `Surabaya, ${tanggalPanjang(tanggalSurat)}`;
      const xBaru = (Number(x) + lebar(lama) - lebar(isiBaru)).toFixed(4);
      return `${xBaru} 0 Td (${isiBaru}) Tj T* -${xBaru} 0 Td`;
    });
    hasil.context.assign(ref, hasil.context.flateStream(Uint8Array.from(baru, (c) => c.charCodeAt(0))));
    return true;
  });
  if (!ketemu) {
    // PDF lain (mis. dari Google Docs/iLovePDF) menyimpan teks sebagai kode glyph, jadi tidak bisa
    // diganti langsung: cari posisinya (cariTeks, pakai pdf.js), tutup dengan putih, tulis tanggal baru
    // rata kanan di posisi yang sama. Teks lama masih ada di bawah tutupan (terbaca kalau diblok).
    const pos = cariTeks && await cariTeks(berkas);
    if (!pos) throw new Error('Tanggal "Surabaya, ..." tidak ditemukan di halaman 1 berkas lamaran.');
    const isiBaru = `Surabaya, ${tanggalPanjang(tanggalSurat)}`;
    const surat = halaman[0];
    surat.drawRectangle({ x: pos.x - 1, y: pos.y - pos.ukuran * 0.3, width: pos.lebar + 2, height: pos.ukuran * 1.3,
      color: rgb(1, 1, 1) });
    surat.drawText(isiBaru, { x: pos.x + pos.lebar - font.widthOfTextAtSize(isiBaru, pos.ukuran), y: pos.y,
      size: pos.ukuran, font, color: rgb(0, 0, 0) });
  }

  const lap = await PDFDocument.load(laporan);
  (await hasil.copyPages(lap, lap.getPageIndices())).forEach((p) => hasil.addPage(p));
  return hasil.save();
}

/** Posisi teks "Surabaya, <tanggal>" di halaman 1 (koordinat PDF, baseline kiri) memakai pdf.js. */
async function cariTanggalSurat(pdfjsLib, data) {
  const doc = await pdfjsLib.getDocument({ data: new Uint8Array(data).slice() }).promise; // pdf.js mengambil alih buffer
  try {
    const { items } = await (await doc.getPage(1)).getTextContent();
    const item = items.find((i) => /Surabaya,\s*\d{1,2}\s+\S+\s+\d{4}/.test(i.str));
    if (!item) return null;
    const [a, b, , , x, y] = item.transform;
    return { x, y, lebar: item.width, ukuran: Math.hypot(a, b) };
  } finally {
    doc.destroy();
  }
}

Object.assign(globalThis, { BULAN, hariKerja, barisLaporan, acakFoto, buatLaporan, akhirBulanLalu, gabungBerkas,
  cariTanggalSurat });
