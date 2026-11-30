// Jalankan: npm i --no-save jspdf@2.5.2 jspdf-autotable@3.8.4 pdf-lib@1.17.1 && node test.mjs
import assert from "node:assert";
import * as PDFLib from "pdf-lib";
import { jsPDF } from "jspdf";
import { applyPlugin } from "jspdf-autotable";
import "./laporan.js";

applyPlugin(jsPDF);
const { hariKerja, barisLaporan, buatLaporan } = globalThis;

// Oktober 2026 tanpa pengecualian = 27 hari, sama dengan laporan manual Oktober
const okt = hariKerja(2026, 10, new Set());
assert.equal(okt.length, 27);
assert.equal(okt[0], "2026-10-01");
assert.equal(okt.at(-1), "2026-10-31");
assert.equal(hariKerja(2026, 10, new Set(["2026-10-01", "2026-10-04"])).length, 26); // tgl 4 = Minggu

// Kolom HARI harus terisi teks, bukan rumus
assert.deepEqual(barisLaporan(["2026-10-01", "2026-10-03"], "Uji", "T"),
  [[1, "Uji", "Kamis", "01-10-26", "T", 1, 1], [2, "Uji", "Sabtu", "03-10-26", "T", 1, 1]]);

const pdf = buatLaporan(jsPDF, okt.slice(0, 3), "Uji", "Tupoksi Uji").output();
assert.ok(pdf.startsWith("%PDF") && pdf.includes("Kamis") && pdf.includes("Tupoksi Uji"));
// 3 foto untuk 25 hari: dibagi rata (8/8/9) dan semua indeks valid
const acak = globalThis.acakFoto(25, 3);
assert.equal(acak.length, 25);
assert.deepEqual([0, 1, 2].map((k) => acak.filter((x) => x === k).length).sort(), [8, 8, 9]);
assert.deepEqual(globalThis.acakFoto(5, 0), []);

// Gabung: berkas 4 halaman, ambil 2, tambah laporan
assert.equal(globalThis.akhirBulanLalu(2026, 10), "2026-09-30");
assert.equal(globalThis.akhirBulanLalu(2027, 1), "2026-12-31");
const { PDFDocument, PDFName, decodePDFRawStream } = PDFLib;
const berkas = await PDFDocument.create();
for (let i = 0; i < 4; i++) berkas.addPage([595.28, 841.89]);
// operator teks tanggal persis seperti di surat lamaran asli
berkas.getPage(0).node.set(PDFName.of("Contents"), berkas.context.register(berkas.context.flateStream(
  "BT /F2 11 Tf 15 TL 309.5653 0 Td (Surabaya, 30 September 2026) Tj T* -309.5653 0 Td ET")));
const lapDoc = buatLaporan(jsPDF, okt, "Uji", "T");
const gabung = await PDFDocument.load(await globalThis.gabungBerkas(PDFLib, await berkas.save(), 2,
  "2026-10-31", lapDoc.output("arraybuffer")));
assert.equal(gabung.getPageCount(), 2 + lapDoc.getNumberOfPages());
const isi = new TextDecoder("latin1").decode(decodePDFRawStream(
  gabung.context.lookup(gabung.getPage(0).node.get(PDFName.of("Contents")))).decode());
assert.ok(isi.includes("(Surabaya, 31 Oktober 2026) Tj") && !isi.includes("September"), isi);

// berkas tanpa teks tanggal harus gagal jelas, bukan diam-diam
const kosong = await PDFDocument.create();
kosong.addPage();
await assert.rejects(globalThis.gabungBerkas(PDFLib, await kosong.save(), 1, "2026-10-31", lapDoc.output("arraybuffer")));
await assert.rejects(globalThis.gabungBerkas(PDFLib, await kosong.save(), 1, "2026-10-31", lapDoc.output("arraybuffer"),
  async () => null));

// jalur tutup-dan-tulis: teks baru ditulis di posisi dari cariTeks
const timpa = await PDFDocument.load(await globalThis.gabungBerkas(PDFLib, await kosong.save(), 1, "2026-10-31",
  lapDoc.output("arraybuffer"), async () => ({ x: 375, y: 760, lebar: 147, ukuran: 12 })));
assert.equal(timpa.getPageCount(), 1 + lapDoc.getNumberOfPages());
console.log("OK");
