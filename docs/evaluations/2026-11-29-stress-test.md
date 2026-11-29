# Evaluasi Uji Konversi, 29 November 2026

Versi yang diuji: commit `8f6b2d4`, profil GUI (`pdf_mode="images"`, `metadata_mode="omit"`), lewat `BatchConverter`, sama seperti aplikasi.

## Ringkasan

- 44 file: 18 file publik dari internet dan 26 file kasus tepi buatan sendiri.
- 36 file berhasil, 8 gagal. Dari 8 yang gagal, 5 memang seharusnya ditolak (file rusak, ekstensi palsu, `.xls`) dan 3 adalah kekurangan nyata (encoding).
- Tidak ada crash atau hang. Waktu konversi paling lama 4,6 detik.
- Masalah terbesar: **PDF buatan LaTeX kehilangan spasi antar-kata**, sehingga hasilnya hampir tidak terbaca.

## Nilai per jenis dokumen

| Jenis | Nilai (1–10) | Catatan singkat |
|---|:---:|---|
| DOCX | 8 | Struktur bagus; garis bawah dan superscript hilang |
| PPTX | 8 | Teks, tabel, catatan, chart terbaca |
| XLSX | 6 | Format angka hilang; sheet tersembunyi ikut; baris kosong membengkak |
| PDF buatan Word | 7.5 | Dua kolom sudah benar |
| PDF buatan LaTeX (paper ilmiah) | 3 | Spasi hilang, teks vertikal terbalik |
| PDF formulir | 4 | Urutan acak, isian dan kotak centang hilang |
| PDF hasil scan | 7 | Gambar ikut, tanpa teks (tanpa OCR, sudah diberi warning) |
| HTML sederhana | 8 | Bersih; ada penggabungan teks di `<details>` |
| HTML halaman web | 4 | Menu dan navigasi ikut semua |
| CSV | 7 | Benar, tetapi ukuran hasil berlipat |
| TXT / JSON / XML | 7 | Isi utuh; hanya UTF-8 yang bisa dibaca |

## Temuan P0: hasil salah atau tidak terbaca

> **Status 29 November 2026:** P0-1 sampai P0-5 sudah diperbaiki. Diuji ulang pada 44 file: 39 berhasil, 5 sisanya memang harus ditolak.

### P0-1. Spasi antar-kata hilang di PDF LaTeX
- **File:** `resnet-2col.pdf`, `tracemonkey-2col.pdf`, `latex-4pages.pdf`, `md-test.pdf`.
- **Contoh hasil:** `presentaresiduallearningframeworktoeasethetraining`, `AndreasGal∗+,BrendanEich∗`.
- **Penyebab:** `converters/layout_pdf.py` memakai toleransi jarak huruf bawaan pdfplumber (3pt). Spasi LaTeX sering lebih sempit dari itu. Ini perilaku lama, bukan akibat perubahan dua kolom.
- **Saran:** pakai `x_tolerance_ratio=0.15` pada `extract_text_lines` dan `extract_words`. Sudah dicoba pada halaman 1 ResNet: hasilnya `present a residual learning framework to ease the training`.
- **Risiko:** perlu dicek ulang ke deteksi kolom dan PDF buatan Word.

### P0-2. Superscript dan subscript DOCX hilang
- **File:** `features.docx`. Sumber `x²`, hasil `x2`.
- **Dampak:** rumus dan satuan berubah arti (`m²` menjadi `m2`).
- **Saran:** petakan `vertAlign` ke `<sup>` / `<sub>`.

### P0-3. PDF tiga kolom dan halaman berotasi tercampur
- **File:** `three-column.pdf` (baris tiga kolom dibaca selang-seling), `rotated.pdf` (hasil `# Baris # Halaman kedua diputar 90 derajat`).
- **Penyebab:** deteksi otomatis hanya mencari satu celah; rotasi halaman tidak ditangani.
- **Saran:** deteksi lebih dari satu celah; putar koordinat untuk halaman berotasi, atau beri warning yang jelas.

### P0-4. Teks hanya bisa dibaca kalau UTF-8
- **File:** `utf16.txt`, `cp1252.txt`, `md-test_mskanji.csv` (Shift-JIS) gagal total.
- **Dampak:** file dari Excel/Notepad lama sering memakai cp1252 atau UTF-16.
- **Saran:** baca BOM untuk UTF-16, lalu deteksi encoding (paket `charset-normalizer` sudah terpasang sebagai dependensi) dengan warning berisi encoding yang dipakai.

### P0-5. Isi tersembunyi ikut terekspor tanpa tanda
- **File:** `features.xlsx` (sheet `Rahasia` berstatus hidden), `features.pptx` (slide tersembunyi).
- **Dampak:** risiko kebocoran data saat Markdown dikirim ke orang lain atau AI.
- **Saran:** lewati secara default, atau beri label "hidden" dan warning.

## Temuan P1: kualitas turun

| No | Temuan | Bukti | Saran |
|---|---|---|---|
| P1-1 | Teks vertikal di margin terbaca terbalik dan menjadi heading | `resnet-2col.pdf`: `# ceD`, `# ]VC.sc[`, `# 1v58330.2151:viXra` | Buang karakter non-tegak (`upright=False`) |
| P1-2 | Heading palsu di PDF | Nama penulis, `# 2026`, `#filters 64`, `{ 5102` | Syarat heading lebih ketat (huruf, bukan hanya ukuran) |
| P1-3 | Kata terpenggal tidak disambung | `adip-iscing`, `ex-tremely` | Hapus tanda hubung jika kedua sisi huruf kecil |
| P1-4 | Grafik dikira tabel | ResNet Gambar 1: sumbu grafik menjadi `<table>` berisi teks terbalik | Tolak tabel tanpa garis isi atau berisi teks tidak tegak |
| P1-5 | Nomor halaman footer masih lolos | `latex-4pages.pdf`: `1`, `2`, `3`, `4` | Batas footer berdasarkan posisi relatif yang lebih longgar |
| P1-6 | Formulir PDF berantakan | `irs-fw4-form.pdf`: urutan acak, kotak centang dan isian hilang, warning "341 token wrap" | Ekstrak field formulir (AcroForm); kurangi perbaikan otomatis pada formulir |
| P1-7 | Halaman web membawa semua menu | `md-test_wikipedia.html`, `md-test_blog.html` | Opsi "ambil konten utama" (`<main>` / `<article>`) |
| P1-8 | Format angka dan tanggal Excel hilang | `2026-11-29T00:00:00`, `0.25` (seharusnya `25%`), `Rp` hilang | Terapkan `number_format` dasar: tanggal, persen, mata uang |
| P1-9 | Satu sel jauh membuat tabel raksasa | Sel `Z2000` menghasilkan 2.000 baris kosong; hasil 160 KB | Potong ke area terisi |
| P1-10 | Header dan footer DOCX hilang tanpa warning | `features.docx`: `HEADER RAHASIA`, `FOOTER` tidak ada | Sertakan sebagai lampiran, atau beri warning |
| P1-11 | Garis bawah hilang; jangkar tautan internal mati | `[tautan internal](#bab)` tanpa tujuan | `<u>` dan jangkar untuk bookmark |

## Temuan P2: kenyamanan

| No | Temuan | Bukti |
|---|---|---|
| P2-1 | Pesan gagal terlalu umum ("check file integrity, encoding, and configured resource limits") untuk semua kasus | 8 file gagal |
| P2-2 | `.xls` lama gagal dengan pesan umum, bukan "format tidak didukung" | `md-test.xls` |
| P2-3 | File kosong dan JSON rusak lolos tanpa warning | `empty.txt`, `invalid.json` |
| P2-4 | CSV ditulis dua kali (tabel plus "Original CSV"), ukuran sekitar 2,5× | `big.csv`: 735 KB menjadi 1,8 MB |
| P2-5 | Karakter di tabel ditulis sebagai entitas HTML, kurang enak dibaca manusia dan LLM | `is&#95;independent`, `=B2&#42;2` |
| P2-6 | Isi `<details>` menempel | `RingkasIsi tersembunyi` |
| P2-7 | Gambar dari URL tetap menjadi tautan jarak jauh; membukanya akan mengakses internet | `kitchen.html` |
| P2-8 | Chart di XLSX tidak muncul dan tidak ada warning | `features.xlsx` |
| P2-9 | Warning teknis PDF muncul di hampir setiap file, sehingga warning penting tenggelam | 3–4 warning per PDF |

## Yang sudah bekerja baik

- File rusak, ekstensi palsu, dan ZIP salah ditolak tanpa crash.
- XML "billion laughs" tidak diekspansi; isinya disimpan sebagai teks.
- HTML: `<script>` dan `<style>` dibuang, tabel bertingkat dipertahankan.
- DOCX: perubahan terlacak diterapkan (sisipan masuk, hapusan dibuang), textbox, persamaan, sel gabung, dan alt dari caption.
- PPTX: catatan pembicara, teks dalam grup, tabel, dan data chart.
- PDF hasil scan: gambar tetap ada dan diberi warning "tidak ada lapisan teks".
- PDF dua kolom buatan Word dan sidebar terbaca dalam urutan benar.
- Unicode (Arab, Mandarin, Ibrani, emoji) utuh.

## Urutan perbaikan yang disarankan

1. P0-1 spasi PDF (satu parameter, dampak terbesar).
2. P0-4 encoding dan P0-5 isi tersembunyi.
3. P0-2 superscript, lalu P1-1, P1-2, P1-3 (kebersihan PDF ilmiah).
4. P1-8 dan P1-9 (Excel).
5. P0-3 tiga kolom dan rotasi, P1-6 formulir (lebih rumit).
6. P2: pesan error dan pengurangan warning.

Setiap perbaikan sebaiknya diuji ulang pada 44 file ini dan dibandingkan dengan hasil sebelumnya, supaya tidak ada yang memburuk.

## Batas pengujian

- Belum diuji: PDF terenkripsi asli, file lebih dari 100 MB, DOCX dengan komentar, PDF dengan tulisan kanan-ke-kiri, dan tampilan hasil di renderer Markdown.
- Nilai per jenis adalah penilaian saya dari membaca hasil, bukan metrik otomatis.
- File publik diambil dari arXiv, PDF.js, IRS, py-pdf/sample-files, microsoft/markitdown, python-docx, dan datasets/country-codes, disimpan di folder sementara, tidak masuk repo.
