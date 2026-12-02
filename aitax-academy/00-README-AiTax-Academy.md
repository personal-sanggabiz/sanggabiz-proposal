# SALES KIT: AiTax Academy

> Aturan: `../ATURAN-PENULISAN.md` (cara menulis). Bentuk mengikuti standar sales kit di `../sales-kit-pak-dah/` (lihat `02-STANDAR-VISUAL.md` dan `03-POLA-COPYWRITING.md`). Cek dengan `python3 ../tools/cek-gaya.py aitax-academy`.
>
> Proyek terpisah dari folder lain. Jangan mencampur aset atau klaim.

Dibuat: 2 Desember 2026. Status: **v2 selesai, 5 halaman A4. Revisi 2 Desember 2026 pukul 18.12: semua sebutan studi kasus Yogyakarta, Sleman, dan pemda pilot dihapus, data tetap dummy.**

## Permintaan
Dari chat 2 Desember 2026 (disalin apa adanya di `sumber/chat-arahan-2-des-2026.md`): sales kit dibuat persis seperti sales kit Pak Dah, isi di luar itu tidak perlu, pelaksanaan cukup ditulis "4 hari 3 malam" seperti di sales kit, jadi malam ini. Arahan tambahan di sesi kerja: jumlah halaman boleh lebih dari 4 asal tidak banyak, warna diganti warna AiTax, ikon diganti, gaya tulisan sama dengan Pak Dah.

## Isi folder
| File | Fungsi |
|---|---|
| `v2 Sales Kit AiTax Academy.pdf` | **Hasil akhir terbaru.** 5 halaman A4, tanpa studi kasus |
| `v1 Sales Kit AiTax Academy.pdf` | Arsip versi pertama, masih memuat studi kasus Yogyakarta dan Sleman |
| `01-CATATAN-TIM.md` | Sumber setiap angka, klaim yang perlu dicek, dan isian tim |
| `_build/sales-kit-aitax.html` | Sumber desain v2. Ubah teks di sini lalu buat ulang PDF |
| `_build/sales-kit-aitax_v1.html` | Sumber desain v1, disimpan supaya v1 bisa dibuat ulang |
| `_build/build.sh` | Membuat PDF dari HTML dengan Chrome: `sh aitax-academy/_build/build.sh` |
| `_build/assets/` | Maskot (latar sudah dihapus), logo, tangkapan layar, foto kegiatan |
| `sumber/AiTax_Academy_Kurikulum_...pdf` | Deck kurikulum asli, sumber modul, JPL, dan pelaksanaan 4 hari 3 malam |
| `sumber/chat-revisi-2-des-2026.md` | Arahan revisi v2 dari Mbak DA |
| `sumber/screenshot-aitax/` | Tangkapan layar asli dari aitax.sanggabiz.com (desktop dan HP) |
| `sumber/maskot-asli.jpg` | Gambar maskot asli dengan latar batik |

## Susunan halaman
| Halaman | Isi | Padanan di Pak Dah |
|---|---|---|
| 1. Sampul | "Bingung Soal Target PAD?", kotak nama program dengan stiker AiTax, kepala maskot, mockup laptop (Jalur A) dan HP (Jalur B), kalimat manfaat | Halaman 1 |
| 2. Masalah dan solusi | Pertanyaan keluhan, "Kami bantu kamu dari nol", Solusi, Fitur Utama, Keunggulan, Produk Pelatihan | Halaman 2 |
| 3. Produk AiTax | Dua jalur AiTax dengan tangkapan layar peragaan, langkah, angka, dan data yang perlu dibawa peserta | Halaman baru. Pengganti mockup bukti yang di Pak Dah hanya ada di sampul |
| 4. Struktur program | Komponen inti (Find, Forecast, Focus, Follow Up), tabel pelaksanaan 4 hari 3 malam, tagline, maskot dengan balon kata, panel 10 modul dan komposisi belajar | Halaman 3 |
| 5. Fasilitas dan ajakan | 6 fasilitas, 2 output, kolaborasi, kontak, QR ke aitax.sanggabiz.com, tombol daftar | Halaman 4 |

## Pemetaan warna dari Pak Dah ke AiTax
Warna AiTax diambil dari CSS situs aitax.sanggabiz.com. Font Plus Jakarta Sans, sama dengan situs AiTax.

| Peran di standar Pak Dah | Pak Dah | AiTax |
|---|---|---|
| Warna dasar latar | `#EA7226` oranye | `#1D4ED8` biru |
| Titik tengah gradien | `#EE8E1E` | `#2F6DF0` |
| Ujung terang gradien | `#F4A31D` | `#0891B2` teal |
| Ujung gelap halaman 2 | `#231F20` | `#0B1728` |
| Judul pertanyaan | `#FCBC00` kuning | `#FBBF24` amber |
| Warna aksi (tombol daftar) | `#C41C24` merah | `#F59E0B` amber, teks navy |
| Teks label dan kepala tabel | `#2A284C` | `#0A1F56` navy |
| Gradien kotak dan label | krem ke peach | putih ke biru muda `#DCEAFE` |

## Mengubah isi
1. Ubah teks di `_build/sales-kit-aitax.html`.
2. Jalankan `sh aitax-academy/_build/build.sh` dari akar repo. PDF baru menimpa `v2 Sales Kit AiTax Academy.pdf`. Untuk versi berikutnya, ganti nama keluaran di `build.sh` dan simpan salinan HTML lama (`ATURAN-PROPOSAL.md` bagian 8).
3. Butuh koneksi internet saat membuat PDF, karena font dan pembuat QR dimuat dari CDN.
