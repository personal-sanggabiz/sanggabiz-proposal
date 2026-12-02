# STANDAR VISUAL SALES KIT (acuan: Pak Dah)

Pegangan desain untuk Mbak DA dan siapa pun yang membuat sales kit. Semua angka diukur dari `sumber/halaman-1.png` sampai `halaman-4.png` (150 dpi). Cara mengukur dijelaskan di `01-ANALISIS-PER-HALAMAN.md`.

Sales kit memakai keluarga warna oranye. Ini berbeda dari compro Sanggabiz (navy dan kuning) dan format proposal (cyan dan biru). Jangan dicampur dalam satu dokumen.

## 1. Ukuran dan grid
| Hal | Nilai |
|---|---|
| Ukuran halaman | A4 tegak, 210 x 297 mm. Empat halaman. Cetak: A3 lipat dua (tafsiran) |
| Resolusi ekspor | 300 dpi untuk cetak. File asli hanya 150 dpi, jangan ditiru |
| Margin kiri | 15 sampai 17 mm |
| Margin kanan | 8 sampai 10 mm untuk unsur di tepi (logo, panel), 15 mm untuk teks |
| Margin atas | 11 sampai 20 mm |
| Margin bawah | 10 mm. Tombol daftar di halaman 4 berakhir 10 mm dari bawah |
| Kolom halaman 2 dan 3 | Dua kolom. Kiri x 15 sampai 105 mm, kanan x 112 sampai 202 mm. Jarak antarkolom sekitar 7 mm |
| Kolom halaman 4 | Bagian atas: mockup HP 55 mm di kiri, daftar fasilitas 126 mm di kanan. Bagian bawah: dua kolom kontak dan QR |

## 2. Palet warna
| Peran | Hex | Dipakai untuk |
|---|---|---|
| Oranye dasar | `#EA7226` | Warna latar utama di semua halaman |
| Oranye terang | `#EE8E1E` | Titik tengah gradien, cahaya sudut halaman 4 |
| Oranye kuning | `#F4A31D` | Ujung terang gradien (kanan bawah sampul, kanan halaman 3), isi panel modul |
| Hitam hangat | `#231F20` | Ujung gelap gradien halaman 2 |
| Kuning judul | `#FCBC00` | Judul pertanyaan di halaman 2 |
| Merah brand program | `#C41C24` | Nama program, teks di kotak nama program, tombol daftar |
| Merah bata | `#CF4126` | Pusat pita judul modul |
| Navy teks | `#2A284C` | Teks label pil dan kepala tabel |
| Navy tautan | `#232751` | Teks "link daftar" di tombol |
| Krem putih | `#FEFAF7` | Ujung atas gradien kotak dan label |
| Peach | `#FAD1B3` | Ujung bawah gradien kotak nama program |
| Krem kepala tabel | `#FDEEDF` | Latar baris kepala tabel |
| Krem balon | `#FCE1C6` | Balon kata maskot |
| Putih | `#FFFFFF` | Hampir semua teks, ikon garis, garis tabel, garis kotak |

Aturan pakai warna:
- Teks di atas oranye selalu putih. Kuning `#FCBC00` hanya di atas latar gelap (halaman 2 kiri).
- Navy hanya dipakai di atas krem atau putih.
- Merah `#C41C24` dipakai hemat: nama program dan tombol daftar. Merah adalah warna "aksi".
- Tidak ada biru, hijau, atau ungu di luar gambar (tangkapan layar dashboard dan ilustrasi).

## 3. Gradien
Empat gradien, satu per halaman. Semua berangkat dari oranye dasar `#EA7226`.

| Kode | Halaman | Arah dan titik warna | Cara membuat |
|---|---|---|---|
| A | 1, sampul | Linear miring ke kanan bawah. `#EA7226` rata sampai sekitar 35 persen, lalu `#EE8E1E`, sampai `#F4A31D` di sudut kanan bawah | Canva: gradien linear dua warna, sudut sekitar 150 derajat, geser titik oranye ke sepertiga atas |
| B | 2, masalah dan solusi | Lapisan linear mendatar `#231F20` di kiri ke `#EA7226` di kanan, di atas foto kegiatan. Lapisan pekat di atas dan makin tipis di bawah | Foto di lapisan paling bawah, lalu kotak gradien hitam ke oranye dengan transparansi bertingkat (atas sekitar 95 persen, bawah sekitar 60 persen) |
| C | 3, struktur program | Linear mendatar `#E97125` di kiri ke `#F39E1D` di kanan. Foto ruang rapat di bawahnya pada transparansi sekitar 10 persen | Canva: gradien linear 90 derajat, foto di bawah dengan transparansi 10 persen |
| D | 4, fasilitas | Oranye rata `#EA7226` dengan cahaya radial `#EE8E1E` dari sudut kiri atas, habis dalam sekitar sepertiga lebar | Canva: latar oranye rata, tambah lingkaran besar `#EE8E1E` dengan pudar tepi tinggi di sudut kiri atas |

Gradien kecil di dalam komponen:
| Komponen | Gradien |
|---|---|
| Kotak nama program (sampul) | Vertikal `#FEFAF7` di atas ke `#FAD1B3` di bawah |
| Label pil | Vertikal krem putih `#FCF0E8` di atas ke peach `#F9C59E` di tepi bawah, ditambah bayangan lembut cokelat di bawahnya |
| Pita judul modul | Mendatar: oranye di kiri, merah bata `#CF4126` di tengah, oranye kuning di kanan. Juga memudar ke bawah, sehingga terlihat seperti cahaya merah di belakang judul |
| Mockup HP halaman 4 | Layar memudar ke oranye di bagian bawah |
| Garis pemisah fasilitas | Putih di kiri, memudar habis di kanan |

Nilai siap tempel untuk HTML atau Figma:
```css
--sk-oranye: #EA7226;
--sk-oranye-terang: #EE8E1E;
--sk-oranye-kuning: #F4A31D;
--sk-hitam: #231F20;
--sk-kuning: #FCBC00;
--sk-merah: #C41C24;
--sk-merah-bata: #CF4126;
--sk-navy: #2A284C;
--sk-krem: #FEFAF7;
--sk-peach: #FAD1B3;

/* Gradien A, sampul */
background: linear-gradient(150deg, #EA7226 0%, #EA7226 35%, #EE8E1E 65%, #F4A31D 100%);
/* Gradien B, halaman 2 (di atas foto) */
background: linear-gradient(90deg, rgba(35,31,32,.95) 0%, rgba(234,114,38,.95) 100%), url(foto.jpg) bottom/cover;
/* Gradien C, halaman 3 */
background: linear-gradient(90deg, #E97125 0%, #F39E1D 100%);
/* Gradien D, halaman 4 */
background: radial-gradient(circle at 0 0, #EE8E1E 0%, #EA7226 35%);
/* Kotak nama program */
background: linear-gradient(180deg, #FEFAF7 0%, #FAD1B3 100%);
/* Label pil */
background: linear-gradient(180deg, #FCF0E8 0%, #F9C59E 100%); box-shadow: 0 2px 4px rgba(120,60,20,.35);
/* Pita judul modul */
background: radial-gradient(ellipse at 50% 0%, #CF4126 0%, rgba(207,65,38,0) 70%);
```

## 4. Huruf
PDF asli tidak menyimpan nama font. Dari bentuk hurufnya (huruf a dua tingkat, huruf bulat dan lebar), seluruh sales kit memakai satu keluarga sans geometris. Bentuknya sama dengan Mont yang dipakai compro Sanggabiz (tafsiran kami). Kalau Mont tidak tersedia, pakai Montserrat atau Plus Jakarta Sans. Jangan menambah keluarga huruf kedua.

| Peran | Ukuran (perkiraan) | Ketebalan | Warna | Perataan |
|---|---|---|---|---|
| Judul sampul | 53 pt, jarak baris 1,25 | Bold | Putih | Kiri |
| Nama program (logo teks) | 60 pt | Black atau Heavy, kapital, efek stiker | Merah, garis putih, garis luar merah muda | Kiri |
| Kepanjangan nama program | 18 pt | Medium | Merah `#C41C24` | Kiri |
| Judul pertanyaan halaman 2 | 26 pt, jarak baris 1,2 | Bold | Kuning `#FCBC00` | Kiri |
| Judul bagian tanpa pil | 14 sampai 16 pt | Bold | Putih | Kiri |
| Label pil | 13 pt | Bold | Navy `#2A284C` | Kiri, dalam pil |
| Pita judul modul | 14,5 pt | Bold | Putih | Tengah |
| Paragraf | 13,5 pt, jarak baris 1,25 | Regular | Putih | Kiri |
| Butir centang | 12 sampai 12,5 pt, jarak baris 1,25 | Regular | Putih | Kiri, baris kedua menjorok |
| Daftar sesi | 11 pt | "Sesi n:" Bold, isi Regular | Putih | Kiri |
| Isi tabel | 8 pt | Regular | Putih | Kiri atas |
| Kepala tabel | 11 pt | Bold | Navy | Tengah |
| Nama fasilitas | 11,5 pt | Bold | Putih | Kiri |
| Teks hasil (output) | 17 pt | Medium | Putih, istilah asing miring | Kiri |
| Kontak | 13 pt | Regular | Putih | Kiri |
| Tombol daftar | 16 pt | Bold | Putih di merah, navy di putih | Kiri |

Isi tabel 8 pt terlalu kecil untuk dibaca nyaman setelah dicetak. Di sales kit baru pakai minimal 9 pt.

## 5. Komponen
Setiap sales kit baru dibangun dari komponen ini. Potongan contohnya ada di `aset/detail/`.

| Kode | Komponen | Bentuk | Contoh |
|---|---|---|---|
| K1 | Label pil | Persegi panjang sudut bulat kecil (radius sekitar 1,5 mm), tinggi sekitar 7 mm, gradien krem ke peach, bayangan lembut di bawah. Teks navy tebal, jarak dalam kiri dan kanan sekitar 2,5 mm. Lebar mengikuti teks | `05-label-pil-dan-butir.png`, `07-label-komponen-inti.png` |
| K2 | Butir centang | Ikon kotak dengan centang, garis putih sekitar 0,5 pt, ukuran sekitar 3,5 mm, sejajar baris pertama. Teks mulai 5 mm dari ikon. Baris lanjutan menjorok sejajar teks | `05-label-pil-dan-butir.png` |
| K3 | Kotak nama program | Kotak sudut bulat 4 mm, gradien krem ke peach, dibagi garis tegak tipis. Kiri: kata ajakan dan nama program. Kanan: kepanjangan nama. Kepala maskot menyembul dari tepi kanan | `03-kotak-nama-program.png` |
| K4 | Kotak garis | Kotak sudut bulat 3,5 mm, hanya garis putih 1 pt, tanpa isi. Teks putih rata tengah | `04-kotak-manfaat-sampul.png` |
| K5 | Tabel garis putih | Garis putih sekitar 1,5 pt di semua sel. Baris kepala krem dengan teks navy tebal rata tengah. Isi tanpa latar, teks putih rata kiri atas. Jarak dalam sel sekitar 2,5 mm | `08-tabel-struktur-program.png` |
| K6 | Panel modul | Kotak sudut bulat 5 mm dengan garis tepi putih transparan (sekitar 30 persen) dan isi oranye kuning sedikit lebih terang dari latar. Di dalamnya pita judul bergradien merah dan daftar sesi | `09-panel-modul.png` |
| K7 | Balon kata | Kotak krem `#FCE1C6` sudut bulat sekitar 3 mm, ekor segitiga ke arah maskot, bayangan tipis. Teks hitam | `aset/gambar/maskot-badan-dan-balon.png` |
| K8 | Baris fasilitas | Ikon garis putih 10 mm di kiri, nama fasilitas tebal, keterangan reguler di bawahnya, garis pemisah putih tipis yang memudar ke kanan | `10-baris-fasilitas.png` |
| K9 | Blok kontak | Judul "Hubungi:" tebal, lalu tiga baris berikon garis putih (bola dunia, Instagram, WhatsApp). Dua lembaga berdampingan dengan bobot sama. QR di kanan dengan judul di atasnya | `12-kontak-dan-qr.png` |
| K10 | Tombol daftar | Satu bar sudut bulat setinggi sekitar 10 mm selebar halaman. Bagian kiri merah `#C41C24` dengan ajakan putih tebal, bagian kanan putih dengan teks navy tebal. Bagian merah menimpa sedikit bagian putih | `13-tombol-daftar.png` |
| K11 | Logo kolaborasi | Logo mitra dan logo Sanggabiz putih penuh, berjajar di kanan atas sampul, tinggi sekitar 7,5 mm. Urutan di Pak Dah: mitra dulu, lalu Sanggabiz | `01-logo-kolaborasi.png` |

## 6. Gambar
| Jenis | Ciri di Pak Dah | Aturan untuk sales kit baru |
|---|---|---|
| Maskot | Kartun laki-laki Jawa: blangkon cokelat, baju lurik garis cokelat hitam, mata terpejam, senyum lebar, pipi merah muda. Garis tepi tipis, warna datar dengan sedikit bayangan. Muncul dua kali: kepala di sampul, setengah badan dengan balon kata di halaman 3 | Satu maskot per program, dengan nama yang sama dengan nama program. Ciri lokal sesuai daerah sasaran. Muncul tepat dua kali di posisi yang sama |
| Mockup perangkat | Laptop perak dan HP hitam berisi tangkapan layar hasil nyata (dashboard Looker Studio dan sampul laporan Pemkot Yogyakarta) | Isi layar harus hasil kerja program yang sungguhan. Data pribadi atau rahasia klien disamarkan. Minta izin klien bila nama klien terlihat |
| Foto kegiatan | Talkshow panggung (halaman 2), ruang rapat (halaman 3). Dipakai sebagai latar di bawah lapisan gradien | Foto kegiatan Sanggabiz sendiri. Bukan foto stok. Selalu ditimpa gradien sehingga teks tetap terbaca |
| Ikon | Garis putih tanpa isi, ketebalan sama, sudut bulat. Fasilitas: dokumen tabel, jendela grafik, dokumen pensil, sertifikat, buku video. Kontak: bola dunia, Instagram, WhatsApp | Satu set ikon dengan gaya garis yang sama untuk seluruh sales kit |
| Ilustrasi | Ilustrasi datar berwarna untuk dua hasil di halaman 4: dokumen laporan (kuning dan merah muda) dan jendela dashboard (biru muda) | Hanya di bagian hasil. Pastikan lisensinya boleh dipakai komersial. `[ISI TIM: sumber dan lisensi ilustrasi di Pak Dah]` |
| QR | QR ke tautan pendaftaran atau brosur, di atas kotak putih | Uji pindai sebelum cetak |

## 7. Yang dijaga dan yang diperbaiki
Dijaga sama persis di sales kit baru:
1. Empat halaman dengan urutan sampul, masalah dan solusi, struktur program, fasilitas dan ajakan.
2. Latar oranye bergradien di semua halaman, satu gradien per halaman sesuai tabel bagian 3.
3. Label pil krem dengan teks navy untuk judul bagian di kolom isi.
4. Butir bertanda kotak centang garis putih.
5. Maskot dua kali, kotak nama program di sampul, tombol daftar merah di akhir.
6. Mockup hasil nyata di sampul.

Diperbaiki dari versi Pak Dah:
1. Ekspor 300 dpi dengan teks yang bisa dicari.
2. Isi tabel minimal 9 pt.
3. Judul bagian halaman 3 dan 4 diseragamkan. Di Pak Dah, "Struktur Program", "Fasilitas Bagi Peserta", dan "Output Pelatihan" tidak memakai label pil, padahal judul bagian lain memakainya. Usul kami: judul bagian di kolom isi pakai pil, judul blok besar di halaman 4 tetap teks putih tebal.
4. Salah ketik dan ejaan, lihat `03-POLA-COPYWRITING.md` bagian 5.
