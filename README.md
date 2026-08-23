# Rekap Absensi

Mengubah rekap absensi yang tadinya dikerjakan satu per satu jadi sekali jalan:
membaca berkas absensi mentah dari mesin absensi, menghitung rekapnya, lalu
menghasilkan laporan Excel yang siap dipakai.

Dibuat atas inisiatif sendiri untuk memangkas pekerjaan harian saya sendiri,
dan dipakai setiap hari sejak itu.

## Masalah yang dipecahkan

Rekap absensi dikerjakan satu per satu dari berkas mentah, setiap hari. Selain
makan waktu, makin banyak barisnya makin besar peluang salah hitung — dan
kesalahan hitung absensi berujung ke kesalahan gaji.

Yang bikin rumit bukan penjumlahannya, melainkan aturan-aturan kecil yang
harus diingat manusia:

- Tiap lokasi punya pembagian shift sendiri — ada yang tiga shift, ada yang
  dua, ada yang jam kantor biasa
- Satu orang bisa punya dua nomor induk kalau pernah pindah lokasi, dan
  keduanya harus dihitung sebagai satu orang
- Anggota yang sudah keluar atau nonaktif harus dibuang dari rekap
- Hanya jabatan tertentu yang masuk hitungan

Aturan seperti itu gampang terlewat kalau dikerjakan dengan mata. Kode tidak
pernah lupa.

## Cara kerjanya

1. Berkas absensi mentah ditaruh di `input/harian/YYYY-MM-DD/`
2. Berkas induk daftar anggota ditaruh di `input/master/` — sekali saja
3. Buka halamannya di peramban, pilih tanggal, tekan proses
4. Hasilnya keluar sebagai Excel di `output/`

Halamannya berjalan lokal di komputer sendiri; tidak ada data yang dikirim ke
mana pun.

## Menjalankan

Butuh Python 3.10 atau lebih baru.

```
pip install -r requirements.txt
python app.py
```

Lalu buka `http://localhost:5000`.

Di Windows, `INSTALL.bat` dan `JALANKAN.bat` melakukan dua hal itu dengan klik
dua kali — dibuat begitu supaya bisa dipakai orang yang tidak biasa dengan
baris perintah.

## Pengujian

```
python -m pytest
```

21 pengujian, semuanya berjalan tanpa berkas absensi sungguhan. Yang diuji
bukan yang gampang, melainkan yang pernah salah: pemetaan nomor induk ganda,
pembuangan anggota nonaktif, dan pembagian shift tiap lokasi.

## Soal data di dalam repo ini

Repo ini **tidak memuat data absensi apa pun**. Folder `input/`, `output/`,
`backup/`, dan `logs/` diabaikan git — di situlah data pribadi karyawan
tinggal, dan tempatnya memang bukan di sini.

Daftar lokasi di `app.py` juga **nama contoh**, bukan lokasi sesungguhnya.
Nama lokasi dan pola nomor induk adalah informasi milik pemberi kerja, bukan
milik aplikasinya. Bentuk datanya dibiarkan persis sama, jadi cara kerja
aplikasinya tetap bisa dibaca utuh — ganti isi `LOKASI_CONFIG` dengan lokasi
sendiri untuk memakainya.

## Dua endpoint yang dikunci

`/api/upload_file` dan `/api/trigger_harian` dipakai untuk otomatisasi, dan
keduanya dikunci token yang dibaca dari variabel lingkungan `API_TOKEN`.

Kalau `API_TOKEN` tidak diatur, kedua endpoint itu **mati** dan menolak semua
permintaan — bukan terbuka tanpa kunci. Pemakaian lokal lewat peramban tidak
menyentuh endpoint tersebut, jadi tidak terpengaruh.

Tokennya tidak pernah ditulis di dalam kode.

## Dibangun dengan

Python · pandas · openpyxl · Flask
