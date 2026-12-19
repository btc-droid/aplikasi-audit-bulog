# Aplikasi Audit Bulog

Aplikasi web statis untuk audit penjualan dan pengadaan Bulog dari file ekspor Excel
(`PENJUALAN.xlsx` dan `PENGADAAN.xlsx`). Berjalan penuh di browser: tanpa server,
tanpa database, tanpa kunci API. Cocok dihosting di Vercel paket gratis.

## Privasi data

File Excel **tidak diunggah ke mana pun**. File dibaca di browser komputer pengguna,
diperiksa di sana, dan hasilnya disimpan di penyimpanan lokal browser itu (IndexedDB).
Server Vercel hanya mengirim file aplikasi (HTML, CSS, JavaScript) ke browser.
Data audit kantor tidak pernah meninggalkan komputer pengguna. Tombol **Hapus Data**
menghapus semua data lokal dari browser.

## Fitur

- Tab **Ringkasan**: jumlah baris, baris berpenanda, rincian penanda, penjualan per gudang,
  pengadaan per komoditi.
- Tab **Penjualan** dan **Pengadaan**: impor file ekspor Excel (jenis dikenali otomatis),
  saringan gudang/lokasi, jenis penjualan/komoditi, bulan, penanda, status review, dan pencarian.
  Tabel ditampilkan 50 baris per halaman supaya tetap ringan untuk belasan ribu baris.
- Penanda anomali otomatis: kuantum negatif/retur, harga menyimpang dari harga umum,
  tanggal kirim sebelum konfirmasi, penerimaan sebelum PO, stok tahun lama, dokumen ganda/kosong,
  total penerimaan per PO kurang dari kuantum PO, nominal tidak sama dengan kuantum × harga.
  Nomor jurnal yang belum terisi dihitung terpisah.
- Klik baris untuk rincian lengkap, isi status review (Sesuai / Perlu tindak lanjut) dan catatan auditor.
  Review tersimpan di browser dan tidak hilang saat file diimpor ulang.
- Tab **Kertas Kerja** manual seperti Excel: item/akun, kategori (Persediaan, Penyaluran,
  Pengadaan, Keuangan, Aset, Piutang), satuan, menurut catatan, hasil pemeriksaan,
  selisih otomatis, status, lokasi/gudang, nomor dokumen, catatan. Ada tombol contoh Bulog.
- Unduh kertas kerja temuan dan kertas kerja manual sebagai CSV (terbuka di Excel).

## Deploy ke Vercel

### Cara 1 — Seret folder (paling gampang)

1. Buka https://vercel.com dan masuk / daftar (bisa pakai akun GitHub atau Google).
2. Di dashboard, klik **Add New… → Project**.
3. Pilih opsi unggah folder / drag and drop bila tersedia, lalu seret folder
   `aplikasi-audit-bulog` ini (atau isi ZIP-nya yang sudah diekstrak).
4. Framework Preset: **Other**. Build Command: kosongkan. Output Directory: kosongkan (root).
5. Klik **Deploy**. Selesai, Vercel memberi alamat seperti
   `https://aplikasi-audit-bulog.vercel.app`.

### Cara 2 — Lewat GitHub

1. Buat repositori baru di GitHub, unggah isi folder ini (index.html, style.css, app.js,
   vercel.json, README.md).
2. Di Vercel: **Add New… → Project → Import** repositori tersebut.
3. Framework Preset: **Other**, tanpa build command, lalu **Deploy**.
4. Setiap perubahan yang di-push ke GitHub akan ter-deploy otomatis.

### Cara 3 — Vercel CLI

```bash
npm i -g vercel
cd aplikasi-audit-bulog
vercel --prod
```

Ikuti pertanyaan di terminal (login, nama proyek, folder root). Tidak perlu pengaturan lain.

## Jalan lokal di komputer sendiri

Tidak perlu instal apa pun. Buka `index.html` langsung di browser, atau jalankan server kecil:

```bash
cd aplikasi-audit-bulog
python -m http.server 8000
```

Lalu buka http://localhost:8000

## Cara pakai

1. Klik **Impor Excel**, pilih file ekspor `PENJUALAN.xlsx` dan/atau `PENGADAAN.xlsx`
   (boleh dua file sekaligus). Baris total dan keterangan filter di file otomatis dilewati.
2. Lihat tab **Ringkasan**, klik baris penanda untuk memeriksa baris datanya.
3. Di tab Penjualan/Pengadaan, saring menurut gudang, bulan, atau penanda, lalu klik baris
   untuk rincian dan mengisi status review beserta catatan.
4. Klik **Unduh Temuan CSV** untuk kertas kerja temuan yang bisa dibuka di Excel.
5. Tab **Kertas Kerja** untuk pemeriksaan manual di luar data ekspor.

Catatan: data tersimpan per browser dan per alamat situs. Kalau ganti komputer atau browser,
impor ulang file Excel-nya. Review dan kertas kerja tidak ikut berpindah.

## Isi proyek

- `index.html` — halaman aplikasi
- `style.css` — tampilan
- `app.js` — pembaca Excel, penanda anomali, saringan, review, kertas kerja, unduh CSV
- `vercel.json` — pengaturan hosting statis Vercel
- `README.md` — dokumen ini

Tidak ada `node_modules`, tidak ada data transaksi, dan tidak ada kunci atau rahasia apa pun
di dalam proyek ini.
