# FortMess v3.0 — Sistem Manajemen Kas, Iuran & ROTG Piket Mes Putra Fortress

Aplikasi manajemen buku kas, status iuran penghuni (`Employee` vs `Magang`), dan rotasi piket mingguan (**ROTG & Jadwal Piket**) **100% gratis** menggunakan **Google Sheets** sebagai database, **Google Drive** sebagai penyimpanan foto nota, dan **Google Apps Script (GAS)** sebagai backend API.

---

## ✨ Fitur & Fungsi Utama (Updated v3.0)

### 1. 📒 Buku Kas & Transparansi Keuangan
* **4 Kartu Ringkasan Real-Time:**
  * **Uang Kas Tersedia (Saldo Saat Ini)** dengan indikator warna otomatis (`Kas Sehat`, `Saldo Menipis`, dan `Defisit (Minus)` berwarna merah).
  * **Estimasi Proyeksi Saldo** jika seluruh penghuni wajib iuran bulan berjalan melunasi tagihan.
  * **Total Uang Masuk** & **Total Uang Keluar**.
* **Catat Transaksi & Kompresi Foto Nota:**
  * Input Pemasukan/Pengeluaran lengkap dengan Tanggal, Qty (opsional), Kategori (bisa ditambah/diubah inline), Keterangan, Nominal, dan Foto Struk/Nota.
  * Kompresi foto otomatis di browser (`HTML5 <canvas>` dari 15MB ➔ ~150KB) dan tersimpan rapi di Google Drive (`FortMess_Bukti/YYYY/YYYY-MM/`).
* **Running Balance Kronologis & Export CSV:**
  * Kolom **Sisa Saldo** dihitung secara kronologis berdasarkan tanggal (otomatis merah jika minus) dan bisa diunduh ke Excel/CSV per bulan atau keseluruhan.

### 2. 👥 Cek Iuran & Status Employee vs Magang (1-Pintu Sinkron)
* **Sinkronisasi 1 Pintu (`Tandai Lunas` ⇄ `Buku Kas`):**
  * Klik **`Tandai Lunas`** otomatis mencatat lunas di `Matriks_Iuran` sekaligus menambah pemasukan di `Buku_Kas` (`IUR-Rxx-YYYY-MM`).
  * Klik **`Batal Lunas`** otomatis membatalkan dan menghapus transaksi terkait di kedua tab.
* **Status Employee vs Magang:**
  * Setiap penghuni bisa diatur statusnya: **`💼 Employee (Wajib Bayar)`**, **`🎓 Magang (Bebas Iuran)`**, atau **`🎓 Magang (Wajib Bayar)`**.
  * Penghuni `🎓 Magang (Bebas Iuran)` tidak ditagih kas Rp 80.000 dan tidak dihitung sebagai penunggak, namun tetap masuk ke dalam jadwal piket.
* **📲 Salin Pesan Tagihan WA:** 1-klik menyalin daftar penghuni wajib bayar yang belum lunas beserta nomor rekening Bendahara.

### 3. 🧹 ROTG & Jadwal Piket Mess Putra (Sesuai Poster Resmi)
* **Layout 2 Kolom Persis Poster:**
  * **Kiri:** 7 Aturan Piket resmi Mess Putra Fortress.
  * **Kanan:** Daftar kartu **`WEEK 1` s/d `WEEK N`** (2 orang per tim; jika jumlah penghuni ganjil, otomatis 1 tim berisi 3 orang).
* **Full CRUD & Kustomisasi Tim Piket (Mode Bendahara):**
  * **`+ Tambah Week`:** Menambah kartu `WEEK` baru.
  * **`✎ Edit Tim`:** Mengganti, menambah, atau mengurangi nama anggota di `WEEK` mana pun.
  * **`× Hapus Week`:** Menghapus `WEEK` dan merapikan urutan `WEEK 1..N`.
  * **`📋 Set Sesuai Poster (Week 1–6)`:** Mengatur 6 tim sesuai poster fisik (*Azzam & Topan*, *Toriq & Firmansah*, *Achdi & Rafli*, *Falih & Dimas*, *Diki & Farros*, *Noviar & Anton*).
  * **`🎲 Bagi Otomatis dari Penghuni Aktif`:** Mengacak adil dari daftar penghuni aktif.
  * **`📅 Hari` & `🔄 Tukar`:** Mengubah hari kesepakatan tim atau menukar anggota antar-Week disertai **Auto-Copy Pengumuman Grup WA** (Aturan #5).
  * **`📲 Salin Jadwal Piket WA`:** Menyalin seluruh jadwal `WEEK 1..N` ke WhatsApp.

---

## 🚀 Cara Setup / Update di Google Apps Script (5 Menit)
1. Buka **Google Spreadsheet** `Database Kas FortMess` di Google Drive.
2. Buka menu **Extensions > Apps Script**.
3. Copy-paste isi file [`Code.gs`](./Code.gs) ke editor `Code.gs` di Apps Script.
4. Copy-paste isi file [`index.html`](./index.html) ke file `index.html` di Apps Script.
5. Jalankan fungsi **`setupDatabase()`** sekali untuk memastikan 5 tab (`Master_Penghuni`, `Matriks_Iuran`, `Buku_Kas`, `Jadwal_Piket`, `Log_Audit`) siap.
6. Untuk mengatur PIN Bendahara dari editor, jalankan **`setAdminPin('300MCapai')`** (atau ubah langsung dari menu **Pengaturan** di dalam web app).
7. Klik **Deploy > Manage deployments > Edit (ikon pensil) > Version: New version > Deploy**:
   * **Execute as:** `Me` (akun pemilik/Bendahara)
   * **Who has access:** `Anyone` (agar penghuni bisa melihat dashboard secara *read-only* tanpa kendala multi-akun Google).
