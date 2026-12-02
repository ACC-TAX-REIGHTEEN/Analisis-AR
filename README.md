# 📊 Automated AR (Accounts Receivable) Analytics System

![Python](https://img.shields.io/badge/Python-3.8%2B-3776AB?style=for-the-badge&logo=python&logoColor=white)
![Pandas](https://img.shields.io/badge/Pandas-Data_Pipeline-150458?style=for-the-badge&logo=pandas&logoColor=white)
![Calamine](https://img.shields.io/badge/Calamine-Fast_Excel_Reader-E65100?style=for-the-badge)
![XlsxWriter](https://img.shields.io/badge/XlsxWriter-Excel_Reporting-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)
![Status](https://img.shields.io/badge/Status-Production_Ready-success?style=for-the-badge)

Sistem otomatisasi *pipeline* ETL (*Extract, Transform, Load*) dan pelaporan analitik piutang pelanggan (*Aging Schedule*) berbasis Python. Dirancang khusus untuk mengolah ekspor data piutang mentah dari sistem akuntansi/ERP (seperti Accurate), menstandardisasi format data secara cerdas, memisahkan data per depo/area operasional menggunakan konfigurasi eksternal (`.conf`), serta menghasilkan laporan eksekutif Excel (`.xlsx`) lengkap dengan **Dashboard Eksekutif & Proyeksi Arus Kas**, *Pivot Summary*, peringkat piutang macet, grafik visual, dan rincian transaksi per wiraniaga (*salesman*).

---

## 📑 Daftar Isi

- [Fitur Utama](#-fitur-utama)
- [Arsitektur & Alur Kerja](#-arsitektur--alur-kerja)
- [Teknologi yang Digunakan](#-teknologi-yang-digunakan)
- [Struktur Direktori](#-struktur-direktori)
- [Prasyarat Sistem](#-prasyarat-sistem)
- [Panduan Instalasi & Konfigurasi](#-panduan-instalasi--konfigurasi)
- [Cara Penggunaan](#-cara-penggunaan)
- [Panduan Lengkap & Referensi Konfigurasi (`.conf`)](#-panduan-lengkap--referensi-konfigurasi-conf)
- [Kamus & Penjelasan Istilah Dashboard](#-kamus--penjelasan-istilah-dashboard)
- [Penanganan Masalah Umum (Troubleshooting)](#-penanganan-masalah-umum-troubleshooting)
- [Kontribusi & Lisensi](#-kontribusi--lisensi)

---

## 🛠️ Fitur Utama

### 1. Orkestrator Pipeline Satu Pintu (`Analisis_AR.py`)
* **Validasi Pra-Eksekusi Ketat**: Memeriksa keberadaan berkas sumber `Piutang.xls`, direktori pemrosesan `dapur/`, serta kelengkapan 4 skrip inti (`1_CleanerAcc.py` hingga `4_Dashboard.py`) dan 5 berkas konfigurasi sebelum menjalankan proses.
* **Manajemen Siklus Hidup Berkas Temporer**: Membersihkan sisa berkas sementara (`*temp.xlsx` dan salinan `Piutang.xls`) sebelum dan sesudah eksekusi di dalam blok `finally` sehingga ruang kerja selalu bersih meskipun terjadi interupsi.
* **Menu CLI Interaktif**: Menyediakan antarmuka pemilihan 5 profil area operasional (**Selatan**, **Utara**, **Sulawesi**, **IRC ZN**, dan **Customized**) dan menamai laporan keluaran secara otomatis sesuai area yang dipilih.

### 2. Pembersihan Data, Engine Adaptif & Deteksi Heuristik (`1_CleanerAcc.py`)
* **Pembacaan Multi-Format & *Engine* Adaptif**: Membaca berkas `Piutang.xls` dimulai dari baris *header* ke-4 (`header=3`) dengan urutan prioritas `pd.read_csv()` → `calamine` (cepat & kompatibel migrasi Pandas terbaru) → *fallback* otomatis ke `openpyxl` → `xlrd` (dengan peredaman peringatan untuk kompatibilitas PC lama).
* **Deteksi Kolom `Kode Pelanggan` Dinamis**: Jika kolom `Kode Pelanggan` tidak bernama eksplisit akibat pergeseran kolom ekspor ERP, sistem menelusuri kolom secara mundur dari posisi `No. Faktur` dan melewati kolom mata uang (`IDR`) secara otomatis.
* **Normalisasi Hierarki & Nilai Numerik**: Melakukan *forward-fill* (`ffill`) pada `Kode Pelanggan` untuk mengisi baris grup pelanggan, membuang baris sub-total/kosong tanpa `No. Faktur`, serta membersihkan akhiran desimal (`.0`, `,00`, `.00`).
* **Deteksi Otomatis Dua Mode `Umur JT`**:
  * **Mode Baru**: Mengenali data umur jatuh tempo yang mengandung teks `"hari"` (contoh: `"15 hari"`), yang merepresentasikan selisih hari dari tanggal jatuh tempo (*DPD*).
  * **Mode Lama**: Mengenali format angka desimal mentah (umur faktur sejak tanggal terbit), membersihkan pemisah ribuan/desimal, dan mengonversinya menjadi bilangan bulat.

### 3. Pemisahan Depo & Penyaringan Produk Dinamis (`2_Split.py`)
* **Pemetaan *Prefix* Multi-Sheet**: Memisahkan baris transaksi ke masing-masing lembar kerja (*worksheet*) Excel berdasarkan kecocokan awalan (*prefix*) pada kolom `Nama Penjual` menggunakan aturan `[PREFIX_TO_SHEET]` atau `[FILTER_PREFIX]`.
* **Penyaringan Kata Kunci Berbasis *Regex* (`[PRODUCT_FILTERS]`)**: Memfilter baris data berdasarkan satu atau beberapa kata kunci pada kolom target tertentu (misalnya menyaring kata `CASH` pada `Nama Pelanggan` atau `IRC, ZN` pada `Nama Kontak`).

### 4. Analitik *Aging Schedule*, Filter Fraud & Visualisasi Excel (`3_Analytics.py`)
* **Integrasi Otomatis ke Modul Dashboard**: Secara dinamis memuat `4_Dashboard.py` dan merender lembar **`Dashboard`** sebagai tab paling kiri (aktif pertama kali dibuka) sebelum menyusun lembar kerja per cabang.
* **Penyaringan Pengecualian Fraud/Kasus (`gen_fraud`)**: Mengecualikan transaksi dengan pola nama penjual tertentu (misalnya `FRAUD` atau `FRAUD|CASE`) menggunakan pencocokan ekspresi reguler (*regex* *case-insensitive*).
* **Normalisasi Tanggal Bahasa Indonesia**: Menerjemahkan singkatan bulan bahasa Indonesia (`Mei`, `Agu`/`Ags`, `Okt`, `Nop`, `Des`) dan mengenali berbagai format tanggal (`dd/mm/yyyy`, `dd MMM yyyy`, `yyyy-mm-dd HH:MM:SS`, `dd-mm-yyyy`) agar pengurutan kronologis faktur akurat.
* **Lembar Analisis Jatuh Tempo Opsional (`<Sheet> JT`)**: Jika parameter `Aktif = YES` pada seksi `[JT]`, sistem otomatis menduplikasi analisis khusus untuk faktur yang sudah jatuh tempo (`Umur_Int >= 0`) ke lembar kerja terpisah.
* **Laporan Eksekutif Terpadu di Setiap Lembar Kerja Cabang**:
  * **Ringkasan Performa Sales**: Tabel *pivot* sisa piutang per penjual yang terbagi dalam 4 keranjang umur piutang (`-30 - 0 Hari`, `1-31 Hari`, `32-60 Hari`, `> 60 Hari`) beserta kolom `Grand Total` berpenanda kuning (`#FFFF00`).
  * **Top 10 Outlet Macet (`> 60 Hari`)**: Peringkat 10 toko/pelanggan dengan akumulasi sisa piutang lewat jatuh tempo di atas 60 hari tertinggi.
  * **Grafik Lingkaran (*Pie Chart*)**: Visualisasi porsi piutang per penjual berukuran `550x400 px` lengkap dengan label nilai dan persentase.
  * **Rincian Detil Transaksi Terkelompok**: Daftar faktur yang dikelompokkan per penjual, diurutkan berdasarkan tanggal faktur terlama, dilengkapi sub-header total piutang per penjual serta penanda warna merah muda (`#FFC7CE`) untuk faktur dalam kategori `> 60 Hari`.

### 5. Dashboard Eksekutif, Proyeksi Arus Kas & *Data Mining* (`4_Dashboard.py`)
* **Tab Pembuka Khusus Non-JT**: Menganalisis seluruh lembar cabang utama (otomatis melewati lembar berakhiran ` JT`) agar tidak terjadi penghitungan ganda, serta menyediakan *hyperlink* navigasi langsung ke masing-masing lembar cabang.
* **Normalisasi Lintas Mode ke `DPD Riil`**: Menyelaraskan perhitungan antara **Mode Baru** (`Umur JT` = DPD langsung) dan **Mode Lama** (`Umur JT` = umur faktur sejak terbit, dikonversi menjadi `DPD Riil = Umur Faktur - TOP Riil`) sekaligus mendeteksi tanggal *Cut-Off* posisi data secara otomatis.
* **6 Kartu KPI Eksekutif**: Menampilkan ringkasan instan *Total Piutang Gross*, *Piutang Aktif (Netto)*, *Estimasi Tertagih (Weighted)*, *Radar Uang Segar (H-7 s.d. +30 Hr)*, *Rawan & Sulit*, serta *Macet / Zonk* (lengkap dengan Rasio NPL dan nilai *Dead Weight*).
* **Klasifikasi 5 Tingkat Kolektibilitas & Sub-Breakdown Macet**: Memetakan piutang ke 5 kelas bobot tertimbang yang dapat dikustomisasi lewat `[DASHBOARD]` pada `.conf`, memisahkan sub-kategori macet hingga *Dead Weight* (`> 1000 hari`), serta mendukung *override* otomatis akun legal/somasi.
* **Visualisasi & Perbandingan Antar Cabang**: Dilengkapi grafik batang *Total Piutang vs Estimasi Tertagih* dan grafik batang bertumpuk (*Stacked Column Chart*) struktur kolektibilitas per cabang dengan penanda merah otomatis jika Rasio NPL cabang `>= 25%`.
* ***Deep-Dive Data Mining* per Cabang**: Untuk setiap cabang, Dashboard menampilkan:
  * **A.** Klasifikasi Kolektibilitas, Estimasi Tertagih & Sub-Breakdown Macet.
  * **B.** Radar Uang Segar (Jendela Jatuh Tempo & *Hot/Active Collection*).
  * **C.** Profil Kesehatan Outlet (Sehat, Campuran/*Leverage* Tinggi, Menunggak, Dormant) & Sinyal Pembayaran Parsial vs Utuh.
  * **D.** Top 10 *Quick-Win* Target Uang Segar (`DPD -7 s.d. +30 Hari`, non-legal).
  * **E.** Deteksi Eksposur Ganda (1 Outlet di `> 1` Sales).
  * **F.** Deteksi *Sales Zonk* / *Ex-Sales* (100% saldo macet) & Akun Legal.
* **Mendukung Eksekusi *Standalone***: Dapat dijalankan terpisah dari `3_Analytics.py` untuk pratinjau cepat (`Dashboard_Preview.xlsx`).

---

## 🔄 Arsitektur & Alur Kerja

```text
+-------------------------------------------------------------------------+
|                        INPUT: Piutang.xls (Root)                        |
|        (Ekspor Data Piutang Mentah ERP / Accurate - Header Baris 4)     |
+------------------------------------+------------------------------------+
                                     |
                                     v
+-------------------------------------------------------------------------+
|                    ORKESTRATOR: Analisis_AR.py                          |
|  1. Validasi keberadaan Piutang.xls & 9 berkas wajib di folder dapur/   |
|  2. Bersihkan berkas *temp.xlsx lama & salin Piutang.xls ke dapur/      |
|  3. Tampilkan Menu CLI:                                                 |
|     (1: Selatan, 2: Utara, 3: Sulawesi, 4: IRC ZN, 5: Customized)       |
+------------------------------------+------------------------------------+
                                     |
                                     v
+-------------------------------------------------------------------------+
|               TAHAP 1: dapur/1_CleanerAcc.py                            |
|  - Baca adaptif (CSV -> calamine -> openpyxl -> xlrd, header=3)         |
|  - Validasi 9 kolom wajib & deteksi heuristik 'Kode Pelanggan'          |
|  - Forward-fill (ffill) Kode Pelanggan & hapus baris tanpa No. Faktur   |
|  - Deteksi Mode Umur JT (MODE BARU berteks 'hari' vs MODE LAMA angka)   |
|  - Output sementara: dapur/Piutang_cleantemp.xlsx                       |
+------------------------------------+------------------------------------+
                                     |
                                     v
+-------------------------------------------------------------------------+
|               TAHAP 2: dapur/2_Split.py <file.conf>                     |
|  - Muat aturan [PREFIX_TO_SHEET] / [FILTER_PREFIX] & [PRODUCT_FILTERS]  |
|  - Saring baris berdasarkan regex kata kunci pada kolom target (opsional)|
|  - Pisahkan data ke multi-sheet berdasarkan prefix 'Nama Penjual'       |
|  - Output sementara: dapur/cleandepotemp.xlsx                           |
+------------------------------------+------------------------------------+
                                     |
                                     v
+-------------------------------------------------------------------------+
|        TAHAP 3 & 4: dapur/3_Analytics.py <file.conf>                    |
|                     + integrasi otomatis dapur/4_Dashboard.py           |
|  - [4_Dashboard.py] Bangun sheet pembuka 'Dashboard' (hanya sheet Non-JT)|
|    menggunakan parameter [DASHBOARD] & [GENERAL] pada file .conf:       |
|    KPI Cards, 5-Tier Kolektibilitas, Matriks Cabang, Radar Uang Segar,  |
|    Profil Outlet, Top 10 Quick-Win, Multi-Sales & Sales Zonk            |
|  - [3_Analytics.py] Saring pengecualian pola 'Nama Penjual' (gen_fraud) |
|  - Buat sheet tambahan '<NamaSheet> JT' (Umur >= 0) bila [JT] Aktif=YES |
|  - Konversi tanggal Indonesia, nominal Rupiah, & 4 kategori Aging       |
|  - Susun Pivot Sales, Top 10 Outlet (>60 Hari), Pie Chart, & Rincian    |
|  - Output sementara: dapur/Laporan_Analisis_Piutang.xlsx                |
+------------------------------------+------------------------------------+
                                     |
                                     v
+-------------------------------------------------------------------------+
|                  FINALISASI & PEMBERSIHAN OTOMATIS                      |
|  - Salin ke root: Laporan_Analisis_Piutang_<Area>.xlsx                  |
|  - Hapus seluruh file temporer di dalam folder dapur/                   |
+-------------------------------------------------------------------------+
```

---

## 💻 Teknologi yang Digunakan

| Komponen / Pustaka | Peran dalam Sistem |
| :--- | :--- |
| **Python 3.x** | Bahasa pemrograman utama untuk orkestrasi proses, pemuatan modul dinamis (`importlib.util`), dan manipulasi data. |
| **`pandas`** | Mesin pemrosesan tabel data (*DataFrame*), pembacaan CSV/Excel, *forward-fill*, *filtering regex*, agregasi *data mining*, dan pembuatan *pivot table*. |
| **`numpy`** | Operasi numerik dasar dan penanganan tipe data *floating-point* / *NaN*. |
| **`python-calamine`** | *Engine* pembaca berkas Excel (`.xlsx` / `.xls`) prioritas utama berbasis Rust untuk performa tinggi dan kompatibilitas migrasi Pandas terbaru. |
| **`openpyxl` / `xlrd`** | *Engine* pembaca cadangan (*fallback*) otomatis apabila `python-calamine` belum terpasang pada komputer lama. |
| **`xlsxwriter`** | Mesin pembuat laporan Excel tingkat lanjut untuk *Dashboard* bergaya eksekutif, formula dinamis, *hyperlink* antar-sheet, format mata uang Rupiah, penanda warna bersyarat, dan penyematan grafik (*Pie*, *Column*, dan *Stacked Column Chart*). |
| **`configparser`** | Modul standar Python untuk mengurai seluruh parameter konfigurasi operasional berbasis berkas `.conf` (format INI). |
| **`subprocess` & `shutil`** | Eksekusi berantai antar-skrip secara terisolasi dan manajemen penyalinan/penghapusan berkas lintas direktori. |

---

## 📁 Struktur Direktori

Pastikan susunan berkas di dalam repositori mengikuti struktur berikut agar validasi `Analisis_AR.py` berjalan lancar:

```text
📂 project-root/
│
├── 📄 Analisis_AR.py                   # Orkestrator CLI utama (Entry Point)
├── 🖼️ Ekspor Data.png                  # Panduan visual ekspor data dari sistem akuntansi/ERP
├── 📄 Piutang.xls                      # Berkas input data piutang mentah (diletakkan oleh pengguna)
├── 📄 README.md                        # Dokumentasi repositori
│
├── 📊 Laporan_Analisis_Piutang_*.xlsx  # Berkas hasil analisis akhir (dihasilkan otomatis)
│
└── 📂 Dapur/                           # Direktori internal pemrosesan pipeline & konfigurasi
    ├── 📄 __init__.py                  # Penanda paket & metadata maintainer (me@ihfandica.com)
    ├── 📄 1_CleanerAcc.py              # Modul Tahap 1: Pembersihan data & deteksi kolom/umur JT
    ├── 📄 2_Split.py                   # Modul Tahap 2: Pemisahan sheet depo & filter produk
    ├── 📄 3_Analytics.py               # Modul Tahap 3: Kalkulasi aging, filter fraud & laporan per cabang
    ├── 📄 4_Dashboard.py               # Modul Tahap 4: Pembuat sheet 'Dashboard' eksekutif & data mining
    ├── ⚙️ selatan.conf                 # Konfigurasi Area Selatan
    ├── ⚙️ utara.conf                   # Konfigurasi Area Utara
    ├── ⚙️ sulawesi.conf                # Konfigurasi Area Sulawesi
    ├── ⚙️ irczn.conf                   # Konfigurasi khusus tim sales SR-* & produk IRC/ZN
    └── ⚙️ customized.conf              # Konfigurasi kustom untuk penyaringan transaksi/area spesifik
```

> **Catatan Sistem Operasi**: Pada Windows, nama folder `Dapur/` dan `dapur/` dianggap sama (*case-insensitive*). Jika dijalankan di Linux/macOS (*case-sensitive*), pastikan nama folder menggunakan huruf kecil `dapur/` sesuai yang dicari oleh `Analisis_AR.py`.

---

## 📋 Prasyarat Sistem

1. **Lingkungan Runtime**:
   * **Python**: Versi `3.8` atau lebih baru.
   * **Sistem Operasi**: Windows (direkomendasikan), macOS, atau Linux.
2. **Spesifikasi Berkas Input (`Piutang.xls`)**:
   * Berkas harus diberi nama persis **`Piutang.xls`** dan diletakkan di direktori akar (*root directory*) sejajar dengan `Analisis_AR.py`. (Lihat referensi tampilan ekspor pada berkas `Ekspor Data.png`).
   * Nama kolom tabel harus berada pada **baris ke-4** (`header=3`, indeks berbasis 0).
   * Wajib memiliki **9 kolom bernama** berikut (nama peka huruf besar/kecil sesudah pemangkasan spasi):
     * `No. Faktur`
     * `Tgl Faktur`
     * `Jatuh Tempo`
     * `Nilai Faktur`
     * `Sisa Piutang`
     * `Umur JT`
     * `Nama Pelanggan`
     * `Nama Penjual`
     * `Nama Kontak`
   * Memiliki kolom **`Kode Pelanggan`** (baik bernama eksplisit `"Kode Pelanggan"` maupun kolom tanpa nama di sebelah kiri kolom `"No. Faktur"`).

---

## ⚙️ Panduan Instalasi & Konfigurasi

1. **Kloning Repositori**
   ```bash
   git clone <url-repositori-anda>
   cd <nama-folder-repositori>
   ```

2. **Buat dan Aktifkan *Virtual Environment* (Disarankan)**
   ```bash
   # Windows
   python -m venv venv
   venv\Scripts\activate

   # macOS / Linux
   python3 -m venv venv
   source venv/bin/activate
   ```

3. **Instal Pustaka Dependensi**
   ```bash
   pip install pandas numpy xlsxwriter python-calamine openpyxl xlrd
   ```
   > **Catatan Kompatibilitas**:
   > * `python-calamine` direkomendasikan sebagai *engine* utama agar pembacaan `.xls`/`.xlsx` jauh lebih cepat dan bebas peringatan deprecasi Pandas versi baru.
   > * Jika `python-calamine` gagal terpasang di komputer lama (misalnya tanpa dukungan *binary wheel* Rust), skrip akan tetap berjalan lancar dengan beralih otomatis ke `openpyxl` dan `xlrd`.

4. **Verifikasi Kelengkapan Folder `Dapur/`**
   Pastikan kesembilan berkas wajib (`1_CleanerAcc.py`, `2_Split.py`, `3_Analytics.py`, `4_Dashboard.py`, `selatan.conf`, `utara.conf`, `sulawesi.conf`, `irczn.conf`, dan `customized.conf`) berada di dalam sub-folder `Dapur/`.

---

## 🚀 Cara Penggunaan

### 1. Eksekusi Otomatis Melalui Orkestrator (Direkomendasikan)

1. Salin atau letakkan berkas data mentah **`Piutang.xls`** ke folder utama (*root*).
2. Jalankan skrip orkestrator dari terminal atau *Command Prompt*:
   ```bash
   python Analisis_AR.py
   ```
3. Pilih nomor area operasional yang ingin dianalisis saat menu interaktif muncul:
   ```text
   --> Membersihkan file sementara di folder dapur...
   --> Menyalin Piutang.xls ke folder dapur...
   --> Pilih Area Operasional:
   --> 1. Selatan
   --> 2. Utara
   --> 3. Sulawesi
   --> 4. IRC ZN
   --> 5. Customized -> Menggunakan aturan konfigurasi pada dapur/customized.conf
   --> Masukkan pilihan (1/2/3/4/5): 
   ```
4. Ketik angka pilihan (`1`, `2`, `3`, `4`, atau `5`) lalu tekan **Enter**.
5. Setelah proses selesai, berkas laporan akhir akan tersedia di folder utama dengan nama sesuai pilihan Anda:
   * Pilihan `1`: `Laporan_Analisis_Piutang_Selatan.xlsx`
   * Pilihan `2`: `Laporan_Analisis_Piutang_Utara.xlsx`
   * Pilihan `3`: `Laporan_Analisis_Piutang_Sulawesi.xlsx`
   * Pilihan `4`: `Laporan_Analisis_Piutang_IRC_ZN.xlsx`
   * Pilihan `5`: `Laporan_Analisis_Piutang_Customized.xlsx`

### 2. Eksekusi Modul Secara Manual (Untuk Debugging & Pratinjau Dashboard)

Jika Anda ingin menguji setiap tahapan secara terpisah di dalam folder `Dapur/`:

```bash
cd Dapur

# Tahap 1: Menghasilkan Piutang_cleantemp.xlsx dari Piutang.xls
python 1_CleanerAcc.py

# Tahap 2: Menghasilkan cleandepotemp.xlsx menggunakan konfigurasi tertentu
python 2_Split.py selatan.conf

# Tahap 3 (+4): Menghasilkan Laporan_Analisis_Piutang.xlsx lengkap dengan Dashboard
python 3_Analytics.py selatan.conf

# Opsional - Mode Standalone 4_Dashboard.py (Hanya membuat preview sheet Dashboard):
# Sintaks: python 4_Dashboard.py [file.conf] [input.xlsx] [output.xlsx]
python 4_Dashboard.py selatan.conf cleandepotemp.xlsx Dashboard_Preview.xlsx
```

---

## 🔧 Panduan Lengkap & Referensi Konfigurasi (`.conf`)

Seluruh perilaku pemisahan cabang, penyaringan data, pengecualian *fraud*, hingga parameter perhitungan *Dashboard* dikendalikan secara penuh melalui berkas konfigurasi `.conf` (berformat INI) di dalam folder `Dapur/` **tanpa perlu mengubah kode Python sama sekali**.

### 1. Daftar Lengkap Seksi & Parameter Konfigurasi

#### A. Pemetaan Cabang & Filter Data (`2_Split.py`)

| Seksi | Kunci / Parameter | Wajib? | Tipe / Format | Deskripsi & Perilaku |
| :--- | :--- | :---: | :--- | :--- |
| **`[PREFIX_TO_SHEET]`** atau **`[FILTER_PREFIX]`** | `<Prefix> = <Nama Sheet>` | **Ya** (Salah satu) | `Teks = Teks` | Memetakan awalan teks (*prefix*) pada kolom `Nama Penjual` ke nama *worksheet* tujuan. **Peka huruf besar/kecil (*case-sensitive*)**. Beberapa *prefix* berbeda dapat diarahkan ke satu *sheet* yang sama (contoh: `SL- = Solo` dan `SL. = Solo`). **Aturan Prioritas**: Jika kedua seksi ada dalam satu file, `[PREFIX_TO_SHEET]` selalu diprioritaskan meskipun `[FILTER_PREFIX]` ada di bawahnya. |
| **`[PRODUCT_FILTERS]`** | `COLUMN_NAME` | Tidak | Nama Kolom | Nama kolom sumber yang akan disaring sebelum pemisahan depo (contoh: `Nama Pelanggan` atau `Nama Kontak`). Kosongkan jika tidak ingin menyaring. |
| **`[PRODUCT_FILTERS]`** | `KEYWORDS` | Tidak | Daftar dipisah koma | Daftar kata kunci penyaring (contoh: `IRC, ZN` atau `CASH`). Sistem mengonversinya menjadi pola *regex* `OR` (`IRC\|ZN`). Hanya baris yang **mengandung** salah satu kata kunci tersebut yang akan ikut diproses. Kosongkan untuk memproses seluruh data. |

#### B. Mode Jatuh Tempo & Filter Pengecualian (`3_Analytics.py` & `4_Dashboard.py`)

| Seksi | Kunci / Parameter | Wajib? | Tipe / Default | Deskripsi & Perilaku |
| :--- | :--- | :---: | :--- | :--- |
| **`[JT]`** | `Aktif` | Tidak | Boolean (`YES`/`NO`, `True`/`False`, `1`/`0`)<br>Default: `False` | Jika `YES`, `3_Analytics.py` membuat lembar tambahan `<NamaSheet> JT` berisi faktur yang sudah jatuh tempo (`Umur_Int >= 0`). **Catatan**: Lembar berakhiran ` JT` otomatis diabaikan oleh `4_Dashboard.py` agar angka konsolidasi tidak terhitung ganda. |
| **`[GENERAL]`** | `gen_fraud` | Tidak | Pola *Regex* (*case-insensitive*)<br>Default: kosong | Mengecualikan baris transaksi yang kolom `Nama Penjual`-nya cocok dengan pola ini (contoh: `FRAUD` atau `FRAUD\|CASE`). Berlaku konsisten baik di lembar cabang (`3_Analytics.py`) maupun di `Dashboard` (`4_Dashboard.py`). Kosongkan bila seluruh penjual ingin disertakan. |

#### C. Pengaturan Bobot, Batas Aging & Akun Legal Dashboard (`4_Dashboard.py`)

Jika seksi `[DASHBOARD]` atau salah satu kuncinya tidak ditulis di dalam `.conf`, sistem otomatis menggunakan nilai *default* di bawah ini:

| Kunci di `[DASHBOARD]` | Nilai *Default* | Format Nilai | Deskripsi & Dampak ke Dashboard |
| :--- | :---: | :--- | :--- |
| `bobot_lancar` | `0.98` | Desimal (`0.98`) atau Persen (`98`) | Estimasi probabilitas tertagih untuk **Tier 1: Lancar (Belum JT)**. *(Catatan: Jika diisi angka `> 1.0`, sistem otomatis membaginya dengan `100`.)* |
| `bobot_bisa_tertagih` | `0.85` | Desimal / Persen | Estimasi probabilitas tertagih untuk **Tier 2: Bisa Tertagih (Prioritas)**. |
| `bobot_perhatian` | `0.55` | Desimal / Persen | Estimasi probabilitas tertagih untuk **Tier 3: Perhatian Khusus (Rawan)**. |
| `bobot_sulit` | `0.20` | Desimal / Persen | Estimasi probabilitas tertagih untuk **Tier 4: Sulit Tertagih (Kritis)**. |
| `bobot_macet` | `0.00` | Desimal / Persen | Estimasi probabilitas tertagih untuk **Tier 5: Macet / Zonk**. Standarnya `0.00` agar piutang macet tidak menggelembungkan proyeksi arus kas. |
| `batas_bisa_tertagih` | `30` | Bilangan Bulat (Hari) | Batas atas DPD untuk **Tier 2** (`1` s.d. nilai ini). Juga menjadi batas atas jendela **Radar Uang Segar** dan **Top 10 Quick-Win** (`-7` s.d. nilai ini) serta kriteria **Outlet Sehat**. |
| `batas_perhatian` | `60` | Bilangan Bulat (Hari) | Batas atas DPD untuk **Tier 3** (`batas_bisa_tertagih + 1` s.d. nilai ini). Juga menjadi ambang batas penanda *Overdue >60 Hr* pada deteksi *Outlet Campuran* dan *Eksposur Ganda*. |
| `batas_sulit` | `180` | Bilangan Bulat (Hari) | Batas atas DPD untuk **Tier 4** (`batas_perhatian + 1` s.d. nilai ini). Faktur dengan `DPD > nilai ini` langsung masuk **Tier 5 (Macet / Zonk)** dan dihitung dalam **Rasio NPL**. |
| `batas_zonk` | `365` | Bilangan Bulat (Hari) | Batas pemisah sub-kategori **Macet Tahap Awal** (`181–365 hr`) dengan **Zonk Kronis** (`366–1000 hr`). |
| `batas_dead_weight` | `1000` | Bilangan Bulat (Hari) | Batas ambang untuk sub-kategori **Dead Weight** (`> 1000 hr` / piutang sangat lama di atas ~3 tahun) yang ditampilkan pada kartu KPI Macet & tabel Sub-Kategori Macet. |
| `keyword_sales_legal` | `SOMASI,LEGAL,HUKUM,BAD DEBT,MACET` | Daftar kata kunci dipisah koma (*case-insensitive*) | Daftar kata kunci pada `Nama Penjual` yang **memaksa (*override*)** faktur masuk ke **Tier 5 (Macet / Zonk)** walaupun nilai DPD-nya masih `<= 180` hari. Juga dipakai untuk mendeteksi baris **Akun Legal / Somasi** di tabel *Sales Zonk* dan mengeluarkannya dari *Radar Uang Segar* & *Quick-Win*. |

> **Penting tentang Urutan Batas Hari**: Pastikan nilai batas hari selalu tersusun menaik secara logis:
> `0 < batas_bisa_tertagih < batas_perhatian < batas_sulit < batas_zonk < batas_dead_weight`

---

### 2. Ringkasan Profil Konfigurasi Bawaan

| Pilihan Menu | Berkas Konfigurasi | Cakupan Area / Pemetaan Sheet | Filter Produk (`[PRODUCT_FILTERS]`) | Mode Sheet JT (`[JT]`) | Filter `gen_fraud` | Seksi `[DASHBOARD]` |
| :---: | :--- | :--- | :--- | :---: | :--- | :---: |
| `1` | **`selatan.conf`** | Area Selatan (Depo wilayah Selatan, mis. Yogya, Solo, Magelang) | Sesuai aturan file | Aktif (`YES`) | `FRAUD` | Aktif / Default |
| `2` | **`utara.conf`** | Area Utara (Depo wilayah Utara / Pantura) | Sesuai aturan file | Aktif (`YES`) | `FRAUD` | Aktif / Default |
| `3` | **`sulawesi.conf`** | Area Sulawesi (Depo wilayah Sulawesi, terpisah dari Area Utara) | Sesuai aturan file | Sesuai aturan file | Sesuai aturan file | Aktif / Default |
| `4` | **`irczn.conf`** | 9 *prefix* `SR-*` (`SR-ADM KTR`, `SR-AGUS`, `SR-AGUS 1`, `SR-AGUS SULISTIONO`, `SR-ALBERTUS`, `SR-BETA`, `SR-DWI IRC`, `SR-ENDI`, `SR-WAHYU`) → **IRC ZN** | Kolom: `Nama Kontak`<br>Kata Kunci: `IRC, ZN` | `YES` | `FRAUD` | Kustom Lengkap |
| `5` | **`customized.conf`** | `YY-` → **Yogya**<br>`SL-`, `SL.` → **Solo**<br>`MGL.` → **Magelang** | Kolom: `Nama Pelanggan`<br>Kata Kunci: `CASH` | `No` | `FRAUD\|CASE` | Kustom Lengkap |

---

### 3. Template Lengkap & Skenario Praktis Menggunakan `.conf`

#### Template Lengkap `.conf`
```ini
[PREFIX_TO_SHEET]
YY- = Yogya
SL- = Solo
SL. = Solo
MGL. = Magelang

[PRODUCT_FILTERS]
COLUMN_NAME = Nama Pelanggan
KEYWORDS = CASH

[FILTER_PREFIX]

[JT]
Aktif = No

[GENERAL]
gen_fraud = FRAUD|CASE

[DASHBOARD]
bobot_lancar = 0.98
bobot_bisa_tertagih = 0.85
bobot_perhatian = 0.55
bobot_sulit = 0.20
bobot_macet = 0.00
batas_bisa_tertagih = 30
batas_perhatian = 60
batas_sulit = 180
batas_zonk = 365
batas_dead_weight = 1000
keyword_sales_legal = SOMASI,LEGAL,HUKUM,BAD DEBT,MACET
```

#### Skenario Praktis Kustomisasi `.conf`

1. **Menggunakan `customized.conf` untuk Analisis Ad-Hoc Tanpa Filter Khusus**
   Jika Anda ingin memakai `customized.conf` untuk memproses **seluruh pelanggan** (tidak hanya yang memuat kata `CASH`), cukup kosongkan nilainya:
   ```ini
   [PRODUCT_FILTERS]
   COLUMN_NAME =
   KEYWORDS =
   ```
2. **Menggabungkan Beberapa Prefix Sales ke Satu Sheet Cabang**
   Tulis masing-masing awalan di baris terpisah dengan nama *sheet* tujuan yang sama persis:
   ```ini
   [PREFIX_TO_SHEET]
   SL- = Solo
   SL. = Solo
   SLB- = Solo
   ```
3. **Menyesuaikan Proyeksi Kas Menjadi Lebih Konservatif (Audit / Ketat)**
   Turunkan bobot estimasi tertagih dan perketat batas macet di `[DASHBOARD]`:
   ```ini
   [DASHBOARD]
   bobot_lancar = 0.95
   bobot_bisa_tertagih = 0.75
   bobot_perhatian = 0.35
   bobot_sulit = 0.10
   bobot_macet = 0.00
   batas_sulit = 120
   ```
4. **Menambahkan Kata Kunci Penanda Akun Legal / Ex-Sales**
   Jika perusahaan menggunakan penamaan khusus untuk akun bermasalah (misal `RESIGN` atau `TITIPAN`), tambahkan dipisahkan koma:
   ```ini
   [DASHBOARD]
   keyword_sales_legal = SOMASI,LEGAL,HUKUM,BAD DEBT,MACET,RESIGN
   ```
5. **Menyertakan Semua Penjual Termasuk Kasus/Fraud Saat Audit Investigasi**
   Kosongkan parameter `gen_fraud`:
   ```ini
   [GENERAL]
   gen_fraud =
   ```
6. **Menambah Profil Area Baru ke Menu `Analisis_AR.py`**
   Buat file baru di folder `Dapur/` (mis. `bali.conf`), lalu tambahkan nama berkasnya ke daftar `required_dapur_files` serta entri baru di kamus `pilihan_map` pada `Analisis_AR.py`.

---

## 📖 Kamus & Penjelasan Istilah Dashboard

Bagian ini merangkum seluruh istilah, singkatan, dan metrik yang tampil pada tab **`Dashboard`** hasil modul `4_Dashboard.py` agar mudah dipahami oleh tim keuangan, AR, manajemen, maupun auditor.

### 1. Istilah Waktu, Umur Piutang & Sumber Data

| Istilah | Kepanjangan / Arti | Penjelasan Praktis |
| :--- | :--- | :--- |
| **Non-JT** | Lembar Non-Jatuh Tempo | Seluruh lembar kerja cabang utama (mis. `Yogya`, `Solo`, `Magelang`) yang memuat seluruh piutang (baik belum maupun sudah jatuh tempo). Lembar berakhiran ` JT` sengaja dikecualikan dari Dashboard agar saldo tidak terhitung ganda. |
| **DPD / DPD Riil** | *Days Past Due* (Hari Lewat Jatuh Tempo) | Jumlah hari keterlambatan pembayaran dihitung dari **tanggal jatuh tempo** faktur:<br>• **Nilai Negatif (`-7` hari)**: Belum jatuh tempo (masih tersisa 7 hari lagi menuju jatuh tempo).<br>• **Nilai `0`**: Jatuh tempo tepat pada tanggal *cut-off*.<br>• **Nilai Positif (`+15` hari)**: Sudah melewati tanggal jatuh tempo selama 15 hari (*overdue*). |
| **TOP / TOP Median** | *Term of Payment* (Termin Kredit) | Jangka waktu kredit faktur (`Jatuh Tempo - Tgl Faktur`, misalnya 30 hari). **TOP Median** adalah nilai tengah termin kredit pada cabang tersebut yang juga dipakai sebagai standar konversi saat data tidak memiliki tanggal jatuh tempo lengkap. |
| **Mode Baru vs Mode Lama** | Metode Pembacaan Kolom `Umur JT` | • **Mode Baru**: Data sumber menuliskan `Umur JT` dengan kata `"hari"` (seperti `"15 hari"`) yang sudah merupakan **DPD Riil**.<br>• **Mode Lama**: Data sumber menuliskan `Umur JT` berupa angka **umur faktur sejak tanggal terbit**; Dashboard otomatis mengonversinya menjadi `DPD Riil = Umur Faktur - TOP Riil` agar analisis tetap setara. |
| **Cut-Off (Posisi Data)** | Tanggal Posisi Laporan | Tanggal acuan penarikan data yang dihitung balik secara otomatis oleh sistem dari kombinasi tanggal faktur/jatuh tempo dan nilai `Umur JT`. |

### 2. Metrik Keuangan & Kartu KPI Utama

| Istilah | Penjelasan & Rumus Perhitungan |
| :--- | :--- |
| **Total Piutang Gross** | Keseluruhan nilai `Sisa Piutang` dari seluruh faktur valid di semua sheet Non-JT (setelah dikurangi filter `gen_fraud` jika aktif), **termasuk** piutang macet. |
| **Piutang Aktif (Netto)** | `Total Piutang Gross - Total Tier 5 (Macet / Zonk)`. Menggambarkan saldo piutang produktif yang masih layak dikelola dan ditagih secara operasional. |
| **Bobot Est.** | Persentase peluang pencairan yang ditetapkan pada setiap kelas kolektibilitas (diatur lewat `bobot_*` di `[DASHBOARD]`). |
| **Estimasi Tertagih (Weighted)** | Proyeksi realistis uang yang dapat ditagih berdasarkan pembobotan risiko: $\sum (\text{Sisa Piutang per Kelas} \times \text{Bobot Kelas})$. |
| **Recovery Rate** | Persentase tingkat keterpulihan kas terhadap total saldo bruto: $(\text{Estimasi Tertagih} \div \text{Total Piutang Gross}) \times 100\%$. |
| **Rasio NPL** | *Non-Performing Loan / Non-Performing Receivable* — porsi piutang **Tier 5 (Macet / Zonk)** terhadap **Total Piutang Gross**. Pada tabel perbandingan cabang, sel Rasio NPL otomatis disorot **merah** apabila nilainya mencapai `>= 25%`. |
| **NOA** | *Number of Accounts* — jumlah **outlet/toko unik** (dihitung berdasarkan `Kode Pelanggan`, atau `Nama Pelanggan` jika kode kosong) agar 1 toko dengan banyak faktur tetap dihitung sebagai 1 akun. |

### 3. Kelas Kolektibilitas & Sub-Kategori Macet

| Kategori | Kriteria Default | Makna & Aksi Manajerial |
| :--- | :--- | :--- |
| **1. Lancar (Belum JT)** | `DPD <= 0 Hari` | Faktur belum melewati tanggal jatuh tempo. Fokus pada pengingat (*reminder*) H-7 s.d. H-0 agar dibayar tepat waktu. |
| **2. Bisa Tertagih (Prioritas)** | `DPD 1 – 30 Hari` | Baru melewati jatuh tempo hingga 1 bulan. Merupakan sumber **uang segar** utama; prioritaskan *follow-up* giro/transfer. |
| **3. Perhatian Khusus (Rawan)** | `DPD 31 – 60 Hari` | Mulai memasuki zona rawan macet. Perlu eskalasi ke SPV/AR, cek kemungkinan sengketa nota/retur, serta pertimbangkan **Hold DO**. |
| **4. Sulit Tertagih (Kritis)** | `DPD 61 – 180 Hari` | Tunggakan 2–6 bulan dengan risiko gagal bayar tinggi. Memerlukan kunjungan langsung, kesepakatan cicilan (restrukturisasi), atau penarikan barang. |
| **5. Macet / Zonk (Non-Performing)** | `DPD > 180 Hari` atau `Akun Legal` | Piutang bermasalah (> 6 bulan) atau sudah dialihkan ke akun berlabel *legal/somasi*. Dikeluarkan dari proyeksi arus kas (`bobot = 0%`). |
| **Override Akun Legal/Somasi** | `DPD <= 180 Hari` tetapi `Nama Penjual` mengandung `keyword_sales_legal` | Faktur yang secara umur sebenarnya belum melewati 180 hari, namun dipaksa masuk kategori **Macet / Zonk** karena akun penjualnya sudah berstatus legal/somasi/bad debt. |
| **Macet Tahap Awal** | `DPD 181 – 365 Hari` | Sub-kategori macet dengan keterlambatan antara 6 bulan hingga 1 tahun. |
| **Zonk Kronis** | `DPD 366 – 1000 Hari` | Sub-kategori macet menahun (1 hingga hampir 3 tahun) dengan probabilitas pemulihan sangat rendah. |
| **Dead Weight** | `DPD > 1000 Hari` (> ~3 Tahun) | Saldo piutang historis sangat lama yang membebani pembukuan (*dead weight*) dan layak dievaluasi untuk penghapusbukuan (*write-off*) atau penyelesaian hukum final. |

### 4. Istilah Radar Penagihan, Profil Outlet & Deteksi Risiko (*Data Mining*)

| Istilah | Penjelasan |
| :--- | :--- |
| **Radar Uang Segar** | Fokus pemantauan piutang non-legal pada rentang `DPD -7 s.d. +30 Hari` (mulai 7 hari sebelum jatuh tempo hingga maksimal 30 hari lewat jatuh tempo) yang paling cepat menghasilkan kas masuk. |
| **Hot Collection** | Faktur non-legal yang baru lewat jatuh tempo **1 – 14 hari**. Prioritas penagihan harian tertinggi karena pelanggan umumnya masih responsif. |
| **Active Collection** | Faktur non-legal yang lewat jatuh tempo **15 – 30 hari**. Membutuhkan *follow-up* intensif sebelum bergeser ke zona Rawan (`> 30 hari`). |
| **Top 10 Quick-Win** | Daftar 10 outlet non-legal dengan nominal piutang terbesar di jendela `DPD -7 s.d. +30 Hari` — target tercepat untuk mendongkrak pencairan kas minggu ini. |
| **Outlet Sehat** | Pelanggan yang seluruh nota aktifnya memiliki `DPD <= 30 hari` dan tidak terkait akun legal. |
| **Outlet Campuran / Leverage Tinggi** | Pelanggan yang memiliki tunggakan lama (`> 60 hari` atau akun legal), **tetapi masih melakukan order baru** (`DPD <= 30 hari`). Disebut *Leverage Tinggi* karena perusahaan masih memiliki daya tawar kuat (misalnya menahan pengiriman barang berikutnya / **Hold DO**) sampai tunggakan lama diselesaikan. |
| **Hold DO** | *Hold Delivery Order* — kebijakan penahanan sementara pengiriman pesanan baru kepada pelanggan sampai kewajiban piutang jatuh tempo dilunasi. |
| **Outlet Menunggak** | Pelanggan dengan tunggakan pada rentang `31 – 180 hari` tanpa adanya nota/order baru yang lancar. |
| **Outlet Dormant / Macet Total** | Pelanggan tidak aktif yang seluruh saldonya hanya tersisa nota `> 180 hari` atau sudah masuk jalur legal. |
| **Overdue Sudah Dicicil / Parsial** | Faktur lewat jatuh tempo yang sebagian nilainya sudah terbayar (`Nilai Faktur - Sisa Piutang >= Rp 1`). Sering menjadi sinyal bahwa outlet masih kooperatif mencicil, atau terdapat selisih kecil akibat potongan/klaim/retur nota yang belum direkonsiliasi. |
| **Overdue Utuh (0% Terbayar)** | Faktur lewat jatuh tempo yang `Sisa Piutang`-nya masih sama persis dengan `Nilai Faktur` (belum ada pembayaran sama sekali). |
| **Eksposur Ganda (Multi-Sales)** | Deteksi 1 outlet yang memiliki tagihan aktif pada **lebih dari 1 nama penjual/sales** dalam cabang yang sama. Bermanfaat mencegah risiko batas kredit (*credit limit*) jebol tanpa disadari antar-sales. |
| **Sales Zonk / Ex-Sales** | Akun penjual yang **100% seluruh notanya sudah macet** (`DPD paling muda > 180 hari` — biasanya milik mantan sales yang sudah keluar) atau akun penampung berlabel `keyword_sales_legal`. |

---

## 🛠️ Penanganan Masalah Umum (Troubleshooting)

| Pesan Error / Gejala | Penyebab Utama | Solusi Langkah-demi-Langkah |
| :--- | :--- | :--- |
| `--> Error: File 'Piutang.xls' tidak ditemukan di folder utama.` | Berkas sumber belum diletakkan di direktori akar atau namanya tidak sesuai. | Pastikan berkas bernama persis `Piutang.xls` (bukan `piutang.xlsx` atau `Piutang (1).xls`) dan berada di folder yang sama dengan `Analisis_AR.py`. |
| `--> Error: File berikut tidak ditemukan di dalam folder 'dapur': [...]` | Salah satu dari 9 berkas wajib (4 skrip `.py` atau 5 berkas `.conf`, termasuk `4_Dashboard.py` dan `sulawesi.conf`) tidak ada di folder `Dapur/`. | Periksa isi folder `Dapur/` dan pastikan seluruh berkas sesuai dengan daftar pada bagian **Struktur Direktori**. |
| `ValueError: Kolom berikut tidak ditemukan di file sumber: [...]` | Posisi baris *header* di berkas `Piutang.xls` bukan berada di baris ke-4 atau ada nama kolom yang berubah saat ekspor. | Buka `Piutang.xls`, pastikan judul kolom (`No. Faktur`, `Tgl Faktur`, dll.) berada tepat di **baris ke-4** (terdapat 3 baris judul/kop di atasnya). Cocokkan juga dengan referensi `Ekspor Data.png`. |
| `--> Peringatan: Tidak ada data yang cocok dengan konfigurasi ini.` | Tidak ada baris data yang memenuhi syarat *prefix* `Nama Penjual` dan/atau syarat `KEYWORDS` pada `[PRODUCT_FILTERS]`. | 1. Periksa isi kolom `Nama Penjual` pada `Piutang.xls` apakah *prefix*-nya sesuai dengan `.conf` (ingat: peka huruf besar/kecil).<br>2. Jika menggunakan `customized.conf`, periksa apakah `[PRODUCT_FILTERS]` (`KEYWORDS = CASH`) terlalu membatasi data; kosongkan nilai `COLUMN_NAME` dan `KEYWORDS` bila ingin memproses seluruh pelanggan. |
| `[PREFIX_TO_SHEET] tidak berubah saat mengedit [FILTER_PREFIX]` pada `.conf` | Di dalam `2_Split.py`, jika sebuah berkas `.conf` memiliki seksi `[PREFIX_TO_SHEET]` sekaligus `[FILTER_PREFIX]` kosong, maka sistem hanya membaca `[PREFIX_TO_SHEET]`. | Tambahkan atau ubah daftar *prefix* langsung di bawah blok `[PREFIX_TO_SHEET]`, atau hapus blok `[PREFIX_TO_SHEET]` jika ingin menggunakan `[FILTER_PREFIX]`. |
| `--> Peringatan: Gagal membuat sheet Dashboard -> ...` | Terjadi kendala pada modul `4_Dashboard.py` atau seluruh sheet hasil split berakhiran ` JT` sehingga tidak ada sheet Non-JT untuk diolah. | Periksa pesan error yang muncul di konsol dan uji terpisah menggunakan `python 4_Dashboard.py <file.conf> cleandepotemp.xlsx Dashboard_Preview.xlsx` di dalam folder `Dapur/`. |
| `ImportError: Missing optional dependency 'xlrd'` / `'calamine'` | Berkas `Piutang.xls` berformat biner Excel `.xls` lawas tetapi *engine* pembaca Excel belum terpasang. | Jalankan perintah `pip install python-calamine openpyxl xlrd` di dalam lingkungan Python Anda. |
| `PermissionError: [Errno 13] Permission denied: 'Laporan_Analisis_Piutang_*.xlsx'` | Berkas laporan hasil analisis sebelumnya sedang terbuka di aplikasi Microsoft Excel. | Tutup jendela Microsoft Excel yang sedang membuka berkas laporan tersebut, lalu jalankan ulang `python Analisis_AR.py`. |

---

## 🤝 Kontribusi & Lisensi

### Panduan Kontribusi
1. Lakukan *Fork* pada repositori ini.
2. Buat *branch* fitur atau perbaikan baru (`git checkout -b fitur/nama-fitur`).
3. Pastikan perubahan telah diuji terhadap kelima profil konfigurasi (`selatan.conf`, `utara.conf`, `sulawesi.conf`, `irczn.conf`, dan `customized.conf`) serta pratinjau `4_Dashboard.py`.
4. Lakukan *Commit* (`git commit -m "Menambahkan fitur X"`) dan *Push* ke *branch* Anda (`git push origin fitur/nama-fitur`).
5. Buat *Pull Request* ke *branch* utama repositori ini.

## 📜 Lisensi

Proyek ini dikembangkan untuk keperluan internal perusahaan. Silakan sesuaikan dengan kebutuhan organisasi Anda.

---

*Dikembangkan oleh [ACC-TAX-REIGHTEEN](https://github.com/ACC-TAX-REIGHTEEN)*