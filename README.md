# SSCASN CLI — Kumpulan Data SSCASN & Formasi CPNS 2026 (Format Excel & JSON)

**SSCASN CLI** adalah alat bantu baris perintah (*command-line tool*) berbasis Rust untuk mengunduh **Data SSCASN** dan daftar **Formasi CPNS 2026** maupun PPPK langsung dari API resmi rekrutmen BKN. 

Alat ini secara otomatis menyimpan seluruh respons API ke dalam format `JSON`, mengubahnya menjadi file **Microsoft Excel (`.xlsx`)** yang rapi dan bebas duplikat, serta menyediakan perintah cepat di terminal untuk memfilter **Data CPNS 2026**, mencari jabatan berdasarkan jurusan pendidikan, dan melihat statistik rekrutmen CASN.


---

## 📥 Download Langsung File Excel (Untuk Pengguna Non-Programmer)

**DATA EXCEL DIPERBARUI SEIRING UPDATE FORMASI DI `sscasn.bkn.go.id`**

**DISCLAIMER** untuk tetap melakukan cross-check dengan data yang ada di **`sscasn.bkn.go.id`**

Jika Anda adalah pelamar CASN atau pengguna umum yang **tidak ingin menjalankan kode/program** dan hanya membutuhkan **Data Formasi CPNS 2026** serta PPPK dalam format Excel, silakan unduh atau buka langsung melalui tautan di bawah ini:

* 📊 **[Download Semua Data SSCASN 2026 (formasi.xlsx)](./formasi.xlsx)** — *Berisi seluruh data formasi CPNS dan PPPK yang tersedia.*
* 🏛️ **[Download Khusus Formasi CPNS 2026 Umum (formasi_CPNS.xlsx)](./formasi_CPNS.xlsx)** — *Data terfilter khusus untuk pengadaan CPNS kategori Umum.*
* 👩‍🏫 **[Download Khusus Formasi PPPK Guru (formasi_PPPK Guru.xlsx)](./formasi_PPPK%20Guru.xlsx)** — *Data terfilter khusus untuk pengadaan PPPK Guru.*
* 👩‍🏫 **[Download Data Sesuai Jurusan Pendidikan (jabatan_{strata}_{jurusan}.xlsx)](./jurusan)** — *Data terfilter berdasarkan JURUSAN*
* 📦 **[Halaman Rilis / Arsip Dataset Terbaru (GitHub Releases)](../../releases)** — *Cek pembaruan berkala file Excel dan JSON di sini.*

* 📩 Request data berdasarkan **jurusan** ke email berikut **nieto.co.id@gmail.com** **GRATIS**

> **💡 Cara Mengunduh di GitHub:** Klik salah satu tautan file `.xlsx` di atas, lalu klik tombol **"Download raw file"** (ikon panah ke bawah di pojok kanan atas tampilan file) untuk menyimpannya ke komputer atau HP Anda. File dapat langsung dibuka menggunakan Microsoft Excel, WPS Office, atau Google Sheets.|



---

## ✨ Fitur Utama

* **Unduh Data Resmi BKN:** Mengambil data formasi terbaru langsung dari API resmi SSCASN/BKN.
* **Hemat Kuota & Cepat:** Dapat memproses ulang data lokal yang sudah diunduh tanpa perlu menarik ulang data dari internet.
* **Format Lengkap (`JSON` & `Excel`):** Menyimpan data mentah ke `formasi.json` sekaligus mengekspornya menjadi tabel rapi di `formasi.xlsx` tanpa data ganda (*deduplicated*).
* **Filter Instan CPNS & PPPK:** Menyaring data berdasarkan jenis pengadaan (seperti **CPNS** atau **PPPK Guru**) khusus kategori **UMUM**.
* **Pencarian Berdasarkan Jurusan:** Mencari daftar jabatan yang sesuai dengan nama pendidikan (baik sebagian kata maupun nama lengkap jurusan).
* **Statistik Ringkas:** Menampilkan total formasi, jumlah instansi, jabatan unik, dan sebaran jurusan pendidikan dalam hitungan detik.
* **Tampilan Terminal Berwarna:** Output teks yang mudah dibaca di terminal modern.

---

## 🛠️ Persyaratan Sistem (Untuk Pengembang / Programmer)

Bagi Anda yang ingin menjalankan atau memodifikasi kode sumbernya sendiri, pastikan perangkat Anda memiliki:

* **Rust dan Cargo** (edisi 2021 atau versi lebih baru).
* **Koneksi internet** untuk menjalankan perintah pengambilan data (`sscasn-cli fetch`).
* Sistem operasi **Windows, Linux, atau macOS**.
* Aplikasi pembaca spreadsheet (Microsoft Excel, LibreOffice Calc, atau Google Sheets) untuk membuka file `.xlsx`.

*Pustaka (library) utama yang digunakan: `Clap` (CLI), `Tokio` & `Reqwest` (HTTP async), `Serde` (JSON), `Anyhow` (penanganan error), `Colored` (warna terminal), dan `Rust XLSX Writer` (ekspor Excel).*

---

## 🚀 Cara Instalasi & Build

1. **Clone repositori** ini dan masuk ke direktori proyek:
   ```bash
   git clone <repository-url>
   cd sscasn_data
   ```

2. **Compile aplikasi** dalam mode rilis (*release*):
   ```bash
   cargo build --release
   ```

3. **Instalasi CLI** Untuk dapat menggunakan sscasn-cli tanpa path:
   ```bash
   cargo install --path .
   ```

4. File aplikasi yang siap dijalankan akan tersedia di lokasi berikut:
   ```text
   target/release/sscasn-cli.exe  # Untuk Windows
   target/release/sscasn-cli      # Untuk Linux/macOS
   ```

> **Catatan:** Selama tahap pengembangan, Anda juga bisa menjalankan perintah secara langsung menggunakan Cargo tanpa perlu mem-build terlebih dahulu, misalnya: `cargo run -- fetch` atau `cargo run -- stats`.

---

## ⚡ Panduan Cepat (Quick Start)

Berikut adalah contoh penggunaan dasar untuk mengolah **Data SSCASN** dan **Formasi CPNS 2026**:

```bash
# 1. Unduh data formasi terbaru dan buat file formasi.xlsx
sscasn-cli fetch

# 2. Lihat ringkasan statistik dataset
sscasn-cli stats

# 3. Filter data CPNS kategori UMUM dan tampilkan 50 baris pertama di terminal
sscasn-cli filter --jenis-pengadaan CPNS

# 4. Filter data PPPK Guru kategori UMUM lalu ekspor ke file Excel terpisah
sscasn-cli filter --jenis-pengadaan "PPPK Guru" --export

# 5. Cari jabatan yang membuka lowongan untuk jurusan Teknik Industri
sscasn-cli jabatan --pendidikan "TEKNIK INDUSTRI"
```

*(Pastikan Anda sudah menjalankan `sscasn-cli fetch` minimal satu kali agar file `formasi.json` tersedia sebelum menggunakan perintah `filter`, `jabatan`, atau `stats`.)*
*(Pastikan Anda sudah menjalankan `cargo install --path .` agar dapat menggunakan CLI tanpa perlu full path    `./target/release/sscasn-cli.)*

---

## 📖 Daftar Lengkap Perintah CLI

Jalankan `sscasn-cli --help` untuk melihat panduan bantuan langsung di terminal.

### 1. `fetch` — Mengunduh Data Formasi
Mengambil data formasi terbaru dari endpoint resmi BKN (`https://api-rekrutmen.bkn.go.id/portal/api/spf`).

```bash
sscasn-cli fetch [OPSI]
```

| Parameter | Singkatan | Deskripsi |
| :--- | :---: | :--- |
| `--force` | `-f` | Memaksa pengunduhan ulang dari API meskipun file `formasi.json` sudah ada di komputer Anda. |

**Cara Kerja:**
* **Tanpa `--force`:** Jika `formasi.json` sudah ada, program tidak akan mengunduh ulang dari internet, melainkan langsung membangun ulang file `formasi.xlsx` dari data lokal tersebut.
* **Dengan `--force`:** Menghubungi server BKN kembali untuk memperbarui data.
* Respons API divalidasi terlebih dahulu sebelum disimpan dalam format JSON yang rapi (*pretty-printed*), dan file Excel lama akan otomatis diperbarui.

**Contoh:**
```bash
sscasn-cli fetch --force
```

---

### 2. `filter` — Menyaring Data CPNS & PPPK
Menampilkan daftar formasi berdasarkan jenis pengadaan tertentu dan otomatis memfilter hanya untuk **`jenis_formasi=UMUM`**.

```bash
sscasn-cli filter --jenis-pengadaan <JENIS_PENGADAAN> [OPSI]
```

| Parameter | Singkatan | Wajib? | Default | Deskripsi |
| :--- | :---: | :---: | :---: | :--- |
| `--jenis-pengadaan` | `-j` | **Ya** | - | Jenis pengadaan yang didukung: `CPNS` dan `PPPK Guru`. |
| `--export` | `-e` | Tidak | `false` | Mengekspor seluruh hasil filter (bebas duplikat) ke file Excel baru. |
| `--limit` | `-l` | Tidak | `50` | Batas maksimal jumlah baris yang ditampilkan di layar terminal. |

**Contoh Penggunaan:**
*(Gunakan tanda kutip jika nilai parameter mengandung spasi. Pencarian tidak membedakan huruf besar/kecil).*
```bash
sscasn-cli filter -j CPNS
sscasn-cli filter -j "PPPK Guru" --limit 100
sscasn-cli filter -j CPNS --export --limit 20
```

**Informasi yang Ditampilkan:**
* Tabel di terminal memuat: **Instansi**, **Nama Jabatan**, **Lokasi Formasi**, dan **Jumlah Kebutuhan**.
* Jika menggunakan opsi `--export`, file Excel akan otomatis dibuat dengan nama sesuai jenis pengadaannya, seperti `formasi_CPNS.xlsx` atau `formasi_PPPK Guru.xlsx`.

---

### 3. `jabatan` — Mencari Jabatan Berdasarkan Pendidikan
Mencari kecocokan kata pada kolom `nama_pendidikan` (tidak sensitif huruf besar/kecil) dan menampilkan daftar unik `nama_jabatan` yang tersedia.

```bash
sscasn-cli jabatan --pendidikan <PENDIDIKAN> [OPSI]
```

| Parameter | Singkatan | Wajib? | Default | Deskripsi |
| :--- | :---: | :---: | :---: | :--- |
| `--pendidikan` | `-p` | **Ya** | - | Nama jurusan pendidikan (bisa sebagian kata atau nama lengkap). |
| `--export` | `-e` | Tidak | `false` | Mengekspor seluruh hasil filter (bebas duplikat) ke file Excel baru. |
| `--cpns-umum` | - | Tidak | `false` | Membatasi hasil hanya untuk formasi **CPNS** dengan kategori **UMUM**. |

**Contoh Penggunaan:**
```bash
sscasn-cli jabatan -p "TEKNIK INDUSTRI"
sscasn-cli jabatan -p "TEKNIK INDUSTRI" --export
sscasn-cli jabatan -p "S-1 TEKNIK INDUSTRI" --cpns-umum
sscasn-cli jabatan --pendidikan EKONOMI
```

**Informasi yang Ditampilkan:**
* Jumlah total baris formasi yang cocok.
* Akumulasi total kuota (`jumlah`) kebutuhan pegawai.
* Daftar hingga 5 instansi dan lokasi penempatan terkait (beserta informasi jumlah lokasi/instansi lainnya jika lebih dari 5).

---

### 4. `stats` — Melihat Statistik Dataset
Menampilkan ringkasan angka dari dataset lokal `formasi.json`.

```bash
sscasn-cli stats
```

**Informasi yang Ditampilkan:**
* Total keseluruhan data formasi.
* Total formasi **CPNS** dan total formasi **PPPK**.
* Total formasi dengan jenis **UMUM**, serta irisan khusus **CPNS + UMUM**.
* Jumlah instansi unik, nama jabatan unik, dan bidang pendidikan unik.

---

## 📂 File yang Dihasilkan

Semua file output akan disimpan di direktori tempat Anda menjalankan perintah CLI:

| Nama File | Keterangan |
| :--- | :--- |
| `formasi.json` | Data lengkap respons API BKN (berisi status, pesan, dan array `data` utuh) dalam format JSON yang mudah dibaca. |
| `formasi.xlsx` | File Excel lengkap berisi seluruh data formasi hasil dari perintah `fetch`. |
| `formasi_<jenis_pengadaan>.xlsx` | File Excel hasil filter dari perintah `filter --export`, contohnya `formasi_CPNS.xlsx` atau `formasi_PPPK Guru.xlsx`. |

---

## 📊 Struktur Kolom pada File Excel

Setiap file Excel yang dihasilkan memiliki satu lembar kerja (*worksheet*) bernama **`Formasi`** dengan baris judul (*header*) bercetak tebal, rata tengah, dan terkunci (*freeze panes*) agar nyaman saat digulir (*scroll*).

| Nama Kolom | Penjelasan Isi Data |
| :--- | :--- |
| `id` | ID unik formasi dari sistem SSCASN |
| `nama_event` | Nama kegiatan/event rekrutmen (misal: Seleksi CPNS / PPPK) |
| `instansi` | Nama kementerian, lembaga, atau pemerintah daerah |
| `jenis_pengadaan` | Kategori pengadaan (CPNS / PPPK) |
| `jenis_formasi` | Jenis formasi (Umum, Cumlaude, Disabilitas, Putra/Putri Papua, dll.) |
| `nama_jabatan` | Nama jabatan yang dibuka |
| `group_pendidikan` | Kelompok jenjang pendidikan |
| `nama_pendidikan` | Kualifikasi jurusan pendidikan yang dipersyaratkan |
| `lokasi_formasi` | Unit kerja atau wilayah penempatan |
| `jumlah` | Jumlah kuota/kebutuhan formasi yang dibuka |
| `usia_min` | Batas usia minimal pelamar |
| `usia_max` | Batas usia maksimal pelamar |
| `penghasilan_min` | Estimasi rentang gaji minimal |
| `penghasilan_max` | Estimasi rentang gaji maksimal |
| `is_disabilitas` | Keterangan apakah formasi dapat dilamar oleh penyandang disabilitas |
| `jobdesc` | Uraian tugas jabatan (dibatasi maksimal 500 karakter agar sel Excel tetap rapi) |
| `jumlah_persyaratan` | Jumlah poin persyaratan administrasi pada jabatan tersebut |

> **Catatan:** Proses ekspor Excel secara otomatis menghapus data ganda berdasarkan kolom `id` (menyimpan kemunculan data pertama).

---

## 🔍 Detail Aturan Penyaringan Data & Penanganan Error

* **Aturan Filter:** Perintah `filter` selalu mewajibkan `jenis_formasi=UMUM` dan mencocokkan `jenis_pengadaan` tanpa membedakan huruf besar/kecil. Sedangkan opsi `--cpns-umum` pada perintah `jabatan` akan memfilter kombinasi `jenis_pengadaan=CPNS` dan `jenis_formasi=UMUM`.
* **Nilai Kosong:** Jika API tidak menyertakan data opsional tertentu, kolom tersebut akan diisi teks kosong (`""`) atau angka `0` di dalam file Excel.
* **Penanganan Error:** Aplikasi akan memberikan pesan kesalahan yang jelas apabila file `formasi.json` belum ada, format JSON rusak, koneksi ke server BKN terputus, atau file Excel sedang terbuka di aplikasi lain sehingga gagal ditimpa. Jika dataset lokal bermasalah, cukup jalankan kembali `sscasn-cli fetch --force`.