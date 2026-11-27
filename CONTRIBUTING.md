# Panduan Kontribusi

Terima kasih telah tertarik berkontribusi pada pengembangan **SSCASN CLI**! Agar proses kolaborasi berjalan lancar, mohon ikuti panduan berikut.

## 1. Melaporkan Bug atau Mengusulkan Fitur

- Periksa terlebih dahulu tab **Issues** untuk memastikan laporan atau usulan serupa belum dibuat.
- Untuk **laporan bug**, sertakan:
  - Perintah CLI yang dijalankan (contoh: `sscasn-cli filter -j CPNS`)
  - Pesan error lengkap yang muncul di terminal
  - Sistem operasi yang digunakan (Windows, Linux, atau macOS)
- Untuk **usulan fitur**, jelaskan kasus penggunaan (*use case*) dan contoh output yang diharapkan.

## 2. Alur Pull Request (PR)

1. **Fork** repositori ini ke akun GitHub Anda.
2. Buat *branch* baru dari `main` dengan nama yang deskriptif:
   - Fitur baru: `git checkout -b feat/nama-fitur`
   - Perbaikan bug: `git checkout -b fix/deskripsi-singkat`
3. Lakukan perubahan kode dan pastikan seluruh pemeriksaan standar Rust lolos sebelum melakukan *commit*:
   ```bash
   cargo fmt --check
   cargo clippy -- -D warnings
   cargo test