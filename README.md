# Project Statistik dan Probabilitas: Pendugaan Parameter Waktu Pelayanan

Project ini mengimplementasikan **Pendugaan Parameter Rata-Rata ($\mu$) dan Variansi ($\sigma^2$)** untuk waktu pelayanan antrean kasir gerai makanan cepat saji (atau waktu tunggu penjemputan ojek online) pada jam makan siang.

> **Catatan Data:** File `data/data_antrean_kasir.csv` saat ini berisi **40 data contoh (simulasi)** untuk demonstrasi. Anda dapat menggantinya langsung dengan hasil observasi lapangan Anda sendiri.

## Struktur Folder

```text
project/
├── data/
│   └── data_antrean_kasir.csv   # Data observasi durasi pelayanan (detik)
├── src/
│   └── analisis_pendugaan.py    # Script analisis statistik & generator laporan HTML
├── output/
│   ├── hasil_analisis.json      # Hasil perhitungan lengkap (otomatis dibuat)
│   └── laporan_visual.html      # Laporan visual interaktif dengan grafik SVG
├── LAPORAN_PROJECT.md           # Draf laporan akademik lengkap (Bab 1 - Bab 5)
└── README.md                    # Panduan penggunaan project
```

## Kebutuhan Sistem

- Python 3.10+
- Library: `numpy` dan `scipy`

## Cara Menjalankan

1. Jalankan script analisis dari direktori utama project:
   ```powershell
   python src/analisis_pendugaan.py
   ```
2. Script akan mencetak ringkasan hasil di terminal serta menghasilkan:
   - `output/hasil_analisis.json`
   - `output/laporan_visual.html` (buka file ini di browser untuk melihat grafik histogram, kurva normal, kurva Chi-Square, dan tabel selang kepercayaan).

## Cara Menggunakan Data Lapangan Anda Sendiri

1. Siapkan file CSV dengan kolom durasi (misalnya `durasi_detik`), atau edit langsung `data/data_antrean_kasir.csv`.
2. Jalankan ulang script dengan argumen `--input` dan `--column` jika nama file atau kolom berbeda:
   ```powershell
   python src/analisis_pendugaan.py --input data/data_ojol.csv --column waktu_tunggu_detik
   ```
3. Perbarui angka-angka pada `LAPORAN_PROJECT.md` sesuai output terbaru.
