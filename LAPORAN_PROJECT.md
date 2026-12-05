# Laporan Project Statistik dan Probabilitas
## Estimasi Waktu Pelayanan Antrean Kasir Gerai Makanan Cepat Saji Menggunakan Pendugaan Rata-Rata ($t$-Student) dan Variansi (Chi-Square)

> **Catatan:** Perhitungan pada laporan ini menggunakan dataset contoh/simulasi (`data/data_antrean_kasir.csv`, $n = 40$). Jika Anda mengganti data dengan hasil observasi lapangan, jalankan ulang `python src/analisis_pendugaan.py` dan sesuaikan angka pada Bab 4 dan Bab 5.

---

## BAB 1: Pendahuluan

### 1.1 Latar Belakang
Kualitas pelayanan pada gerai makanan cepat saji sangat bergantung pada dua aspek utama waktu pelayanan di kasir: **kecepatan** dan **konsistensi**. Pelanggan tidak hanya menginginkan rata-rata waktu layanan yang singkat, tetapi juga variasi waktu layanan yang kecil agar waktu tunggu lebih dapat diprediksi. Pada jam sibuk seperti jam makan siang (11.30–13.30), beban antrean meningkat sehingga perlu dilakukan pendugaan parameter populasi—baik rata-rata ($\mu$) maupun variansi ($\sigma^2$)—berdasarkan data sampel observasi langsung.

### 1.2 Rumusan Masalah
1. Berapakah estimasi titik dan selang kepercayaan rata-rata waktu pelayanan kasir ($\mu$) pada jam makan siang?
2. Berapakah estimasi titik dan selang kepercayaan variansi ($\sigma^2$) serta simpangan baku ($\sigma$) waktu pelayanan kasir menggunakan distribusi Chi-Square?
3. Bagaimana tingkat kecepatan dan konsistensi layanan berdasarkan hasil pendugaan parameter tersebut?

### 1.3 Tujuan Project
1. Menduga parameter rata-rata waktu pelayanan ($\mu$) menggunakan distribusi $t$-Student.
2. Menduga parameter variansi ($\sigma^2$) dan simpangan baku ($\sigma$) waktu pelayanan menggunakan distribusi Chi-Square ($\chi^2$).
3. Mengevaluasi konsistensi pelayanan kasir pada jam makan siang.

---

## BAB 2: Landasan Teori

### 2.1 Pendugaan Titik (*Point Estimation*)
* **Rata-rata sampel ($\bar{x}$)** merupakan penduga tak bias bagi rata-rata populasi ($\mu$):
  $$\bar{x} = \frac{1}{n} \sum_{i=1}^{n} x_i$$
* **Variansi sampel ($s^2$)** merupakan penduga tak bias bagi variansi populasi ($\sigma^2$):
  $$s^2 = \frac{1}{n - 1} \sum_{i=1}^{n} (x_i - \bar{x})^2$$

### 2.2 Selang Kepercayaan Rata-Rata ($\mu$)
Karena variansi populasi ($\sigma^2$) tidak diketahui, selang kepercayaan $(1 - \alpha)100\%$ untuk $\mu$ menggunakan **distribusi $t$-Student** dengan derajat bebas $df = n - 1$:

$$\bar{x} - t_{\alpha/2,\, n-1} \left(\frac{s}{\sqrt{n}}\right) < \mu < \bar{x} + t_{\alpha/2,\, n-1} \left(\frac{s}{\sqrt{n}}\right)$$

### 2.3 Selang Kepercayaan Variansi ($\sigma^2$) dan Simpangan Baku ($\sigma$)
Dengan asumsi data sampel berasal dari populasi yang berdistribusi normal, statistik $\frac{(n - 1)s^2}{\sigma^2}$ mengikuti **distribusi Chi-Square ($\chi^2$)** dengan derajat bebas $df = n - 1$. Selang kepercayaan $(1 - \alpha)100\%$ untuk $\sigma^2$ adalah:

$$\frac{(n - 1)s^2}{\chi^2_{\alpha/2,\, n-1}} < \sigma^2 < \frac{(n - 1)s^2}{\chi^2_{1-\alpha/2,\, n-1}}$$

Sedangkan selang kepercayaan untuk simpangan baku ($\sigma$) diperoleh dengan menarik akar kuadrat dari batas bawah dan batas atas variansi.

---

## BAB 3: Metodologi Pengumpulan dan Pengolahan Data

1. **Objek Pengamatan:** Durasi pelayanan kasir gerai makanan cepat saji (dalam satuan detik), diukur mulai dari pelanggan mulai dilayani di depan kasir hingga pembayaran selesai.
2. **Waktu Pengamatan:** Jam makan siang pukul 11.30–13.30.
3. **Ukuran Sampel:** $n = 40$ transaksi.
4. **Alat Bantu Analisis:** Script Python (`src/analisis_pendugaan.py`) dengan library `numpy` dan `scipy.stats` untuk uji normalitas Shapiro-Wilk, perhitungan selang kepercayaan, serta pembuatan laporan visual (`output/laporan_visual.html`).

---

## BAB 4: Hasil dan Pembahasan

### 4.1 Statistik Deskriptif
Dari $n = 40$ observasi pada `data/data_antrean_kasir.csv`, diperoleh ringkasan berikut:

| Statistik | Nilai |
| :--- | :--- |
| Jumlah Sampel ($n$) | 40 |
| Minimum | 66,00 detik |
| Kuartil 1 ($Q_1$) | 98,25 detik |
| Median | 115,00 detik |
| Kuartil 3 ($Q_3$) | 130,50 detik |
| Maksimum | 165,00 detik |
| Rata-Rata ($\bar{x}$) | 114,90 detik (1,92 menit) |
| Variansi ($s^2$) | 592,35 detik² |
| Simpangan Baku ($s$) | 24,34 detik |
| Koefisien Variasi (CV) | 21,18% |

### 4.2 Uji Prasyarat Normalitas
Uji **Shapiro-Wilk** menghasilkan nilai statistik $W = 0{,}9895$ dengan $p\text{-value} = 0{,}9672$ ($\alpha = 0{,}05$). Karena $p\text{-value} \ge 0{,}05$, data dapat dianggap **berdistribusi normal**, sehingga penggunaan distribusi Chi-Square untuk pendugaan variansi valid secara statistik.

### 4.3 Hasil Pendugaan Selang Kepercayaan

| Tingkat Kepercayaan | Selang Rata-Rata ($\mu$) | Selang Variansi ($\sigma^2$) | Selang Simpangan Baku ($\sigma$) |
| :---: | :---: | :---: | :---: |
| **90%** | [108,42 ; 121,38] detik | [423,32 ; 899,06] detik² | [20,57 ; 29,98] detik |
| **95%** | **[107,12 ; 122,68] detik** | **[397,48 ; 976,63] detik²** | **[19,94 ; 31,25] detik** |
| **99%** | [104,48 ; 125,32] detik | [352,83 ; 1155,32] detik² | [18,78 ; 33,99] detik |

Detail parameter kritis pada tingkat kepercayaan 95% ($df = 39$):
* $t_{0{,}025,\, 39} = 2{,}0227$ dengan *margin of error* $= 7{,}78$ detik.
* $\chi^2_{0{,}975,\, 39} = 23{,}6543$ dan $\chi^2_{0{,}025,\, 39} = 58{,}1201$.

### 4.4 Pembahasan
1. **Kecepatan Layanan:** Pada tingkat kepercayaan 95%, rata-rata waktu pelayanan kasir berada pada kisaran **107,12 detik hingga 122,68 detik** (sekitar **1,79 – 2,04 menit**). Waktu ini tergolong cukup cepat untuk layanan makanan cepat saji pada jam sibuk.
2. **Konsistensi Layanan:** Simpangan baku populasi ($\sigma$) diduga berada antara **19,94 detik hingga 31,25 detik** dengan Koefisien Variasi sebesar **21,18%**. Variasi ini masih tergolong moderat dan wajar, yang umumnya dipengaruhi oleh perbedaan jumlah menu yang dipesan dan metode pembayaran (tunai vs. QRIS/debit).

---

## BAB 5: Kesimpulan dan Saran

### 5.1 Kesimpulan
1. Penduga titik rata-rata waktu pelayanan kasir adalah **114,90 detik**, dengan selang kepercayaan 95% berada di antara **107,12 detik hingga 122,68 detik**.
2. Penduga titik variansi waktu pelayanan adalah **592,35 detik²** ($s = 24{,}34$ detik), dengan selang kepercayaan 95% untuk variansi berada di antara **397,48 hingga 976,63 detik²** dan simpangan baku antara **19,94 hingga 31,25 detik**.
3. Layanan kasir pada jam makan siang sudah cukup cepat dan memiliki konsistensi yang moderat.

### 5.2 Saran
1. Mendorong penggunaan pembayaran nontunai (QRIS) atau *self-order kiosk* untuk transaksi dengan jumlah item banyak agar variansi waktu pelayanan semakin kecil.
2. Menambah sampel observasi di hari kerja vs. akhir pekan untuk melihat apakah terdapat perbedaan konsistensi layanan.
