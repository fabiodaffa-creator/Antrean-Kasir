"""Generator Presentasi PowerPoint Interaktif (12 Slide) untuk Project Pendugaan Parameter.

Membaca hasil analisis dari `output/hasil_analisis.json` dan data mentah dari
`data/data_antrean_kasir.csv`, lalu menyusun presentasi 12 slide lengkap dengan:
- Navigasi interaktif (klik Agenda untuk lompat ke bagian & tombol kembali ke Agenda)
- Penjelasan perhitungan step-by-step (substitusi angka ke rumus)
- Grafik native PowerPoint (Histogram, Perbandingan Selang Kepercayaan, Metode Bayar)
- Cuplikan kode Python penting + speaker notes di setiap slide
"""

from __future__ import annotations

import csv
import json
from collections import defaultdict
from pathlib import Path
from typing import Any

import numpy as np
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

from analisis_pendugaan import load_durations

# Palet warna modern
NAVY = RGBColor(15, 23, 42)          # #0F172A
SLATE_DARK = RGBColor(30, 41, 59)    # #1E293B
SLATE = RGBColor(71, 85, 105)        # #475569
LIGHT_BG = RGBColor(248, 250, 252)   # #F8FAFC
CARD_BG = RGBColor(241, 245, 249)    # #F1F5F9
BORDER = RGBColor(203, 213, 225)     # #CBD5E1
BLUE = RGBColor(37, 99, 235)         # #2563EB
BLUE_SOFT = RGBColor(239, 246, 255)  # #EFF6FF
EMERALD = RGBColor(5, 150, 105)      # #059669
EMERALD_SOFT = RGBColor(236, 253, 245)  # #ECFDF5
AMBER = RGBColor(217, 119, 6)        # #D97706
AMBER_SOFT = RGBColor(255, 251, 235) # #FFFBEB
WHITE = RGBColor(255, 255, 255)
CODE_TEXT = RGBColor(226, 232, 240)  # #E2E8F0

TOTAL_SLIDES = 12


def _set_bg(slide: Any, color: RGBColor) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def _add_header(
    slide: Any,
    title: str,
    tag: str,
    slide_num: int,
    agenda_slide: Any | None = None,
) -> None:
    _set_bg(slide, LIGHT_BG)
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.08))
    bar.fill.solid()
    bar.fill.fore_color.rgb = BLUE
    bar.line.fill.background()

    tb_tag = slide.shapes.add_textbox(Inches(0.6), Inches(0.24), Inches(8.5), Inches(0.28))
    p_tag = tb_tag.text_frame.paragraphs[0]
    p_tag.text = tag.upper()
    p_tag.font.size = Pt(10)
    p_tag.font.bold = True
    p_tag.font.color.rgb = BLUE

    tb_title = slide.shapes.add_textbox(Inches(0.6), Inches(0.48), Inches(10.5), Inches(0.55))
    p_title = tb_title.text_frame.paragraphs[0]
    p_title.text = title
    p_title.font.size = Pt(23)
    p_title.font.bold = True
    p_title.font.color.rgb = NAVY

    # Tombol interaktif kembali ke Agenda
    if agenda_slide is not None:
        nav_btn = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(11.35), Inches(0.32), Inches(1.4), Inches(0.38)
        )
        nav_btn.adjustments[0] = 0.2
        nav_btn.fill.solid()
        nav_btn.fill.fore_color.rgb = BLUE_SOFT
        nav_btn.line.color.rgb = BLUE
        nav_btn.line.width = Pt(1)
        p_nav = nav_btn.text_frame.paragraphs[0]
        p_nav.text = "⌂ Agenda"
        p_nav.alignment = PP_ALIGN.CENTER
        p_nav.font.size = Pt(11)
        p_nav.font.bold = True
        p_nav.font.color.rgb = BLUE
        nav_btn.click_action.target_slide = agenda_slide

    tb_num = slide.shapes.add_textbox(Inches(12.0), Inches(7.05), Inches(0.9), Inches(0.3))
    p_num = tb_num.text_frame.paragraphs[0]
    p_num.text = f"{slide_num} / {TOTAL_SLIDES}"
    p_num.alignment = PP_ALIGN.RIGHT
    p_num.font.size = Pt(10)
    p_num.font.color.rgb = SLATE


def _add_card(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    title: str,
    bullets: list[str],
    bg: RGBColor = CARD_BG,
    accent: RGBColor = BLUE,
    font_size: int = 12.5,
) -> Any:
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.adjustments[0] = 0.04
    shape.fill.solid()
    shape.fill.fore_color.rgb = bg
    shape.line.color.rgb = BORDER
    shape.line.width = Pt(1)

    tf = shape.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.22)
    tf.margin_right = Inches(0.22)
    tf.margin_top = Inches(0.16)
    tf.margin_bottom = Inches(0.14)

    p0 = tf.paragraphs[0]
    p0.text = title
    p0.font.size = Pt(14.5)
    p0.font.bold = True
    p0.font.color.rgb = accent
    p0.space_after = Pt(7)

    for item in bullets:
        p = tf.add_paragraph()
        p.text = f"• {item}"
        p.font.size = Pt(font_size)
        p.font.color.rgb = SLATE_DARK
        p.space_after = Pt(5)
    return shape


def _add_kpi_card(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    label: str,
    value: str,
    sub: str,
    accent: RGBColor = BLUE,
) -> None:
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.adjustments[0] = 0.06
    shape.fill.solid()
    shape.fill.fore_color.rgb = WHITE
    shape.line.color.rgb = BORDER
    shape.line.width = Pt(1)

    tf = shape.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.18)
    tf.margin_right = Inches(0.18)
    tf.margin_top = Inches(0.14)

    p0 = tf.paragraphs[0]
    p0.text = label
    p0.font.size = Pt(11)
    p0.font.bold = True
    p0.font.color.rgb = SLATE
    p0.space_after = Pt(4)

    p1 = tf.add_paragraph()
    p1.text = value
    p1.font.size = Pt(22)
    p1.font.bold = True
    p1.font.color.rgb = accent
    p1.space_after = Pt(2)

    p2 = tf.add_paragraph()
    p2.text = sub
    p2.font.size = Pt(10.5)
    p2.font.color.rgb = SLATE


def _add_code_block(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    caption: str,
    code: str,
) -> None:
    box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    box.adjustments[0] = 0.04
    box.fill.solid()
    box.fill.fore_color.rgb = SLATE_DARK
    box.line.color.rgb = NAVY

    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.22)
    tf.margin_right = Inches(0.22)
    tf.margin_top = Inches(0.15)

    p0 = tf.paragraphs[0]
    p0.text = caption
    p0.font.size = Pt(10.5)
    p0.font.bold = True
    p0.font.color.rgb = RGBColor(96, 165, 250)
    p0.space_after = Pt(7)

    for line in code.strip().splitlines():
        p = tf.add_paragraph()
        p.text = line
        p.font.name = "Consolas"
        p.font.size = Pt(12)
        p.font.color.rgb = CODE_TEXT
        p.space_after = Pt(3)


def _set_notes(slide: Any, text: str) -> None:
    slide.notes_slide.notes_text_frame.text = text.strip()


def _load_payment_breakdown(csv_path: Path) -> dict[str, dict[str, float]]:
    groups: dict[str, list[float]] = defaultdict(list)
    with csv_path.open("r", encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            method = (row.get("metode_bayar") or "Lainnya").strip()
            val = float(row["durasi_detik"])
            groups[method].append(val)

    summary: dict[str, dict[str, float]] = {}
    for method, vals in groups.items():
        arr = np.array(vals, dtype=float)
        summary[method] = {
            "n": int(arr.size),
            "mean": float(np.mean(arr)),
            "std": float(np.std(arr, ddof=1)) if arr.size > 1 else 0.0,
        }
    return summary


def build_presentation(
    results_path: Path = Path("output/hasil_analisis.json"),
    csv_path: Path = Path("data/data_antrean_kasir.csv"),
    output_pptx: Path = Path("output/Presentasi_Pendugaan_Parameter.pptx"),
) -> None:
    results = json.loads(results_path.read_text(encoding="utf-8"))
    data = load_durations(csv_path, column=results["column"])
    payment_stats = _load_payment_breakdown(csv_path)

    desc = results["descriptive"]
    norm = results["normality"]
    ci90 = results["confidence_intervals"]["90%"]
    ci95 = results["confidence_intervals"]["95%"]
    ci99 = results["confidence_intervals"]["99%"]
    m95 = ci95["mean"]
    v95 = ci95["variance"]

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # Pre-create 12 slides so interactive hyperlinks can target any slide
    slides = [prs.slides.add_slide(blank) for _ in range(TOTAL_SLIDES)]
    s1, s2, s3, s4, s5, s6, s7, s8, s9, s10, s11, s12 = slides

    # ------------------------------------------------------------------
    # SLIDE 1: JUDUL
    # ------------------------------------------------------------------
    _set_bg(s1, NAVY)
    accent_bar = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.9), Inches(1.45), Inches(1.2), Inches(0.08))
    accent_bar.fill.solid()
    accent_bar.fill.fore_color.rgb = BLUE
    accent_bar.line.fill.background()

    tb = s1.shapes.add_textbox(Inches(0.9), Inches(1.7), Inches(11.4), Inches(2.5))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "Estimasi Waktu Pelayanan Antrean Kasir\nGerai Makanan Cepat Saji"
    p.font.size = Pt(38)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.space_after = Pt(14)

    p2 = tf.add_paragraph()
    p2.text = "Pendugaan Parameter Rata-Rata (μ) dengan Distribusi t-Student dan Variansi (σ²) dengan Distribusi Chi-Square (χ²)"
    p2.font.size = Pt(18)
    p2.font.color.rgb = RGBColor(148, 163, 184)

    start_btn = s1.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.9), Inches(4.5), Inches(2.8), Inches(0.55)
    )
    start_btn.adjustments[0] = 0.25
    start_btn.fill.solid()
    start_btn.fill.fore_color.rgb = BLUE
    start_btn.line.fill.background()
    ps = start_btn.text_frame.paragraphs[0]
    ps.text = "Buka Agenda Interaktif  →"
    ps.alignment = PP_ALIGN.CENTER
    ps.font.size = Pt(14)
    ps.font.bold = True
    ps.font.color.rgb = WHITE
    start_btn.click_action.target_slide = s2

    meta = s1.shapes.add_textbox(Inches(0.9), Inches(5.6), Inches(10.5), Inches(1.1))
    mtf = meta.text_frame
    mp1 = mtf.paragraphs[0]
    mp1.text = "Mata Kuliah: Statistik dan Probabilitas"
    mp1.font.size = Pt(15)
    mp1.font.bold = True
    mp1.font.color.rgb = RGBColor(96, 165, 250)
    mp2 = mtf.add_paragraph()
    mp2.text = "Disusun oleh: [Nama Anda / NIM]  •  Python (NumPy & SciPy)"
    mp2.font.size = Pt(14)
    mp2.font.color.rgb = RGBColor(203, 213, 225)
    _set_notes(s1, "Selamat pagi/siang. Hari ini saya mempresentasikan project pendugaan parameter waktu pelayanan kasir.")

    # ------------------------------------------------------------------
    # SLIDE 2: AGENDA INTERAKTIF (CLICKABLE NAVIGATION)
    # ------------------------------------------------------------------
    _add_header(s2, "Agenda Presentasi (Klik Kartu untuk Lompat ke Bagian)", "Navigasi Interaktif", 2)

    agenda_items = [
        ("01 • Latar Belakang", "Mengapa rata-rata & variansi sama-sama penting?", s3, BLUE, BLUE_SOFT),
        ("02 • Metodologi & Kode", "Definisi pengukuran, sampling, & alur Python", s4, EMERALD, EMERALD_SOFT),
        ("03 • Eksplorasi & Normalitas", "Statistik deskriptif, histogram, & uji Shapiro-Wilk", s5, BLUE, BLUE_SOFT),
        ("04 • Pendugaan μ (t-Student)", "Rumus, substitusi angka, & kode Python", s7, EMERALD, EMERALD_SOFT),
        ("05 • Pendugaan σ² (Chi-Square)", "Sifat tak simetris, perhitungan, & kode Python", s8, BLUE, BLUE_SOFT),
        ("06 • Evaluasi, Kesimpulan & Q&A", "Perbandingan CI, metode bayar, & tanya jawab", s9, AMBER, AMBER_SOFT),
    ]
    for idx, (atitle, adesc, target, acc, bgc) in enumerate(agenda_items):
        col = idx % 2
        row = idx // 2
        left = 0.6 + col * 6.2
        top = 1.45 + row * 1.8
        card = _add_card(s2, left, top, 5.9, 1.55, atitle, [adesc], bg=bgc, accent=acc, font_size=13)
        card.click_action.target_slide = target

    _set_notes(s2, "Berikut alur pembahasan kita hari ini. Setiap kartu di slide ini bisa diklik untuk langsung menuju bagian terkait.")

    # ------------------------------------------------------------------
    # SLIDE 3: LATAR BELAKANG — KECEPATAN VS KONSISTENSI
    # ------------------------------------------------------------------
    _add_header(s3, "Latar Belakang: Kecepatan (μ) vs. Konsistensi (σ²)", "01 • Pendahuluan", 3, s2)
    _add_card(
        s3, 0.6, 1.35, 5.9, 2.75,
        "Mengapa Mengukur Dua Parameter?",
        [
            "Rata-rata (μ) mengukur kecepatan layanan secara umum.",
            "Variansi (σ²) & simpangan baku (σ) mengukur kestabilan/konsistensi waktu pelayanan.",
            "Fokus pada jam makan siang (11.30–13.30) karena beban antrean tertinggi.",
        ],
        bg=BLUE_SOFT,
        accent=BLUE,
    )
    _add_card(
        s3, 6.8, 1.35, 5.9, 2.75,
        "Analogi Sederhana di Lapangan",
        [
            "Kasir A: rata-rata 2 menit, selalu antara 1,8–2,2 menit (konsisten).",
            "Kasir B: rata-rata 2 menit, tapi kadang 30 detik, kadang 5 menit (tidak konsisten).",
            "Pelanggan lebih nyaman pada layanan yang konsisten dan mudah diprediksi.",
        ],
        bg=EMERALD_SOFT,
        accent=EMERALD,
    )
    _add_card(
        s3, 0.6, 4.35, 12.1, 2.25,
        "Rumusan Masalah Project",
        [
            "Berapa estimasi selang kepercayaan 95% untuk rata-rata waktu pelayanan kasir (μ)?",
            "Berapa estimasi selang kepercayaan 95% untuk variansi (σ²) dan simpangan baku (σ) waktu pelayanan?",
            "Apakah layanan kasir pada jam makan siang sudah cepat dan konsisten?",
        ],
    )
    _set_notes(s3, "Rata-rata saja belum cukup menggambarkan kualitas antrean. Dengan menghitung variansi, kita tahu seberapa stabil pelayanan kasir.")

    # ------------------------------------------------------------------
    # SLIDE 4: METODOLOGI & ALUR PROGRAM
    # ------------------------------------------------------------------
    _add_header(s4, "Metodologi Pengumpulan Data & Alur Script", "02 • Metodologi", 4, s2)
    _add_card(
        s4, 0.6, 1.35, 5.9, 5.25,
        "Aturan Pengukuran (Definisi Operasional)",
        [
            "Objek: Antrean kasir gerai makanan cepat saji.",
            "Mulai ukur: Saat pelanggan mulai dilayani di depan kasir.",
            "Selesai ukur: Saat pembayaran selesai dan struk keluar.",
            "Satuan: Detik (menggunakan stopwatch agar presisi).",
            f"Sampel: n = {desc['n']} transaksi pada jam makan siang (11.30–13.30).",
            "Data dicatat beserta metode bayar (QRIS, Tunai, Debit).",
        ],
    )
    _add_code_block(
        s4, 6.8, 1.35, 5.9, 2.65,
        "ARSITEKTUR OTOMATISASI (src/analisis_pendugaan.py)",
        "data/data_antrean_kasir.csv\n"
        "  ├──▶ load_durations()         # Validasi & baca CSV\n"
        "  ├──▶ test_normality()         # Uji Shapiro-Wilk\n"
        "  ├──▶ estimate_mean_ci()       # Selang t-Student\n"
        "  ├──▶ estimate_variance_ci()   # Selang Chi-Square\n"
        "  └──▶ Output: JSON, HTML Visual, & PPTX",
    )
    _add_card(
        s4, 6.8, 4.25, 5.9, 2.35,
        "Reusability untuk Kasus Lain",
        [
            "Script mendukung argumen --input dan --column.",
            "Dapat langsung dipakai untuk data waktu tunggu penjemputan Ojek Online tanpa ubah kode.",
        ],
        bg=BLUE_SOFT,
        accent=BLUE,
    )
    _set_notes(s4, "Pengukuran dilakukan secara konsisten dalam detik. Script Python memvalidasi data CSV dan menghitung seluruh statistik secara otomatis.")

    # ------------------------------------------------------------------
    # SLIDE 5: STATISTIK DESKRIPTIF & HISTOGRAM
    # ------------------------------------------------------------------
    _add_header(s5, "Eksplorasi Data & Statistik Deskriptif (n = 40)", "03 • Eksplorasi Data", 5, s2)

    _add_kpi_card(s5, 0.6, 1.3, 2.8, 1.25, "Rata-Rata (x̄)", f"{desc['mean']:.2f} s", f"≈ {desc['mean']/60:.2f} menit", BLUE)
    _add_kpi_card(s5, 3.6, 1.3, 2.8, 1.25, "Simpangan Baku (s)", f"{desc['std_dev']:.2f} s", f"Variansi s² = {desc['variance']:.2f}", EMERALD)
    _add_kpi_card(s5, 0.6, 2.75, 2.8, 1.25, "Median", f"{desc['median']:.2f} s", f"Min {desc['min']:.0f}s  •  Max {desc['max']:.0f}s", SLATE_DARK)
    _add_kpi_card(s5, 3.6, 2.75, 2.8, 1.25, "Koef. Variasi (CV)", f"{desc['cv_percent']:.2f}%", "Rasio s / x̄ (konsistensi)", AMBER)

    _add_card(
        s5, 0.6, 4.2, 5.8, 2.4,
        "Pembacaan Awal Distribusi",
        [
            f"Nilai rata-rata ({desc['mean']:.2f}s) dan median ({desc['median']:.2f}s) hampir sama → distribusi simetris.",
            f"Rentang kuartil (IQR) = {desc['iqr']:.2f} detik (Q1 = {desc['q1']:.2f}s, Q3 = {desc['q3']:.2f}s).",
        ],
    )

    counts, edges = np.histogram(data, bins=7)
    chart_data = CategoryChartData()
    chart_data.categories = [f"{int(edges[i])}-{int(edges[i+1])}s" for i in range(len(counts))]
    chart_data.add_series("Frekuensi", tuple(int(c) for c in counts))
    ch_shape = s5.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(6.65), Inches(1.3), Inches(6.05), Inches(5.3), chart_data
    )
    ch = ch_shape.chart
    ch.has_legend = False
    ch.has_title = True
    ch.chart_title.text_frame.text = "Histogram Durasi Pelayanan Kasir (detik)"
    ch.chart_title.text_frame.paragraphs[0].font.size = Pt(14)
    _set_notes(s5, f"Dari 40 transaksi, rata-rata waktu pelayanan 114,90 detik atau hampir 2 menit, dengan simpangan baku 24,34 detik. Histogram menunjukkan bentuk simetris menyerupai lonceng.")

    # ------------------------------------------------------------------
    # SLIDE 6: UJI PRASYARAT NORMALITAS (SHAPIRO-WILK)
    # ------------------------------------------------------------------
    _add_header(s6, "Uji Prasyarat Normalitas (Shapiro-Wilk)", "03 • Uji Asumsi", 6, s2)
    _add_card(
        s6, 0.6, 1.35, 5.9, 5.25,
        "Mengapa Harus Cek Normalitas?",
        [
            "Pendugaan rata-rata (t) cukup tahan pada n ≥ 30, TETAPI pendugaan variansi (Chi-Square) sangat sensitif terhadap asumsi normalitas.",
            "Hipotesis: H₀ = Data berdistribusi normal.",
            f"Hasil Uji Shapiro-Wilk: W = {norm['statistic']:.4f}",
            f"p-value = {norm['p_value']:.4f} (jauh di atas α = 0,05).",
            "Kesimpulan: Gagal tolak H₀ → Data Normal, metode Chi-Square valid digunakan.",
            f"Skewness = {norm['skewness']:.3f} (mendekati 0).",
        ],
        bg=EMERALD_SOFT,
        accent=EMERALD,
    )
    _add_code_block(
        s6, 6.8, 1.35, 5.9, 3.1,
        "IMPLEMENTASI PYTHON — test_normality()",
        "shapiro_stat, shapiro_p = stats.shapiro(data)\n"
        "skewness = stats.skew(data, bias=False)\n"
        "is_normal = bool(shapiro_p >= 0.05)\n\n"
        f"# Output: W={norm['statistic']:.4f}, p={norm['p_value']:.4f}\n"
        "# is_normal = True",
    )
    _add_card(
        s6, 6.8, 4.7, 5.9, 1.9,
        "Apa Jika Data Tidak Normal?",
        [
            "Jika di lapangan p-value < 0,05, cek apakah ada outlier ekstrem atau lakukan transformasi logaritma sebelum memakai Chi-Square.",
        ],
        bg=AMBER_SOFT,
        accent=AMBER,
    )
    _set_notes(s6, "Ini poin penting yang sering ditanyakan dosen: sebelum memakai Chi-Square untuk variansi, kita buktikan dulu datanya normal lewat Shapiro-Wilk.")

    # ------------------------------------------------------------------
    # SLIDE 7: PENDUGAAN RATA-RATA (t-STUDENT) STEP-BY-STEP
    # ------------------------------------------------------------------
    _add_header(s7, "Pendugaan Rata-Rata (μ) — Langkah Perhitungan", "04 • Distribusi t-Student", 7, s2)
    _add_card(
        s7, 0.6, 1.35, 6.0, 5.25,
        "Substitusi Angka Step-by-Step (Kepercayaan 95%)",
        [
            "1. Alasan pakai t-Student: σ populasi tidak diketahui.",
            f"2. Derajat bebas: df = n - 1 = {m95['df']}",
            f"3. Standard Error: SE = s / √n = {desc['std_dev']:.2f} / √40 = {m95['std_error']:.2f} detik",
            f"4. Nilai kritis: t(0,025; {m95['df']}) = {m95['t_critical']:.4f}",
            f"5. Margin of Error: ME = {m95['t_critical']:.4f} × {m95['std_error']:.2f} = {m95['margin_of_error']:.2f} detik",
            f"6. Selang 95%: {desc['mean']:.2f} ± {m95['margin_of_error']:.2f} → [{m95['lower']:.2f} ; {m95['upper']:.2f}] detik",
        ],
        bg=BLUE_SOFT,
        accent=BLUE,
    )
    _add_code_block(
        s7, 6.9, 1.35, 5.8, 3.25,
        "KODE PYTHON — estimate_mean_ci()",
        "df = n - 1\n"
        "se = np.std(data, ddof=1) / math.sqrt(n)\n"
        "t_crit = stats.t.ppf(1.0 - alpha / 2.0, df=df)\n"
        "margin_of_error = t_crit * se\n"
        "lower = mean - margin_of_error\n"
        "upper = mean + margin_of_error",
    )
    _add_card(
        s7, 6.9, 4.85, 5.8, 1.75,
        "Interpretasi Praktis",
        [
            f"Kita yakin 95% rata-rata waktu pelayanan kasir sebenarnya berada di antara {m95['lower']/60:.2f} hingga {m95['upper']/60:.2f} menit.",
        ],
    )
    _set_notes(s7, "Berikut langkah perhitungannya secara manual maupun di Python. Perhatikan ddof=1 pada np.std agar pembaginya n-1.")

    # ------------------------------------------------------------------
    # SLIDE 8: PENDUGAAN VARIANSI (CHI-SQUARE) STEP-BY-STEP
    # ------------------------------------------------------------------
    _add_header(s8, "Pendugaan Variansi (σ²) — Langkah Perhitungan", "05 • Distribusi Chi-Square", 8, s2)
    _add_card(
        s8, 0.6, 1.35, 6.0, 5.25,
        "Substitusi Angka Step-by-Step (Kepercayaan 95%)",
        [
            f"1. Pembilang: (n - 1) × s² = 39 × {desc['variance']:.2f} = {39 * desc['variance']:.2f}",
            f"2. Nilai kritis kiri (α/2 = 0,025): χ²_L = {v95['chi2_left']:.4f}",
            f"3. Nilai kritis kanan (1-α/2 = 0,975): χ²_R = {v95['chi2_right']:.4f}",
            f"4. Batas bawah σ² = {39 * desc['variance']:.2f} / {v95['chi2_right']:.4f} = {v95['var_lower']:.2f} detik²",
            f"5. Batas atas σ² = {39 * desc['variance']:.2f} / {v95['chi2_left']:.4f} = {v95['var_upper']:.2f} detik²",
            f"6. Tarik akar → Selang σ: [{v95['std_lower']:.2f} ; {v95['std_upper']:.2f}] detik",
        ],
        bg=EMERALD_SOFT,
        accent=EMERALD,
    )
    _add_code_block(
        s8, 6.9, 1.35, 5.8, 3.25,
        "KODE PYTHON — estimate_variance_ci()",
        "df = n - 1\n"
        "var_sample = np.var(data, ddof=1)\n"
        "chi2_right = stats.chi2.ppf(1.0 - alpha / 2.0, df=df)\n"
        "chi2_left = stats.chi2.ppf(alpha / 2.0, df=df)\n\n"
        "var_lower = (df * var_sample) / chi2_right\n"
        "var_upper = (df * var_sample) / chi2_left",
    )
    _add_card(
        s8, 6.9, 4.85, 5.8, 1.75,
        "Kenapa χ²_right Membagi Batas Bawah?",
        [
            "Karena pembagi yang lebih besar menghasilkan angka yang lebih kecil. Distribusi χ² miring ke kanan (tidak simetris).",
        ],
    )
    _set_notes(s8, "Perhatikan bahwa nilai kritis Chi-Square sebelah kanan (58,12) dipakai untuk mencari batas bawah variansi, dan sebelah kiri (23,65) untuk batas atas.")

    # ------------------------------------------------------------------
    # SLIDE 9: PERBANDINGAN SELANG KEPERCAYAAN (90%, 95%, 99%)
    # ------------------------------------------------------------------
    _add_header(s9, "Perbandingan Tingkat Kepercayaan (90%, 95%, 99%)", "06 • Sensitivitas Estimasi", 9, s2)

    tbl_shape = s9.shapes.add_table(4, 4, Inches(0.6), Inches(1.35), Inches(12.1), Inches(2.2))
    tbl = tbl_shape.table
    headers = ["Tingkat Kepercayaan", "Selang Rata-Rata (μ)", "Selang Variansi (σ²)", "Selang Simpangan Baku (σ)"]
    trows = [
        [
            "90%",
            f"[{ci90['mean']['lower']:.2f} ; {ci90['mean']['upper']:.2f}] s",
            f"[{ci90['variance']['var_lower']:.2f} ; {ci90['variance']['var_upper']:.2f}] s²",
            f"[{ci90['variance']['std_lower']:.2f} ; {ci90['variance']['std_upper']:.2f}] s",
        ],
        [
            "95% (Standar)",
            f"[{m95['lower']:.2f} ; {m95['upper']:.2f}] s",
            f"[{v95['var_lower']:.2f} ; {v95['var_upper']:.2f}] s²",
            f"[{v95['std_lower']:.2f} ; {v95['std_upper']:.2f}] s",
        ],
        [
            "99%",
            f"[{ci99['mean']['lower']:.2f} ; {ci99['mean']['upper']:.2f}] s",
            f"[{ci99['variance']['var_lower']:.2f} ; {ci99['variance']['var_upper']:.2f}] s²",
            f"[{ci99['variance']['std_lower']:.2f} ; {ci99['variance']['std_upper']:.2f}] s",
        ],
    ]
    for c_i, h in enumerate(headers):
        cell = tbl.cell(0, c_i)
        cell.fill.solid()
        cell.fill.fore_color.rgb = NAVY
        p = cell.text_frame.paragraphs[0]
        p.text = h
        p.font.size = Pt(12.5)
        p.font.bold = True
        p.font.color.rgb = WHITE
    for r_i, rv in enumerate(trows, start=1):
        for c_i, val in enumerate(rv):
            cell = tbl.cell(r_i, c_i)
            cell.fill.solid()
            cell.fill.fore_color.rgb = BLUE_SOFT if r_i == 2 else WHITE
            p = cell.text_frame.paragraphs[0]
            p.text = val
            p.font.size = Pt(12.5)
            p.font.bold = (r_i == 2)
            p.font.color.rgb = SLATE_DARK

    # Grafik perbandingan batas bawah & atas simpangan baku
    ci_chart_data = CategoryChartData()
    ci_chart_data.categories = ["90%", "95%", "99%"]
    ci_chart_data.add_series(
        "Batas Bawah σ (detik)",
        (ci90["variance"]["std_lower"], v95["std_lower"], ci99["variance"]["std_lower"]),
    )
    ci_chart_data.add_series(
        "Batas Atas σ (detik)",
        (ci90["variance"]["std_upper"], v95["std_upper"], ci99["variance"]["std_upper"]),
    )
    ci_ch_shape = s9.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(3.8), Inches(7.2), Inches(3.0), ci_chart_data
    )
    ci_ch = ci_ch_shape.chart
    ci_ch.has_title = True
    ci_ch.chart_title.text_frame.text = "Perbandingan Batas Selang Simpangan Baku (σ)"
    ci_ch.chart_title.text_frame.paragraphs[0].font.size = Pt(12.5)

    _add_card(
        s9, 8.05, 3.8, 4.65, 3.0,
        "Trade-Off Kepercayaan vs. Presisi",
        [
            "Semakin tinggi tingkat kepercayaan (90% → 99%), semakin lebar interval estimasinya.",
            "95% dipilih sebagai kompromi terbaik antara kepastian dan ketajaman rentang.",
        ],
        bg=BLUE_SOFT,
        accent=BLUE,
    )
    _set_notes(s9, "Grafik ini memperjelas konsep trade-off: saat kita ingin lebih yakin 99%, rentang estimasinya otomatis melebar.")

    # ------------------------------------------------------------------
    # SLIDE 10: ANALISIS BERDASARKAN METODE PEMBAYARAN
    # ------------------------------------------------------------------
    _add_header(s10, "Insight Tambahan: Pengaruh Metode Pembayaran", "06 • Analisis Konsistensi", 10, s2)

    methods = sorted(payment_stats.keys(), key=lambda k: payment_stats[k]["mean"])
    m_chart_data = CategoryChartData()
    m_chart_data.categories = [f"{m} (n={payment_stats[m]['n']})" for m in methods]
    m_chart_data.add_series("Rata-Rata Durasi (detik)", tuple(round(payment_stats[m]["mean"], 2) for m in methods))
    m_chart_data.add_series("Simpangan Baku (detik)", tuple(round(payment_stats[m]["std"], 2) for m in methods))

    m_ch_shape = s10.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(1.35), Inches(6.9), Inches(5.3), m_chart_data
    )
    m_ch = m_ch_shape.chart
    m_ch.has_title = True
    m_ch.chart_title.text_frame.text = "Rata-Rata & Simpangan Baku per Metode Bayar"
    m_ch.chart_title.text_frame.paragraphs[0].font.size = Pt(13.5)

    breakdown_bullets = [
        f"{m}: rata-rata {payment_stats[m]['mean']:.1f}s, std {payment_stats[m]['std']:.1f}s (n={payment_stats[m]['n']})"
        for m in methods
    ]
    _add_card(
        s10, 7.75, 1.35, 4.95, 2.7,
        "Ringkasan per Metode Bayar",
        breakdown_bullets,
        bg=EMERALD_SOFT,
        accent=EMERALD,
    )
    _add_card(
        s10, 7.75, 4.3, 4.95, 2.35,
        "Mengapa Variansi Terjadi?",
        [
            "Transaksi QRIS cenderung lebih cepat dan stabil dibanding Debit yang butuh proses PIN/mesin EDC.",
            "Jumlah item pesanan juga ikut memperlebar variasi waktu pelayanan.",
        ],
    )
    _set_notes(s10, "Jika dipecah berdasarkan metode pembayaran, kita bisa melihat langsung salah satu sumber variansi layanan kasir.")

    # ------------------------------------------------------------------
    # SLIDE 11: KESIMPULAN & REKOMENDASI
    # ------------------------------------------------------------------
    _add_header(s11, "Kesimpulan & Rekomendasi Operasional", "07 • Kesimpulan", 11, s2)
    _add_card(
        s11, 0.6, 1.35, 12.1, 2.65,
        "Kesimpulan Statistik",
        [
            f"Dengan tingkat kepercayaan 95%, rata-rata waktu pelayanan kasir (μ) berada di antara {m95['lower']:.2f} – {m95['upper']:.2f} detik (≈ {m95['lower']/60:.2f} – {m95['upper']/60:.2f} menit).",
            f"Dengan tingkat kepercayaan 95%, variansi (σ²) berada di antara {v95['var_lower']:.2f} – {v95['var_upper']:.2f} detik², atau simpangan baku (σ) antara {v95['std_lower']:.2f} – {v95['std_upper']:.2f} detik.",
            f"Data memenuhi asumsi normalitas (Shapiro-Wilk p = {norm['p_value']:.4f}), sehingga pendugaan Chi-Square valid.",
        ],
        bg=BLUE_SOFT,
        accent=BLUE,
    )
    _add_card(
        s11, 0.6, 4.25, 12.1, 2.4,
        "Rekomendasi untuk Pengelola Gerai",
        [
            "Dorong penggunaan pembayaran QRIS / cashless cepat untuk menekan variansi waktu transaksi.",
            "Pisahkan antrean pesanan kecil (minuman/snack) dan pesanan paket besar pada jam makan siang.",
            "Lakukan pemantauan berkala menggunakan script Python ini di hari kerja vs akhir pekan.",
        ],
        bg=EMERALD_SOFT,
        accent=EMERALD,
    )
    _set_notes(s11, "Kesimpulannya, layanan kasir sudah cukup cepat dengan konsistensi moderat, dan penggunaan QRIS serta pemisahan antrean bisa menekan variansi lebih jauh.")

    # ------------------------------------------------------------------
    # SLIDE 12: Q&A & ANTISIPASI PERTANYAAN DOSEN
    # ------------------------------------------------------------------
    _add_header(s12, "Sesi Tanya Jawab & Antisipasi Pertanyaan", "08 • Q&A", 12, s2)
    _add_card(
        s12, 0.6, 1.35, 5.9, 2.55,
        "Q1: Kenapa pakai t-Student padahal n = 40 ≥ 30?",
        [
            "Karena variansi populasi (σ²) tidak diketahui. Secara teoritis t-Student tetap lebih tepat, meski pada n ≥ 30 nilainya sudah mendekati distribusi Z.",
        ],
        bg=BLUE_SOFT,
        accent=BLUE,
    )
    _add_card(
        s12, 6.8, 1.35, 5.9, 2.55,
        "Q2: Mengapa variansi perlu diakar jadi σ?",
        [
            "Satuan variansi adalah detik² yang sulit dibayangkan. Dengan menarik akar menjadi simpangan baku (σ), satuannya kembali ke detik sehingga mudah dibandingkan dengan rata-rata.",
        ],
        bg=EMERALD_SOFT,
        accent=EMERALD,
    )
    _add_card(
        s12, 0.6, 4.15, 12.1, 2.45,
        "Terima Kasih — Ada Pertanyaan?",
        [
            "Seluruh kode, data observasi, dan laporan visual HTML tersedia di repository project.",
            "Klik '⌂ Agenda' di pojok kanan atas jika ingin kembali meninjau bagian tertentu saat diskusi.",
        ],
        bg=CARD_BG,
        accent=NAVY,
    )
    _set_notes(s12, "Terima kasih atas perhatiannya. Saya membuka sesi tanya jawab, dan kita bisa langsung melompat ke slide terkait lewat tombol Agenda jika ada yang ingin didiskusikan.")

    output_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output_pptx))
    print(f"PPT interaktif 12 slide berhasil dibuat: {output_pptx}")


if __name__ == "__main__":
    build_presentation()
