"""Analisis Pendugaan Parameter (Rata-Rata & Variansi) Waktu Pelayanan.

Script ini membaca data durasi layanan dari file CSV, melakukan uji prasyarat
normalitas (Shapiro-Wilk), menghitung pendugaan titik dan selang kepercayaan
untuk rata-rata (distribusi t-Student) serta variansi/simpangan baku
(distribusi Chi-Square), lalu mengekspor hasilnya ke JSON dan laporan HTML.
"""

from __future__ import annotations

import argparse
import csv
import json
import math
from pathlib import Path
from typing import Any

import numpy as np
from scipy import stats


def load_durations(csv_path: Path, column: str = "durasi_detik") -> np.ndarray:
    """Membaca kolom durasi numerik dari file CSV."""
    if not csv_path.exists():
        raise FileNotFoundError(f"File data tidak ditemukan: {csv_path}")

    values: list[float] = []
    with csv_path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        if reader.fieldnames is None or column not in reader.fieldnames:
            raise ValueError(
                f"Kolom '{column}' tidak ditemukan di {csv_path}. "
                f"Kolom tersedia: {reader.fieldnames}"
            )
        for row_idx, row in enumerate(reader, start=2):
            raw = (row.get(column) or "").strip()
            if not raw:
                continue
            try:
                val = float(raw)
            except ValueError as exc:
                raise ValueError(
                    f"Nilai non-numerik pada baris {row_idx} kolom '{column}': {raw!r}"
                ) from exc
            if val <= 0:
                raise ValueError(
                    f"Durasi harus > 0 pada baris {row_idx}, ditemukan: {val}"
                )
            values.append(val)

    if len(values) < 2:
        raise ValueError("Minimal diperlukan 2 data observasi untuk menghitung variansi.")

    return np.array(values, dtype=float)


def compute_descriptive_stats(data: np.ndarray) -> dict[str, float]:
    """Menghitung statistik deskriptif sampel."""
    n = int(data.size)
    mean = float(np.mean(data))
    median = float(np.median(data))
    var_sample = float(np.var(data, ddof=1))
    std_sample = float(np.std(data, ddof=1))
    q1, q3 = np.percentile(data, [25, 75])
    cv_percent = (std_sample / mean) * 100.0 if mean != 0 else 0.0

    return {
        "n": n,
        "min": float(np.min(data)),
        "q1": float(q1),
        "median": median,
        "q3": float(q3),
        "max": float(np.max(data)),
        "iqr": float(q3 - q1),
        "mean": mean,
        "variance": var_sample,
        "std_dev": std_sample,
        "cv_percent": float(cv_percent),
    }


def test_normality(data: np.ndarray, alpha: float = 0.05) -> dict[str, Any]:
    """Melakukan uji normalitas Shapiro-Wilk, skewness, dan kurtosis."""
    shapiro_stat, shapiro_p = stats.shapiro(data)
    skewness = float(stats.skew(data, bias=False))
    kurtosis_excess = float(stats.kurtosis(data, bias=False))
    is_normal = bool(shapiro_p >= alpha)

    return {
        "test": "Shapiro-Wilk",
        "statistic": float(shapiro_stat),
        "p_value": float(shapiro_p),
        "alpha": alpha,
        "is_normal": is_normal,
        "skewness": skewness,
        "excess_kurtosis": kurtosis_excess,
    }


def estimate_mean_ci(data: np.ndarray, confidence: float = 0.95) -> dict[str, float]:
    """Menghitung selang kepercayaan rata-rata (mu) menggunakan distribusi t-Student."""
    n = data.size
    df = n - 1
    alpha = 1.0 - confidence
    mean = float(np.mean(data))
    std_sample = float(np.std(data, ddof=1))
    se = std_sample / math.sqrt(n)
    t_crit = float(stats.t.ppf(1.0 - alpha / 2.0, df=df))
    margin_of_error = t_crit * se

    return {
        "confidence": confidence,
        "alpha": alpha,
        "df": df,
        "point_estimate": mean,
        "std_error": float(se),
        "t_critical": t_crit,
        "margin_of_error": float(margin_of_error),
        "lower": float(mean - margin_of_error),
        "upper": float(mean + margin_of_error),
    }


def estimate_variance_ci(data: np.ndarray, confidence: float = 0.95) -> dict[str, float]:
    """Menghitung selang kepercayaan variansi (sigma^2) dan simpangan baku (sigma)
    menggunakan distribusi Chi-Square.
    """
    n = data.size
    df = n - 1
    alpha = 1.0 - confidence
    var_sample = float(np.var(data, ddof=1))
    std_sample = math.sqrt(var_sample)

    # chi2_upper corresponds to right tail (alpha/2), chi2_lower to left tail (1 - alpha/2)
    chi2_right = float(stats.chi2.ppf(1.0 - alpha / 2.0, df=df))
    chi2_left = float(stats.chi2.ppf(alpha / 2.0, df=df))

    var_lower = (df * var_sample) / chi2_right
    var_upper = (df * var_sample) / chi2_left

    return {
        "confidence": confidence,
        "alpha": alpha,
        "df": df,
        "point_estimate_var": var_sample,
        "point_estimate_std": std_sample,
        "chi2_left": chi2_left,
        "chi2_right": chi2_right,
        "var_lower": float(var_lower),
        "var_upper": float(var_upper),
        "std_lower": float(math.sqrt(var_lower)),
        "std_upper": float(math.sqrt(var_upper)),
    }


def _build_histogram_svg(data: np.ndarray, mean: float, std: float) -> str:
    """Membuat SVG histogram distribusi durasi layanan + kurva normal teoretis."""
    width, height = 640, 320
    pad_l, pad_r, pad_t, pad_b = 55, 25, 25, 45
    plot_w = width - pad_l - pad_r
    plot_h = height - pad_t - pad_b

    bins = min(10, max(6, int(round(math.sqrt(data.size)))))
    counts, edges = np.histogram(data, bins=bins)
    x_min, x_max = float(edges[0]), float(edges[-1])
    x_span = max(x_max - x_min, 1.0)
    bin_w = float(edges[1] - edges[0])

    # Scale normal PDF to histogram count scale: pdf * N * bin_width
    xs = np.linspace(x_min, x_max, 120)
    norm_counts = stats.norm.pdf(xs, loc=mean, scale=std) * data.size * bin_w
    y_max = max(float(np.max(counts)), float(np.max(norm_counts))) * 1.15

    def sx(x: float) -> float:
        return pad_l + ((x - x_min) / x_span) * plot_w

    def sy(y: float) -> float:
        return pad_t + plot_h - (y / y_max) * plot_h

    bars = []
    for i, c in enumerate(counts):
        bx = sx(float(edges[i])) + 1.5
        bw = max(sx(float(edges[i + 1])) - sx(float(edges[i])) - 3.0, 2.0)
        by = sy(float(c))
        bh = pad_t + plot_h - by
        bars.append(
            f'<rect x="{bx:.1f}" y="{by:.1f}" width="{bw:.1f}" height="{bh:.1f}" '
            f'fill="#3b82f6" fill-opacity="0.72" rx="3" />'
        )

    curve_pts = " ".join(f"{sx(float(x)):.1f},{sy(float(y)):.1f}" for x, y in zip(xs, norm_counts))
    mean_x = sx(mean)

    x_ticks = []
    for edge in edges[::2]:
        tx = sx(float(edge))
        x_ticks.append(
            f'<text x="{tx:.1f}" y="{height - 16}" text-anchor="middle" '
            f'font-size="11" fill="#475569">{edge:.0f}</text>'
        )

    y_ticks = []
    max_int = int(math.ceil(y_max))
    step = max(1, max_int // 5)
    for yv in range(0, max_int + 1, step):
        yy = sy(float(yv))
        if yy < pad_t:
            continue
        y_ticks.append(
            f'<line x1="{pad_l}" y1="{yy:.1f}" x2="{width - pad_r}" y2="{yy:.1f}" '
            f'stroke="#e2e8f0" stroke-dasharray="3,3" />'
            f'<text x="{pad_l - 8}" y="{yy + 4:.1f}" text-anchor="end" '
            f'font-size="11" fill="#475569">{yv}</text>'
        )

    return f"""
    <svg viewBox="0 0 {width} {height}" width="100%" xmlns="http://www.w3.org/2000/svg">
      {''.join(y_ticks)}
      {''.join(bars)}
      <polyline fill="none" stroke="#ef4444" stroke-width="2.4" points="{curve_pts}" />
      <line x1="{mean_x:.1f}" y1="{pad_t}" x2="{mean_x:.1f}" y2="{pad_t + plot_h}"
            stroke="#0f172a" stroke-width="1.8" stroke-dasharray="5,4" />
      <text x="{mean_x + 6:.1f}" y="{pad_t + 14}" font-size="11" font-weight="600" fill="#0f172a">
        x&#772; = {mean:.1f}s
      </text>
      <line x1="{pad_l}" y1="{pad_t + plot_h}" x2="{width - pad_r}" y2="{pad_t + plot_h}" stroke="#64748b" />
      <line x1="{pad_l}" y1="{pad_t}" x2="{pad_l}" y2="{pad_t + plot_h}" stroke="#64748b" />
      {''.join(x_ticks)}
      <text x="{pad_l + plot_w / 2:.1f}" y="{height - 2}" text-anchor="middle" font-size="11" fill="#334155">
        Durasi Pelayanan (detik)
      </text>
    </svg>
    """


def _build_chi2_svg(df: int, chi2_left: float, chi2_right: float) -> str:
    """Membuat SVG kurva distribusi Chi-Square beserta daerah penerimaan 95%."""
    width, height = 640, 280
    pad_l, pad_r, pad_t, pad_b = 50, 25, 25, 45
    plot_w = width - pad_l - pad_r
    plot_h = height - pad_t - pad_b

    x_min = max(0.0, float(stats.chi2.ppf(0.001, df=df)))
    x_max = float(stats.chi2.ppf(0.999, df=df))
    xs = np.linspace(x_min, x_max, 200)
    ys = stats.chi2.pdf(xs, df=df)
    y_max = float(np.max(ys)) * 1.15

    def sx(x: float) -> float:
        return pad_l + ((x - x_min) / (x_max - x_min)) * plot_w

    def sy(y: float) -> float:
        return pad_t + plot_h - (y / y_max) * plot_h

    mid_mask = (xs >= chi2_left) & (xs <= chi2_right)
    xs_mid = xs[mid_mask]
    ys_mid = ys[mid_mask]

    area_pts = [f"{sx(float(xs_mid[0])):.1f},{sy(0.0):.1f}"]
    area_pts += [f"{sx(float(x)):.1f},{sy(float(y)):.1f}" for x, y in zip(xs_mid, ys_mid)]
    area_pts.append(f"{sx(float(xs_mid[-1])):.1f},{sy(0.0):.1f}")

    curve_pts = " ".join(f"{sx(float(x)):.1f},{sy(float(y)):.1f}" for x, y in zip(xs, ys))
    xl = sx(chi2_left)
    xr = sx(chi2_right)

    return f"""
    <svg viewBox="0 0 {width} {height}" width="100%" xmlns="http://www.w3.org/2000/svg">
      <polygon points="{' '.join(area_pts)}" fill="#10b981" fill-opacity="0.25" />
      <polyline fill="none" stroke="#059669" stroke-width="2.4" points="{curve_pts}" />
      <line x1="{xl:.1f}" y1="{pad_t}" x2="{xl:.1f}" y2="{pad_t + plot_h}" stroke="#047857" stroke-dasharray="4,3" />
      <line x1="{xr:.1f}" y1="{pad_t}" x2="{xr:.1f}" y2="{pad_t + plot_h}" stroke="#047857" stroke-dasharray="4,3" />
      <text x="{xl:.1f}" y="{pad_t + 14}" text-anchor="middle" font-size="11" fill="#065f46">
        &chi;&sup2;_L = {chi2_left:.2f}
      </text>
      <text x="{xr:.1f}" y="{pad_t + 14}" text-anchor="middle" font-size="11" fill="#065f46">
        &chi;&sup2;_R = {chi2_right:.2f}
      </text>
      <line x1="{pad_l}" y1="{pad_t + plot_h}" x2="{width - pad_r}" y2="{pad_t + plot_h}" stroke="#64748b" />
      <text x="{pad_l + plot_w / 2:.1f}" y="{height - 8}" text-anchor="middle" font-size="11" fill="#334155">
        Distribusi Chi-Square (df = {df})
      </text>
    </svg>
    """


def generate_html_report(results: dict[str, Any], data: np.ndarray, output_path: Path) -> None:
    """Menyusun laporan HTML mandiri dengan visualisasi SVG dan interpretasi."""
    desc = results["descriptive"]
    norm = results["normality"]
    ci_95 = results["confidence_intervals"]["95%"]
    mean_ci = ci_95["mean"]
    var_ci = ci_95["variance"]

    hist_svg = _build_histogram_svg(data, desc["mean"], desc["std_dev"])
    chi2_svg = _build_chi2_svg(var_ci["df"], var_ci["chi2_left"], var_ci["chi2_right"])

    norm_badge = (
        '<span class="badge ok">Normal (p &ge; 0.05)</span>'
        if norm["is_normal"]
        else '<span class="badge warn">Tidak Normal (p &lt; 0.05)</span>'
    )

    ci_rows = ""
    for label, block in results["confidence_intervals"].items():
        m = block["mean"]
        v = block["variance"]
        ci_rows += f"""
        <tr>
          <td><strong>{label}</strong></td>
          <td>[{m['lower']:.2f}, {m['upper']:.2f}] detik</td>
          <td>[{v['var_lower']:.2f}, {v['var_upper']:.2f}] detik&sup2;</td>
          <td>[{v['std_lower']:.2f}, {v['std_upper']:.2f}] detik</td>
        </tr>
        """

    html = f"""<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Laporan Pendugaan Parameter Waktu Pelayanan</title>
  <style>
    body {{
      font-family: 'Segoe UI', system-ui, -apple-system, sans-serif;
      background: #f8fafc;
      color: #0f172a;
      margin: 0;
      padding: 32px 16px;
      line-height: 1.6;
    }}
    .container {{
      max-width: 960px;
      margin: 0 auto;
      background: #ffffff;
      border: 1px solid #e2e8f0;
      border-radius: 14px;
      padding: 32px;
      box-shadow: 0 8px 24px rgba(15, 23, 42, 0.05);
    }}
    h1 {{ margin-top: 0; font-size: 1.75rem; color: #0f172a; }}
    h2 {{ margin-top: 28px; font-size: 1.2rem; border-bottom: 2px solid #e2e8f0; padding-bottom: 6px; }}
    .subtitle {{ color: #475569; margin-bottom: 24px; }}
    .grid {{
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
      gap: 14px;
      margin: 18px 0;
    }}
    .card {{
      background: #f1f5f9;
      border-radius: 10px;
      padding: 14px 16px;
      border: 1px solid #e2e8f0;
    }}
    .card .label {{ font-size: 0.82rem; color: #475569; }}
    .card .value {{ font-size: 1.35rem; font-weight: 700; color: #0f172a; margin-top: 4px; }}
    .badge {{
      display: inline-block;
      padding: 3px 10px;
      border-radius: 999px;
      font-size: 0.8rem;
      font-weight: 600;
    }}
    .badge.ok {{ background: #dcfce7; color: #166534; }}
    .badge.warn {{ background: #fef3c7; color: #92400e; }}
    table {{
      width: 100%;
      border-collapse: collapse;
      margin: 14px 0;
      font-size: 0.94rem;
    }}
    th, td {{
      border: 1px solid #e2e8f0;
      padding: 10px 12px;
      text-align: left;
    }}
    th {{ background: #f8fafc; font-weight: 600; }}
    .chart-box {{
      border: 1px solid #e2e8f0;
      border-radius: 10px;
      padding: 16px;
      margin: 16px 0;
      background: #ffffff;
    }}
    .insight {{
      background: #eff6ff;
      border-left: 4px solid #3b82f6;
      padding: 14px 16px;
      border-radius: 6px;
      margin-top: 16px;
    }}
  </style>
</head>
<body>
  <div class="container">
    <h1>Estimasi Waktu Pelayanan Antrean Kasir</h1>
    <p class="subtitle">
      Pendugaan Parameter Rata-Rata (&mu;) dengan Distribusi t-Student dan Variansi (&sigma;&sup2;) dengan Distribusi Chi-Square (&chi;&sup2;)
    </p>

    <div class="grid">
      <div class="card">
        <div class="label">Jumlah Sampel (n)</div>
        <div class="value">{desc['n']} observasi</div>
      </div>
      <div class="card">
        <div class="label">Rata-Rata Sampel (x&#772;)</div>
        <div class="value">{desc['mean']:.2f} detik</div>
      </div>
      <div class="card">
        <div class="label">Simpangan Baku (s)</div>
        <div class="value">{desc['std_dev']:.2f} detik</div>
      </div>
      <div class="card">
        <div class="label">Koefisien Variasi (CV)</div>
        <div class="value">{desc['cv_percent']:.1f}%</div>
      </div>
    </div>

    <h2>1. Uji Prasyarat Normalitas</h2>
    <p>
      Uji <strong>{norm['test']}</strong> menghasilkan statistik <code>W = {norm['statistic']:.4f}</code>
      dengan <code>p-value = {norm['p_value']:.4f}</code> {norm_badge}.
      Skewness = <code>{norm['skewness']:.3f}</code>, Excess Kurtosis = <code>{norm['excess_kurtosis']:.3f}</code>.
    </p>

    <div class="chart-box">
      {hist_svg}
    </div>

    <h2>2. Hasil Pendugaan Selang Kepercayaan</h2>
    <table>
      <thead>
        <tr>
          <th>Tingkat Kepercayaan</th>
          <th>Selang Rata-Rata (&mu;)</th>
          <th>Selang Variansi (&sigma;&sup2;)</th>
          <th>Selang Simpangan Baku (&sigma;)</th>
        </tr>
      </thead>
      <tbody>
        {ci_rows}
      </tbody>
    </table>

    <div class="chart-box">
      {chi2_svg}
    </div>

    <h2>3. Interpretasi Utama (Tingkat Kepercayaan 95%)</h2>
    <div class="insight">
      <p>
        <strong>Kecepatan Layanan (&mu;):</strong> Dengan tingkat kepercayaan 95%, rata-rata waktu pelayanan kasir pada jam makan siang berada di antara
        <strong>{mean_ci['lower']:.2f} detik</strong> hingga <strong>{mean_ci['upper']:.2f} detik</strong>
        ({mean_ci['lower'] / 60:.2f} &ndash; {mean_ci['upper'] / 60:.2f} menit).
      </p>
      <p>
        <strong>Konsistensi Layanan (&sigma;&sup2; &amp; &sigma;):</strong> Dengan tingkat kepercayaan 95%, variansi waktu pelayanan berada di antara
        <strong>{var_ci['var_lower']:.2f}</strong> hingga <strong>{var_ci['var_upper']:.2f} detik&sup2;</strong>,
        atau simpangan baku antara <strong>{var_ci['std_lower']:.2f} detik</strong> hingga <strong>{var_ci['std_upper']:.2f} detik</strong>.
      </p>
    </div>
  </div>
</body>
</html>
"""
    output_path.write_text(html, encoding="utf-8")


def run_analysis(csv_path: Path, column: str, output_dir: Path) -> dict[str, Any]:
    """Menjalankan seluruh pipeline analisis dan menyimpan output."""
    data = load_durations(csv_path, column=column)
    descriptive = compute_descriptive_stats(data)
    normality = test_normality(data)

    confidence_levels = [0.90, 0.95, 0.99]
    ci_results: dict[str, Any] = {}
    for conf in confidence_levels:
        key = f"{int(round(conf * 100))}%"
        ci_results[key] = {
            "mean": estimate_mean_ci(data, confidence=conf),
            "variance": estimate_variance_ci(data, confidence=conf),
        }

    results: dict[str, Any] = {
        "source_file": str(csv_path),
        "column": column,
        "descriptive": descriptive,
        "normality": normality,
        "confidence_intervals": ci_results,
    }

    output_dir.mkdir(parents=True, exist_ok=True)
    json_path = output_dir / "hasil_analisis.json"
    html_path = output_dir / "laporan_visual.html"

    json_path.write_text(json.dumps(results, indent=2, ensure_ascii=False), encoding="utf-8")
    generate_html_report(results, data, html_path)
    return results


def print_summary(results: dict[str, Any]) -> None:
    """Menampilkan ringkasan hasil analisis ke terminal."""
    desc = results["descriptive"]
    norm = results["normality"]
    ci95 = results["confidence_intervals"]["95%"]
    m95 = ci95["mean"]
    v95 = ci95["variance"]

    print("=" * 65)
    print("  HASIL ANALISIS PENDUGAAN PARAMETER WAKTU PELAYANAN")
    print("=" * 65)
    print(f"Sumber data        : {results['source_file']}")
    print(f"Jumlah sampel (n)  : {desc['n']}")
    print(f"Rata-rata (x-bar)  : {desc['mean']:.2f} detik ({desc['mean']/60:.2f} menit)")
    print(f"Median             : {desc['median']:.2f} detik")
    print(f"Variansi (s^2)     : {desc['variance']:.2f} detik^2")
    print(f"Simpangan baku (s) : {desc['std_dev']:.2f} detik")
    print(f"Min / Max          : {desc['min']:.2f} / {desc['max']:.2f} detik")
    print(f"Koef. Variasi (CV) : {desc['cv_percent']:.2f}%")
    print("-" * 65)
    status_norm = "Normal (asumsi Chi-Square terpenuhi)" if norm["is_normal"] else "Tidak Normal"
    print(f"Uji Shapiro-Wilk   : W = {norm['statistic']:.4f}, p-value = {norm['p_value']:.4f} -> {status_norm}")
    print("-" * 65)
    print("Selang Kepercayaan 95%:")
    print(f"  * Rata-rata (mu)        : [{m95['lower']:.2f}, {m95['upper']:.2f}] detik  (t_crit = {m95['t_critical']:.4f})")
    print(f"  * Variansi (sigma^2)    : [{v95['var_lower']:.2f}, {v95['var_upper']:.2f}] detik^2")
    print(f"    (chi2_left = {v95['chi2_left']:.4f}, chi2_right = {v95['chi2_right']:.4f})")
    print(f"  * Simpangan Baku (sigma): [{v95['std_lower']:.2f}, {v95['std_upper']:.2f}] detik")
    print("=" * 65)


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Analisis pendugaan rata-rata (t) dan variansi (Chi-Square) waktu pelayanan."
    )
    parser.add_argument(
        "--input",
        type=Path,
        default=Path("data/data_antrean_kasir.csv"),
        help="Path ke file CSV data observasi.",
    )
    parser.add_argument(
        "--column",
        type=str,
        default="durasi_detik",
        help="Nama kolom durasi numerik di dalam CSV.",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path("output"),
        help="Direktori output untuk JSON dan laporan HTML.",
    )
    args = parser.parse_args()

    results = run_analysis(args.input, args.column, args.output_dir)
    print_summary(results)


if __name__ == "__main__":
    main()
