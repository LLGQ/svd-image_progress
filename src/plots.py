"""绘图：从 results/ 下的 CSV 生成课程报告需要的 4 张图。

图 1  原图与 k = 5/20/50/100/200 的重建对比（2x3）
图 2  奇异值衰减曲线与累计能量占比
图 3  MSE / PSNR 随 k 的变化（含 Eckart-Young 解析值对照）
图 4  分块 SVD 与全局 SVD 的对比（PSNR-压缩率曲线 + 等存储预算差值）

所有数字都从 results/*.csv 读取，图片保存到 results/figures/。
用法：python src/plots.py
"""

from __future__ import annotations

import argparse
import csv
import sys
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402
from matplotlib import font_manager, rcParams  # noqa: E402
from matplotlib.ticker import FuncFormatter, NullFormatter  # noqa: E402

sys.path.insert(0, str(Path(__file__).resolve().parent))
import svd_core as core  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
RESULTS = ROOT / "results"
FIGDIR = RESULTS / "figures"

# 中文标签优先用黑体，找不到就退回 DejaVu Sans（此时标签会退化为英文风险较低）
CJK_CANDIDATES = ["SimHei", "Microsoft YaHei", "SimSun", "Noto Sans CJK SC", "DejaVu Sans"]


def setup_style() -> str:
    """设置全局绘图风格，返回实际使用的中文字体名。

    字体族使用“中文字体 + DejaVu Sans”的回落链：汉字由黑体渲染，而黑体缺少的
    数学符号（如 U+2212 减号、指数上下标）由 DejaVu Sans 补齐，避免出现方框。
    """
    available = {f.name for f in font_manager.fontManager.ttflist}
    chosen = next((name for name in CJK_CANDIDATES if name in available), "DejaVu Sans")
    family = [chosen] if chosen == "DejaVu Sans" else [chosen, "DejaVu Sans"]
    rcParams.update(
        {
            "font.family": family,
            "font.sans-serif": family,
            "axes.unicode_minus": False,
            "mathtext.fontset": "dejavusans",
            "font.size": 9,
            "axes.titlesize": 10,
            "axes.labelsize": 9,
            "legend.fontsize": 8,
            "xtick.labelsize": 8,
            "ytick.labelsize": 8,
            "axes.grid": True,
            "grid.alpha": 0.3,
            "grid.linestyle": "--",
            "figure.dpi": 120,
            "savefig.dpi": 200,
            "savefig.bbox": "tight",
        }
    )
    return chosen


def plain_log_ticks(ax, which: str = "both") -> None:
    """把对数坐标的刻度改成普通小数（避免 mathtext 的 10^{-n} 缺字）。"""
    axes = [ax.xaxis, ax.yaxis] if which == "both" else [getattr(ax, f"{which}axis")]
    for axis in axes:
        axis.set_major_formatter(FuncFormatter(lambda value, _pos: f"{value:g}"))
        axis.set_minor_formatter(NullFormatter())


def read_csv(path: Path) -> list[dict]:
    """读 CSV 为字符串字典列表（数值在调用处转换）。"""
    with open(path, newline="", encoding="utf-8") as fh:
        return list(csv.DictReader(fh))


def save(fig, name: str) -> Path:
    """保存图片并打印路径。"""
    FIGDIR.mkdir(parents=True, exist_ok=True)
    path = FIGDIR / name
    fig.savefig(path)
    plt.close(fig)
    print(f"已保存：{path.relative_to(ROOT)}")
    return path


def fig1_reconstruction(image_path: Path, size: int, rows: list[dict]) -> None:
    """图 1：原图与 5 个 k 值的重建结果。"""
    A = core.load_gray_image(image_path, size=size)
    U, s, Vt = core.svd_decompose(A)
    psnr_of = {int(r["k"]): float(r["psnr"]) for r in rows}
    cr_of = {int(r["k"]): float(r["compression_ratio"]) for r in rows}

    panels = [(0, A, "原图（rank = %d）" % min(A.shape))]
    for k in (5, 20, 50, 100, 200):
        panels.append((k, core.reconstruct(U, s, Vt, k), k))

    fig, axes = plt.subplots(2, 3, figsize=(7.0, 4.7))
    for ax, (k, img, title) in zip(axes.ravel(), panels):
        ax.imshow(np.clip(img, 0.0, 1.0), cmap="gray", vmin=0.0, vmax=1.0, interpolation="nearest")
        ax.set_axis_off()
        if k == 0:
            ax.set_title(title, fontsize=10)
        else:
            ax.set_title(f"k = {k}\nPSNR = {psnr_of[k]:.2f} dB，ρ = {cr_of[k]:.3f}", fontsize=8.5)
    fig.suptitle("截断 SVD 的重建效果：k 越大细节越清楚，但存储也越多", fontsize=9.5)
    fig.tight_layout(rect=(0, 0, 1, 0.96))
    save(fig, "fig1_reconstruction.png")


def fig2_singular_values(A: np.ndarray) -> None:
    """图 2：奇异值衰减（半对数）与累计能量占比。"""
    s = core.svd_decompose(A)[1]
    eta = core.cumulative_energy(s)
    idx = np.arange(1, s.size + 1)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(6.8, 2.9))

    ax1.semilogy(idx, s, color="#1f4e79", lw=1.2)
    loffsets = {5: (10, 10), 50: (14, -20), 200: (12, 10)}
    for k in (5, 50, 200):
        ax1.axvline(k, color="#c00000", ls=":", lw=1.0)
        ax1.annotate(
            rf"$k={k}$：$\sigma_{{{k}}}={s[k - 1]:.2f}$",
            xy=(k, s[k - 1]),
            xytext=loffsets[k],
            textcoords="offset points",
            fontsize=7.5,
            color="#c00000",
            arrowprops=dict(arrowstyle="-", color="#c00000", lw=0.6),
        )
    ax1.set_xlabel("奇异值序号 i")
    ax1.set_ylabel(r"奇异值 $\sigma_i$（对数坐标）")
    ax1.set_title("奇异值按指数式快速衰减")
    ax1.set_xlim(1, s.size)
    plain_log_ticks(ax1, "y")

    ax2.plot(idx, 100.0 * eta, color="#2e7d32", lw=1.4)
    ax2.axhline(99.9, color="#c00000", ls=":", lw=1.0)
    ax2.text(s.size * 0.03, 97.35, "99.9% 能量线", color="#c00000", fontsize=7.5, va="center")
    positions = {5: (45, 98.85), 50: (185, 98.25), 200: (330, 97.72)}
    for k in (5, 50, 200):
        ax2.plot([k], [100.0 * eta[k - 1]], "o", color="#c00000", ms=4)
        ax2.annotate(
            rf"$k={k}$：{100.0 * eta[k - 1]:.2f}%",
            xy=(k, 100.0 * eta[k - 1]),
            xytext=positions[k],
            textcoords="data",
            fontsize=7.5,
            arrowprops=dict(arrowstyle="-", color="0.45", lw=0.5),
        )
    ax2.set_xlabel("保留的奇异值个数 k")
    ax2.set_ylabel(r"累计能量占比 $\eta_k$ / %")
    ax2.set_title("能量几乎全在前几个奇异值上")
    ax2.set_xlim(1, s.size)
    ax2.set_ylim(max(90.0, 100.0 * eta[0] - 2.0), 100.15)

    fig.suptitle("奇异值谱：为什么可以只保留前 k 个", fontsize=9.5)
    fig.tight_layout(rect=(0, 0, 1, 0.93))
    save(fig, "fig2_singular_values.png")


def fig3_error_curves(A: np.ndarray, rows: list[dict]) -> None:
    """图 3：MSE 与 PSNR 随 k 的变化，并叠加 Eckart-Young 解析值。"""
    s = core.svd_decompose(A)[1]
    M, N = A.shape
    ks = np.array([int(r["k"]) for r in rows])
    mses = np.array([float(r["mse"]) for r in rows])
    psnrs = np.array([float(r["psnr"]) for r in rows])
    theory = np.array([core.theory_mse(s, int(k), M, N) for k in ks])

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(6.8, 2.9))

    ax1.semilogy(ks, mses, "o-", color="#1f4e79", lw=1.4, ms=5, label="实测 MSE")
    ax1.semilogy(ks, theory, "x--", color="#c00000", lw=1.0, ms=5,
                 label=r"解析值 $\sum_{i>k}\sigma_i^2/(MN)$")
    ax1.set_xscale("log")
    ax1.set_xticks(ks)
    ax1.set_xticklabels([str(k) for k in ks])
    ax1.set_xlabel("保留的奇异值个数 k")
    ax1.set_ylabel("MSE（对数坐标）")
    ax1.set_title("MSE 随 k 单调下降")
    ax1.legend(loc="lower left")
    plain_log_ticks(ax1, "y")

    ax2.plot(ks, psnrs, "o-", color="#2e7d32", lw=1.4, ms=5)
    for k, p in zip(ks, psnrs):
        ax2.annotate(f"{p:.2f}", xy=(k, p), xytext=(0, 7), textcoords="offset points",
                     ha="center", fontsize=7.5)
    ax2.set_xscale("log")
    ax2.set_xticks(ks)
    ax2.set_xticklabels([str(k) for k in ks])
    ax2.set_xlabel("保留的奇异值个数 k")
    ax2.set_ylabel("PSNR / dB")
    ax2.set_title(f"PSNR 随 k 单调上升（{psnrs[0]:.1f} → {psnrs[-1]:.1f} dB）")
    ax2.set_ylim(psnrs.min() - 4, psnrs.max() + 5)

    fig.suptitle("重建误差随保留奇异值个数的变化", fontsize=9.5)
    fig.tight_layout(rect=(0, 0, 1, 0.93))
    save(fig, "fig3_error_curves.png")


def fig4_block_vs_global(rows: list[dict], gap_rows: list[dict]) -> None:
    """图 4：分块 SVD 与全局 SVD 的 PSNR–压缩率对比与等预算差值。"""
    series = {
        "global": ("global", "全局 SVD", "#1f4e79", "-"),
        "block256": ("block256", "2×2 分块（每块 256×256）", "#c00000", "--"),
        "block128": ("block128", "4×4 分块（每块 128×128）", "#2e7d32", "-."),
    }
    # 只比较“确实省存储”的区间：压缩率 > 0.8 时分块几乎用尽块内秩，已不属于压缩场景
    window = 0.80
    rows = [r for r in rows if float(r["compression_ratio"]) <= window]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(7.2, 3.0))

    for key, (method, label, color, ls) in series.items():
        pts = sorted((r for r in rows if r["method"] == method), key=lambda r: float(r["compression_ratio"]))
        cr = np.array([float(p["compression_ratio"]) for p in pts])
        psnr = np.array([float(p["psnr"]) for p in pts])
        ax1.plot(cr, psnr, ls, color=color, lw=1.3, label=label)

    # 全局曲线在主导 k 网格上的取样点
    main = sorted((r for r in rows if r["method"] == "global"), key=lambda r: int(r["k"]))
    main = [r for r in main if int(r["k"]) in {5, 10, 20, 50, 100, 200}]
    ax1.plot([float(r["compression_ratio"]) for r in main], [float(r["psnr"]) for r in main],
             "o", color="#1f4e79", ms=4, label="k = 5/10/20/50/100/200")
    ax1.set_xscale("log")
    ax1.set_xlim(0.014, 0.9)
    ax1.set_xticks([0.02, 0.05, 0.1, 0.2, 0.5])
    ax1.set_xlabel("压缩率 ρ（存储元素数之比，越小越省）")
    ax1.set_ylabel("PSNR / dB")
    ax1.set_title(f"同样压缩率下，全局 SVD 的 PSNR 更高（只画 ρ ≤ {window:.2f}）")
    ax1.legend(loc="upper left", fontsize=7.5)
    plain_log_ticks(ax1, "x")

    ks = [int(r["k_global"]) for r in gap_rows]
    gap256 = [float(r["gap256"]) for r in gap_rows]
    gap128 = [float(r["gap128"]) for r in gap_rows]
    x = np.arange(len(ks))
    width = 0.38
    b1 = ax2.bar(x - width / 2, gap256, width, color="#c00000", label="2×2 分块")
    b2 = ax2.bar(x + width / 2, gap128, width, color="#2e7d32", label="4×4 分块")
    for bars in (b1, b2):
        for bar in bars:
            ax2.annotate(f"{bar.get_height():.2f}", xy=(bar.get_x() + bar.get_width() / 2, bar.get_height()),
                         xytext=(0, 2), textcoords="offset points", ha="center", fontsize=7)
    ax2.set_xticks(x)
    ax2.set_xticklabels([str(k) for k in ks])
    ax2.set_xlabel("全局 SVD 的 k（各柱对应同一压缩率）")
    ax2.set_ylabel("PSNR 差值（全局 - 分块）/ dB")
    ax2.set_title("等存储预算下的差值：越大说明分块越吃亏")
    ax2.legend(loc="upper left", fontsize=7.5)
    ax2.set_ylim(0, max(gap256 + gap128) * 1.18)

    fig.suptitle("分块 SVD 与全局 SVD：同一存储预算下的公平比较", fontsize=9.5)
    fig.tight_layout(rect=(0, 0, 1, 0.93))
    save(fig, "fig4_block_vs_global.png")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="生成课程报告所需的 4 张图")
    parser.add_argument("--image", type=Path, default=ROOT / "data" / "test_image.jpg")
    parser.add_argument("--size", type=int, default=512)
    parser.add_argument("--results", type=Path, default=RESULTS)
    args = parser.parse_args(argv)

    metrics_path = args.results / "metrics.csv"
    curves_path = args.results / "metrics_block.csv"
    gap_path = args.results / "block_gap.csv"
    for path in (metrics_path, curves_path, gap_path):
        if not path.exists():
            print(f"错误：缺少 {path}，请先运行 python src/experiment.py", file=sys.stderr)
            return 2

    font = setup_style()
    print(f"中文字体：{font}")
    rows = read_csv(metrics_path)
    A = core.load_gray_image(args.image, size=args.size)

    fig1_reconstruction(args.image, args.size, rows)
    fig2_singular_values(A)
    fig3_error_curves(A, rows)
    fig4_block_vs_global(read_csv(curves_path), read_csv(gap_path))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
