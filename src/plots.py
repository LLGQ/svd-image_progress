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
import hashlib
import json
import sys
import time
from pathlib import Path
import pandas as pd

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
    """保存图片并打印路径与修改时间（确认确实覆盖了旧图）。"""
    FIGDIR.mkdir(parents=True, exist_ok=True)
    path = FIGDIR / name
    fig.savefig(path)
    plt.close(fig)
    stamp = time.strftime("%H:%M:%S", time.localtime(path.stat().st_mtime))
    print(f"已保存：{path.relative_to(ROOT)}  （{stamp}）")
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

def save_reconstructions(image_path: Path, size: int, ks=(5, 20, 50, 100, 200)) -> None:
    """把原图和每个 k 的重建图单独保存到 results/figures/recon/ 下。"""
    A = core.load_gray_image(image_path, size=size)
    U, s, Vt = core.svd_decompose(A)
    outdir = FIGDIR / "recon"
    outdir.mkdir(parents=True, exist_ok=True)

    # 原图也存一份，方便对比
    fig, ax = plt.subplots(figsize=(3, 3))
    ax.imshow(np.clip(A, 0, 1), cmap="gray", vmin=0, vmax=1, interpolation="nearest")
    ax.set_axis_off()
    fig.savefig(outdir / "original.png", dpi=200, bbox_inches="tight", pad_inches=0)
    plt.close(fig)

    for k in ks:
        Ak = core.reconstruct(U, s, Vt, k)
        fig, ax = plt.subplots(figsize=(3, 3))
        ax.imshow(np.clip(Ak, 0, 1), cmap="gray", vmin=0, vmax=1, interpolation="nearest")
        ax.set_axis_off()
        fig.savefig(outdir / f"recon_k{k:03d}.png", dpi=200, bbox_inches="tight", pad_inches=0)
        plt.close(fig)
        print(f"已保存：{(outdir / f'recon_k{k:03d}.png').relative_to(ROOT)}")

def report_storage_sizes(A: np.ndarray, image_path: Path, ks=(5, 20, 50, 100, 200)) -> None:
    """物理存储占用测试：对比原矩阵和不同 k 值下保存的 npz 文件大小。"""
    M, N = A.shape
    outdir = FIGDIR / "storage"
    outdir.mkdir(parents=True, exist_ok=True)
    
    # 1. 保存原矩阵
    orig_file = outdir / "original_matrix.npy"
    np.save(orig_file, A)
    orig_kb = orig_file.stat().st_size / 1024.0
    
    # 2. 分解并保存不同 k 的 npz
    U, s, Vt = core.svd_decompose(A)
    rows = [{"k": "原图", "理论元素数": M*N, "文件大小(KB)": round(orig_kb, 2), "物理压缩倍数": "1.00x"}]
    
    print("\n==== 物理存储空间测试 ====")
    print(f"{'k':>4} | {'理论元素数':>10} | {'实际文件(KB)':>12} | {'物理压缩倍数':>12}")
    print("-" * 55)
    print(f"{'原图':>4} | {M*N:>10} | {orig_kb:>12.2f} | {'1.00x':>12}")
    
    for k in ks:
        svd_file = outdir / f"svd_k{k:03d}.npz"
        np.savez_compressed(svd_file, U=U[:, :k], s=s[:k], Vt=Vt[:k, :])
        
        svd_kb = svd_file.stat().st_size / 1024.0
        theoretical_elems = core.storage_elements(k, M, N)
        factor = orig_kb / svd_kb
        
        print(f"{k:>4} | {theoretical_elems:>10} | {svd_kb:>12.2f} | {factor:>11.2f}x")
        
        rows.append({
            "k": k,
            "理论元素数": theoretical_elems,
            "文件大小(KB)": round(svd_kb, 2),
            "物理压缩倍数": f"{factor:.2f}x"
        })
        
    # 导出为 CSV 方便填报告
    df = pd.DataFrame(rows)
    csv_path = RESULTS / "storage_comparison.csv"
    df.to_csv(csv_path, index=False, encoding="utf-8-sig")
    print(f"已写出存储对比表：{csv_path.relative_to(ROOT)}")

def fig2_singular_values(A: np.ndarray) -> None:
    """图 2：奇异值衰减（半对数）与累计能量占比。

    为避免不同图像下数值位置不同导致标注重叠，这里只在左图用竖虚线标出
    k = 5/50/200 三个位置，在右图标出一条 95% 能量参考线并注明所需 k；
    具体数值在正文中给出。
    """
    s = core.svd_decompose(A)[1]
    eta = core.cumulative_energy(s)
    idx = np.arange(1, s.size + 1)
    k95 = core.k_for_energy(s, 0.95)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(6.8, 2.9))

    ax1.semilogy(idx, s, color="#1f4e79", lw=1.2)
    y_frac = {5: 0.55, 50: 0.22, 200: 0.45}
    for k in (5, 50, 200):
        ax1.axvline(k, color="#c00000", ls=":", lw=1.0)
        ax1.text(k + 8, float(s.max()) * y_frac[k], f"k={k}", color="#c00000", fontsize=7.5, va="center")
    ax1.set_xlabel("奇异值序号 i")
    ax1.set_ylabel(r"奇异值 $\sigma_i$（对数坐标）")
    ax1.set_title("奇异值随序号快速衰减")
    ax1.set_xlim(1, s.size)
    plain_log_ticks(ax1, "y")

    ax2.plot(idx, 100.0 * eta, color="#2e7d32", lw=1.4)
    ax2.axhline(95.0, color="#c00000", ls=":", lw=1.0)
    ax2.text(s.size * 0.52, 95.5, f"95% 能量线（k={k95}）", color="#c00000", fontsize=7.5, va="bottom")
    ax2.set_xlabel("保留的奇异值个数 k")
    ax2.set_ylabel(r"累计能量占比 $\eta_k$ / %")
    ax2.set_title("累计能量随 k 缓慢趋近 100%")
    ax2.set_xlim(1, s.size)
    bottom = min(90.0, 100.0 * eta[0] - 2.0)
    ax2.set_ylim(bottom, 100.6)

    fig.suptitle("奇异值谱与累计能量占比", fontsize=9.5)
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
    ax2.set_xscale("log")
    ax2.set_xticks(ks)
    ax2.set_xticklabels([str(k) for k in ks])
    ax2.set_xlabel("保留的奇异值个数 k")
    ax2.set_ylabel("PSNR / dB")
    ax2.set_title("PSNR 随 k 单调上升")
    ax2.set_ylim(psnrs.min() - 4, psnrs.max() + 5)

    fig.suptitle("重建误差随保留奇异值个数的变化", fontsize=9.5)
    fig.tight_layout(rect=(0, 0, 1, 0.93))
    save(fig, "fig3_error_curves.png")

"""
def fig4_block_vs_global(gap_rows: list[dict]) -> None:
    #图 4：同一压缩率下全局 SVD 与 2×2 分块 SVD 的 PSNR 对比。

    #为便于阅读，只画两种方法的分组柱状图；4×4 分块的结果与二者相差很小，
    #在图下方用一行小字说明，避免三条曲线 + 差值柱状图带来的阅读负担。
    
    ks = [int(r["k_global"]) for r in gap_rows]
    psnr_global = [float(r["psnr_global"]) for r in gap_rows]
    psnr_block = [float(r["psnr_block256"]) for r in gap_rows]
    gaps = [float(r["gap256"]) for r in gap_rows]

    x = np.arange(len(ks))
    width = 0.38
    fig, ax = plt.subplots(figsize=(6.8, 3.2))
    b1 = ax.bar(x - width / 2, psnr_global, width, color="#1f4e79", label="全局 SVD")
    b2 = ax.bar(x + width / 2, psnr_block, width, color="#c0504d", label="2×2 分块 SVD")
    for bars in (b1, b2):
        for bar in bars:
            ax.annotate(f"{bar.get_height():.1f}",
                        xy=(bar.get_x() + bar.get_width() / 2, bar.get_height()),
                        xytext=(0, 2), textcoords="offset points", ha="center", fontsize=6.5)
    ax.set_xticks(x)
    ax.set_xticklabels([str(k) for k in ks])
    ax.set_xlabel("全局 SVD 的 k（各柱对应同一压缩率）")
    ax.set_ylabel("PSNR / dB")
    ax.set_ylim(0, max(psnr_global + psnr_block) * 1.22)
    ax.legend(loc="upper left", fontsize=8)
    ax.set_title("同一压缩率下两种方法的重建质量几乎相同", fontsize=9.5)
    fig.text(0.5, 0.012,
             "注：4×4 分块 SVD 的趋势与 2×2 相近，完整数据见 results/block_gap.csv",
             ha="center", fontsize=7)
    fig.tight_layout(rect=(0, 0.05, 1, 1))
    save(fig, "fig4_block_vs_global.png")
"""
def fig4_block_vs_global(gap_rows: list[dict]) -> None:
    """图 4：同一压缩率下全局 SVD、2×2 分块与 4×4 分块 SVD 的 PSNR 对比。"""
    ks = [int(r["k_global"]) for r in gap_rows]
    psnr_global = [float(r["psnr_global"]) for r in gap_rows]
    psnr_block256 = [float(r["psnr_block256"]) for r in gap_rows]  # 2x2 分块
    psnr_block128 = [float(r["psnr_block128"]) for r in gap_rows]  # 4x4 分块

    x = np.arange(len(ks))
    width = 0.25  # 因为有3根柱子，宽度调小一点避免重叠
    
    fig, ax = plt.subplots(figsize=(7.5, 3.5)) # 稍微加宽一点图幅
    
    # 画三组柱子
    b1 = ax.bar(x - width, psnr_global, width, color="#1f4e79", label="全局 SVD")
    b2 = ax.bar(x, psnr_block256, width, color="#c0504d", label="2×2 分块 SVD")
    b3 = ax.bar(x + width, psnr_block128, width, color="#9bbb59", label="4×4 分块 SVD")
    
    # 在柱子上标注数值
    for bars in (b1, b2, b3):
        for bar in bars:
            ax.annotate(f"{bar.get_height():.1f}",
                        xy=(bar.get_x() + bar.get_width() / 2, bar.get_height()),
                        xytext=(0, 2), textcoords="offset points", ha="center", fontsize=6.5)
            
    ax.set_xticks(x)
    ax.set_xticklabels([str(k) for k in ks])
    ax.set_xlabel("全局 SVD 的 k（各柱对应同一压缩率）")
    ax.set_ylabel("PSNR / dB")
    
    # 动态调整 y 轴上限
    max_y = max(psnr_global + psnr_block256 + psnr_block128)
    ax.set_ylim(0, max_y * 1.25)
    
    ax.legend(loc="upper left", fontsize=8)
    ax.set_title("同一压缩率下三种方法的重建质量对比", fontsize=9.5)
    
    # 删除了原来底下那行“注：4x4分块趋势相近”的小字，因为现在已经画出来了
    fig.tight_layout()
    save(fig, "fig4_block_vs_global.png")


def resolve_image(source_path: Path, cli_image: Path | None) -> tuple[Path, dict]:
    """确定本次绘图使用的图片，并校验它与 source.json 记录的是同一张。

    这样可以避免“换了图但只跑 plots.py”或“experiment 与 plots 用不同图”导致的
    图文不一致：只要图片的 SHA-256 与数据来源记录不同，就直接报错退出。
    """
    if not source_path.exists():
        print("错误：缺少 results/source.json，请先运行 python src/experiment.py", file=sys.stderr)
        raise SystemExit(2)
    source = json.loads(source_path.read_text(encoding="utf-8"))
    image = cli_image if cli_image is not None else (ROOT / source["image"])
    if not image.exists():
        print(f"错误：找不到图片 {image}", file=sys.stderr)
        raise SystemExit(2)
    digest = hashlib.sha256(image.read_bytes()).hexdigest()
    if digest != source["sha256"]:
        print(
            "错误：图片与 results/source.json 记录不一致（图片已更换，但数据尚未重算）。\n"
            "请先运行：python src/experiment.py",
            file=sys.stderr,
        )
        raise SystemExit(3)
    return image, source


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="生成课程报告所需的 4 张图")
    parser.add_argument("--image", type=Path, default=None,
                        help="默认使用 results/source.json 中记录的实验图片")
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

    image, source = resolve_image(args.results / "source.json", args.image)
    font = setup_style()
    print(f"中文字体：{font}")
    print(f"实验图片：{source['image']}（SHA-256 前 8 位 {source['sha256'][:8]}）")
    rows = read_csv(metrics_path)
    A = core.load_gray_image(image, size=args.size)

    fig1_reconstruction(image, args.size, rows)
    save_reconstructions(image, args.size)
    fig2_singular_values(A)
    fig3_error_curves(A, rows)
    fig4_block_vs_global(read_csv(gap_path))
    report_storage_sizes(A, image)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
