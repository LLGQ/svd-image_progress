"""主实验：对一张灰度照片做 k = 5, 10, 20, 50, 100, 200 的截断 SVD 重建。

产出
----
* ``results/metrics.csv``        —— 全局 SVD 的压缩率、MSE、PSNR、能量占比；
* ``results/metrics_block.csv``  —— 全局/2x2 分块/4x4 分块的 PSNR–压缩率曲线（图 4 底稿）；
* ``results/block_gap.csv``      —— 等存储预算下全局 SVD 与分块 SVD 的 PSNR 对比；
* ``results/source.json``        —— 图像来源、预处理与软件版本，供报告引用；
* ``results/checks.json``        —— 检验结果与误差数字，供报告引用。

同时执行大纲要求的“检验”：PSNR 单调上升、MSE 单调下降、压缩率公式与存储元素数一致、
实测 MSE 与 Eckart-Young 解析值吻合、Parseval 能量恒等式成立、满秩重建无误差。
任何一项不通过，脚本以非零码退出。

用法
----
    python src/experiment.py
    python src/experiment.py --image data/test_image.jpg --size 512
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import json
import sys
import time
from datetime import datetime
from pathlib import Path

import numpy as np
from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parent))
import svd_core as core  # noqa: E402  （位于同目录）

ROOT = Path(__file__).resolve().parents[1]
DEFAULT_IMAGE = ROOT / "data" / "test_image.jpg"
DEFAULT_OUTDIR = ROOT / "results"
DEFAULT_K = (5, 10, 20, 50, 100, 200)
BLOCK_SIZES = (256, 128)
DENSE_MAX_K = 200  # 对比曲线的 k 上限（分块时再按块边长截断）
TARGET_PSNR = (30, 35, 40, 45, 50)  # 表 2：按目标 PSNR 反解所需 k


def sha256_file(path: Path, chunk: int = 1 << 20) -> str:
    """文件的 SHA-256，用于在报告中锁定数据版本。"""
    digest = hashlib.sha256()
    with open(path, "rb") as fh:
        for block in iter(lambda: fh.read(chunk), b""):
            digest.update(block)
    return digest.hexdigest()


def version_of(module_name: str) -> str:
    """取某个包的版本号；没装就返回 '—'。"""
    try:
        module = __import__(module_name)
    except Exception:
        return "—"
    return getattr(module, "__version__", "—")


def format_float(value: float) -> str:
    """inf 也写成字符串，避免 CSV 里出现 nan/inf。"""
    if value == float("inf"):
        return "inf"
    return f"{value:.6e}"


def run_global_grid(A: np.ndarray, k_grid: tuple[int, ...]) -> tuple[dict, list[dict]]:
    """对全局 SVD 逐个 k 重建，返回 (SVD 结果字典, 指标行列表)。"""
    M, N = A.shape
    U, s, Vt = core.svd_decompose(A)
    fro2 = float(np.sum(A * A))
    rows: list[dict] = []
    for k in k_grid:
        Ak = core.reconstruct(U, s, Vt, k)
        err = core.mse(A, Ak)
        rows.append(
            {
                "k": int(k),
                "storage_elements": core.storage_elements(k, M, N),
                "compression_ratio": core.compression_ratio(k, M, N),
                "mse": err,
                "psnr": core.psnr(err),
                "energy_ratio": core.energy_ratio(s, k),
            }
        )
    info = {
        "shape": (M, N),
        "singular_values": s,
        "fro2": fro2,
        "U": U,
        "Vt": Vt,
        "rows": rows,
    }
    return info, rows


def run_block_curves(A: np.ndarray, targets: tuple[int, ...]) -> tuple[list[dict], list[dict]]:
    """计算全局/分块 SVD 的 PSNR–压缩率曲线，并在等存储预算下对比。

    分块时每块各自保留 k 个奇异值，存储量为 ``块数*k*(2b+1)``；同一个 k 下
    分块的存储比全局大得多，所以直接比 PSNR 不公平，图 4 与对比表都以
    “压缩率相同”为基准：在分块曲线上用线性插值取到与全局相同的压缩率。
    """
    M, N = A.shape
    U, s, Vt = core.svd_decompose(A)
    curves: list[dict] = []
    for k in range(1, min(DENSE_MAX_K, min(M, N)) + 1):
        Ak = core.reconstruct(U, s, Vt, k)
        curves.append(
            {
                "method": "global",
                "block_size": 0,
                "k": k,
                "compression_ratio": core.compression_ratio(k, M, N),
                "psnr": core.psnr(core.mse(A, Ak)),
            }
        )
    for block_size in BLOCK_SIZES:
        for k in range(1, min(DENSE_MAX_K, block_size) + 1):
            Ak = core.block_svd(A, k, block_size)
            curves.append(
                {
                    "method": f"block{block_size}",
                    "block_size": block_size,
                    "k": k,
                    "compression_ratio": core.block_compression_ratio(k, M, N, block_size),
                    "psnr": core.psnr(core.mse(A, Ak)),
                }
            )

    def curve_of(method: str) -> tuple[np.ndarray, np.ndarray]:
        pts = sorted((r for r in curves if r["method"] == method), key=lambda r: r["compression_ratio"])
        return np.array([p["compression_ratio"] for p in pts]), np.array([p["psnr"] for p in pts])

    cg, pg = curve_of("global")
    gaps: list[dict] = []
    for k in targets:
        cr = core.compression_ratio(k, M, N)
        row = {"target_cr": cr, "k_global": int(k), "psnr_global": float(np.interp(cr, cg, pg))}
        for block_size in BLOCK_SIZES:
            cb, pb = curve_of(f"block{block_size}")
            row[f"psnr_block{block_size}"] = float(np.interp(cr, cb, pb))
            row[f"gap{block_size}"] = row["psnr_global"] - row[f"psnr_block{block_size}"]
        gaps.append(row)
    return curves, gaps


def print_table(rows: list[dict]) -> None:
    """打印指标表（有 pandas 用 pandas，没有就手写对齐）。"""
    headers = ["k", "存储元素数", "压缩率 rho_k", "压缩倍数", "MSE", "PSNR/dB", "能量占比"]
    table = [
        [
            row["k"],
            row["storage_elements"],
            f"{row['compression_ratio']:.4f}",
            f"{1.0 / row['compression_ratio']:.2f}x",
            f"{row['mse']:.6e}",
            f"{row['psnr']:.2f}",
            f"{row['energy_ratio'] * 100:.2f}%",
        ]
        for row in rows
    ]
    try:
        import pandas as pd

        print(pd.DataFrame(table, columns=headers).to_string(index=False))
    except Exception:
        widths = [max(len(str(headers[i])), *(len(str(r[i])) for r in table)) for i in range(len(headers))]
        print("  ".join(str(h).ljust(w) for h, w in zip(headers, widths)))
        for line in table:
            print("  ".join(str(c).ljust(w) for c, w in zip(line, widths)))


class Checker:
    """收集检验结果，最后统一判定。"""

    def __init__(self) -> None:
        self.items: list[tuple[str, bool, str]] = []

    def check(self, name: str, ok: bool, detail: str = "") -> None:
        self.items.append((name, bool(ok), detail))
        print(f"[{'PASS' if ok else 'FAIL'}] {name}" + (f"  ({detail})" if detail else ""))

    @property
    def ok(self) -> bool:
        return all(flag for _, flag, _ in self.items)

    def summary(self) -> str:
        passed = sum(1 for _, flag, _ in self.items if flag)
        return f"{passed}/{len(self.items)} 项检验通过"


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="SVD 低秩逼近图像压缩实验")
    parser.add_argument("--image", type=Path, default=DEFAULT_IMAGE, help="输入照片路径")
    parser.add_argument("--size", type=int, default=512, help="处理为 size x size 灰度图")
    parser.add_argument("--outdir", type=Path, default=DEFAULT_OUTDIR, help="结果输出目录")
    parser.add_argument("--k", type=int, nargs="+", default=list(DEFAULT_K), help="保留的奇异值个数")
    args = parser.parse_args(argv)

    image_path: Path = args.image
    if not image_path.exists():
        print(f"错误：找不到图像 {image_path}", file=sys.stderr)
        return 2
    k_grid = tuple(sorted({int(k) for k in args.k}))
    outdir: Path = args.outdir
    (outdir / "figures").mkdir(parents=True, exist_ok=True)

    t0 = time.perf_counter()
    A = core.load_gray_image(image_path, size=args.size)
    M, N = A.shape
    with Image.open(image_path) as im:
        original_size = list(im.size)
    print(f"图像：{image_path}  原始 {original_size[0]}x{original_size[1]} -> 灰度 {M}x{N}")
    print(f"预处理：EXIF 摆正 -> 灰度 -> 中心裁剪 -> LANCZOS 缩放 -> 归一化 [0,1]")

    info, rows = run_global_grid(A, k_grid)
    s = info["singular_values"]
    print(f"秩：min(M,N) = {min(M, N)}；前 6 个奇异值 = {np.round(s[:6], 2).tolist()}")
    print()
    print_table(rows)
    print()

    # ---- 写 metrics.csv -------------------------------------------------
    metrics_path = outdir / "metrics.csv"
    with open(metrics_path, "w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(
            fh, fieldnames=["k", "storage_elements", "compression_ratio", "mse", "psnr", "energy_ratio"]
        )
        writer.writeheader()
        for row in rows:
            writer.writerow(
                {
                    "k": row["k"],
                    "storage_elements": row["storage_elements"],
                    "compression_ratio": f"{row['compression_ratio']:.6f}",
                    "mse": f"{row['mse']:.6e}",
                    "psnr": f"{row['psnr']:.4f}",
                    "energy_ratio": f"{row['energy_ratio']:.6f}",
                }
            )
    print(f"已写出：{metrics_path.relative_to(ROOT)}  （{len(rows)} 行）")

    # ---- 分块对比数据 ---------------------------------------------------
    curves, gaps = run_block_curves(A, k_grid)
    curve_path = outdir / "metrics_block.csv"
    with open(curve_path, "w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=["method", "block_size", "k", "compression_ratio", "psnr"])
        writer.writeheader()
        for row in curves:
            writer.writerow(
                {
                    "method": row["method"],
                    "block_size": row["block_size"],
                    "k": row["k"],
                    "compression_ratio": f"{row['compression_ratio']:.6f}",
                    "psnr": format_float(row["psnr"]),
                }
            )
    print(f"已写出：{curve_path.relative_to(ROOT)}  （{len(curves)} 行）")

    gap_path = outdir / "block_gap.csv"
    gap_fields = ["k_global", "target_cr", "psnr_global"]
    for block_size in BLOCK_SIZES:
        gap_fields += [f"psnr_block{block_size}", f"gap{block_size}"]
    with open(gap_path, "w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=gap_fields)
        writer.writeheader()
        for row in gaps:
            record = {name: (row[name] if isinstance(row[name], int) else f"{row[name]:.4f}") for name in gap_fields}
            writer.writerow(record)
    print(f"已写出：{gap_path.relative_to(ROOT)}  （{len(gaps)} 行）")
    print()
    print("等存储预算下的对比（压缩率相同）：")
    for row in gaps:
        print(
            f"  k_global={row['k_global']:>3}  CR={row['target_cr']:.4f}  "
            f"全局 {row['psnr_global']:.2f} dB | 2x2 {row['psnr_block256']:.2f} dB "
            f"(差 {row['gap256']:+.2f}) | 4x4 {row['psnr_block128']:.2f} dB (差 {row['gap128']:+.2f})"
        )

    # ---- 按目标 PSNR 反解所需 k（报告表 2） ------------------------------
    target_rows = []
    rank = int(min(M, N))
    for target in TARGET_PSNR:
        k_req = core.k_for_psnr(s, target, M, N)
        Ak = core.reconstruct(info["U"], s, info["Vt"], k_req)
        target_rows.append(
            {
                "target_psnr": target,
                "k": int(k_req),
                "storage_elements": core.storage_elements(k_req, M, N),
                "compression_ratio": core.compression_ratio(k_req, M, N),
                "psnr_measured": core.psnr(core.mse(A, Ak)),
                "energy_ratio": core.energy_ratio(s, k_req),
                "note": "已达满秩，失去压缩意义" if k_req >= rank else "",
            }
        )
    target_path = outdir / "target_k.csv"
    with open(target_path, "w", newline="", encoding="utf-8") as fh:
        fields = ["target_psnr", "k", "storage_elements", "compression_ratio", "psnr_measured", "energy_ratio", "note"]
        writer = csv.DictWriter(fh, fieldnames=fields)
        writer.writeheader()
        for row in target_rows:
            writer.writerow(
                {
                    "target_psnr": row["target_psnr"],
                    "k": row["k"],
                    "storage_elements": row["storage_elements"],
                    "compression_ratio": f"{row['compression_ratio']:.6f}",
                    "psnr_measured": f"{row['psnr_measured']:.4f}",
                    "energy_ratio": f"{row['energy_ratio']:.6f}",
                    "note": row["note"],
                }
            )
    print(f"已写出：{target_path.relative_to(ROOT)}  （{len(target_rows)} 行）")
    print("按目标 PSNR 反解所需 k：")
    for row in target_rows:
        print(
            f"  ≥{row['target_psnr']} dB -> k={row['k']:>3}  ρ={row['compression_ratio']:.4f}  "
            f"实测 {row['psnr_measured']:.2f} dB  {row['note']}"
        )

    # ---- 图像来源与运行环境 ---------------------------------------------
    k95 = core.k_for_energy(s, 0.95)
    try:
        image_rel = image_path.resolve().relative_to(ROOT).as_posix()
    except ValueError:
        image_rel = str(image_path)
    source = {
        "image": image_rel,
        "original_size": original_size,
        "processed_size": [int(M), int(N)],
        "sha256": sha256_file(image_path),
        "image_bytes": image_path.stat().st_size,
        "sigma": {
            "sigma_1": float(s[0]),
            "sigma_5": float(s[4]),
            "sigma_50": float(s[49]),
            "sigma_200": float(s[199]),
        },
        "k_grid": [int(k) for k in k_grid],
        "license": "作者自摄，保留所有权利；已去除 EXIF 元数据",
        "preprocess": "EXIF 摆正 -> 灰度 -> 中心裁剪为正方形 -> LANCZOS 缩放到 NxN -> 除以 255 归一化",
        "rank": int(min(M, N)),
        "k_for_energy_95": int(k95),
        "timestamp": datetime.now().astimezone().isoformat(timespec="seconds"),
        "generated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        "environment": {
            "python": sys.version.split()[0],
            "numpy": np.__version__,
            "pandas": version_of("pandas"),
            "matplotlib": version_of("matplotlib"),
            "pillow": version_of("PIL"),
            "scikit_image": version_of("skimage"),
        },
    }
    source_path = outdir / "source.json"
    source_path.write_text(json.dumps(source, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"已写出：{source_path.relative_to(ROOT)}")

    # ---- 检验 -----------------------------------------------------------
    print()
    print("==== 检验 ====")
    checker = Checker()
    psnrs = [row["psnr"] for row in rows]
    mses = [row["mse"] for row in rows]
    checker.check(
        "PSNR 随 k 严格单调上升",
        all(b > a for a, b in zip(psnrs, psnrs[1:])),
        f"k={k_grid[0]} 的 {psnrs[0]:.2f} dB -> k={k_grid[-1]} 的 {psnrs[-1]:.2f} dB",
    )
    checker.check(
        "MSE 随 k 严格单调下降",
        all(b < a for a, b in zip(mses, mses[1:])),
        f"{mses[0]:.3e} -> {mses[-1]:.3e}",
    )
    rel_err = max(
        abs(core.theory_mse(s, k, M, N) - row["mse"]) / max(row["mse"], 1e-30) for k, row in zip(k_grid, rows)
    )
    checker.check("实测 MSE 与 Eckart-Young 解析值一致", rel_err < 1e-9, f"最大相对偏差 {rel_err:.1e}")
    storage_ok = all(
        row["storage_elements"] == int(k * (M + N + 1))
        and abs(row["compression_ratio"] - row["storage_elements"] / (M * N)) < 1e-12
        for k, row in zip(k_grid, rows)
    )
    checker.check("压缩率公式 k(M+N+1)/(MN) 与存储元素数一致", storage_ok, f"M=N={M}")
    parseval = abs(info["fro2"] - float(np.sum(s * s))) / info["fro2"]
    checker.check("Parseval 能量恒等式 sum(sigma_i^2) = ||A||_F^2", parseval < 1e-12, f"相对偏差 {parseval:.1e}")
    full_err = core.mse(A, core.reconstruct(info["U"], s, info["Vt"], min(M, N)))
    checker.check("满秩重建误差接近机器精度", full_err < 1e-20, f"MSE = {full_err:.1e}")
    skimage_gap: float | None = None
    try:
        from skimage.metrics import peak_signal_noise_ratio as sk_psnr

        max_gap = 0.0
        U, Vt = info["U"], info["Vt"]
        for k, row in zip(k_grid, rows):
            Ak = core.reconstruct(U, s, Vt, k)
            max_gap = max(max_gap, abs(float(sk_psnr(A, Ak, data_range=1.0)) - row["psnr"]))
        skimage_gap = max_gap
        checker.check("PSNR 与 scikit-image 实现一致", max_gap < 1e-9, f"最大偏差 {max_gap:.1e} dB")
    except Exception as exc:  # pragma: no cover - 可选依赖
        print(f"[SKIP] PSNR 与 scikit-image 交叉核对（{exc.__class__.__name__}: {exc}）")

    checks_path = outdir / "checks.json"
    checks = {
        "all_passed": checker.ok,
        "summary": checker.summary(),
        "items": [{"name": name, "passed": flag, "detail": detail} for name, flag, detail in checker.items],
        "max_rel_mse_error": rel_err,
        "parseval_rel_error": parseval,
        "full_rank_mse": full_err,
        "psnr_vs_skimage_max_gap_db": skimage_gap,
    }
    checks_path.write_text(json.dumps(checks, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"已写出：{checks_path.relative_to(ROOT)}")

    elapsed = time.perf_counter() - t0
    print()
    print(f"{checker.summary()}；用时 {elapsed:.1f} s")
    print(f"参考：累计能量 eta_k >= 95% 需要 k = {k95}")
    return 0 if checker.ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
