"""截断奇异值分解（SVD）用于灰度图像低秩逼近的核心函数。

约定
----
* 图像矩阵 ``A`` 为 float64、形状 ``(M, N)``，像素值已归一化到 ``[0, 1]``；
* ``k`` 为保留的奇异值个数（即秩-k 截断的秩），满足 ``0 <= k <= min(M, N)``；
* 误差一律用 Frobenius 范数度量，它与逐元素均方误差只差一个因子 ``M*N``：
  ``MSE = ||A - A_k||_F^2 / (M*N)``；
* PSNR 的峰值取 ``1``（图像已归一化），与取 255 的口径等价。

存储口径
--------
秩-k 截断只需保存 ``U`` 的 k 列（``M*k`` 个数）、``V`` 的 k 列（``N*k`` 个数）
以及 k 个奇异值，共 ``k*(M+N+1)`` 个实数，而不是 ``M*N`` 个像素。
本模块把 ``k*(M+N+1)/(M*N)`` 定义为压缩率（存储元素数之比，小于 1 表示省存储），
其倒数称为压缩倍数。
"""

from __future__ import annotations

import warnings
from pathlib import Path

import numpy as np
from PIL import Image, ImageOps

__all__ = [
    "block_compression_ratio",
    "block_size_ok",
    "block_storage_elements",
    "block_svd",
    "compression_factor",
    "compression_ratio",
    "cumulative_energy",
    "energy_ratio",
    "k_for_energy",
    "k_for_psnr",
    "load_gray_image",
    "mse",
    "psnr",
    "reconstruct",
    "storage_elements",
    "svd_decompose",
    "theory_mse",
    "theory_psnr",
]


# --------------------------------------------------------------------------
# 图像读入
# --------------------------------------------------------------------------
def load_gray_image(path: str | Path, size: int = 512) -> np.ndarray:
    """读入一张照片并转成 ``size x size`` 的灰度矩阵（float64，值域 [0,1]）。

    处理步骤：按 EXIF 方向摆正 -> 转灰度 -> 中心裁剪为正方形 -> LANCZOS 缩放。
    中心裁剪是为了保持长宽比，避免把 4:3 的手机照片直接拉成正方形造成形变。
    由于只保留 ``size x size`` 的缩放结果，上千万像素的手机原图也能直接处理。
    """
    with Image.open(path) as im:
        im = ImageOps.exif_transpose(im).convert("L")
        w, h = im.size
        side = min(w, h)
        left, top = (w - side) // 2, (h - side) // 2
        im = im.crop((left, top, left + side, top + side))
        im = im.resize((int(size), int(size)), Image.LANCZOS)
        arr = np.asarray(im, dtype=np.float64) / 255.0
    return arr


# --------------------------------------------------------------------------
# SVD 与截断重建
# --------------------------------------------------------------------------
def _clip_k(k: int, kmax: int) -> int:
    """把 k 限制在 [0, kmax]；越界时给出警告而不是静默改值。"""
    k = int(k)
    if k < 0:
        warnings.warn(f"k={k} 为负，已按 0 处理", RuntimeWarning, stacklevel=2)
        return 0
    if k > kmax:
        warnings.warn(f"k={k} 超过 min(M,N)={kmax}，已截断为 {kmax}", RuntimeWarning, stacklevel=2)
        return int(kmax)
    return k


def svd_decompose(A: np.ndarray) -> tuple[np.ndarray, np.ndarray, np.ndarray]:
    """对矩阵 A 做薄 SVD，返回 ``(U, s, Vt)``，满足 ``A = U @ diag(s) @ Vt``。

    使用 ``full_matrices=False``：只计算 ``min(M, N)`` 个奇异三元组，正好够用。
    numpy 返回的奇异值已按降序排列。
    """
    A = np.asarray(A, dtype=np.float64)
    U, s, Vt = np.linalg.svd(A, full_matrices=False)
    return U, s, Vt


def reconstruct(U: np.ndarray, s: np.ndarray, Vt: np.ndarray, k: int) -> np.ndarray:
    """用前 k 个奇异三元组重建：``A_k = sum_{i<=k} s_i * u_i @ v_i^T``。"""
    k = _clip_k(k, s.size)
    return (U[:, :k] * s[:k]) @ Vt[:k, :]


# --------------------------------------------------------------------------
# 存储量、压缩率、误差指标
# --------------------------------------------------------------------------
def storage_elements(k: int, M: int, N: int) -> int:
    """秩-k 表示需要保存的实数个数：``k*(M+N+1)``。"""
    k = max(0, min(int(k), min(M, N)))
    return int(k * (M + N + 1))


def compression_ratio(k: int, M: int, N: int) -> float:
    """压缩率 ``rho_k = k*(M+N+1) / (M*N)``（存储元素数之比）。"""
    return storage_elements(k, M, N) / float(M * N)


def compression_factor(k: int, M: int, N: int) -> float:
    """压缩倍数 ``1 / rho_k``，即原图元素数是压缩后元素数的多少倍。"""
    rho = compression_ratio(k, M, N)
    return float("inf") if rho <= 0.0 else 1.0 / rho


def mse(A: np.ndarray, Ak: np.ndarray) -> float:
    """均方误差 ``MSE = ||A - A_k||_F^2 / (M*N)``。"""
    diff = np.asarray(A, dtype=np.float64) - np.asarray(Ak, dtype=np.float64)
    return float(np.sum(diff * diff) / diff.size)


def psnr(value: float, peak: float = 1.0) -> float:
    """峰值信噪比 ``PSNR = 10 * log10(peak^2 / MSE)``；MSE 为 0 时返回 inf。"""
    if value <= 0.0:
        return float("inf")
    return float(10.0 * np.log10(peak * peak / value))


def energy_ratio(s: np.ndarray, k: int) -> float:
    """前 k 个奇异值占总平方能量的比例 ``eta_k``。"""
    s = np.asarray(s, dtype=np.float64)
    total = float(np.sum(s * s))
    if total <= 0.0:
        return 1.0
    k = _clip_k(k, s.size)
    return float(np.sum(s[:k] ** 2) / total)


def cumulative_energy(s: np.ndarray) -> np.ndarray:
    """累计能量曲线 ``eta_k``，长度为 ``len(s)``，单调不减、末端为 1。"""
    s = np.asarray(s, dtype=np.float64)
    total = float(np.sum(s * s))
    if total <= 0.0:
        return np.ones_like(s)
    return np.cumsum(s * s) / total


def k_for_energy(s: np.ndarray, tau: float = 0.95) -> int:
    """满足累计能量 ``eta_k >= tau`` 的最小 k。"""
    if not 0.0 < tau <= 1.0:
        raise ValueError("tau 必须落在 (0, 1] 区间")
    eta = cumulative_energy(s)
    idx = int(np.searchsorted(eta, tau, side="left")) + 1
    return int(min(max(idx, 1), eta.size))


def k_for_psnr(s: np.ndarray, target_db: float, M: int, N: int, peak: float = 1.0) -> int:
    """给定目标 PSNR（dB），由解析式反解满足要求的最小 k。

    PSNR_k = 10 lg(peak^2 / MSE_k)，故所需 MSE 上限为 peak^2 * 10^(-target/10)，
    再由 MSE_k = sum_{i>k} s_i^2 / (MN) 得到尾部能量预算，找最小的 k。
    若 k <= min(M,N) 内无法达到目标，返回 min(M,N)（此时已是满秩）。
    """
    target_mse = (peak * peak) * 10.0 ** (-float(target_db) / 10.0)
    budget = target_mse * float(M * N)
    s = np.asarray(s, dtype=np.float64)
    tail = np.cumsum((s * s)[::-1])[::-1]  # tail[i] = sum_{j>=i} s_j^2
    ok = np.nonzero(tail <= budget)[0]
    return int(ok[0]) if ok.size else int(s.size)


def theory_mse(s: np.ndarray, k: int, M: int, N: int) -> float:
    """Eckart-Young 推论：``MSE_k = sum_{i>k} s_i^2 / (M*N)``（无需重建即可预测）。"""
    s = np.asarray(s, dtype=np.float64)
    k = _clip_k(k, s.size)
    return float(np.sum(s[k:] ** 2) / float(M * N))


def theory_psnr(s: np.ndarray, k: int, M: int, N: int, peak: float = 1.0) -> float:
    """由解析 MSE 直接算出的 PSNR，用于与实测值对照。"""
    return psnr(theory_mse(s, k, M, N), peak=peak)


# --------------------------------------------------------------------------
# 分块 SVD（用于与全局 SVD 对比）
# --------------------------------------------------------------------------
def block_size_ok(M: int, N: int, block_size: int) -> bool:
    """块边长能否整除图像长宽。"""
    b = int(block_size)
    return b > 0 and M % b == 0 and N % b == 0


def block_storage_elements(k: int, M: int, N: int, block_size: int) -> int:
    """分块存储量：块数 * k * (b+b+1)，每块各自保留 k 个奇异值。"""
    b = int(block_size)
    if not block_size_ok(M, N, b):
        raise ValueError(f"块边长 {b} 不能整除图像 {M}x{N}")
    n_blocks = (M // b) * (N // b)
    k = max(0, min(int(k), b))
    return int(n_blocks * k * (b + b + 1))


def block_compression_ratio(k: int, M: int, N: int, block_size: int) -> float:
    """分块压缩率 ``块数*k*(2b+1) / (M*N)``。"""
    return block_storage_elements(k, M, N, block_size) / float(M * N)


def block_svd(A: np.ndarray, k: int, block_size: int) -> np.ndarray:
    """把 A 切成若干 ``block_size x block_size`` 小块，每块独立做秩-k 截断重建。

    返回重建后的整幅矩阵。k 超过块边长时按块边长截断。
    """
    A = np.asarray(A, dtype=np.float64)
    M, N = A.shape
    b = int(block_size)
    if not block_size_ok(M, N, b):
        raise ValueError(f"块边长 {b} 不能整除图像 {M}x{N}")
    k = _clip_k(k, b)
    out = np.empty_like(A)
    for i in range(M // b):
        for j in range(N // b):
            block = A[i * b : (i + 1) * b, j * b : (j + 1) * b]
            U, s, Vt = np.linalg.svd(block, full_matrices=False)
            out[i * b : (i + 1) * b, j * b : (j + 1) * b] = reconstruct(U, s, Vt, k)
    return out
