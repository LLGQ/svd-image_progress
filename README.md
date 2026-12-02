# 基于奇异值分解（SVD）的图像压缩实验分析

矩阵分析课程期末报告 + 配套代码仓库。把一幅自摄灰度照片看成 512×512 的实矩阵 $A$，对它做
秩-$k$ 截断奇异值分解，用 $A_k=\sum_{i\le k}\sigma_i u_i v_i^{\mathsf T}$ 重建，定量分析
**压缩率与图像质量的权衡**，并用实验验证 Eckart–Young 定理给出的误差解析式。

- 报告：`report/课程报告.docx`（8 页，含封面；另有 `report/课程报告.pdf` 仅供预览）
- 数据：`results/metrics.csv`（主结果）、`results/metrics_block.csv`（分块对比曲线）
- 图：`results/figures/` 下 4 张 PNG，报告中的图与它们一一对应

![重建对比](results/figures/fig1_reconstruction.png)

## 目录结构

```
.
├── data/test_image.jpg          # 自摄手机照片（4080×3056，已去 EXIF，实验时预处理为 512×512 灰度）
├── src/
│   ├── svd_core.py              # SVD 分解、截断重建、压缩率、MSE、PSNR、分块 SVD
│   ├── experiment.py            # 主实验：k=5,10,20,50,100,200 → metrics.csv + 自动检验
│   └── plots.py                 # 生成 4 张图
├── results/
│   ├── metrics.csv              # k、存储元素数、压缩率、MSE、PSNR、累计能量
│   ├── metrics_block.csv        # 全局 / 2×2 分块 / 4×4 分块的 PSNR–压缩率曲线
│   ├── block_gap.csv            # 等存储预算下全局与分块的 PSNR 差值
│   ├── source.json              # 图像来源、SHA-256、预处理、软件版本
│   ├── checks.json              # 7 项检验的通过情况与误差数字
│   └── figures/                 # fig1..fig4（报告引用）
├── report/
│   ├── build_report.py          # 从 CSV/JSON 生成 docx（数字不手抄）
│   ├── 课程报告.docx             # 提交版报告
│   └── 课程报告.pdf              # 预览版（由 docx 转换）
├── requirements.txt
└── 要求大纲.txt                  # 课程要求原文
```

## 快速开始

```bash
pip install -r requirements.txt

python src/experiment.py     # 跑实验，写 results/metrics.csv 等，并执行 7 项检验
python src/plots.py          # 生成 results/figures/ 下 4 张图
python report/build_report.py  # 生成 report/课程报告.docx
```

三条命令都从仓库根目录执行；`experiment.py` 若任一检验不通过会以非零码退出。
本机实测环境：Python 3.11.18、NumPy 2.3.5、pandas 3.1.1、Matplotlib 3.11.2、
Pillow 13.0.0、scikit-image 0.26.0、python-docx 1.2.0。

## 主要结果

| k | 存储元素数 | 压缩率 ρ_k | 压缩倍数 | MSE | PSNR/dB | 累计能量 η_k |
|---|---|---|---|---|---|---|
| 5 | 5,125 | 1.96% | 51.15× | 2.26e−03 | 26.45 | 99.35% |
| 10 | 10,250 | 3.91% | 25.58× | 1.57e−03 | 28.03 | 99.55% |
| 20 | 20,500 | 7.82% | 12.79× | 9.26e−04 | 30.33 | 99.74% |
| 50 | 51,250 | 19.55% | 5.12× | 3.43e−04 | 34.64 | 99.90% |
| 100 | 102,500 | 39.10% | 2.56× | 9.44e−05 | 40.25 | 99.97% |
| 200 | 205,000 | 78.20% | 1.28× | 4.66e−06 | 53.31 | 100.00% |

压缩率按 $\rho_k=k(M+N+1)/(MN)$（存储元素数之比，越小越省）计算；512×512 原图共 262 144 个元素。

要点：

1. PSNR 随 $k$ 单调上升、MSE 单调下降；实测 MSE 与解析值 $\sum_{i>k}\sigma_i^2/(MN)$
   的最大相对偏差为 6.9×10⁻¹⁶，验证了 Eckart–Young 定理。
2. 能量占比不是质量指标：$k=5$ 时累计能量已达 99.35%，PSNR 却只有 26.45 dB。
3. 同一存储预算下，全局 SVD 的 PSNR 比 2×2 分块高 0.67–7.70 dB、比 4×4 分块最多高 9.03 dB。

## 数据来源与许可

`data/test_image.jpg` 为作者自摄照片（海边日落，原尺寸 4080×3056），已去除 EXIF 元数据；
实验时按 EXIF 摆正、转灰度、中心裁剪为正方形、LANCZOS 缩放到 512×512 并归一化到 [0,1]。
原图的 SHA-256 记录在 `results/source.json` 中。仓库代码与报告仅用于课程作业。

## 换成自己的照片

把任意一张照片覆盖 `data/test_image.jpg`，然后重跑：

```bash
python src/experiment.py
python src/plots.py
python report/build_report.py
```

报告中的文字、表格、图注数字都从 `results/*.csv|json` 读取，会随新数据一起更新，
不会出现“文字与图不符”。代码对手机原图的大尺寸没有依赖：读入后统一缩放到 512×512。

## 复现与检验

`src/experiment.py` 内置 7 项检验（未安装 scikit-image 时为 6 项），全部通过才返回 0：

1. PSNR 随 k 严格单调上升；
2. MSE 随 k 严格单调下降；
3. 实测 MSE 与 Eckart–Young 解析值一致（相对偏差 < 1e-9）；
4. 压缩率公式与存储元素数逐行一致；
5. Parseval 能量恒等式 $\sum\sigma_i^2=\lVert A\rVert_F^2$；
6. 满秩重建误差接近机器精度；
7. PSNR 与 scikit-image 的 `peak_signal_noise_ratio` 一致。

结果与限制：本实验只处理灰度图，未做量化与熵编码，因此“压缩倍数”是**元素数口径**，
与 JPEG 的比特流压缩比不可直接比较；报告的 4.3–4.4 节对此有讨论。
