# 基于奇异值分解（SVD）的图像压缩实验分析

矩阵分析课程期末报告 + 配套代码仓库。把一幅自摄灰度照片看成 512×512 的实矩阵 $A$，做秩-$k$ 截断
奇异值分解，用 $A_k=\sum_{i\le k}\sigma_i u_i v_i^{\mathsf T}$ 重建，定量分析**压缩率与重建质量的关系**，
并用实验验证 Eckart–Young 定理给出的误差解析式。

- 报告：[report/课程报告.docx](report/课程报告.docx)（8 页，含封面与参考文献）
- 主数据：[results/metrics.csv](results/metrics.csv)；分块对比：[results/block_gap.csv](results/block_gap.csv)
- 图：[results/figures/](results/figures/) 下 4 张 PNG，报告中的图与它们一一对应

![重建对比](results/figures/fig1_reconstruction.png)

## 目录结构

```
.
├── data/test_image.jpg          # 自摄手机照片（4080×3056，无 EXIF，实验时预处理为 512×512 灰度）
├── src/
│   ├── svd_core.py              # SVD 分解、截断重建、压缩率、MSE、PSNR、分块 SVD
│   ├── experiment.py            # 主实验：k=5..200 → metrics.csv、target_k.csv，并做 7 项检验
│   ├── plots.py                 # 生成 4 张图（会校验图片与数据是否一致）
│   └── run_all.py               # 一键运行：实验 → 绘图 → 报告
├── results/
│   ├── metrics.csv              # k、存储元素数、压缩率、MSE、PSNR、累计能量
│   ├── metrics_block.csv        # 全局 / 2×2 / 4×4 分块的 PSNR–压缩率曲线
│   ├── block_gap.csv            # 同一压缩率下全局与分块的 PSNR 对比
│   ├── target_k.csv             # 按目标 PSNR 反解所需的最小 k
│   ├── source.json              # 图像来源、SHA-256、奇异值摘要、软件版本
│   ├── checks.json              # 7 项检验结果与误差数字
│   └── figures/                 # fig1..fig4（报告引用）
├── report/
│   ├── build_report.py          # 从 CSV/JSON 生成 docx（数字不手抄，生成前校验图文一致）
│   ├── 课程报告.docx             # 提交版报告
│   └── 课程报告.pdf              # 预览版（由 docx 转换，便于核对排版）
├── requirements.txt
└── 要求大纲.txt                  # 课程要求原文
```

## 快速开始

```bash
pip install -r requirements.txt
python src/run_all.py          # 实验 → 绘图 → 报告，一条命令跑完
```

Windows 下也可以直接双击 `start.bat`（内部调用 `run_all.py`）。若想分步执行：

```bash
python src/experiment.py       # 跑实验，写 results/*.csv|json，并执行 7 项检验
python src/plots.py            # 生成 4 张图，并校验图片与数据一致
python report/build_report.py  # 生成 report/课程报告.docx（需要 python-docx）
```

本机实测环境：Python 3.11.18、NumPy 2.3.5、pandas 3.1.1、Matplotlib 3.11.2、scikit-image 0.26.0、
python-docx 1.2.0。

## 换图步骤（重要）

1. 把新照片覆盖为 `data/test_image.jpg`；
2. 双击 `start.bat`，或运行 `python src/run_all.py`。

三步会按顺序完成。**不要只跑 `plots.py`**：换图后若没有重跑实验，`plots.py` 会检测到图片的
SHA-256 与 `results/source.json` 记录不一致，直接报错并提示先运行 `experiment.py`，避免图 1 用新图、
图 2–4 用旧数据的混用问题；同样，`build_report.py` 会检查图片与数据是否一致、图片是否比数据新，
不满足就报错而不是静默生成旧报告。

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

结论要点（详见报告第 3、4 章）：

1. **压缩率与质量此消彼长**：k=50 时以 19.55% 的存储达到 34.64 dB，k=200 时以 78.20% 的存储达到
   53.31 dB——后者几乎不省存储。
2. **能量占比不能当质量指标**：k=5 时累计能量已达 99.35%，PSNR 只有 26.45 dB；能量饱和后质量仍有
   很大提升空间。
3. **误差可提前预测**：实测 MSE 与 Eckart–Young 解析值的最大相对偏差为 6.9×10⁻¹⁶；据此可按目标
   PSNR 反解 k（见 `results/target_k.csv`：30 dB→k=19，40 dB→k=98，50 dB→k=178）。
4. **同一存储预算下分块 SVD 更差**：2×2 分块低 0.59–7.70 dB，4×4 分块低 0.75–9.03 dB；分块的价值在
   并行与局部处理，而不是提高质量。

## 数据来源与许可

`data/test_image.jpg` 为作者自摄照片（海边日落，原尺寸 4080×3056，无 EXIF），实验时按 EXIF 摆正、
转灰度、中心裁剪为正方形、LANCZOS 缩放到 512×512 并归一化到 [0,1]，SHA-256 记录在
`results/source.json`。代码与报告仅用于课程作业。

## 复现与检验

`src/experiment.py` 内置 7 项检验（未安装 scikit-image 时为 6 项），全部通过才返回 0：

1. PSNR 随 k 严格单调上升；
2. MSE 随 k 严格单调下降；
3. 实测 MSE 与 Eckart–Young 解析值一致（相对偏差 < 1e-9）；
4. 压缩率公式与存储元素数逐行一致；
5. Parseval 能量恒等式 $\sum\sigma_i^2=\lVert A\rVert_F^2$；
6. 满秩重建误差接近机器精度；
7. PSNR 与 scikit-image 的 `peak_signal_noise_ratio` 一致。

局限：只处理灰度图，压缩率按“存储元素数”计算，未做量化与熵编码，因此不能与 JPEG 的比特流压缩比
直接比较；实验只使用一幅图像，结论的普适性有待更多样本检验。报告的 4.2 节对此有讨论。
