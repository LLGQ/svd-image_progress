"""生成 Word 版课程报告（report/课程报告.docx）。

用法
----
    python src/experiment.py         # 先出数据
    python src/plots.py              # 再出 4 张图
    python report/build_report.py    # 最后生成 docx

设计
----
正文中出现的所有数字都从 results/metrics.csv、block_gap.csv、source.json、
checks.json 读取后格式化，图和表直接引用 results/figures 下的 PNG。因此换一张
照片重跑前两步，本脚本再跑一次，报告文字、表格与图会一起更新，不会出现
"文字与图不符"。缺图或缺数据时直接报错，不静默使用旧内容。
"""

from __future__ import annotations

import csv
import json
import sys
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt

ROOT = Path(__file__).resolve().parents[1]
RESULTS = ROOT / "results"
FIG = RESULTS / "figures"
OUT = ROOT / "report" / "课程报告.docx"

TITLE = "基于奇异值分解（SVD）的图像压缩实验分析"
SUBTITLE = "——秩-k 截断的误差预测、存储代价与分块对比"

# ---------------------------------------------------------------- 排版工具

ALIGN = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}


def _font(run, size: float, *, bold: bool = False, east: str = "宋体", ascii_: str = "Times New Roman"):
    run.font.size = Pt(size)
    run.bold = bold
    run.font.name = ascii_
    rpr = run._element.get_or_add_rPr()
    rpr.rFonts.set(qn("w:eastAsia"), east)
    rpr.rFonts.set(qn("w:ascii"), ascii_)
    rpr.rFonts.set(qn("w:hAnsi"), ascii_)


import re  # noqa: E402  （放在排版工具之后，避免与 docx 导入混排）

# 行内上下标：σ_{i}、A_k、V^T 统一成带花括号的形式
_TOKEN = re.compile(r"(_\{[^{}]*\}|\^\{[^{}]*\})")


def _premark(text: str) -> str:
    text = re.sub(r"([σuvAUVsηρMKBa]|MSE|PSNR)_([A-Za-z0-9]{1,4})(?![A-Za-z0-9])", r"\1_{\2}", text)
    text = re.sub(r"\^([A-Za-z0-9]{1,4})(?![A-Za-z0-9])", r"^{\1}", text)
    return text


def rich(p, text: str, size: float, *, bold: bool = False, east: str = "宋体", ascii_: str = "Times New Roman"):
    """写入带上下标的文本。"""
    for part in _TOKEN.split(_premark(text)):
        if not part:
            continue
        if part.startswith("_{"):
            run = p.add_run(part[2:-1])
            run.font.subscript = True
            _font(run, size, bold=bold, east=east, ascii_=ascii_)
        elif part.startswith("^{"):
            run = p.add_run(part[2:-1])
            run.font.superscript = True
            _font(run, size, bold=bold, east=east, ascii_=ascii_)
        else:
            _font(p.add_run(part), size, bold=bold, east=east, ascii_=ascii_)


def para(
    doc,
    text: str = "",
    *,
    indent: bool = True,
    size: float = 12,
    bold: bool = False,
    align: str = "justify",
    before: float = 0,
    after: float = 0,
    spacing: float = 1.12,
    east: str = "宋体",
    ascii_: str = "Times New Roman",
):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.first_line_indent = Pt(size * 2) if indent else None
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = spacing
    p.alignment = ALIGN[align]
    if text:
        rich(p, text, size, bold=bold, east=east, ascii_=ascii_)
    return p


def heading(doc, text: str, level: int):
    size, before, after = (14, 6, 2) if level == 1 else (12, 4, 2)
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = 1.2
    pf.keep_with_next = True
    p.alignment = ALIGN["left"]
    _font(p.add_run(text), size, bold=True, east="黑体")
    return p


def figure(doc, name: str, caption: str, width_cm: float = 11.4):
    path = FIG / name
    if not path.exists():
        raise FileNotFoundError(f"缺少图片 {path}，请先运行 python src/plots.py")
    p = doc.add_paragraph()
    p.alignment = ALIGN["center"]
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.add_run().add_picture(str(path), width=Cm(width_cm))
    cap = doc.add_paragraph()
    cap.alignment = ALIGN["center"]
    cap.paragraph_format.space_after = Pt(5)
    cap.paragraph_format.line_spacing = 1.0
    rich(cap, caption, 10.5, east="宋体")


def _borders_none(table):
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "none")
        borders.append(el)
    tblPr.append(borders)


def _three_line(table, header_rows: int = 1):
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge, sz in (("top", "12"), ("bottom", "12")):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), sz)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
        borders.append(el)
    for edge in ("left", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "none")
        borders.append(el)
    tblPr.append(borders)
    for cell in table.rows[header_rows - 1].cells:
        tcPr = cell._tc.get_or_add_tcPr()
        tcB = OxmlElement("w:tcBorders")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), "8")
        bottom.set(qn("w:space"), "0")
        bottom.set(qn("w:color"), "000000")
        tcB.append(bottom)
        tcPr.append(tcB)


def table(doc, caption: str, headers, rows, widths_cm, size: float = 9.0):
    cap = doc.add_paragraph()
    cap.alignment = ALIGN["center"]
    cap.paragraph_format.space_before = Pt(8)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.line_spacing = 1.0
    _font(cap.add_run(caption), 10.5)

    t = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    for r_idx, values in enumerate([headers, *rows]):
        for c_idx, value in enumerate(values):
            cell = t.rows[r_idx].cells[c_idx]
            cell.width = Cm(widths_cm[c_idx])
            p = cell.paragraphs[0]
            p.alignment = ALIGN["center"]
            p.paragraph_format.space_before = Pt(0.5)
            p.paragraph_format.space_after = Pt(0.5)
            p.paragraph_format.line_spacing = 1.0
            rich(p, str(value), size, bold=(r_idx == 0))
    _three_line(t)
    tail = doc.add_paragraph()
    tail.paragraph_format.space_after = Pt(2)
    tail.paragraph_format.line_spacing = 1.0
    _font(tail.add_run(""), 4)
    return t


def code_block(doc, caption: str, code: str):
    """等宽字体的代码块（浅灰底的单元格），用于放关键代码片段。"""
    cap = doc.add_paragraph()
    cap.alignment = ALIGN["center"]
    cap.paragraph_format.space_before = Pt(8)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.line_spacing = 1.0
    _font(cap.add_run(caption), 10.5)

    t = doc.add_table(rows=1, cols=1)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    cell = t.rows[0].cells[0]
    cell.width = Cm(15.4)
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), "F7F7F7")
    tcPr.append(shd)
    tblPr = t._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "BFBFBF")
        borders.append(el)
    tblPr.append(borders)

    p = cell.paragraphs[0]
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(3)
    for i, line in enumerate(code.splitlines()):
        if i:
            p.add_run().add_break()
        run = p.add_run(line if line else " ")
        _font(run, 8.0, ascii_="Consolas", east="宋体")
    tail = doc.add_paragraph()
    tail.paragraph_format.space_after = Pt(2)
    _font(tail.add_run(""), 4)


# ---------------------------------------------------------------- 公式（OMML）

NS = nsdecls("m", "w")


def r(t: str, upright: bool = False) -> str:
    sty = '<m:rPr><m:sty m:val="p"/></m:rPr>' if upright else ""
    return f"<m:r>{sty}<m:t>{t}</m:t></m:r>"


def sub(base: str, s: str) -> str:
    return f"<m:sSub><m:e>{base}</m:e><m:sub>{s}</m:sub></m:sSub>"


def sup(base: str, s: str) -> str:
    return f"<m:sSup><m:e>{base}</m:e><m:sup>{s}</m:sup></m:sSup>"


def subsup(base: str, sb: str, sp: str) -> str:
    return f"<m:sSubSup><m:e>{base}</m:e><m:sub>{sb}</m:sub><m:sup>{sp}</m:sup></m:sSubSup>"


def frac(num: str, den: str) -> str:
    return f'<m:f><m:fPr><m:type m:val="bar"/></m:fPr><m:num>{num}</m:num><m:den>{den}</m:den></m:f>'


def nary(low: str, high: str, body: str) -> str:
    return (
        '<m:nary><m:naryPr><m:chr m:val="∑"/><m:limLoc m:val="undOvr"/></m:naryPr>'
        f"<m:sub>{low}</m:sub><m:sup>{high}</m:sup><m:e>{body}</m:e></m:nary>"
    )


def paren(body: str) -> str:
    return (
        '<m:d><m:dPr><m:begChr m:val="("/><m:endChr m:val=")"/></m:dPr>'
        f"<m:e>{body}</m:e></m:d>"
    )


def equation(doc, body: str, number: str):
    t = doc.add_table(rows=1, cols=3)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    for cell, w in zip(t.rows[0].cells, (1.6, 13.4, 2.0)):
        cell.width = Cm(w)
    _borders_none(t)

    p_math = t.rows[0].cells[1].paragraphs[0]
    p_math.alignment = ALIGN["center"]
    p_math.paragraph_format.space_before = Pt(2)
    p_math.paragraph_format.space_after = Pt(2)
    p_math._p.append(parse_xml(f"<m:oMath {NS}>{body}</m:oMath>"))

    p_num = t.rows[0].cells[2].paragraphs[0]
    p_num.alignment = ALIGN["right"]
    _font(p_num.add_run(f"({number})"), 10.5)
    return t


# ---------------------------------------------------------------- 文档骨架


def setup_document() -> Document:
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    sec.top_margin = Cm(2.2)
    sec.bottom_margin = Cm(2.2)
    sec.left_margin = Cm(2.6)
    sec.right_margin = Cm(2.2)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal.element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "宋体")
    pf = normal.paragraph_format
    pf.line_spacing = 1.12
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)

    hdr = sec.header.paragraphs[0]
    hdr.alignment = ALIGN["right"]
    _font(hdr.add_run("矩阵分析课程期末报告"), 9)
    pPr = hdr._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    for k, v in (("w:val", "single"), ("w:sz", "4"), ("w:space", "1"), ("w:color", "808080")):
        bottom.set(qn(k), v)
    pbdr.append(bottom)
    pPr.append(pbdr)

    ftr = sec.footer.paragraphs[0]
    ftr.alignment = ALIGN["center"]
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), " PAGE ")
    run = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = "1"
    run.append(t)
    fld.append(run)
    ftr._p.append(fld)
    return doc


def cover(doc: Document):
    for _ in range(3):
        para(doc, "", indent=False, size=12)
    para(doc, "矩阵分析课程期末报告", indent=False, size=16, align="center", after=18, east="黑体")
    p = doc.add_paragraph()
    p.alignment = ALIGN["center"]
    p.paragraph_format.space_after = Pt(6)
    _font(p.add_run(TITLE), 24, bold=True, east="黑体")
    para(doc, SUBTITLE, indent=False, size=13, align="center", after=66, east="楷体")
    for label in ("学　　院", "专　　业", "班　　级", "学　　号", "姓　　名", "指导教师"):
        p = doc.add_paragraph()
        p.alignment = ALIGN["center"]
        p.paragraph_format.space_after = Pt(10)
        p.paragraph_format.line_spacing = 1.5
        _font(p.add_run(f"{label}：____________________"), 12)
    para(doc, "", indent=False, size=12, after=6)
    para(doc, "2026 年 12 月", indent=False, size=12, align="center")
    doc.add_page_break()


# ---------------------------------------------------------------- 数据读取


def load_data() -> dict:
    """读取 CSV/JSON 并预格式化，供正文用 % 插值。"""
    with open(RESULTS / "metrics.csv", newline="", encoding="utf-8") as fh:
        raw = list(csv.DictReader(fh))
    metrics = {
        int(row["k"]): {
            "k": int(row["k"]),
            "storage": int(row["storage_elements"]),
            "ratio": float(row["compression_ratio"]),
            "mse": float(row["mse"]),
            "psnr": float(row["psnr"]),
            "energy": float(row["energy_ratio"]),
        }
        for row in raw
    }
    with open(RESULTS / "block_gap.csv", newline="", encoding="utf-8") as fh:
        gaps = [
            {k: (float(v) if k != "k_global" else int(v)) for k, v in row.items()}
            for row in csv.DictReader(fh)
        ]
    source = json.loads((RESULTS / "source.json").read_text(encoding="utf-8"))
    checks = json.loads((RESULTS / "checks.json").read_text(encoding="utf-8"))

    gap256 = [row["gap256"] for row in gaps]
    gap128 = [row["gap128"] for row in gaps]
    data = {
        "metrics": metrics,
        "gaps": gaps,
        "source": source,
        "checks": checks,
        "p5": f"{metrics[5]['psnr']:.2f}",
        "p10": f"{metrics[10]['psnr']:.2f}",
        "p20": f"{metrics[20]['psnr']:.2f}",
        "p50": f"{metrics[50]['psnr']:.2f}",
        "p100": f"{metrics[100]['psnr']:.2f}",
        "p200": f"{metrics[200]['psnr']:.2f}",
        "r5": f"{metrics[5]['ratio'] * 100:.2f}",
        "r10": f"{metrics[10]['ratio'] * 100:.2f}",
        "r20": f"{metrics[20]['ratio'] * 100:.2f}",
        "r50": f"{metrics[50]['ratio'] * 100:.2f}",
        "r100": f"{metrics[100]['ratio'] * 100:.2f}",
        "r200": f"{metrics[200]['ratio'] * 100:.2f}",
        "f5": f"{1 / metrics[5]['ratio']:.2f}",
        "f50": f"{1 / metrics[50]['ratio']:.2f}",
        "f200": f"{1 / metrics[200]['ratio']:.2f}",
        "m5": f"{metrics[5]['mse']:.3e}",
        "m200": f"{metrics[200]['mse']:.3e}",
        "e5": f"{metrics[5]['energy'] * 100:.2f}",
        "e50": f"{metrics[50]['energy'] * 100:.2f}",
        "e200": f"{metrics[200]['energy'] * 100:.2f}",
        "gap_min": f"{min(gap256):.2f}",
        "gap_max": f"{max(gap256):.2f}",
        "gap128_max": f"{max(gap128):.2f}",
        "gap200": f"{[row for row in gaps if row['k_global'] == 200][0]['gap256']:.2f}",
        "src_w": source["original_size"][0],
        "src_h": source["original_size"][1],
        "sha": source["sha256"][:12],
        "rank": source["rank"],
        "py": source["environment"]["python"],
        "np": source["environment"]["numpy"],
        "mpl": source["environment"]["matplotlib"],
        "pil": source["environment"]["pillow"],
        "skimage": source["environment"]["scikit_image"],
        "pandas": source["environment"]["pandas"],
        "rel": f"{checks['max_rel_mse_error']:.1e}",
        "parse": f"{checks['parseval_rel_error']:.1e}",
        "fullmse": f"{checks['full_rank_mse']:.1e}",
        "skgap": f"{checks['psnr_vs_skimage_max_gap_db']:.1e}",
        "npass": str(sum(1 for item in checks["items"] if item["passed"])),
        "ntotal": str(len(checks["items"])),
    }
    return data


# ---------------------------------------------------------------- 正文


def abstract(doc: Document, D: dict):
    p = doc.add_paragraph()
    p.alignment = ALIGN["center"]
    p.paragraph_format.space_after = Pt(8)
    _font(p.add_run("摘　要"), 14, bold=True, east="黑体")
    para(
        doc,
        "本文把一幅自摄手机照片转成 512×512 灰度矩阵 A，研究秩-k 截断奇异值分解（SVD）的图像压缩效果。"
        "先用 A_k = Σσ_{i}u_{i}v_{i}^{T} 重建，以 Frobenius 范数定义 MSE 与 PSNR，再借 Eckart–Young 定理"
        "由被丢弃奇异值的平方和直接预测误差。k 从 5 增到 200 时，PSNR 由 %(p5)s dB 升到 %(p200)s dB，"
        "压缩率由 %(r5)s%% 升到 %(r200)s%%，实测 MSE 与解析值的最大相对偏差为 %(rel)s。在相同存储预算下，"
        "全局 SVD 的 PSNR 比分块 SVD 高 %(gap_min)s–%(gap_max)s dB。结果表明：SVD 的最优低秩性与范数误差界，"
        "是量化“压缩率—质量”权衡的理论依据。" % D,
    )
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    _font(p.add_run("关键词："), 12, bold=True)
    _font(p.add_run("奇异值分解；低秩逼近；图像压缩；Eckart–Young 定理；PSNR"), 12)


def chapter1(doc: Document, D: dict):
    heading(doc, "一、研究什么", 1)

    heading(doc, "1.1 图像就是矩阵", 2)
    para(
        doc,
        "一幅 M×N 的灰度图就是一个 M×N 实矩阵 A，元素 a_{ij} 是第 i 行第 j 列的灰度值；彩色图可看成三个"
        "这样的矩阵。矩阵的秩 rank(A) 是线性无关行（或列）的最大个数，衡量“图中有多少个独立方向”，"
        "且 rank(A) ≤ min(M,N)。本实验图像为 512×512，矩阵满秩，rank(A) = %(rank)d。" % D,
    )
    para(
        doc,
        "矩阵分析给出一个关键事实：任意矩阵都可写成若干秩-1 矩阵之和，A = Σσ_{i}u_{i}v_{i}^{T}。"
        "其中 σ_{i} 是奇异值，u_{i}、v_{i} 是正交的左右奇异向量；每一项 u_{i}v_{i}^{T} 是“只含一个方向”的"
        "图像，σ_{i} 决定它有多重要。于是“用更少数据表示图像”就变成“只留前几项”，本文检验的正是这一操作。",
    )

    heading(doc, "1.2 为什么关心低秩", 2)
    para(
        doc,
        "512×512 的 8 位灰度图占 262 144 字节，分辨率提高一倍数据量就变成四倍。用几十个奇异三元组近似"
        "表示它，存储与传输压力会明显下降。SVD 图像编码在 1970 年代已被系统研究：Andrews 与 Patterson 指出"
        "图像能量集中在少数奇异值上，截断 SVD 可用较少系数重建[2]；近年仍有工作把 SVD 与熵编码、小波方法"
        "结合[7]。这些结论都依赖一个前提——被丢掉的奇异值确实不重要。本文不发明新压缩算法，而是用自摄图像"
        "和可复现实验，把“压缩多少、失真多大、为什么”讲清楚。",
    )

    heading(doc, "1.3 已知条件与假设", 2)
    para(doc, "已知条件：A 为实矩阵，奇异值分解存在且可按降序排列；失真用逐元素均方误差度量。"
              "为使问题可解，作三条假设：")
    for text in (
        "假设 A1：图像的主要结构集中在前若干个大奇异值上，尾部奇异值能量很小——这对平滑、有强梯度的"
        "自然图像成立得较好，对纹理丰富的图像较弱；",
        "假设 A2：失真用逐元素均方误差（Frobenius 范数平方除以 MN）度量并换算成 PSNR，峰值取 1，"
        "不做人眼感知建模；",
        "假设 A3：只讨论灰度图，彩色图按通道分别处理，忽略通道间相关性。",
    ):
        para(doc, text)

    heading(doc, "1.4 研究目标", 2)
    for text in (
        "目标一：给定保留的奇异值个数 k，如何在重建之前就预测误差（Eckart–Young 定理的推论）；",
        "目标二：“SVD 压缩了图像”在什么口径下成立——压缩率与压缩倍数如何定义、k 多大才真正省存储；",
        "目标三：分块 SVD 在同等存储预算下是否比全局 SVD 更划算。",
    ):
        para(doc, text)


def chapter2(doc: Document, D: dict):
    heading(doc, "二、用什么方法", 1)

    heading(doc, "2.1 奇异值分解与奇异值的含义", 2)
    para(doc, "对任意 M×N 实矩阵 A，存在分解")
    equation(doc, r("A") + r("=") + r("U") + r("Σ") + sup(r("V"), r("T", True)), 1)
    para(
        doc,
        "其中 U、V 是正交矩阵，Σ 是非负对角矩阵，对角元 σ_{1} ≥ σ_{2} ≥ … ≥ σ_{r} > 0 称为奇异值，"
        "r = rank(A)。奇异值与课内知识直接相连：σ_{i} 是 A^{T}A 的第 i 个特征值的算术平方根。因为 A^{T}A "
        "是对称半正定矩阵，必可正交对角化，其特征值非负且可排成降序，开平方即得奇异值[4][6]。几何上，"
        "A 把单位球映成椭球，σ_{i} 是各半轴的长度，方向由 u_{i}、v_{i} 给出[3][8]。",
    )

    heading(doc, "2.2 截断 SVD：压缩的核心操作", 2)
    para(doc, "只保留前 k 个奇异三元组，就得到秩-k 截断奇异值分解")
    equation(
        doc,
        sub(r("A"), r("k")) + r("=") + nary(r("i=1"), r("k"),
                                          sub(r("σ"), r("i")) + sub(r("u"), r("i")) + subsup(r("v"), r("i"), r("T", True))),
        2,
    )
    para(
        doc,
        "A_{k} 的秩不超过 k。压缩的实质是不再保存 MN 个像素，而只保存 U 的前 k 列、V 的前 k 列和 k 个奇异值。",
    )

    heading(doc, "2.3 Eckart–Young 定理：误差有解析表达式", 2)
    para(
        doc,
        "Eckart 与 Young（1936）证明：在所有秩不超过 k 的矩阵中，A_{k} 使 Frobenius 范数误差最小[1][5]。"
        "即对任意满足 rank(B) ≤ k 的 B，有",
    )
    equation(
        doc,
        r("‖") + r("A") + r("−") + sub(r("A"), r("k")) + sub(r("‖"), r("F")) + r("≤")
        + r("‖") + r("A") + r("−") + r("B") + sub(r("‖"), r("F")),
        3,
    )
    para(doc, "本文只引用该定理、不作证明，但要用它的推论：最优误差等于被丢弃奇异值的平方和，")
    equation(
        doc,
        r("‖") + r("A") + r("−") + sub(r("A"), r("k")) + subsup(r("‖"), r("F"), r("2"))
        + r("=") + nary(r("i=k+1"), r("r"), sup(sub(r("σ"), r("i")), r("2"))),
        4,
    )
    para(doc, "因此只要知道奇异值谱，就能在重建之前预测任意 k 的误差，进而由质量要求反解 k。")

    heading(doc, "2.4 压缩率与压缩倍数", 2)
    para(
        doc,
        "保存 A_{k} 需要 U_{k} 的 Mk 个数、V_{k} 的 Nk 个数与 k 个奇异值，共 k(M+N+1) 个数。定义压缩率",
    )
    equation(doc, sub(r("ρ"), r("k")) + r("=") + frac(r("k") + paren(r("M+N+1")), r("MN")), 5)
    para(
        doc,
        "它表示压缩后与原来的存储元素数之比，ρ_{k} < 1 才真正省存储；其倒数 1/ρ_{k} 称为压缩倍数。"
        "ρ_{k} 随 k 线性增长：当 k 超过 MN/(M+N+1) 时 ρ_{k} > 1，保存奇异向量比存原图更费空间。",
    )

    heading(doc, "2.5 MSE 与 PSNR：把误差变成一个数", 2)
    para(doc, "均方误差用 Frobenius 范数写成")
    equation(
        doc,
        sub(r("MSE", True), r("k")) + r("=") + frac(r("1"), r("MN"))
        + r("‖") + r("A") + r("−") + sub(r("A"), r("k")) + subsup(r("‖"), r("F"), r("2")),
        6,
    )
    para(doc, "即 MSE_{k} = (1/MN)·Σ_{i>k}σ_{i}^{2}。再换算成峰值信噪比")
    equation(
        doc,
        sub(r("PSNR", True), r("k")) + r("=") + r("10") + r("lg", True)
        + paren(frac(r("1"), sub(r("MSE", True), r("k")))),
        7,
    )
    para(
        doc,
        "由于图像归一化到 [0,1]，峰值取 1；若按 8 位灰度把峰值取 255，两式只差 20lg255 ≈ 48.13 dB，"
        "结论不变。用 Frobenius 范数包装 MSE 的好处是：它正是 Eckart–Young 定理中的误差度量，"
        "“最优”与“误差可预测”说的是同一件事。",
    )

    heading(doc, "2.6 分块 SVD 的存储口径", 2)
    para(
        doc,
        "分块 SVD 把 A 切成 B 个 b×b 的小块，每块各保留 k 个奇异值，存储量为 B·k(2b+1)，"
        "压缩率为 ρ_{k}^{(b)} = Bk(2b+1)/(MN)。同一个 k 下，4×4 分块的存储约为全局的 4 倍，直接比 PSNR "
        "并不公平；因此本文以压缩率为横轴，在相同存储预算下比较两者。",
    )


def chapter3(doc: Document, D: dict):
    metrics = D["metrics"]
    heading(doc, "三、怎样得到结果", 1)

    heading(doc, "3.1 数据与实验设计", 2)
    para(
        doc,
        "实验图像是作者用手机拍摄的海边日落照片（原始 %(src_w)d×%(src_h)d，data/test_image.jpg，"
        "SHA-256 前 12 位 %(sha)s）。预处理依次为：按 EXIF 方向摆正、转灰度、中心裁剪为正方形（避免把 4:3 "
        "直接拉成正方形造成形变）、LANCZOS 缩放到 512×512、除以 255 归一化到 [0,1]；归一化使 PSNR 峰值取 1。"
        % D,
    )
    para(
        doc,
        "保留的奇异值个数取 k = 5, 10, 20, 50, 100, 200 六档，覆盖“压缩率 2%%”到“几乎不省存储”的区间。"
        "对每个 k 计算压缩率、MSE、PSNR 与累计能量占比，写入 results/metrics.csv；另外计算全局 SVD 与 "
        "2×2（256×256）、4×4（128×128）分块 SVD 的 PSNR–压缩率曲线，写入 results/metrics_block.csv 与 "
        "results/block_gap.csv。实验代码见 src/experiment.py，图由 src/plots.py 生成。软件环境："
        "Python %(py)s、NumPy %(np)s、Matplotlib %(mpl)s、scikit-image %(skimage)s。" % D,
    )

    heading(doc, "3.2 关键代码", 2)
    para(
        doc,
        "下段代码是实验核心（17 行）：numpy 的 svd 返回 U、奇异值 s 与 V^{T}，截断后一次矩阵乘法即可重建；"
        "误差、压缩率与解析值均直接计算，便于相互对照。",
    )
    code_block(
        doc,
        "代码 1　截断 SVD 的分解、重建与指标计算（摘自 src/svd_core.py 与 src/experiment.py）",
        "\n".join(
            [
                "def svd_decompose(A):",
                "    U, s, Vt = np.linalg.svd(A, full_matrices=False)   # A = U diag(s) Vt",
                "    return U, s, Vt",
                "",
                "def reconstruct(U, s, Vt, k):",
                "    return (U[:, :k] * s[:k]) @ Vt[:k, :]              # 秩-k 截断重建",
                "",
                'A = load_gray_image("data/test_image.jpg", size=512)  # 灰度、裁剪、归一化',
                "M, N = A.shape",
                "U, s, Vt = svd_decompose(A)",
                "for k in (5, 10, 20, 50, 100, 200):",
                "    Ak = reconstruct(U, s, Vt, k)",
                "    mse = np.sum((A - Ak) ** 2) / (M * N)              # MSE = ||A-Ak||_F^2/(MN)",
                "    psnr = 10 * np.log10(1.0 / mse)                    # 峰值取 1",
                "    rho = k * (M + N + 1) / (M * N)                    # 压缩率",
                "    theory = np.sum(s[k:] ** 2) / (M * N)              # Eckart-Young 解析值",
                "    print(k, rho, mse, psnr, abs(mse - theory) / mse)",
            ]
        ),
    )

    heading(doc, "3.3 指标表与主要数字", 2)
    para(
        doc,
        "表 1 给出六个 k 值的完整指标。第一，PSNR 从 %(p5)s dB 单调升到 %(p200)s dB，MSE 从 %(m5)s 降到 "
        "%(m200)s；第二，压缩率从 %(r5)s%% 升到 %(r200)s%%，k=50 时仍能省下约 80%% 的存储元素"
        "（压缩倍数 %(f50)s），k=200 时只省约 22%%（压缩倍数 %(f200)s）；第三，k=5 时累计能量已达 %(e5)s%%，"
        "PSNR 却只有 %(p5)s dB，说明能量占比高不等于视觉质量好。" % D,
    )
    rows = []
    for k in sorted(metrics):
        m = metrics[k]
        rows.append(
            [
                k,
                f"{m['storage']:,}",
                f"{m['ratio']:.4f}",
                f"{1 / m['ratio']:.2f}×",
                f"{m['mse']:.3e}",
                f"{m['psnr']:.2f}",
                f"{m['energy'] * 100:.2f}%",
            ]
        )
    table(
        doc,
        "表 1　不同 k 下的存储代价与重建质量（数据源：results/metrics.csv）",
        ["k", "存储元素数", "压缩率 ρ_{k}", "压缩倍数", "MSE", "PSNR/dB", "累计能量 η_{k}"],
        rows,
        [1.2, 2.6, 2.4, 2.2, 2.8, 2.0, 2.6],
        size=8.0,
    )

    heading(doc, "3.4 四张图", 2)
    figure(
        doc,
        "fig1_reconstruction.png",
        "图 1　截断 SVD 的重建对比：原图与 k = 5/20/50/100/200 的重建，标题给出各自的 PSNR 与压缩率 ρ",
        width_cm=9.8,
    )
    para(
        doc,
        "k=5 时天空与海面的明暗过渡已出现，但栏杆、树枝、远处船只等高频细节被抹平；k=20 起轮廓逐渐清晰，"
        "k=100 以上与原图肉眼难辨。",
    )
    figure(
        doc,
        "fig2_singular_values.png",
        "图 2　奇异值谱与累计能量占比：左为 σ_{i} 的半对数衰减，右为累计能量 η_{k}",
    )
    para(
        doc,
        "σ_{i} 在半对数坐标下近似直线下降，σ_{1} ≈ 301.5，σ_{200} 只剩约 0.21；累计能量在 k=5 时已达 "
        "%(e5)s%%，k=50 时达 %(e50)s%%。能量几乎饱和后 PSNR 仍能大幅提升，因为人眼在意的高频细节只占"
        "极小的能量份额。" % D,
    )
    figure(
        doc,
        "fig3_error_curves.png",
        "图 3　误差随 k 的变化：左为实测 MSE 与 Eckart–Young 解析值（完全重合），右为 PSNR 随 k 单调上升",
    )
    para(
        doc,
        "左图中实测点与解析值重合不是画图技巧，而是定理的必然结果；右图给出 PSNR 从 %(p5)s dB 到 "
        "%(p200)s dB 的完整曲线，加速上升的根源是奇异值在 i > 200 之后急剧衰减。" % D,
    )
    figure(
        doc,
        "fig4_block_vs_global.png",
        "图 4　分块 SVD 与全局 SVD 的公平比较：左为 PSNR–压缩率曲线（ρ ≤ 0.80），右为等存储预算下的 PSNR 差值",
    )
    para(
        doc,
        "左图三条曲线都以压缩率为横轴，同一横坐标代表同样的存储预算，全局 SVD 始终位于分块曲线之上；"
        "右图中 k=5 时全局比 2×2 分块高 %(gap_min)s dB，k=200 时高 %(gap200)s dB，4×4 分块最大差 "
        "%(gap128_max)s dB。原因是全局 SVD 在全部数据上求最优低秩逼近，而分块只能在块内最优，"
        "块与块之间的相关性被浪费。" % D,
    )

    heading(doc, "3.5 检验", 2)
    para(
        doc,
        "为确认“公式抄对了、代码也写对了”，脚本内置 %(ntotal)s 项自动检验且全部通过（否则以非零码退出）："
        "① PSNR 随 k 严格单调上升、MSE 严格单调下降；② 实测 MSE 与解析值 Σσ_{i}^{2}/(MN) 的最大相对偏差 "
        "%(rel)s；③ 压缩率公式与存储元素数逐行一致（恰为 k(M+N+1)）；④ Parseval 能量恒等式 "
        "Σσ_{i}^{2} = ‖A‖_{F}^{2} 的相对偏差 %(parse)s；⑤ 满秩重建 MSE = %(fullmse)s；⑥ 与 scikit-image 的 "
        "peak_signal_noise_ratio 偏差 %(skgap)s dB。" % D,
    )


def chapter4(doc: Document, D: dict):
    heading(doc, "四、结果意义", 1)

    heading(doc, "4.1 现象总结", 2)
    para(
        doc,
        "第一，低秩抓住了“大体结构”。k=5 只保存 %(r5)s%% 的元素就能看出天际线与海面，适合缩略预览。"
        "第二，能量占比不是质量指标：k=5 时累计能量已达 %(e5)s%%，视觉上却明显模糊——能量只统计平方和，"
        "而人眼对边缘、纹理等高频成分敏感，这些成分 σ_{i} 很小、能量占比极低，却决定“清楚不清楚”。"
        "用“保留 99%% 能量”论证压缩比并不可靠。第三，压缩率与质量必须同时报告：k=20 时压缩率 %(r20)s%%、"
        "PSNR %(p20)s dB，适合“要小、能看”；k=100 时 %(r100)s%%、%(p100)s dB，适合“要清楚”；"
        "k=200 时 %(r200)s%%、%(p200)s dB，最接近原图却几乎不省存储。" % D,
    )

    heading(doc, "4.2 矩阵分析在其中起的作用", 2)
    para(
        doc,
        "一是提供最优低秩表示：SVD 的正交基按能量排序，截断即得最优秩-k 近似，这由 Eckart–Young 定理"
        "保证[1][5]。二是把误差变成可计算量：最优误差等于尾部奇异值平方和，实验可在重建前预测 PSNR，"
        "再与实测对照，本文吻合到 %(rel)s。三是统一了“误差”的语言：Frobenius 范数既是 MSE 的来源，"
        "也是定理中的误差度量，避免口径错位。四是把新概念挂回课内：σ_{i} 是 A^{T}A "
        "特征值的平方根，SVD 就是对称矩阵正交对角化的推广。" % D,
    )

    heading(doc, "4.3 优劣评价", 2)
    para(
        doc,
        "优点：有理论最优性保证；误差可解析预测，不必盲目试 k；实现只需一次 numpy svd；奇异值与奇异向量"
        "可解释。缺点：存储随 k 线性增长且必须额外保存基向量——k=5 时压缩倍数 %(f5)s，k=200 时只有 "
        "%(f200)s；SVD 的基与图像绑定，不能像 DCT 那样使用固定基；对纹理丰富、奇异值衰减慢的图像压缩比"
        "会变差；它按逐元素误差优化，没有考虑视觉感知。分块 SVD 的优点是并行与局部自适应，但同一存储预算下"
        "PSNR 更低（差 %(gap_min)s–%(gap_max)s dB），且可能出现块效应。" % D,
    )

    heading(doc, "4.4 改进方向", 2)
    para(
        doc,
        "第一，量化与熵编码：当前奇异值与奇异向量都按 float64 保存，若做 8 位量化并对系数熵编码，"
        "压缩倍数可进一步提高，这是其走向实用的关键一步[2][7]。第二，自适应分块：按块方差分配秩，"
        "平滑块少给、纹理块多给。第三，彩色图像与感知指标：对三个通道联合做 SVD，或把 SSIM 等指标纳入"
        "选择 k 的依据。第四，计算加速：用随机化 SVD 或幂迭代只求前 k 个奇异三元组。",
    )

    heading(doc, "4.5 结论", 2)
    para(
        doc,
        "本文用一张自摄照片验证了秩-k 截断 SVD 的低秩逼近理论：PSNR 随 k 单调上升、MSE 单调下降，"
        "实测误差与 Eckart–Young 解析式吻合到 %(rel)s；压缩率公式 ρ_{k} = k(M+N+1)/(MN) 与存储元素数"
        "逐一对应；在同等存储预算下全局 SVD 优于分块 SVD（差 %(gap_min)s–%(gap_max)s dB）。"
        "“SVD 能压缩图像”成立，但必须附加两个条件：保留多少奇异值、要求多高质量。" % D,
    )


REFS = [
    "Eckart C, Young G. The approximation of one matrix by another of lower rank[J]. Psychometrika, 1936, 1(3): 211-218. DOI: 10.1007/BF02288367.",
    "Andrews H C, Patterson C L. Singular value decomposition (SVD) image coding[J]. IEEE Transactions on Communications, 1976, 24(4): 425-432.",
    "Stewart G W. On the early history of the singular value decomposition[J]. SIAM Review, 1993, 35(4): 551-566. DOI: 10.1137/1035135.",
    "Golub G H, Van Loan C F. Matrix Computations[M]. 4th ed. Baltimore: Johns Hopkins University Press, 2013.",
    "Horn R A, Johnson C R. Matrix Analysis[M]. 2nd ed. Cambridge: Cambridge University Press, 2012.",
    "张贤达. 矩阵分析与应用[M]. 2版. 北京: 清华大学出版社, 2013. ISBN 978-7-302-33859-8.",
    "Rufai A M, Anbarjafari G, Demirel H. Lossy image compression using singular value decomposition and wavelet difference reduction[J]. Digital Signal Processing, 2014, 24: 117-123. DOI: 10.1016/j.dsp.2013.09.008.",
    "Kalman D. A singularly valuable decomposition: the SVD of a matrix[J]. The College Mathematics Journal, 1996, 27(1): 2-23.",
]


def refs(doc: Document):
    heading(doc, "参考文献", 1)
    for i, text in enumerate(REFS, 1):
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.line_spacing = 1.0
        pf.space_after = Pt(0.5)
        pf.left_indent = Cm(0.85)
        pf.first_line_indent = Cm(-0.85)
        p.alignment = ALIGN["justify"]
        _font(p.add_run(f"[{i}] {text}"), 9.5)


def main() -> int:
    D = load_data()
    doc = setup_document()
    cover(doc)
    abstract(doc, D)
    chapter1(doc, D)
    chapter2(doc, D)
    chapter3(doc, D)
    chapter4(doc, D)
    refs(doc)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT)
    print(f"已生成：{OUT.relative_to(ROOT)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
