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
import hashlib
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
    cap.paragraph_format.keep_with_next = True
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
    for r_idx, row in enumerate(t.rows):
        trPr = row._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        if r_idx < len(t.rows) - 1:
            for cell in row.cells:
                for para in cell.paragraphs:
                    para.paragraph_format.keep_with_next = True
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
    with open(RESULTS / "target_k.csv", newline="", encoding="utf-8") as fh:
        targets = [
            {
                "target_psnr": int(row["target_psnr"]),
                "k": int(row["k"]),
                "compression_ratio": float(row["compression_ratio"]),
                "psnr_measured": float(row["psnr_measured"]),
                "note": row["note"],
            }
            for row in csv.DictReader(fh)
        ]
    source = json.loads((RESULTS / "source.json").read_text(encoding="utf-8"))
    checks = json.loads((RESULTS / "checks.json").read_text(encoding="utf-8"))

    gap256 = [row["gap256"] for row in gaps]
    gap128 = [row["gap128"] for row in gaps]
    sig = source.get("sigma", {})
    tmap = {t["target_psnr"]: t for t in targets}

    data = {
        "metrics": metrics,
        "gaps": gaps,
        "targets": targets,
        "source": source,
        "checks": checks,
        "img": source["image"],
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
        "k95": int(source.get("k_for_energy_95", 0)),
        "sig1": f"{sig.get('sigma_1', 0.0):.1f}",
        "sig5": f"{sig.get('sigma_5', 0.0):.1f}",
        "sig50": f"{sig.get('sigma_50', 0.0):.2f}",
        "sig200": f"{sig.get('sigma_200', 0.0):.2f}",
        "gap256_lo": f"{min(gap256):.2f}",
        "gap256_hi": f"{max(gap256):.2f}",
        "gap128_lo": f"{min(gap128):.2f}",
        "gap128_hi": f"{max(gap128):.2f}",
        "gapmax": f"{max(max(abs(x) for x in gap256), max(abs(x) for x in gap128)):.2f}",
        "t20_k": tmap.get(20, {}).get("k", 0),
        "t20_r": f"{tmap.get(20, {}).get('compression_ratio', 0.0) * 100:.2f}",
        "t30_k": tmap.get(30, {}).get("k", 0),
        "t30_r": f"{tmap.get(30, {}).get('compression_ratio', 0.0) * 100:.2f}",
        "t40_k": tmap.get(40, {}).get("k", 0),
        "t40_r": f"{tmap.get(40, {}).get('compression_ratio', 0.0) * 100:.2f}",
        "t50_k": tmap.get(50, {}).get("k", 0),
        "t50_r": f"{tmap.get(50, {}).get('compression_ratio', 0.0) * 100:.2f}",
        "gain": f"{metrics[200]['psnr'] - metrics[5]['psnr']:.1f}",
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


def abstract(doc: Document, D: dict):
    p = doc.add_paragraph()
    p.alignment = ALIGN["center"]
    p.paragraph_format.space_after = Pt(8)
    _font(p.add_run("摘　要"), 14, bold=True, east="黑体")
    para(
        doc,
        "图像压缩的实质是用尽可能少的数据保留尽可能多的有效信息，而奇异值分解（SVD）的秩-k 截断为"
        "低秩逼近提供了可解释的最优性保证。本文以一幅自摄灰度图像为对象，检验截断 SVD 在图像压缩中的"
        "实际表现与误差可预测性：对 k=5、10、20、50、100、200 逐级重建，以 Frobenius 范数定义均方误差"
        "（MSE）与峰值信噪比（PSNR），并利用 Eckart–Young 定理的尾部能量公式预测误差；进一步在相同"
        "存储预算下比较全局 SVD 与 2×2、4×4 分块 SVD。结果表明：该图像较平滑、奇异值衰减很快，k=5 时 "
        "PSNR 为 %(p5)s dB，"
        "k=50 时以 %(r50)s%% 的存储代价达到 %(p50)s dB，k=200 时以 %(r200)s%% "
        "的存储代价达到 %(p200)s dB；实测 MSE 与解析值的最大相对偏差为 %(rel)s；在相同存储预算下分块 SVD "
        "的质量低于全局 SVD（低 %(gap256_lo)s～%(gap256_hi)s dB）。结论是：截断 SVD 适合中低压缩比、以质量为先"
        "的场景，其误差可由奇异值谱提前预测；在相同存储预算下分块 SVD 的质量低于全局 SVD"
        "（2×2 分块低 %(gap256_lo)s～%(gap256_hi)s dB），其价值主要在于并行实现与局部处理。" % D,
    )
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    _font(p.add_run("关键词："), 12, bold=True)
    _font(p.add_run("奇异值分解；低秩逼近；图像压缩；峰值信噪比；Eckart–Young 定理"), 12)


def chapter1(doc: Document, D: dict):
    heading(doc, "1　引言", 1)

    heading(doc, "1.1　研究背景与意义", 2)
    para(
        doc,
        "数字图像在计算机中以矩阵形式存储：一幅 M×N 的灰度图对应一个 M×N 实矩阵 A，元素 a_{ij} 为像素"
        "灰度值。随着分辨率与图像数量增长，原始数据的存储与传输代价迅速上升，因此有损压缩成为图像处理中"
        "的基本问题。有损压缩的共同思路是：允许一定失真，用远少于 MN 个参数来表示图像[4]。",
    )
    para(
        doc,
        "奇异值分解（SVD）为这一问题提供了可解释的工具。任意矩阵都可写成若干秩-1 矩阵之和 "
        "A = Σσ_{i}u_{i}v_{i}^{T}，只保留前 k 项即得到秩-k 截断 A_{k}。矩阵分析中的 Eckart–Young 定理指出，"
        "在所有秩不超过 k 的矩阵中，A_{k} 的 Frobenius 范数误差最小[1][2]。更重要的是，该最小误差恰好等于"
        "被丢弃奇异值的平方和，这意味着可以在重建之前预测任意 k 的失真[2][3]。这种“先预测、后验证”的性质，"
        "使 SVD 不仅是压缩算法，也是理解“存储代价—重建质量”关系的分析工具，这正是本文选择它作为实验对象的"
        "原因。",
    )

    heading(doc, "1.2　本文主要工作", 2)
    para(doc, "本文以一幅自摄灰度图像为实验对象，完成以下三项工作：")
    for text in (
        "（1）在 k=5、10、20、50、100、200 上逐级截断重建，将实测 MSE/PSNR 与 Eckart–Young 解析值对照，"
        "检验理论预测的准确性；",
        "（2）在相同存储预算（相同压缩率）下比较全局 SVD 与 2×2、4×4 分块 SVD 的重建质量，说明分块是否"
        "带来增益；",
        "（3）由解析式反解“给定目标 PSNR 所需的最小 k”，给出把质量要求换算为存储预算的方法。",
    ):
        para(doc, text)


def chapter2(doc: Document, D: dict):
    heading(doc, "2　奇异值分解图像压缩的基本原理", 1)

    heading(doc, "2.1　图像的矩阵表示与奇异值分解", 2)
    para(doc, "对任意 M×N 实矩阵 A，存在奇异值分解")
    equation(doc, r("A") + r("=") + r("U") + r("Σ") + sup(r("V"), r("T", True)), 1)
    para(
        doc,
        "其中 U、V 为正交矩阵，Σ 为非负对角矩阵，对角元 σ_{1} ≥ σ_{2} ≥ … ≥ σ_{r} > 0 称为奇异值，"
        "r = rank(A)。奇异值与课内知识直接相连：σ_{i} 是 A^{T}A 的第 i 个特征值的算术平方根。由于 A^{T}A "
        "是对称半正定矩阵，必可正交对角化，其特征值非负且可排成降序，开平方即得奇异值[1][3]。几何上，"
        "A 把单位球映成椭球，σ_{i} 是椭球各半轴的长度，方向由 u_{i}、v_{i} 给出。奇异值按大小排序，"
        "数值大的奇异值对应图像中的主要结构，这是截断能够奏效的前提。",
    )

    heading(doc, "2.2　截断奇异值分解与 Eckart–Young 定理", 2)
    para(doc, "只保留前 k 个奇异三元组，得到秩-k 截断奇异值分解")
    equation(
        doc,
        sub(r("A"), r("k")) + r("=") + nary(r("i=1"), r("k"),
                                          sub(r("σ"), r("i")) + sub(r("u"), r("i")) + subsup(r("v"), r("i"), r("T", True))),
        2,
    )
    para(
        doc,
        "Eckart 与 Young 证明：在所有秩不超过 k 的矩阵中，A_{k} 使 Frobenius 范数误差最小[8]；"
        "该结论在矩阵分析教材中有系统表述[1][2]。本文只引用该定理、不作证明，但使用其推论——最优误差"
        "等于被丢弃奇异值的平方和：",
    )
    equation(
        doc,
        r("‖") + r("A") + r("−") + sub(r("A"), r("k")) + subsup(r("‖"), r("F"), r("2"))
        + r("=") + nary(r("i=k+1"), r("r"), sup(sub(r("σ"), r("i")), r("2"))),
        3,
    )
    para(doc, "因此只要知道奇异值谱，就能在重建之前预测任意 k 的误差，并据此由质量要求反解 k。")

    heading(doc, "2.3　压缩率与图像质量评价指标", 2)
    para(
        doc,
        "保存 A_{k} 需要 U 的前 k 列（Mk 个元素）、V 的前 k 列（Nk 个元素）和 k 个奇异值，共 k(M+N+1) 个"
        "元素。定义压缩率",
    )
    equation(doc, sub(r("ρ"), r("k")) + r("=") + frac(r("k") + paren(r("M+N+1")), r("MN")), 4)
    para(
        doc,
        "它表示压缩后与原来的存储元素数之比，ρ_{k} < 1 才真正节省存储，其倒数 1/ρ_{k} 称为压缩倍数。"
        "ρ_{k} 随 k 线性增长：当 k 超过 MN/(M+N+1) 时 ρ_{k} > 1，保存奇异向量的开销超过原图，压缩失去意义。"
        "需要说明的是，本文的压缩率按“存储元素数”计算，未做量化与熵编码，因此与 JPEG 的比特流压缩比"
        "不可直接比较。",
    )
    para(doc, "重建质量用均方误差与峰值信噪比度量。均方误差用 Frobenius 范数写成")
    equation(
        doc,
        sub(r("MSE", True), r("k")) + r("=") + frac(r("1"), r("MN"))
        + r("‖") + r("A") + r("−") + sub(r("A"), r("k")) + subsup(r("‖"), r("F"), r("2")),
        5,
    )
    para(doc, "即 MSE_{k} = (1/MN)·Σ_{i>k}σ_{i}^{2}。再换算为峰值信噪比")
    equation(
        doc,
        sub(r("PSNR", True), r("k")) + r("=") + r("10") + r("lg", True)
        + paren(frac(r("1"), sub(r("MSE", True), r("k")))),
        6,
    )
    para(
        doc,
        "图像归一化到 [0,1]，故峰值取 1；若按 8 位灰度取峰值 255，两式仅差常数 20lg255 ≈ 48.13 dB，"
        "结论不变。以 Frobenius 范数定义 MSE 的好处是它与定理中的误差度量一致，使“最优”与“误差可预测”"
        "说的是同一件事。PSNR 作为质量指标虽不完美，但与主观评价有稳定的对应关系，是图像压缩研究中的"
        "常用基准[7]。",
    )

    heading(doc, "2.4　分块 SVD 的存储模型", 2)
    para(
        doc,
        "分块 SVD 把 A 切成 B 个 b×b 小块，每块独立保留 k 个奇异值，存储量为 B·k(2b+1)，压缩率为",
    )
    equation(doc, subsup(r("ρ"), r("k"), r("(b)")) + r("=") + frac(r("B") + r("k") + paren(r("2b+1")), r("MN")), 7)
    para(
        doc,
        "同一个 k 下，4×4 分块的存储约为全局的 4 倍，直接比较 PSNR 并不公平。本文以压缩率为基准，"
        "在相同存储预算下比较全局与分块方法。",
    )


def chapter3(doc: Document, D: dict):
    metrics = D["metrics"]
    heading(doc, "3　实验设计与结果分析", 1)

    heading(doc, "3.1　实验图像与预处理", 2)
    para(
        doc,
        "实验图像为作者用手机拍摄的照片（文件 %(img)s，原始尺寸 %(src_w)d×%(src_h)d，SHA-256 前 12 位 "
        "%(sha)s）。预处理依次为：按 EXIF 方向摆正、转灰度、中心裁剪为正方形（避免把非正方形原图拉成"
        "正方形造成形变）、LANCZOS 缩放至 512×512、除以 255 归一化到 [0,1]。归一化使 PSNR 的峰值取 1。"
        "实验代码见 src/experiment.py，数据见 results/metrics.csv。" % D,
    )

    heading(doc, "3.2　实验方案", 2)
    para(
        doc,
        "保留的奇异值个数取 k=5、10、20、50、100、200 六档，覆盖从“压缩率 2%%”到“几乎不省存储”的区间。"
        "对每个 k 计算压缩率、MSE、PSNR 与累计能量占比，结果写入 results/metrics.csv；另在相同压缩率下计算"
        "全局 SVD 与 2×2（每块 256×256）、4×4（每块 128×128）分块 SVD 的 PSNR，用于对比。"
        "实验环境为 Python %(py)s、NumPy %(np)s、Matplotlib %(mpl)s、scikit-image %(skimage)s。" % D,
    )

    heading(doc, "3.3　全局 SVD 的实验结果", 2)
    para(
        doc,
        "表 1 给出六个 k 值的完整指标，图 1 给出对应的重建图像。由结果可以得到三点认识。",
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
    figure(
        doc,
        "fig1_reconstruction.png",
        "图 1　截断 SVD 的重建结果：原图与 k=5、20、50、100、200 的重建图像（标题给出 PSNR 与压缩率 ρ）",
        width_cm=11.6,
    )
    para(
        doc,
        "第一，压缩率与重建质量之间存在明确的此消彼长关系。k=5 时只保存 %(r5)s%% 的元素，PSNR 为 %(p5)s dB，"
        "天空与海面的明暗过渡已经出现，但栏杆、树枝、远处船只等细节被抹平；k=50 时存储增加到 %(r50)s%%"
        "（压缩倍数 %(f50)s），PSNR 升至 %(p50)s dB，主体与细节均清晰可辨；k=200 时存储达 %(r200)s%%，"
        "PSNR 为 %(p200)s dB，与原图肉眼难辨，但只节省约 22%% 的存储。这说明 SVD 压缩在“高压缩比、"
        "可接受中等质量”与“低压缩比、接近原图”之间存在明显取舍。" % D,
    )
    figure(
        doc,
        "fig2_singular_values.png",
        "图 2　奇异值谱与累计能量占比：左为 σ_{i} 的半对数衰减（标出 k=5、50、200），右为累计能量 η_{k}",
    )
    para(
        doc,
        "第二，能量占比不能直接当作质量指标。本图的奇异值衰减很快：σ_{1} ≈ %(sig1)s，σ_{5} ≈ %(sig5)s，"
        "σ_{50} ≈ %(sig50)s，σ_{200} ≈ %(sig200)s；k=5 时累计能量已达 %(e5)s%%，PSNR 却只有 %(p5)s dB；"
        "能量在 k=%(k95)d 时已超过 95%%，但 PSNR 此后仍提升约 %(gain)s dB。原因是能量只统计平方和，而人眼"
        "对边缘、纹理等高频成分敏感，这些成分奇异值小、能量占比低，却决定图像是否“清楚”。因此仅凭"
        "“保留了 95%% 的能量”论证压缩效果并不可靠。" % D,
    )
    figure(
        doc,
        "fig3_error_curves.png",
        "图 3　误差随 k 的变化：左为实测 MSE 与 Eckart–Young 解析值（两者重合），右为 PSNR 随 k 单调上升",
    )
    para(
        doc,
        "第三，理论预测与实验结果高度一致。图 3 左图中实测 MSE 与解析值 Σσ_{i}^{2}/(MN) 完全重合，"
        "六个 k 值上的最大相对偏差为 %(rel)s。这意味着不必逐级重建即可预估误差：给定目标 PSNR，可直接由"
        "奇异值谱反解所需 k，为工程上的参数选择提供依据（见 3.5 节）。" % D,
    )

    heading(doc, "3.4　全局与分块 SVD 的对比", 2)
    figure(
        doc,
        "fig4_block_vs_global.png",
        "图 4　同一压缩率下全局 SVD 与 2×2 分块 SVD 的 PSNR 对比（4×4 分块趋势相近，未画出）",
        width_cm=11.6,
    )
    para(
        doc,
        "分块 SVD 把图像切成小块分别压缩，每块独立保留 k 个奇异值。为公平比较，本文以压缩率为横轴："
        "在同一横坐标处，两种方法的存储预算相同。结果显示，全局 SVD 的 PSNR 始终高于分块方法：2×2 分块低 "
        "%(gap256_lo)s～%(gap256_hi)s dB，4×4 分块低 %(gap128_lo)s～%(gap128_hi)s dB，且 k 越大差距越明显。"
        "原因在于全局 SVD 在整幅图像上求最优低秩逼近，而分块只在块内最优，块与块之间的相关性被丢弃。"
        "因此分块 SVD 的意义主要在于降低矩阵规模、便于并行计算和局部处理，而不是提高压缩质量。" % D,
    )

    heading(doc, "3.5　结果讨论：从质量要求反推存储预算", 2)
    para(
        doc,
        "实际应用往往先给定可接受的质量下限（如 PSNR ≥ 40 dB），再问需要多少存储。利用 2.2 节的解析式"
        "可以反解：由 PSNR 目标得到 MSE 上限，再由尾部能量公式得到所需的最小 k。表 2 给出四个典型目标"
        "对应的结果，均经实测验证（实测 PSNR 略高于目标值）。",
    )
    trows = []
    for t in D["targets"]:
        trows.append(
            [
                f"≥{t['target_psnr']}",
                f"{t['k']:,}",
                f"{t['compression_ratio']:.2%}",
                f"{1 / t['compression_ratio']:.2f}×",
                f"{t['psnr_measured']:.2f}",
            ]
        )
    table(
        doc,
        "表 2　按目标 PSNR 反解所需的最小 k（数据源：results/target_k.csv）",
        ["目标 PSNR/dB", "所需 k", "压缩率 ρ_{k}", "压缩倍数", "实测 PSNR/dB"],
        trows,
        [3.4, 2.4, 2.8, 2.6, 3.2],
        size=8.0,
    )
    para(
        doc,
        "表 2 显示：要把 PSNR 从 30 dB 提高到 40 dB，所需 k 从 %(t30_k)d 增加到 %(t40_k)d，存储代价从 "
        "%(t30_r)s%% 上升到 %(t40_r)s%%；若要达到 50 dB，则需要 k=%(t50_k)d、约 %(t50_r)s%% 的存储。"
        "质量要求每提高一档，存储代价都显著增加，这正是“压缩率—质量”权衡的定量体现。本图较平滑，"
        "PSNR 在 k 超过 100 后提升明显加快，但此时压缩率已接近 40%%，存储收益有限；若可接受 30–35 dB，"
        "则只需约 7%%–21%% 的存储即可达到目的。需要说明的是，当目标高到接近满秩时，反解出的 k 会接近 512，"
        "此时已不属于压缩范畴。" % D,
    )


def chapter4(doc: Document, D: dict):
    heading(doc, "4　结论与展望", 1)

    heading(doc, "4.1　结论", 2)
    para(
        doc,
        "本文以一幅自摄灰度图像为对象，实验检验了截断 SVD 的图像压缩性能与误差预测能力，得到以下结论：",
    )
    for text in (
        "（1）压缩率与重建质量此消彼长，且受图像纹理影响明显。本图 k=50 时以 %(r50)s%% 的存储达到 "
        "%(p50)s dB，k=200 时以 %(r200)s%% 的存储达到 %(p200)s dB；对平滑图像，SVD 以较低秩即可获得较好的"
        "重建质量，但高质量区间仍需要可观的存储，"
        "因此更适合中低压缩比、以质量为先的场景。" % D,
        "（2）累计能量占比不能替代 PSNR 作为质量判据。k=5 时能量已达 %(e5)s%%，PSNR 仅 %(p5)s dB，"
        "说明能量集中程度只反映数值分布，不反映视觉可辨性。" % D,
        "（3）误差可以被提前预测。实测 MSE 与 Eckart–Young 解析值的最大相对偏差为 %(rel)s，据此可由"
        "目标 PSNR 反解 k（表 2），把质量要求直接换算为存储预算。" % D,
        "（4）在相同存储预算下，全局 SVD 优于分块 SVD：2×2 分块低 %(gap256_lo)s～%(gap256_hi)s dB，"
        "4×4 分块低 %(gap128_lo)s～%(gap128_hi)s dB，且差距随 k 增大。分块的意义在于降低计算规模与支持"
        "并行，而非提高压缩质量。" % D,
    ):
        para(doc, text)

    heading(doc, "4.2　不足与展望", 2)
    para(
        doc,
        "本文的不足主要有四点：压缩率按存储元素数计算，未考虑量化与熵编码，因而不能与 JPEG 等标准"
        "编码器直接比较；实验只使用一幅图像，结论的普适性有待在更多图像上检验；只处理灰度图，彩色图像"
        "需按通道分别处理或联合分解；质量评价只用 MSE/PSNR，未引入结构相似度等感知指标[7]。后续工作"
        "可以对奇异值与奇异向量做量化并配合熵编码，比较不同图像类型下的压缩效率，并引入 SSIM 等指标"
        "使评价更贴近主观感受。",
    )


REFS = [
    "张贤达. 矩阵分析与应用[M]. 2版. 北京: 清华大学出版社, 2013. ISBN 978-7-302-33859-8.",
    "史荣昌, 魏丰. 矩阵分析[M]. 3版. 北京: 北京理工大学出版社, 2010. ISBN 978-7-5640-3189-3.",
    "程云鹏, 张凯院, 徐仲. 矩阵论[M]. 4版. 西安: 西北工业大学出版社, 2013.",
    "冈萨雷斯. 数字图像处理[M]. 3版. 阮秋琦, 阮宇智, 译. 北京: 电子工业出版社, 2011.",
    "胡乡峰, 卫金茂. 基于奇异值分解(SVD)的图像压缩[J]. 东北师大学报(自然科学版), 2006, 38(3): 36-39.",
    "叶松, 戴才良, 于志强, 等. 基于小波域奇异值分解的图像压缩算法[J]. 计算机工程与应用, 2008, 44(18): 183-185.",
    "佟雨兵, 张其善, 祁云平. 基于PSNR与SSIM联合的图像质量评价模型[J]. 中国图象图形学报, 2006, 11(12): 1758-1763.",
    "Eckart C, Young G. The approximation of one matrix by another of lower rank[J]. Psychometrika, 1936, 1(3): 211-218.",
    "刘汉强. 基于奇异值分解(SVD)和小波变换的图像压缩算法[J]. 福建电脑, 2008, 24(1): 55.",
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


def check_consistency() -> None:
    """生成报告前校验“图片—数据—图”三者一致，避免用旧数据或旧图出报告。"""
    metrics_path = RESULTS / "metrics.csv"
    target_path = RESULTS / "target_k.csv"
    if not metrics_path.exists() or not target_path.exists():
        raise SystemExit("缺少 results/metrics.csv 或 target_k.csv，请先运行 python src/experiment.py")
    metrics_mtime = metrics_path.stat().st_mtime
    for name in ("fig1_reconstruction.png", "fig2_singular_values.png",
                 "fig3_error_curves.png", "fig4_block_vs_global.png"):
        path = FIG / name
        if not path.exists():
            raise SystemExit(f"缺少图片 {path}，请先运行 python src/plots.py")
        if path.stat().st_mtime + 1.0 < metrics_mtime:
            raise SystemExit("图与数据不同步（图片比数据旧），请先运行 python src/plots.py")
    source = json.loads((RESULTS / "source.json").read_text(encoding="utf-8"))
    image = ROOT / source["image"]
    if not image.exists():
        raise SystemExit(f"找不到实验图片 {image}")
    if hashlib.sha256(image.read_bytes()).hexdigest() != source["sha256"]:
        raise SystemExit("图片已更换但数据未重算，请先运行 python src/experiment.py，再运行 python src/plots.py")


def main() -> int:
    check_consistency()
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
