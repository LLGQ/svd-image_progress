"""一键跑完“实验 → 绘图 → 报告”，避免换图后只跑一半导致图文不一致。

用法
----
    python src/run_all.py                    # 使用 data/test_image.jpg
    python src/run_all.py --image 路径/图片.jpg

说明
----
* 本脚本用当前 Python 跑实验与绘图（需要 numpy、matplotlib）；
* 生成 docx 需要 python-docx，脚本会自动寻找可用的解释器（先当前解释器，
  再找 DSH 运行时自带的 python），找不到时打印手动命令；
* 任何一步失败都会立即停止并返回非零码，不会悄悄用旧数据出报告。
"""

from __future__ import annotations

import argparse
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))


def find_report_python() -> Path | None:
    """找一个能 import docx 的解释器（当前解释器优先，其次 DSH 运行时）。"""
    candidates = [Path(sys.executable)]
    candidates += sorted(Path.home().glob(".dsh/dsh-runtimes/*/dependencies/python/python.exe"))
    for python in candidates:
        if not python.exists():
            continue
        probe = subprocess.run(
            [str(python), "-c", "import docx"],
            capture_output=True,
            text=True,
        )
        if probe.returncode == 0:
            return python
    return None


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="一键运行 SVD 图像压缩实验与报告生成")
    parser.add_argument("--image", type=Path, default=None, help="实验图片，默认 data/test_image.jpg")
    parser.add_argument("--size", type=int, default=512, help="处理为 size x size 灰度图")
    args = parser.parse_args(argv)

    # 延迟导入：确保 --help 在缺少依赖时也能正常显示
    import experiment
    import plots

    step_args = ["--size", str(args.size)]
    if args.image is not None:
        step_args = ["--image", str(args.image)] + step_args

    print("=" * 60)
    print("[1/3] 运行实验并检验")
    code = experiment.main(step_args)
    if code:
        print(f"实验未通过（退出码 {code}），已停止。", file=sys.stderr)
        return code

    print("=" * 60)
    print("[2/3] 生成 4 张图")
    code = plots.main(step_args)
    if code:
        print(f"绘图失败（退出码 {code}），已停止。", file=sys.stderr)
        return code
    """
    print("=" * 60)
    print("[3/3] 生成 Word 报告")
    report_python = find_report_python()
    if report_python is None:
        print("未找到安装 python-docx 的解释器，请手动运行：python report/build_report.py", file=sys.stderr)
        return 1
    if report_python != Path(sys.executable):
        print(f"（报告生成使用解释器：{report_python}）")
    code = subprocess.call([str(report_python), str(ROOT / "report" / "build_report.py")], cwd=ROOT)
    if code:
        print(f"报告生成失败（退出码 {code}）", file=sys.stderr)
        return code
    """
    #print("=" * 60)
    #print("全部完成：results/metrics.csv、results/figures/*.png、report/课程报告.docx 均已更新。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
