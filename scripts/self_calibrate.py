#!/usr/bin/env python3
"""
自校准脚本 — 在你自己的机器上验证引擎精度。

使用方法：
    python scripts/self_calibrate.py

它会在当前目录生成一个 self_calibrate.pptx，每页包含：
  - 一段文字（不同字体 × 字号）
  - 红色标线 = 引擎预测的文本底部
  - 蓝色标线 = ×1.10 安全系数线

打开 PPTX，看文字底部是否与红线对齐。
结果会打印在终端，方便截图贴到 Issue 里。
"""

import sys, os
from pathlib import Path

# 从源码跑（开发模式）
sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))
from cjk_measure import measure_h, wrap_lines, safe_textbox

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_AUTO_SIZE
from pptx.dml.color import RGBColor

# ── 测试内容 ──────────────────────────────────────────────────────────

TEXT = (
    "为进一步规范城市管理执法行为，提高执法效能，"
    "保障公民、法人和其他组织的合法权益，"
    "根据《中华人民共和国行政处罚法》等法律法规的规定，"
    "结合本市城市管理执法工作实际，制定本指导意见。"
)

FONTS = [
    "微软雅黑",
    "宋体",
    "黑体",
    "楷体",
    "仿宋",
    "等线",
]

SIZES = [10, 14, 18]

HEADER = f"{'字体':12} {'字号':>4} {'预测行数':>6} {'预测高度':>8} {'×1.00':>8} {'×1.10':>8}"
SEP = "-" * 60


def add_ruler(slide, left, y, width, color, label=""):
    shape = slide.shapes.add_shape(
        1, Inches(left), Inches(y), Inches(width), Pt(2)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()


def main():
    out_dir = Path(__file__).resolve().parent.parent
    pptx_path = out_dir / "self_calibrate.pptx"

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    results = []
    page = 0

    for font_name in FONTS:
        for pt in SIZES:
            page += 1
            slide = prs.slides.add_slide(prs.slide_layouts[6])

            # 标题
            safe_textbox(slide, 0.5, 0.1, 12, 0.4,
                         f"[{page}] 字体: {font_name}  {pt}pt",
                         font_name="微软雅黑", font_size=13, bold=True, fit=False)

            # 放文字（框足够高保证完全显示）
            box_w = 8.0
            predicted = measure_h(TEXT, pt, box_w, font_name=font_name)
            lines_count = len(wrap_lines(TEXT, pt, box_w, font_name=font_name))
            box_h = max(predicted * 1.3, 1.5)

            safe_textbox(slide, 1.0, 1.0, box_w, box_h,
                         TEXT, font_name=font_name, font_size=pt, fit=False,
                         quiet=True)

            # 红线 = 预测底部
            add_ruler(slide, 1.0, 1.0 + predicted, box_w, RGBColor(0xFF, 0x00, 0x00))

            # 蓝线 = ×1.10 安全系数
            add_ruler(slide, 1.0, 1.0 + predicted * 1.10, box_w, RGBColor(0x00, 0x70, 0xC0))

            # 标签
            safe_textbox(slide, 1.0, 1.0 + box_h + 0.05, box_w, 0.4,
                         f"🔴 红线=引擎预测({predicted:.3f}in, {lines_count}行)  "
                         f"🔵 蓝线=×1.10安全系数({predicted*1.10:.3f}in)",
                         font_name="微软雅黑", font_size=8, fit=False)

            # 记录结果
            results.append((font_name, pt, lines_count, predicted, predicted))

    # 打印报告
    print(f"\n{'=' * 60}")
    print(f"  自校准结果 — {page} 个测试用例")
    print(f"{'=' * 60}")
    print(HEADER)
    print(SEP)
    for font_name, pt, lines, pred, _ in results:
        print(f"{font_name:12} {pt:>4}pt {lines:>4}行 {pred:>7.3f}in"
              f" {pred:>7.3f}in {pred*1.10:>7.3f}in")

    print(f"\n{SEP}")
    print(f"\n✅ 已生成: {pptx_path}")
    print()
    print("=== 验证方法 ===")
    print("1. 用 PowerPoint 打开 self_calibrate.pptx")
    print("2. 逐页看：文字底部是否与红线对齐？")
    print("3. 如果红线刚好对齐 → 引擎在你机器上准的 ✅")
    print("4. 如果文字超出红线 → 需要安全系数（看蓝线是否对齐）")
    print("5. 如果蓝线都不够 → 你机器渲染差异较大，请提 Issue 附上截图")
    print()
    print("=== 报告结果 ===")
    print("验证完后，把上面表格里的数据截图贴到 GitHub Issue 里，")
    print("告诉我们你的操作系统和 Office 版本，帮更多人校准。")
    print()

    prs.save(str(pptx_path))


if __name__ == "__main__":
    main()
