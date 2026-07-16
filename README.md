<p align="center">
  <img src="https://img.shields.io/badge/python-3.9+-blue" alt="Python 3.9+">
  <img src="https://img.shields.io/badge/license-MIT-green" alt="MIT License">
  <img src="https://img.shields.io/badge/status-alpha-yellow" alt="Alpha">
</p>

<h1 align="center">CJK PPTX Engine</h1>
<p align="center">
  <b>让 AI 生成的中文 PPT 不再「字顶穿框」。</b><br>
  从字体文件读取真实度量，逐字量宽、逐行算高，精度经 PowerPoint 渲染校准验证。
</p>

---

## 问题

用 `python-pptx` 做中文 PPT 时，**文字溢出是最常见的缺陷**。根因是 python-pptx 不做文字度量——它把文字放进固定大小的框里，然后默认能放下。一旦中文字多了、换行多了、字体不同了，**字就顶穿框、甚至顶穿页面**。

现有方案靠「中文字 ≈ 1em」估算，误差可达 **14%**（因为不同字体的行高/字宽差异很大），正好落在「看着差不多、实际放不下」的坑里。

| 场景 | 旧方案（估算） | 本引擎（真字体测量） |
|------|:------------:|:-----------------:|
| 微软雅黑 14pt 3 行 | 0.583in ❌ 溢出 | **0.781in** ✅ 刚好 |
| 宋体 14pt 3 行 | 0.583in ❌ 溢出 | **0.677in** ✅ 刚好 |
| 正文框固定高度，字多时 | 手动试错 / 大概缩 | **`fit_size` 自动缩到放得下** |

> 校准方法：生成测试 PPTX，每页在引擎预测的文本底部画红色标线，PowerPoint 目视验证。参见 [`workspace/calibration_v3.pptx`](workspace/calibration_v3.pptx)。

## 解法

真字体测量 → 精确折行 → 精确高度 → 自动缩字/分页 → 交付前审计。

```
                        ┌─  resolve_font：别名 → 真实字体文件
  原文本 ─→ 逐字量宽 ──┼─  折行（尊重 \n） ─→ 精确行数
                        └─  读 font metrics + lineGap → 精确行高
                                    │
                                    ▼
                           fit_size / clip_to_box / 分页
                                    │
                                    ▼
                           audit_pptx：交付闸门（BOUNDS + OVERFLOW + 字体替换）
                                    │
                                    ▼
                           美学 lint：对齐 / 假斜体 / 对比度 / 字号节奏 / 重叠
```

## 精度

经 **PowerPoint 实际渲染校准验证**（14pt 中文本, 3 行）：

| 字体 | 引擎测量(含lineGap) | vs PowerPoint |
|------|:------------------:|:------------:|
| 微软雅黑 | 1.34× 字号 | ✅ 匹配 |
| 宋体 / 黑体 / 楷体 / 仿宋 | 1.16× 字号（lineGap 修正） | ✅ 匹配 |
| 等线 | 1.05× 字号 | ⚠️ +5%（safety_factor 可选） |

> **校准方法**：生成测试 PPTX，每页在预测底部画红色标线，PowerPoint 目视验证。见 `workspace/calibration_v3.pptx`。

## 安装

```bash
pip install cjk-pptx-engine
```

或从源码安装：

```bash
git clone https://github.com/Poy-Coder/cjk-pptx-engine.git
cd cjk-pptx-engine
pip install -e .
```

## 快速上手

### 量一段文字

```python
from cjk_measure import measure_h, wrap_lines

text = "根据《中华人民共和国行政处罚法》第五十四条的规定，行政机关应当依法作出行政处罚决定。"

# 量一下这段文字在 8 英寸宽的框里占多高
h = measure_h(text, pt=14, box_w_in=8.0, font_name="微软雅黑")
print(f"需要 {h:.3f} 英寸高")  # → 0.781 in (3行)

# 看具体怎么折行的
lines = wrap_lines(text, pt=14, box_w_in=8.0, font_name="微软雅黑")
for i, l in enumerate(lines, 1):
    print(f"  行{i}: {l}")
```

### 生成 PPTX 时使用（完整示例）

```python
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import MSO_AUTO_SIZE
from cjk_measure import measure_h, fit_size

prs = Presentation()
slide = prs.slides.add_slide(prs.slide_layouts[6])

text = "违法行为事实清楚，证据确凿充分，且依据有关法律法规应当给予行政处罚的。"
box_w, box_h = 8.0, 1.2  # 英寸

# 先量——用渲染时的真实字体
predicted = measure_h(text, pt=14, box_w_in=box_w, font_name="仿宋")
print(f"文字需要 {predicted:.3f}in，框高 {box_h:.1f}in")

# 如果放不下，自动缩到最大可容字号
if predicted > box_h:
    safe_pt = fit_size(text, box_w, box_h, want_pt=14, font_name="仿宋")
    print(f"缩到 {safe_pt:.0f}pt")
else:
    safe_pt = 14

# 创建文本框（尺寸精确，关掉自动缩字）
txBox = slide.shapes.add_textbox(
    Inches(1), Inches(1), Inches(box_w), Inches(box_h)
)
tf = txBox.text_frame
tf.word_wrap = True
tf.auto_size = MSO_AUTO_SIZE.NONE
tf.margin_left = Inches(0)
tf.margin_right = Inches(0)
tf.margin_top = Inches(0)
tf.margin_bottom = Inches(0)

p = tf.paragraphs[0]
p.line_spacing = 1.0
run = p.add_run()
run.text = text
run.font.size = Pt(safe_pt)
run.font.name = "仿宋"

# 交付前审计
import subprocess
subprocess.run(["cjk-audit", "my_deck.pptx"])
```

### 一键审计已生成的 PPTX

```bash
# 溢出 + 越界 + 字体替换 + 重叠检测 + 美学检查
cjk-audit my_deck.pptx

# 输出示例:
#   slide 13.333x7.500 in
#   — BLOCKING: bounds/overflow = 0
#   — AESTHETIC: P1=0 others=3 (纯逻辑建议)
#   RESULT: PASS — 0 越界 · 0 溢出。
```

```bash
# 严格模式（美学 P1 也阻断交付）
cjk-audit my_deck.pptx --strict
```

### 美学检查（单独运行）

```bash
# 纯逻辑检查：对齐、重叠、对比度、假斜体、字号节奏…
python -m cjk_measure.aesthetic_lint my_deck.pptx
```

### 字体诊断

```bash
# 查看本机已安装/待替换的字体
cjk-measure registry

# 量一段具体文字
cjk-measure measure "违法行为事实清楚" --font 宋体 --size 14 --width 8
```

## 核心函数

| 函数 | 用途 |
|------|------|
| `wrap_lines(text, pt, box_w, ...)` → `list[str]` | 逐字量宽，精确折行 |
| `measure_h(text, pt, box_w, ...)` → `float` | 精确渲染高度（英寸） |
| `fit_size(text, w, h, want_pt, ...)` → `float` | 最大可容字号 |
| `clip_to_box(text, pt, w, max_lines, ...)` → `str` | 裁 N 行加"…" |
| `resolve_font(name, bold)` → `FontResolution` | 字体别名→真实文件路径 |
| `registry_report()` → `dict` | 字体安装状态报告 |

## 字体覆盖

支持 6 个度量类、**30+ 款主流中文字体**，覆盖：

**Windows 标配**：微软雅黑、宋体、黑体、楷体、仿宋、等线  
**Office 标配**：等线（DengXian）  
**政务公文**：方正小标宋、方正仿宋\_GBK、方正楷体\_GBK、方正黑体\_GBK  
**思源系列**：思源黑体/宋体、Noto Sans CJK/SC  
**macOS 标配**：苹方（PingFang SC）  
**现代 UI**：阿里巴巴普惠体、HarmonyOS Sans、MiSans、OPPO Sans  
**标题/装饰**：得意黑、优设标题黑  

未安装的字体自动按字宽度量类寻找替身（偏宽 = 保守 = 不漏判溢出）。详见 [`measure_engine.py`](src/cjk_measure/measure_engine.py) 的 `_ALIAS_CLASS` 表。

## 美学检查

无需视觉模型，纯逻辑判定（`aesthetic_lint.py`）：

| 检查项 | 说明 | 级别 |
|--------|------|:----:|
| TEXT\_OVERLAP | 两个文本框重叠 | P1 |
| TEXT\_COVERED | 填充形状覆盖文字 | P1 |
| ITALIC\_CJK | 中文设斜体（假斜） | P1 |
| LOW\_CONTRAST | 文字/背景对比度不足 | P1/P2 |
| ALIGN\_NEAR\_MISS | 近似对齐（差一笔） | P2 |
| SIZE\_SOUP | 字号级数过多 | P2 |
| TITLE\_INCONSISTENT | 标题跨页不统一 | P2 |
| PALETTE\_SPRAWL | 用色过多 | P3 |
| EDGE\_HUG | 文字贴安全边 | P3 |

## 项目背景

本项目最初是 [Poy-Coder](https://github.com/Poy-Coder) 内部工作流的一部分，用于解决 AI 批量生成中文 PPT 时「文字溢出」这一系统性缺陷。经过 PowerPoint 实际校准验证后整理成独立工具开源。

## License

[MIT](LICENSE) © 2026 Poy-Coder
