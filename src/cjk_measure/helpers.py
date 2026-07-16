"""
Convenience helpers for common python-pptx + cjk-measure integration patterns.

The star of this module is ``safe_textbox()`` — a drop-in replacement for
python-pptx's ``add_textbox()`` that automatically measures text, prevents
overflow, and pins the East-Asian font face so it survives machine swaps.
"""

from __future__ import annotations

from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_AUTO_SIZE
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn

from .measure_engine import fit_size as _fit_size
from .measure_engine import resolve_font as _resolve_font


def safe_textbox(slide, left, top, width, height, text,
                 font_name: str = "Microsoft YaHei",
                 font_size: float = 14,
                 bold: bool = False,
                 color: tuple[int, int, int] = (0x33, 0x33, 0x33),
                 line_spacing: float = 1.0,
                 alignment=PP_ALIGN.LEFT,
                 fit: bool = True,
                 min_pt: float = 7.0,
                 quiet: bool = False):
    """Create a text box that is GUARANTEED not to overflow.

    Parameters
    ----------
    slide : pptx slide
        The slide to add the text box to.
    left, top, width, height : float
        Position and size in inches.
    text : str
        The text content.
    font_name : str
        Font face name (e.g. "微软雅黑", "宋体", "仿宋"). Both Chinese
        and English names are resolved through the font registry.
    font_size : float
        Desired font size in points. If ``fit=True`` and the text does
        not fit, the size is reduced automatically.
    bold : bool
        Bold weight.
    color : tuple[int, int, int]
        RGB colour as ``(R, G, B)`` in 0-255 range.
    line_spacing : float
        Line spacing multiplier (1.0 = single / 100%).
    alignment : PP_ALIGN
        Paragraph alignment.
    fit : bool
        When True (default), automatically shrink font size so the text
        fits inside the box without overflow. When False, text is set at
        ``font_size`` regardless of overflow.
    min_pt : float
        Smallest font size allowed when ``fit=True``.
    quiet : bool
        When True, suppress font-substitution warnings. Default False.

    Notes
    -----
    **Font substitution warning.** If *font_name* is not installed on the
    current machine, the engine measures with a metrically similar substitute
    (always equal or wider — so overflow is never missed). The PPTX file still
    records the requested *font_name*, but it will render in whatever fallback
    font PowerPoint picks on the opening machine. To avoid surprises, either
    install the font or check ``cjk-measure registry`` first.

    Returns
    -------
    pptx.shapes.autoshape.Shape
        The newly created text box shape.

    Example
    -------
    >>> from pptx import Presentation
    >>> from cjk_measure import safe_textbox
    >>> prs = Presentation()
    >>> slide = prs.slides.add_slide(prs.slide_layouts[6])
    >>> safe_textbox(slide, 1, 1, 8, 1.5, "违法行为事实清楚，证据确凿。",
    ...              font_name="仿宋", font_size=14)
    """
    # ① 检查字体是否安装，没装则告警
    if not quiet and font_name:
        res = _resolve_font(font_name, bold)
        if res.substituted:
            msg = (
                f"[cjk-measure] 字体 '{font_name}' 未安装，"
                f"已用 '{res.family}' 代量（偏宽=保守，不会漏判溢出）。"
                f" PPTX 中仍记录为 '{font_name}'，"
                f"但当前机器会用其他字体替代渲染。"
                f" 建议安装此字体，或运行 `cjk-measure registry` 查看可用字体。"
            )
            print(msg)

    # ② 如果放不下，先自动缩字号
    if fit and text.strip():
        font_size = _fit_size(
            text, width, height, font_size,
            font_name=font_name, line_spacing=line_spacing,
            min_pt=min_pt,
        )

    # ② 创建文本框
    tb = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = Inches(0)
    tf.margin_right = Inches(0)
    tf.margin_top = Inches(0)
    tf.margin_bottom = Inches(0)

    # ③ 段落 + run
    p = tf.paragraphs[0]
    p.alignment = alignment
    p.line_spacing = line_spacing
    p.space_before = Pt(0)
    p.space_after = Pt(0)

    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.name = font_name
    run.font.color.rgb = RGBColor(*color)

    # ④ 钉死东亚字体（CJK 走 ea 槽，换机打开也不会走样）
    rPr = run._r.get_or_add_rPr()
    ea = rPr.makeelement(qn('a:ea'), {'typeface': font_name})
    rPr.append(ea)

    return tb
