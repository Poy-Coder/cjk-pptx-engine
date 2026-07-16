"""
aesthetic_lint.py — DETERMINISTIC design-quality checks for .pptx, NO vision.

============================================================================
THE IDEA
----------------------------------------------------------------------------
A large fraction of what a vision model "sees" as an ugly slide is not
actually visual — it is STRUCTURAL, and already encoded as numbers in the
.pptx XML (positions, sizes, colors, font flags). So it can be checked with
pure math: no screenshot, no LLM, no tokens.

This module computes those structural aesthetics as WEIGHTS/penalties, so the
generator (or a post-render audit) can catch and fix them at the source — the
same philosophy as the overflow engine.

What we CAN check without vision (implemented here)
  1. ALIGNMENT      near-miss edges (almost aligned but off by 1–8px = ugly)
  2. ITALIC LEAK    CJK text set italic (CJK has no true italic → fake skew)
  3. SIZE RHYTHM    too many distinct sizes, body below readable floor,
                    same-role titles inconsistent across slides
  4. CONTRAST       WCAG text-vs-background ratio (pure RGB math)
  5. PALETTE        too many distinct colors (palette out of control)
  6. SAFE MARGIN    shapes crossing the safe zone / hugging the edge
  7. SPACING        too many distinct line spacings (rhythm noise)

What we CANNOT check without vision (honest boundary — reported, not faked)
  - true whitespace *balance* / optical weight distribution
  - whether an image's content is on-topic or attractive
  - "does this look modern / on-brand" as a gestalt
  - semantic grouping that isn't expressed by geometry
  These need a rendered pixel view (that's where slides-polish-style vision
  review still earns its keep). We do NOT pretend to judge them.
============================================================================

Severity: P1 = clear defect, P2 = likely issue, P3 = style nit.
"""

from __future__ import annotations

import os
import sys
from dataclasses import dataclass, field

EMU_PER_IN = 914400.0


def _in(v) -> float:
    return (v / EMU_PER_IN) if v is not None else 0.0


@dataclass
class Finding:
    sev: str      # P1 / P2 / P3
    slide: int    # 1-based, 0 = deck-wide
    kind: str
    msg: str


# --------------------------------------------------------------------------
# color helpers (WCAG contrast — pure math)
# --------------------------------------------------------------------------
def _lum(rgb) -> float:
    def ch(c):
        c = c / 255.0
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    r, g, b = rgb
    return 0.2126 * ch(r) + 0.7152 * ch(g) + 0.0722 * ch(b)


def _contrast(fg, bg) -> float:
    l1, l2 = _lum(fg), _lum(bg)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


# theme color scheme, loaded once per presentation into this module global
_THEME: dict[str, tuple[int, int, int]] = {}

# MSO_THEME_COLOR enum name -> clrScheme tag
_THEME_MAP = {
    "DARK_1": "dk1", "TEXT_1": "dk1",
    "LIGHT_1": "lt1", "BACKGROUND_1": "lt1",
    "DARK_2": "dk2", "TEXT_2": "dk2",
    "LIGHT_2": "lt2", "BACKGROUND_2": "lt2",
    "ACCENT_1": "accent1", "ACCENT_2": "accent2", "ACCENT_3": "accent3",
    "ACCENT_4": "accent4", "ACCENT_5": "accent5", "ACCENT_6": "accent6",
    "HYPERLINK": "hlink", "FOLLOWED_HYPERLINK": "folHlink",
}


def load_theme(prs) -> dict:
    """Read the master's color scheme so theme-colored fills/text resolve to
    real RGB. Without this, theme-colored backgrounds look 'white' and we get
    massive white-on-white false positives."""
    global _THEME
    _THEME = {}
    try:
        from pptx.opc.constants import RELATIONSHIP_TYPE as RT
        from pptx.oxml.ns import qn
        from lxml import etree
        master = prs.slide_masters[0]
        theme_part = master.part.part_related_by(RT.THEME)
        theme = etree.fromstring(theme_part.blob)  # generic Part → parse blob
        scheme = theme.find(qn("a:themeElements")).find(qn("a:clrScheme"))
        for child in scheme:
            tag = child.tag.split("}")[-1]  # dk1/lt1/accent1...
            srgb = child.find(qn("a:srgbClr"))
            sysc = child.find(qn("a:sysClr"))
            hexv = None
            if srgb is not None:
                hexv = srgb.get("val")
            elif sysc is not None:
                hexv = sysc.get("lastClr") or sysc.get("val")
            if hexv and len(hexv) == 6:
                _THEME[tag] = (int(hexv[0:2], 16), int(hexv[2:4], 16), int(hexv[4:6], 16))
    except Exception:
        pass
    return _THEME


def _apply_brightness(rgb, b):
    if not b:
        return rgb
    r, g, bl = rgb
    if b > 0:
        return (int(r + (255 - r) * b), int(g + (255 - g) * b), int(bl + (255 - bl) * b))
    return (int(r * (1 + b)), int(g * (1 + b)), int(bl * (1 + b)))


def _rgb_of(color) -> tuple[int, int, int] | None:
    """Return (r,g,b) for an explicit RGB OR a resolvable theme color, else
    None (truly unknown / auto)."""
    try:
        if color is None:
            return None
        ctype = str(getattr(color, "type", "") or "")
        # explicit RGB
        if ctype.endswith("RGB"):
            rgb = color.rgb
            return (rgb[0], rgb[1], rgb[2])
        # theme / scheme color
        try:
            tc = color.theme_color
        except Exception:
            tc = None
        if tc is not None:
            tag = _THEME_MAP.get(str(tc).split(".")[-1].split(" ")[0])
            if tag and tag in _THEME:
                base = _THEME[tag]
                try:
                    return _apply_brightness(base, float(color.brightness or 0))
                except Exception:
                    return base
        # last try: maybe .rgb works anyway
        rgb = color.rgb
        return (rgb[0], rgb[1], rgb[2])
    except Exception:
        return None


def _has_cjk(s: str) -> bool:
    return any("\u4e00" <= c <= "\u9fff" or "\u3400" <= c <= "\u4dbf" for c in s)


# --------------------------------------------------------------------------
# collectors
# --------------------------------------------------------------------------
def _iter_runs(tf):
    for p in tf.paragraphs:
        for r in p.runs:
            yield p, r


def _is_solid(fill) -> bool:
    try:
        return "SOLID" in str(fill.type)  # repr is 'SOLID (1)', not 'SOLID'
    except Exception:
        return False


def _shape_fill_rgb(shape):
    try:
        fe = shape.fill
        if _is_solid(fe):
            return _rgb_of(fe.fore_color)
    except Exception:
        pass
    return None


def _bg_rgb(slide, prs):
    # slide background solid fill, else assume white (most decks)
    try:
        bg = slide.background.fill
        if _is_solid(bg):
            c = _rgb_of(bg.fore_color)
            if c:
                return c
    except Exception:
        pass
    return (255, 255, 255)


# --------------------------------------------------------------------------
# CHECKS
# --------------------------------------------------------------------------
def check_alignment(slide, idx, tol_lo=0.015, tol_hi=0.06) -> list[Finding]:
    """Near-miss edges: two shapes whose L/R/T/B differ by tol_lo..tol_hi are
    'almost aligned' — the single most common source of an amateur look.
    Deduped so N boxes sharing one stray edge don't spam N findings."""
    out = []
    seen = set()
    edges = {"L": [], "R": [], "T": [], "B": []}
    for sh in slide.shapes:
        l, t = _in(sh.left), _in(sh.top)
        w, h = _in(sh.width), _in(sh.height)
        if w <= 0 or h <= 0:
            continue
        nm = sh.name
        edges["L"].append((l, nm))
        edges["R"].append((l + w, nm))
        edges["T"].append((t, nm))
        edges["B"].append((t + h, nm))
    for side, arr in edges.items():
        arr.sort()
        for i in range(len(arr) - 1):
            d = abs(arr[i + 1][0] - arr[i][0])
            if tol_lo < d < tol_hi:
                key = (side, round(arr[i][0], 2), round(arr[i + 1][0], 2))
                if key in seen:
                    continue
                seen.add(key)
                out.append(Finding(
                    "P2", idx, "ALIGN_NEAR_MISS",
                    f"{side}边缘几乎对齐但差{d*72:.1f}pt: '{arr[i][1]}' vs "
                    f"'{arr[i+1][1]}' → 建议吸附到同一{side}线"))
    return out


def check_italic_leak(slide, idx) -> list[Finding]:
    out = []
    for sh in slide.shapes:
        if not sh.has_text_frame:
            continue
        for p, r in _iter_runs(sh.text_frame):
            try:
                it = bool(r.font.italic)
            except Exception:
                it = False
            if it and _has_cjk(r.text or ""):
                out.append(Finding(
                    "P1", idx, "ITALIC_CJK",
                    f"中文被设成斜体(伪斜/机器歪切,不美观): '{(r.text or '')[:16]}' "
                    f"@'{sh.name}' → 去掉 italic"))
    return out


def _effective_bg(slide, target, target_i, prs, cover=0.6):
    """Resolve the REAL background behind a text box via geometry + z-order.
    A text box usually has no fill; the visible background is the topmost
    FILLED shape drawn BEFORE it that SUBSTANTIALLY covers it (>= `cover` of
    the text box area). Requiring real coverage — not just a center hit — kills
    both the 'white-on-white' miss (white text over a dark banner) AND the
    tiny-decoration false positive (a small arrow under a wide label)."""
    tl, tt = _in(target.left), _in(target.top)
    tw, th = _in(target.width), _in(target.height)
    area = max(1e-6, tw * th)
    bg = _bg_rgb(slide, prs)
    for i, sh in enumerate(slide.shapes):
        if i >= target_i or sh is target:
            continue
        l, t = _in(sh.left), _in(sh.top)
        w, h = _in(sh.width), _in(sh.height)
        if w <= 0 or h <= 0:
            continue
        # intersection area between candidate fill and the text box
        ix = max(0.0, min(tl + tw, l + w) - max(tl, l))
        iy = max(0.0, min(tt + th, t + h) - max(tt, t))
        if (ix * iy) / area >= cover:
            f = _shape_fill_rgb(sh)
            if f:
                bg = f  # topmost sufficiently-covering fill wins
    return bg


def check_contrast(slide, idx, prs) -> list[Finding]:
    out = []
    shapes = list(slide.shapes)
    for si, sh in enumerate(shapes):
        if not sh.has_text_frame:
            continue
        behind = _shape_fill_rgb(sh) or _effective_bg(slide, sh, si, prs)
        for p, r in _iter_runs(sh.text_frame):
            if not (r.text or "").strip():
                continue
            fg = _rgb_of(r.font.color)
            if fg is None:
                continue  # theme/auto color — needs theme resolution, skip honestly
            ratio = _contrast(fg, behind)
            try:
                sz = r.font.size.pt if r.font.size else 18.0
            except Exception:
                sz = 18.0
            big = sz >= 18 or (sz >= 14 and r.font.bold)
            floor = 3.0 if big else 4.5
            if ratio < floor:
                # severity split: <3.0 is a real readability defect (P1);
                # 3.0–4.5 body text is sub-AA but still readable (P2 advisory).
                sev = "P1" if ratio < 3.0 else "P2"
                out.append(Finding(
                    sev, idx, "LOW_CONTRAST",
                    f"对比度{ratio:.1f}<{floor}(字#{fg[0]:02X}{fg[1]:02X}{fg[2]:02X} "
                    f"底#{behind[0]:02X}{behind[1]:02X}{behind[2]:02X}, {sz:.0f}pt): "
                    f"'{(r.text or '')[:14]}' → 加深/提亮或换底色"))
    return out


def check_sizes_and_palette(prs) -> list[Finding]:
    """Deck-wide: size soup, body floor, title consistency, palette sprawl,
    line-spacing noise."""
    out = []
    sizes = {}
    title_sizes = []
    colors = set()
    spacings = set()
    body_floor = 10.0  # pt; <10 unreadable on 16:9 projection, <12 is tight

    for idx, slide in enumerate(prs.slides, 1):
        for sh in slide.shapes:
            if not sh.has_text_frame:
                continue
            is_title = False
            try:
                is_title = (sh.is_placeholder and
                            "TITLE" in str(sh.placeholder_format.type))
            except Exception:
                pass
            for p, r in _iter_runs(sh.text_frame):
                if not (r.text or "").strip():
                    continue
                try:
                    sz = round(r.font.size.pt, 1) if r.font.size else None
                except Exception:
                    sz = None
                if sz:
                    sizes[sz] = sizes.get(sz, 0) + len(r.text)
                    if is_title:
                        title_sizes.append(sz)
                    if sz < body_floor and not is_title:
                        out.append(Finding(
                            "P2", idx, "SIZE_TOO_SMALL",
                            f"正文{sz:.0f}pt<{body_floor:.0f}pt 投屏难看清: "
                            f"'{(r.text or '')[:14]}'"))
                c = _rgb_of(r.font.color)
                if c:
                    colors.add(c)
                try:
                    ls = p.line_spacing
                    if ls:
                        spacings.add(round(float(ls), 2))
                except Exception:
                    pass
        for sh in slide.shapes:
            c = None
            try:
                c = _shape_fill_rgb(sh)
            except Exception:
                pass
            if c:
                colors.add(c)

    distinct = sorted(sizes.keys())
    if len(distinct) > 6:
        out.append(Finding(
            "P2", 0, "SIZE_SOUP",
            f"全局用了{len(distinct)}种字号{distinct} → 建议收敛到 3–5 级"
            f"字阶(标题/小标题/正文/注释)"))
    if len(set(title_sizes)) > 2 and title_sizes:
        out.append(Finding(
            "P2", 0, "TITLE_INCONSISTENT",
            f"标题字号跨页不统一:{sorted(set(title_sizes))} → 同角色应同号"))
    if len(colors) > 8:
        out.append(Finding(
            "P3", 0, "PALETTE_SPRAWL",
            f"全局出现{len(colors)}种显式颜色 → 建议主色≤3+中性色,过多显杂"))
    if len(spacings) > 3:
        out.append(Finding(
            "P3", 0, "SPACING_NOISE",
            f"行距有{len(spacings)}种{sorted(spacings)} → 收敛到 1–2 种更整齐"))
    return out


def check_safe_margin(slide, idx, sw, sh, margin=0.3) -> list[Finding]:
    out = []
    for shp in slide.shapes:
        l, t = _in(shp.left), _in(shp.top)
        w, h = _in(shp.width), _in(shp.height)
        if w <= 0 or h <= 0:
            continue
        r, b = l + w, t + h
        # only flag TEXT hugging the edge (decorative bleed is often intended)
        if not shp.has_text_frame or not shp.text_frame.text.strip():
            continue
        # skip full-width / full-height containers: a box spanning the slide
        # with centered/justified text is NOT edge-hugging (the glyphs sit in
        # the middle). Only genuinely placed narrow boxes poking out matter.
        if w >= sw * 0.85 or h >= sh * 0.85:
            continue
        if l < margin - 0.02 or t < margin - 0.02 or r > sw - margin + 0.02 or b > sh - margin + 0.02:
            near = []
            if l < margin - 0.02: near.append(f"左{l:.2f}")
            if t < margin - 0.02: near.append(f"上{t:.2f}")
            if r > sw - margin + 0.02: near.append(f"右{sw-r:.2f}")
            if b > sh - margin + 0.02: near.append(f"下{sh-b:.2f}")
            out.append(Finding(
                "P3", idx, "EDGE_HUG",
                f"文字贴边(安全边距{margin}\"):{','.join(near)} '{shp.name}'"))
    return out


# --------------------------------------------------------------------------
# Text overlap / coverage check
# --------------------------------------------------------------------------

def _rect(l, t, r, b):
    return (l, t, r, b)


def _intersection_pct(r1, r2):
    """Intersection area as % of r1's area. r = (left, top, right, bottom)."""
    l1, t1, r1b, b1 = r1
    l2, t2, r2b, b2 = r2
    ix = max(0.0, min(r1b, r2b) - max(l1, l2))
    iy = max(0.0, min(b1, b2) - max(t1, t2))
    area1 = max(0.001, (r1b - l1) * (b1 - t1))
    return (ix * iy) / area1


def _has_text_content(shape) -> bool:
    """Check if shape has visible text (not just empty)."""
    if not shape.has_text_frame:
        return False
    return bool(shape.text_frame.text.strip())


def _has_solid_fill(shape) -> bool:
    """Check if shape has a solid fill that would obscure things behind it."""
    try:
        fill = shape.fill
        if fill.type is not None:
            from pptx.enum.dml import MSO_FILL_TYPE
            if fill.type == MSO_FILL_TYPE.SOLID:
                return True
            if fill.type == MSO_FILL_TYPE.BACKGROUND:
                return True
    except Exception:
        pass
    return False


def _is_transparent_fill(shape) -> bool:
    """Check if shape is invisible (no fill / only outline)."""
    try:
        fill = shape.fill
        if fill.type is None:
            return True
        from pptx.enum.dml import MSO_FILL_TYPE
        if fill.type == MSO_FILL_TYPE.BACKGROUND:
            return False
    except Exception:
        pass
    return False


def check_overlap(slide, idx) -> list[Finding]:
    """Detect text overlap and coverage issues.

    Types of issues detected:
      1. TEXT_OVERLAP  — two text boxes whose bounding boxes intersect
                         (both carry visible text → almost certainly a bug)
      2. TEXT_COVERED  — a filled shape sits on top of a text box and
                         covers a significant portion of it
                         (may be intentional design, but often a paste/placement error)

    Z-order: slide.shapes returns shapes in drawing order (first=bottom, last=top).
    """
    EMU_PER_IN = 914400.0
    out = []
    shapes = list(slide.shapes)
    n = len(shapes)

    # Build (index, shape, rect_in_inches, has_text, has_fill) tuples
    info = []
    for si, sh in enumerate(shapes):
        try:
            l = (sh.left or 0) / EMU_PER_IN
            t = (sh.top or 0) / EMU_PER_IN
            w = (sh.width or 0) / EMU_PER_IN
            h = (sh.height or 0) / EMU_PER_IN
        except Exception:
            continue
        if w <= 0 or h <= 0:
            continue
        ht = _has_text_content(sh)
        hf = _has_solid_fill(sh)
        info.append((si, sh, _rect(l, t, l + w, t + h), ht, hf))

    for i in range(len(info)):
        si_a, sh_a, rect_a, text_a, fill_a = info[i]
        for j in range(i + 1, len(info)):
            si_b, sh_b, rect_b, text_b, fill_b = info[j]

            # j is drawn ON TOP of i
            top_is_text = text_b
            top_has_fill = fill_b
            bottom_has_text = text_a
            bottom_name = sh_a.name or f"shape#{si_a}"
            top_name = sh_b.name or f"shape#{si_b}"

            # --- CASE 1: Two text boxes overlapping ---
            if text_a and text_b:
                pct_a = _intersection_pct(rect_a, rect_b)  # % of bottom box
                pct_b = _intersection_pct(rect_b, rect_a)  # % of top box
                if pct_a > 0.15 or pct_b > 0.15:
                    out.append(Finding(
                        "P1", idx, "TEXT_OVERLAP",
                        f"文本框重叠: '{sh_a.name}' 与 '{sh_b.name}' "
                        f"重叠(下框{pct_a*100:.0f}% 上框{pct_b*100:.0f}%) → "
                        f"需调整位置/删除冗余框"))
            # --- CASE 2: Filled shape covering text ---
            elif bottom_has_text and top_has_fill:
                cov = _intersection_pct(rect_a, rect_b)  # how much of text box is covered
                if cov > 0.30:
                    sev = "P1" if cov > 0.60 else "P2"
                    out.append(Finding(
                        sev, idx, "TEXT_COVERED",
                        f"文字被覆盖: '{sh_b.name}' (填充) 覆盖了 "
                        f"'{sh_a.name}' 的 {cov*100:.0f}% → "
                        f"可能被遮挡，检查是否需要上移/去填充"))
            # --- CASE 3: Top text covering a filled bottom shape (text on banner) ---
            elif text_b and fill_a and not bottom_has_text:
                # Text on top of a filled shape — this is usually intentional
                # (title text on a colored banner). Only flag if the text box
                # is MUCH smaller than the shape, suggesting bad placement.
                pass  # usually intentional, skip

    return out


# --------------------------------------------------------------------------
# runner
# --------------------------------------------------------------------------
def lint(path: str):
    from pptx import Presentation
    prs = Presentation(path)
    load_theme(prs)  # resolve theme colors before any contrast check
    sw = _in(prs.slide_width) or 13.333
    sh = _in(prs.slide_height) or 7.5
    findings: list[Finding] = []
    for idx, slide in enumerate(prs.slides, 1):
        findings += check_alignment(slide, idx)
        findings += check_italic_leak(slide, idx)
        findings += check_contrast(slide, idx, prs)
        findings += check_safe_margin(slide, idx, sw, sh)
        findings += check_overlap(slide, idx)
    findings += check_sizes_and_palette(prs)
    return findings


def main():
    if len(sys.argv) < 2:
        print("usage: python aesthetic_lint.py <deck.pptx>")
        return 2
    fs = lint(sys.argv[1])
    order = {"P1": 0, "P2": 1, "P3": 2}
    fs.sort(key=lambda f: (order.get(f.sev, 9), f.slide))
    by = {"P1": 0, "P2": 0, "P3": 0}
    for f in fs:
        by[f.sev] = by.get(f.sev, 0) + 1
    print(f"AESTHETIC LINT  P1={by['P1']} P2={by['P2']} P3={by['P3']}  (纯逻辑,无视觉)")
    print("-" * 74)
    for f in fs:
        loc = f"p{f.slide}" if f.slide else "deck"
        print(f"  [{f.sev}] {loc:5} {f.kind:18} {f.msg}")
    if not fs:
        print("  ✓ 无结构性美学问题")
    print("\n注: 白平衡/留白观感/图片内容/整体'现代感'需渲染像素才能判,本器不臆断。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
