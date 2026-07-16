"""
audit_pptx.py — one-command gate for a generated .pptx.

Run AFTER rendering:
    python audit_pptx.py deck.pptx            # overflow + bounds (+ aesthetic advisory)
    python audit_pptx.py deck.pptx --strict   # also gate on aesthetic P1

Exit code 0 = clean, 1 = blocking issues (so it can gate CI / a post-render step).

WHAT IT CHECKS
--------------
BLOCKING (always):
  1. SHAPE BOUNDS  — every shape inside the slide, tolerance 0.05".
  2. TEXT OVERFLOW — per PARAGRAPH, rendered height measured with the RUN'S
     ACTUAL FONT (name + weight, resolved through the font registry), summed
     per frame, vs available inner height. This is font-accurate: a deck set
     in SimSun is measured with SimSun, not YaHei.
  3. FONT SUBSTITUTION — any run whose font is NOT installed is reported (its
     width was measured with a stand-in, so verify on the render machine).

ADVISORY (blocks only with --strict):
  4. AESTHETIC LINT — alignment / italic-leak / contrast / size-rhythm /
     palette (see aesthetic_lint.py). Pure logic, no vision, no tokens.
"""

from __future__ import annotations

import os
import sys

from .measure_engine import measure_h, resolve_font

EMU_PER_IN = 914400.0
_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def _in(v) -> float:
    return (v / EMU_PER_IN) if v is not None else 0.0


def _run_font(run) -> str | None:
    """Effective CJK font name for a run: prefer the East-Asian typeface
    (<a:ea>), fall back to the Latin name. Returns None if unset."""
    try:
        rPr = run._r.rPr
        if rPr is not None:
            ea = rPr.find(_A + "ea")
            if ea is not None and ea.get("typeface"):
                return ea.get("typeface")
    except Exception:
        pass
    try:
        return run.font.name
    except Exception:
        return None


def audit(path: str, slide_w: float = 13.333, slide_h: float = 7.5,
          tol: float = 0.05, overflow_tol: float = 0.03):
    from pptx import Presentation

    prs = Presentation(path)
    sw = _in(prs.slide_width) or slide_w
    sh = _in(prs.slide_height) or slide_h

    blocking: list[str] = []
    subs: dict[str, str] = {}  # requested font -> substitute note (deduped)

    for idx, slide in enumerate(prs.slides, 1):
        for shape in slide.shapes:
            l, t = _in(shape.left), _in(shape.top)
            w, h = _in(shape.width), _in(shape.height)
            r, b = l + w, t + h

            # 1. bounds
            if l < -tol or t < -tol or r > sw + tol or b > sh + tol:
                blocking.append(
                    f"[p{idx}] OUT_OF_BOUNDS shape='{shape.name}' "
                    f"L={l:.2f} T={t:.2f} R={r:.2f} B={b:.2f} (slide {sw:.3f}x{sh:.3f})")

            # 2 + 3. per-paragraph, font-accurate overflow
            if shape.has_text_frame and shape.text_frame.text.strip():
                tf = shape.text_frame
                inner_w = max(0.3, w - 0.12)
                inner_h = max(0.2, h - 0.06)
                total = 0.0
                for p in tf.paragraphs:
                    ptxt = "".join(run.text for run in p.runs) or p.text
                    if not ptxt:
                        # empty paragraph still takes ~ one line of default size
                        total += 12.0 * 1.05 / 72.0
                        continue
                    pmax = 0.0
                    pfont = None
                    pbold = False
                    for run in p.runs:
                        try:
                            if run.font.size:
                                if run.font.size.pt > pmax:
                                    pmax = run.font.size.pt
                                    pfont = _run_font(run)
                                    pbold = bool(run.font.bold)
                        except Exception:
                            pass
                        # record substitutions
                        fn = _run_font(run)
                        if fn:
                            res = resolve_font(fn, bool(run.font.bold) if run.font else False)
                            if res.substituted and fn not in subs:
                                subs[fn] = res.warning
                    if pmax == 0:
                        pmax = 18.0
                    total += measure_h(ptxt, pmax, inner_w, bold=pbold,
                                       line_spacing=1.05, font_name=pfont)
                if total > inner_h + overflow_tol:
                    blocking.append(
                        f"[p{idx}] TEXT_OVERFLOW shape='{shape.name}' "
                        f"need={total:.2f}in avail={inner_h:.2f}in "
                        f"({len(tf.text)} chars)")

    return blocking, subs, sw, sh


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    strict = "--strict" in sys.argv
    if not args:
        print("usage: python audit_pptx.py <deck.pptx> [--strict]")
        return 2
    path = args[0]

    blocking, subs, sw, sh = audit(path)

    # aesthetic advisory
    aes = []
    try:
        from .aesthetic_lint import lint as _lint
        aes = _lint(path)
    except Exception as e:
        print(f"(aesthetic lint skipped: {e})")

    aes_p1 = [f for f in aes if f.sev == "P1"]
    aes_rest = [f for f in aes if f.sev != "P1"]

    print(f"slide {sw:.3f}x{sh:.3f} in")
    print(f"— BLOCKING: bounds/overflow = {len(blocking)}")
    for it in blocking:
        print("   " + it)
    if subs:
        print(f"— FONT SUBSTITUTIONS = {len(subs)} (测量用了替身字体,渲染端请装原字体)")
        for fn, warn in subs.items():
            print(f"   · {warn or fn}")
    print(f"— AESTHETIC: P1={len(aes_p1)} others={len(aes_rest)} (纯逻辑建议)")
    for f in aes_p1:
        loc = f"p{f.slide}" if f.slide else "deck"
        print(f"   [P1] {loc} {f.kind} {f.msg}")
    if aes_rest:
        print(f"   (+{len(aes_rest)} 条 P2/P3 建议,跑 aesthetic_lint.py 查看明细)")

    fail = bool(blocking) or (strict and bool(aes_p1))
    if fail:
        print("\nRESULT: FAIL — 修复后再交付。")
        return 1
    tag = "0 越界 · 0 溢出" + ("" if not aes_p1 else f" · 但有 {len(aes_p1)} 条美学P1(建议修)")
    print(f"\nRESULT: PASS — {tag}。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
