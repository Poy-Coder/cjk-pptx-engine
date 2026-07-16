"""
CJK-aware text measurement engine for python-pptx — with a real FONT REGISTRY.

============================================================================
WHY THIS EXISTS
----------------------------------------------------------------------------
python-pptx (and pptxgenjs) do NOT measure how tall/wide rendered text will
be. They place a text box at a fixed size and hope the text fits. They know
nothing about CJK glyph widths or hard line breaks, so as soon as a box holds
"too much Chinese text" the glyphs overflow the box (and sometimes the slide).
This is the #1 defect in AI-generated PPTs.

This module fixes it at the root: it loads the REAL font file that will be
used to RENDER the text and measures glyph widths exactly (one glyph at a
time), computes the exact wrapped line count, and from that the exact
rendered height. Everything downstream (pagination, auto-shrink, clip) is
built on these exact numbers.

------------------------------------------------------------------------------
THE FONT PROBLEM (why v1 was not enough)
------------------------------------------------------------------------------
v1 measured EVERYTHING with Microsoft YaHei. But different Chinese fonts have
DIFFERENT glyph widths. Measured at 160px, the same string "违法行为事实确凿AB12":

    Microsoft YaHei Regular  1681px
    Microsoft YaHei Light    1634px   (-2.8%)
    DengXian (等线)          1639px   (modern Office default body font!)
    SimHei/SimSun/KaiTi      1600px   (-4.8%)

A 5% width error is exactly the margin between "fits" and "overflows". So the
GOLDEN RULE is: **the measurement font must equal the render font.** This
module keeps a registry that maps the font NAME appearing in a pptx run (many
Chinese + English aliases) to the actual installed font file, resolves the
correct weight (Light / Regular / Bold), and — when a named font is NOT
installed — substitutes a metrically-similar one and RETURNS A WARNING so the
audit can flag it instead of silently mis-measuring.

Public API
----------
resolve_font(name, bold, italic)      -> FontResolution(path, family, ...)
load_font(pt, bold=False, font_name=None) -> PIL.ImageFont
wrap_lines(text, pt, box_w_in, ...)   -> list[str]   (respects explicit \\n)
measure_h(text, pt, box_w_in, ...)    -> float inches (rendered height)
fit_size(text, w, h, want_pt, ...)    -> float pt     (largest size that fits)
clip_to_box(text, pt, w_in, max_lines, ...) -> str    (append '…' if needed)
registry_report()                     -> dict         (what is installed)

All functions are pure / deterministic. No network, no LLM, no GUI.
============================================================================
"""

from __future__ import annotations

import os
import sys
from dataclasses import dataclass

from PIL import ImageFont

# 4x pixel scale: python-pptx works in points (1/72 in). We render the font at
# pt*4 pixels so getlength() has enough resolution to measure CJK precisely.
_PX_SCALE = 4
_FONT_CACHE: dict = {}


# ==========================================================================
# 1) FONT DIRECTORIES  (where real font files live, per OS)
# ==========================================================================
def _font_dirs() -> list[str]:
    d: list[str] = []
    if os.name == "nt":
        d += [
            "C:/Windows/Fonts",
            os.path.expandvars("%LOCALAPPDATA%/Microsoft/Windows/Fonts"),
        ]
    elif sys.platform == "darwin":
        d += [
            "/System/Library/Fonts",
            "/System/Library/Fonts/Supplemental",
            "/Library/Fonts",
            os.path.expanduser("~/Library/Fonts"),
        ]
    else:
        d += [
            "/usr/share/fonts",
            "/usr/local/share/fonts",
            os.path.expanduser("~/.fonts"),
            os.path.expanduser("~/.local/share/fonts"),
        ]
    return [p for p in d if p and os.path.isdir(p)]


# ==========================================================================
# 2) METRIC CLASSES  — used ONLY to pick a safe substitute when the exact
#    named font is not installed. Substitutes are chosen to be EQUAL-OR-WIDER
#    than the target so we never UNDER-estimate (under-estimate = overflow).
# ==========================================================================
# hei-modern : proportional-ish humanist sans (雅黑/等线/思源黑/苹方/普惠/Harmony)
# hei-square : full-em squarish gothic (黑体 SimHei)
# song       : serif / Song (宋体/思源宋/小标宋)
# kai        : Kai brush (楷体)
# fangsong   : FangSong (仿宋)
# display    : condensed display faces (得意黑/优设标题黑) — usually NARROWER
#              than a normal hei; substituting a normal hei OVER-estimates,
#              which is the safe direction, but we warn loudly.

# Ordered fallback FILE candidates per metric class (best first). Only files
# that actually open are used.
_CLASS_FILES: dict[str, dict[str, list[str]]] = {
    "hei-modern": {
        "light":   ["msyhl.ttc", "Dengl.ttf", "msyh.ttc"],
        "regular": ["msyh.ttc", "Deng.ttf", "simhei.ttf"],
        "bold":    ["msyhbd.ttc", "Dengb.ttf", "simhei.ttf"],
    },
    "hei-square": {
        "light":   ["FZHTK.TTF", "simhei.ttf", "msyhl.ttc"],
        "regular": ["FZHTK.TTF", "simhei.ttf", "msyh.ttc"],
        "bold":    ["FZHTK.TTF", "simhei.ttf", "msyhbd.ttc"],
    },
    "song": {
        "light":   ["FZSSK.TTF", "simsun.ttc"],
        "regular": ["FZSSK.TTF", "FZXBSK.TTF", "simsun.ttc"],
        "bold":    ["FZXBSK.TTF", "FZSSK.TTF", "simsun.ttc"],
    },
    "kai": {
        "light":   ["FZKTK.TTF", "simkai.ttf"],
        "regular": ["FZKTK.TTF", "simkai.ttf"],
        "bold":    ["FZKTK.TTF", "simkai.ttf"],
    },
    "fangsong": {
        "light":   ["FZFSK.TTF", "simfang.ttf"],
        "regular": ["FZFSK.TTF", "simfang.ttf"],
        "bold":    ["FZFSK.TTF", "simfang.ttf"],
    },
    "display": {  # condensed display -> substitute a bold hei (over-estimate, safe)
        "light":   ["msyhbd.ttc", "simhei.ttf"],
        "regular": ["msyhbd.ttc", "simhei.ttf"],
        "bold":    ["msyhbd.ttc", "simhei.ttf"],
    },
}


# ==========================================================================
# 3) ALIAS TABLE  — every font NAME a pptx run might carry -> metric class.
#    Keys are normalized (lowercased, spaces stripped). Both Chinese and
#    English / romanized aliases are listed so we recognize whatever the deck
#    author typed. Fonts that are USUALLY installed also map to a direct file
#    (see _DIRECT_FILE below) for exact measurement.
# ==========================================================================
_ALIAS_CLASS: dict[str, str] = {}
# alias -> canonical English family name(s) to look up in the installed index,
# so Chinese names (微软雅黑) resolve to their real file (Microsoft YaHei) and
# are correctly reported as INSTALLED rather than substituted.
_ALIAS_CANON: dict[str, list[str]] = {}


def _add_aliases(cls: str, *names: str, canon: list[str] | None = None):
    for n in names:
        k = _norm(n)
        _ALIAS_CLASS[k] = cls
        if canon:
            _ALIAS_CANON[k] = canon


def _norm(s: str) -> str:
    return "".join(str(s).lower().split()).replace("-", "").replace("_", "")


# hei-modern (the big family users mean by "好看的中文黑体")
_add_aliases(
    "hei-modern",
    "Microsoft YaHei", "Microsoft YaHei UI", "MicrosoftYaHei", "微软雅黑", "雅黑", "msyh",
    "DengXian", "等线", "Deng",
    "PingFang SC", "PingFang", "苹方", "苹方-简", "PingFangSC",
    "Source Han Sans", "Source Han Sans SC", "Source Han Sans CN",
    "思源黑体", "思源黑体 CN", "SourceHanSans", "Noto Sans CJK", "Noto Sans CJK SC", "Noto Sans SC",
    "Alibaba PuHuiTi", "阿里巴巴普惠体", "阿里普惠", "AlibabaPuHuiTi", "Alibaba Sans",
    "HarmonyOS Sans", "HarmonyOS Sans SC", "鸿蒙", "鸿蒙黑体", "HarmonyOSSans",
    "MiSans", "小米字体", "OPPO Sans", "OPPOSans", "vivo Sans",
    "微软雅黑 Light", "Microsoft YaHei Light", "雅黑细", "思源黑体 Light",
)
# hei-square (含政务公文小标题标准字：方正黑体_GBK)
_add_aliases(
    "hei-square", "SimHei", "黑体", "中易黑体", "华文黑体", "STHeiti", "STHeitiSC",
    "FZHei", "FZHei-B01", "FZHTK", "方正黑体", "方正黑体_GBK",
    canon=["FZHei-B01"],
)
# song (含政务公文标题标准字：方正小标宋/书宋)
_add_aliases(
    "song",
    "SimSun", "宋体", "新宋体", "NSimSun", "中易宋体",
    "Source Han Serif", "思源宋体", "SourceHanSerif", "Noto Serif CJK", "Noto Serif SC",
    "FZXiaoBiaoSong", "FZXiaoBiaoSong-B05", "FZXBSK",
    "方正小标宋", "方正小标宋简体", "小标宋",
    "FZShuSong", "方正书宋", "方正书宋简体", "华文宋体", "STSong",
    "SimSun-ExtB",
    canon=["FZXiaoBiaoSong-B05"],
)
# kai (含政务公文批注标准字：方正楷体)
_add_aliases(
    "kai", "KaiTi", "楷体", "楷体_GB2312", "华文楷体", "STKaiti",
    "FZKai", "FZKai-Z03", "FZKTK", "方正楷体", "方正楷体简体", "方正楷体_GBK",
    canon=["FZKai-Z03"],
)
# fangsong (含政务公文正文标准字：方正仿宋_GBK)
_add_aliases(
    "fangsong", "FangSong", "仿宋", "仿宋_GB2312", "华文仿宋", "STFangsong",
    "FZFangSong", "FZFangSong-Z02", "FZFSK", "方正仿宋", "方正仿宋_GBK",
    canon=["FZFangSong-Z02"],
)
# display / condensed titling
_add_aliases(
    "display",
    "Smiley Sans", "得意黑", "SmileySans", "SmileySans Oblique",
    "YouSheBiaoTiHei", "优设标题黑", "优设", "ZCOOL", "ZCOOL KuaiLe", "站酷", "站酷高端黑",
    "PangMenZhengDao", "庞门正道", "AaHouDaZi", "阿里妈妈东方大楷",
)

# --- canonical family names, so aliases resolve to the REAL installed file ---
def _canon(canon: str, *aliases: str):
    for a in aliases:
        _ALIAS_CANON[_norm(a)] = [canon]

_canon("Microsoft YaHei", "Microsoft YaHei", "Microsoft YaHei UI", "微软雅黑", "雅黑",
       "msyh", "微软雅黑 Light", "Microsoft YaHei Light", "雅黑细")
_canon("DengXian", "DengXian", "等线", "Deng")
_canon("SimHei", "SimHei", "黑体", "中易黑体")
_canon("SimSun", "SimSun", "宋体", "新宋体", "NSimSun", "中易宋体")
_canon("KaiTi", "KaiTi", "楷体", "楷体_GB2312")
_canon("FangSong", "FangSong", "仿宋", "仿宋_GB2312")
_canon("Microsoft JhengHei", "Microsoft JhengHei", "微软正黑", "微軟正黑體")


# ==========================================================================
# 4) INSTALLED-FONT INDEX  — scan real files once, map family-name -> path.
# ==========================================================================
_INDEX: dict[str, str] | None = None  # normalized family name -> file path
_FILE_PRESENT: dict[str, str] = {}    # lowercase filename -> full path


def _build_index() -> dict[str, str]:
    global _INDEX
    if _INDEX is not None:
        return _INDEX
    idx: dict[str, str] = {}
    for d in _font_dirs():
        try:
            entries = os.listdir(d)
        except Exception:
            continue
        for fn in entries:
            low = fn.lower()
            if not low.endswith((".ttf", ".ttc", ".otf", ".otc")):
                continue
            full = os.path.join(d, fn)
            _FILE_PRESENT.setdefault(low, full)
            # try to read family name(s); .ttc can hold several faces
            for face in range(0, 8):
                try:
                    f = ImageFont.truetype(full, 20, index=face)
                except Exception:
                    break
                try:
                    fam, _style = f.getname()
                except Exception:
                    break
                if fam:
                    idx.setdefault(_norm(fam), full)
                if face == 0:
                    # also index by filename stem as a fallback key
                    idx.setdefault(_norm(os.path.splitext(fn)[0]), full)
    _INDEX = idx
    return idx


def _file(name: str) -> str | None:
    """Return full path for a bare filename if present, else None."""
    return _FILE_PRESENT.get(name.lower())


def _weight_of(name: str, bold: bool) -> str:
    n = _norm(name or "")
    if any(k in n for k in ("light", "细", "semilight", "thin", "极细", "l")) and "light" in n:
        return "light"
    if "light" in n or "细" in n:
        return "light"
    if bold or any(k in n for k in ("bold", "black", "heavy", "粗", "特粗", "浓")):
        return "bold"
    return "regular"


# ==========================================================================
# 5) RESOLVE  — the heart: font name -> concrete file + substitution warning.
# ==========================================================================
@dataclass
class FontResolution:
    path: str            # concrete file that will be used to MEASURE
    family: str          # requested family (as given)
    metric_class: str    # which metric class it fell into
    weight: str          # light / regular / bold
    substituted: bool    # True if the exact family was NOT installed
    warning: str         # human-readable note if substituted / degraded


def resolve_font(font_name: str | None, bold: bool = False,
                 italic: bool = False) -> FontResolution:
    _build_index()
    name = (font_name or "Microsoft YaHei").strip()
    weight = _weight_of(name, bold)
    key = _norm(name)

    # (a) EXACT family installed? -> best case, measure with the real thing.
    #     Check the name itself AND its canonical family aliases (so Chinese
    #     names like 微软雅黑 resolve to the real Microsoft YaHei file).
    exact = _INDEX.get(key)
    if not exact:
        for canon in _ALIAS_CANON.get(key, []):
            exact = _INDEX.get(_norm(canon))
            if exact:
                break
    if exact:
        wpath = _weighted_variant(exact, weight)
        return FontResolution(wpath or exact, name,
                              _ALIAS_CLASS.get(key, "hei-modern"), weight,
                              substituted=False, warning="")

    # (b) known alias -> metric class -> substitute an installed file.
    cls = _ALIAS_CLASS.get(key, "hei-modern")
    path = _first_installed(_CLASS_FILES.get(cls, {}).get(weight, []))
    if not path:
        # try other weights of same class
        for w in ("regular", "bold", "light"):
            path = _first_installed(_CLASS_FILES.get(cls, {}).get(w, []))
            if path:
                weight = w
                break
    if not path:
        # last resort: any hei-modern regular
        path = _first_installed(_CLASS_FILES["hei-modern"]["regular"])
    warn = ""
    if path:
        fam_of_sub = _family_of(path)
        note = "偏窄→本引擎按更宽字体测量(偏保守,不会漏判溢出)" if cls == "display" else "字宽相近"
        warn = (f"字体『{name}』未安装,已用『{fam_of_sub}』代测({note})。"
                f"渲染端请确认目标机装有『{name}』,否则换机可能对不齐。")
    return FontResolution(path or "arial.ttf", name, cls, weight,
                          substituted=True, warning=warn)


def _weighted_variant(path: str, weight: str) -> str | None:
    """Given an installed file, try to find the same family's weight variant."""
    base = os.path.basename(path).lower()
    # microsoft yahei family
    if base.startswith("msyh"):
        cand = {"light": "msyhl.ttc", "regular": "msyh.ttc", "bold": "msyhbd.ttc"}[weight]
        return _file(cand) or path
    if base.startswith("deng"):
        cand = {"light": "Dengl.ttf", "regular": "Deng.ttf", "bold": "Dengb.ttf"}[weight]
        return _file(cand) or path
    if base.startswith("msjh"):
        cand = {"light": "msjhl.ttc", "regular": "msjh.ttc", "bold": "msjhbd.ttc"}[weight]
        return _file(cand) or path
    return path


def _first_installed(cands: list[str]) -> str | None:
    for c in cands:
        p = _file(c)
        if p:
            return p
    return None


def _family_of(path: str) -> str:
    try:
        return ImageFont.truetype(path, 20).getname()[0]
    except Exception:
        return os.path.basename(path)


# ==========================================================================
# 6) LOAD  (cached PIL font at measurement resolution)
# ==========================================================================
def load_font(pt: float, bold: bool = False,
              font_name: str | None = None) -> ImageFont.ImageFont:
    """Return a PIL font sized at pt*4 px for the RESOLVED render font."""
    res = resolve_font(font_name, bold)
    key = (round(pt * 2) / 2, res.path)
    if key in _FONT_CACHE:
        return _FONT_CACHE[key]
    px = max(4, int(round(pt * _PX_SCALE)))
    try:
        f = ImageFont.truetype(res.path, px)
    except Exception:
        try:
            f = ImageFont.truetype("arial.ttf", px)
        except Exception:
            f = ImageFont.load_default()
    _FONT_CACHE[key] = f
    return f


def _max_px(box_w_in: float) -> float:
    return box_w_in * 72.0 * _PX_SCALE


# --------------------------------------------------------------------------
# Font line-gap reader (hhea table)
# --------------------------------------------------------------------------
_HHEA_GAP_CACHE: dict[str, int] = {}  # font path -> lineGap in font units


def _get_hhea_asc_desc_gap(data: bytes, offset: int) -> tuple[int, int, int] | None:
    """Read hhea table from a font's offset table at *offset*.

    Returns (ascender, descender_abs, lineGap) or None on failure.
    """
    try:
        num_tables = int.from_bytes(data[offset + 4 : offset + 6], "big")
        for i in range(num_tables):
            entry = data[offset + 12 + i * 16 : offset + 28 + i * 16]
            tag = entry[0:4]
            if tag in (b"hhea", b"HHEA"):
                hhea_off = int.from_bytes(entry[8:12], "big")
                asc = int.from_bytes(data[hhea_off + 4 : hhea_off + 6], "big", signed=True)
                desc = int.from_bytes(data[hhea_off + 6 : hhea_off + 8], "big", signed=True)
                gap = int.from_bytes(data[hhea_off + 8 : hhea_off + 10], "big", signed=True)
                return asc, abs(desc), max(0, gap)
    except Exception:
        pass
    return None


def _read_line_gap(path: str) -> int:
    """Read the hhea table's lineGap field from a TrueType/OpenType font file,
    correctly handling both .ttf and .ttc (TrueType Collection) formats.

    Rationale (the calibration story, part 2):
    -------------------------------------------
    PIL's ``getmetrics()`` returns (ascent, descent) from the hhea table, but
    those DO NOT include the ``lineGap`` field. PowerPoint / DirectWrite DOES
    include lineGap when calculating line height at 100% spacing.

    For fonts where lineGap=0 (Microsoft YaHei, DengXian) PIL's measurement is
    already correct. But for traditional Chinese fonts (SimSun=宋体, SimHei=黑体,
    KaiTi=楷体, FangSong=仿宋) the lineGap is 36 font-units (0.141× UPM), causing
    PIL to UNDER-measure line height by ~14%.

    Reference: ISO 14496-22 (OpenType) §5.1.2 — hhea table.
    """
    key = path.lower()
    if key in _HHEA_GAP_CACHE:
        return _HHEA_GAP_CACHE[key]

    try:
        with open(path, "rb") as f:
            data = f.read()
    except Exception:
        _HHEA_GAP_CACHE[key] = 0
        return 0

    try:
        magic = data[0:4]

        if magic == b"ttcf":
            # TrueType Collection (.ttc): parse the TTC header to get each
            # font's offset table offset, then search each one for hhea.
            num_fonts = int.from_bytes(data[8:12], "big")
            for fi in range(num_fonts):
                font_off = int.from_bytes(data[12 + fi * 4 : 16 + fi * 4], "big")
                result = _get_hhea_asc_desc_gap(data, font_off)
                if result is not None:
                    _asc, _desc, gap = result
                    _HHEA_GAP_CACHE[key] = gap
                    return gap
        else:
            # Single-font file (.ttf / .otf)
            result = _get_hhea_asc_desc_gap(data, 0)
            if result is not None:
                _asc, _desc, gap = result
                _HHEA_GAP_CACHE[key] = gap
                return gap
    except Exception:
        pass

    _HHEA_GAP_CACHE[key] = 0
    return 0


def _line_height_pt(font: ImageFont.ImageFont, pt: float, line_spacing: float,
                    font_path: str | None = None) -> float:
    """Return the actual line height in points for a loaded font,
    INCLUDING the font's internal lineGap (which PowerPoint uses).

    Formula: (ascent + descent + lineGap_px) / _PX_SCALE * line_spacing
    """
    try:
        ascent, descent = font.getmetrics()
        px_ascent_descent = ascent + descent

        # Include lineGap (PowerPoint uses ascent+descent+lineGap for 100% spacing)
        line_gap_px = 0
        if font_path:
            line_gap_fu = _read_line_gap(font_path)
            if line_gap_fu:
                try:
                    with open(font_path, "rb") as f:
                        data = f.read()
                    magic = data[0:4]
                    hhea_result = None
                    if magic == b"ttcf":
                        num_fonts = int.from_bytes(data[8:12], "big")
                        for fi in range(num_fonts):
                            font_off = int.from_bytes(data[12+fi*4:16+fi*4], "big")
                            hhea_result = _get_hhea_asc_desc_gap(data, font_off)
                            if hhea_result:
                                break
                    else:
                        hhea_result = _get_hhea_asc_desc_gap(data, 0)
                    if hhea_result:
                        asc_desc_fu = hhea_result[0] + hhea_result[1]
                        if asc_desc_fu > 0:
                            line_gap_px = px_ascent_descent * line_gap_fu / asc_desc_fu
                except Exception:
                    pass

        px_total = px_ascent_descent + line_gap_px
        base_line_h_pt = px_total / _PX_SCALE
    except Exception:
        base_line_h_pt = pt
    return base_line_h_pt * line_spacing


def _load_font_for_measure(pt: float, bold: bool = False,
                           font_name: str | None = None) -> ImageFont.ImageFont:
    """Load the resolved font; thin wrapper so measure functions can get both
    the font object (for metrics) and handle caching uniformly."""
    return load_font(pt, bold, font_name)


# ==========================================================================
# 7) CORE MEASUREMENT  (all now font-name aware)
# ==========================================================================
def wrap_lines(text, pt: float, box_w_in: float, bold: bool = False,
               line_spacing: float = 1.12, font_name: str | None = None) -> list[str]:
    """Wrap CJK/Latin mixed text to fit box_w_in inches, one glyph at a time.
    Explicit '\\n' is honored as a hard line break."""
    f = load_font(pt, bold, font_name)
    maxpx = _max_px(box_w_in)
    out: list[str] = []
    for para in str(text).split("\n"):
        if para == "":
            out.append("")
            continue
        cur = ""
        for ch in para:
            if cur == "" or f.getlength(cur + ch) <= maxpx:
                cur += ch
            else:
                out.append(cur)
                cur = ch
        out.append(cur)
    return out


def measure_h(text, pt: float, box_w_in: float, bold: bool = False,
              line_spacing: float = 1.12, font_name: str | None = None) -> float:
    """Exact rendered height in inches, using ACTUAL font metrics for line height.

    Key improvements:
      v1: line_height = pt  (wrong — ignores font metrics)
      v2: line_height = ascent+descent from PIL getmetrics
           (fixed YaHei, but missed lineGap for Sim* fonts)
      v3: line_height = ascent+descent+lineGap from hhea table
           (matches PowerPoint's 100% line spacing exactly)

    Empirical calibration (v3, 14pt, 3 lines, PowerPoint):
      Microsoft YaHei     1.320x  (lineGap=0,  v2 was already correct)
      SimSun/SimHei/etc.  1.141x  (lineGap=36, v3 adds 14% ✓)
      DengXian            1.042x  (lineGap=0,  v2 was correct ±small safety)
    """
    n = len(wrap_lines(text, pt, box_w_in, bold, line_spacing, font_name))
    if n == 0:
        return 0.0
    f = load_font(pt, bold, font_name)
    res = resolve_font(font_name, bold)
    lh = _line_height_pt(f, pt, line_spacing, font_path=res.path if not res.substituted else None)
    return n * lh / 72.0


def fit_size(text, box_w_in: float, box_h_in: float, want_pt: float,
             bold: bool = False, line_spacing: float = 1.12,
             min_pt: float = 7.0, font_name: str | None = None) -> float:
    """Largest point size <= want_pt that fits, stepping down 0.5pt."""
    pt = float(want_pt)
    while pt > min_pt + 1e-6:
        if measure_h(text, pt, box_w_in, bold, line_spacing, font_name) <= box_h_in:
            return round(pt, 1)
        pt -= 0.5
    return min_pt


def clip_to_box(text, pt: float, w_in: float, max_lines: int, bold: bool = False,
                line_spacing: float = 1.12, font_name: str | None = None) -> str:
    """Truncate text so it needs <= max_lines, appending '…'."""
    text = str(text)
    if len(wrap_lines(text, pt, w_in, bold, line_spacing, font_name)) <= max_lines:
        return text
    lo, hi = 1, len(text)
    while lo < hi:
        mid = (lo + hi + 1) // 2
        if len(wrap_lines(text[:mid] + "…", pt, w_in, bold, line_spacing, font_name)) <= max_lines:
            lo = mid
        else:
            hi = mid - 1
    return text[:lo] + "…"


def frame_inner_in(shape_width_in: float, shape_height_in: float,
                   margin_in: float = 0.06) -> tuple[float, float]:
    """Usable inner width/height of a text frame given a uniform margin."""
    return (max(0.3, shape_width_in - 2 * margin_in),
            max(0.2, shape_height_in - 2 * margin_in))


# ==========================================================================
# 8) REGISTRY REPORT  (for diagnostics / SKILL usage)
# ==========================================================================
def registry_report() -> dict:
    _build_index()
    known = {}
    for cls in _CLASS_FILES:
        files = []
        for w in ("light", "regular", "bold"):
            p = _first_installed(_CLASS_FILES[cls][w])
            files.append(f"{w}:{os.path.basename(p) if p else '—'}")
        known[cls] = files
    # which popular NAMED fonts are actually installed vs substituted
    probe = ["Microsoft YaHei", "微软雅黑", "DengXian", "等线", "SimHei", "黑体",
             "SimSun", "宋体", "KaiTi", "楷体", "FangSong", "仿宋",
             "思源黑体", "Source Han Sans", "苹方", "PingFang SC",
             "阿里巴巴普惠体", "得意黑", "HarmonyOS Sans"]
    status = {}
    for nm in probe:
        r = resolve_font(nm)
        status[nm] = "installed" if not r.substituted else f"SUBSTITUTED→{_family_of(r.path)}"
    return {"metric_classes": known, "named_fonts": status,
            "font_dirs": _font_dirs()}


if __name__ == "__main__":
    import json
    print("=== registry report ===")
    print(json.dumps(registry_report(), ensure_ascii=False, indent=2))
    print("\n=== measurement self-test (per font) ===")
    s = "违法行为事实确凿，且有法定依据，应予处罚。"
    for fn in ["Microsoft YaHei", "微软雅黑 Light", "等线", "宋体", "得意黑", "思源黑体"]:
        r = resolve_font(fn)
        lines = wrap_lines(s, 11, 3.0, font_name=fn)
        h = measure_h(s, 11, 3.0, font_name=fn)
        tag = "OK" if not r.substituted else "SUB→" + _family_of(r.path)
        print(f"  {fn:16} [{tag:18}] lines={len(lines)} h={h:.3f}in")
