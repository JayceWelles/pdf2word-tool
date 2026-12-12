"""CJK-aware text, encoding, punctuation, font, and paragraph quality utilities."""

from __future__ import annotations

import re
import unicodedata
from typing import Dict, Optional, Tuple

# Font-specific Private Use Area (0xF020..0xF0FF) maps for Windows symbol fonts -> standard Unicode
WINGDINGS_PUA_MAP: Dict[str, str] = {
    "\uf0fe": "☑",
    "\uf0fd": "☒",
    "\uf0a8": "☐",
    "\uf06f": "☐",
    "\uf070": "☐",
    "\uf071": "❑",
    "\uf072": "❏",
    "\uf073": "❐",
    "\uf074": "❖",
    "\uf075": "◆",
    "\uf076": "❖",
    "\uf06c": "●",
    "\uf06d": "❍",
    "\uf06e": "■",
    "\uf0a7": "▪",
    "\uf0d8": "➢",
    "\uf0e0": "➔",
    "\uf0e8": "☞",
    "\uf0f0": "➔",
    "\uf0fc": "✓",
    "\uf0fb": "✗",
    "\uf0b7": "•",
}

WINGDINGS2_PUA_MAP: Dict[str, str] = {
    "\uf050": "✓",
    "\uf051": "☐",
    "\uf052": "☑",
    "\uf053": "☒",
    "\uf04f": "✗",
    "\uf0a3": "☐",
    "\uf097": "■",
    "\uf098": "▪",
    "\uf099": "●",
}

SYMBOL_PUA_MAP: Dict[str, str] = {
    "\uf0b7": "•",
    "\uf02d": "-",
    "\uf0b0": "°",
    "\uf0b1": "±",
    "\uf0b4": "×",
    "\uf0b8": "÷",
    "\uf0a3": "≤",
    "\uf0b3": "≥",
    "\uf0b9": "≠",
    "\uf0bb": "≈",
    "\uf0a5": "∞",
    "\uf0d6": "√",
    "\uf0d7": "×",
    "\uf061": "α",
    "\uf062": "β",
    "\uf067": "γ",
    "\uf064": "δ",
    "\uf06d": "μ",
    "\uf070": "π",
    "\uf053": "Σ",
    "\uf057": "Ω",
}

# Fallback PUA bullet/symbol map when font context is unknown / non-symbol
PUA_BULLET_MAP: Dict[str, str] = {
    "\uf0b7": "•",
    "\uf0a7": "▪",
    "\uf0d8": "➢",
    "\uf076": "❖",
    "\uf0fc": "✓",
    "\uf0fb": "✗",
    "\uf0fe": "☑",
    "\uf0fd": "☒",
    "\uf0a8": "☐",
    "\uf06e": "■",
    "\uf06c": "●",
    "\uf06f": "☐",
    "\uf071": "❑",
    "\uf02d": "-",
    "\uf0b0": "°",
    "\uf0b1": "±",
    "\uf0b4": "×",
    "\uf0b8": "÷",
    "\uf0a3": "≤",
    "\uf0b3": "≥",
    "\uf0b9": "≠",
    "\uf0bb": "≈",
}

LIGATURE_MAP: Dict[str, str] = {
    "\ufb00": "ff",
    "\ufb01": "fi",
    "\ufb02": "fl",
    "\ufb03": "ffi",
    "\ufb04": "ffl",
    "\ufb05": "st",
    "\ufb06": "st",
}

# XML-illegal control characters (except \t \n \r)
_ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
_ZERO_WIDTH_RE = re.compile(r"[\u200b\u200c\u200d\u2060\ufeff\u00ad]")

# CJK ranges
CJK_CHAR = r"\u4e00-\u9fff\u3400-\u4dbf\uf900-\ufaff"
# Strictly East Asian full-width punctuation (never used with surrounding spaces in English)
CJK_EXCLUSIVE_PUNCT = r"，。！？；：、（）【】《》「」『』〔〕〈〉"
# Typographic punctuation shared between English and CJK (only strip spaces adjacent to CJK!)
SHARED_PUNCT = r"“”‘’—…·"
CJK_PUNCT = CJK_EXCLUSIVE_PUNCT + SHARED_PUNCT
CJK_ALL = CJK_CHAR + CJK_PUNCT

_SPACE_BETWEEN_CJK_RE = re.compile(rf"(?<=[{CJK_CHAR}])[ \t]+(?=[{CJK_CHAR}])")
_SPACE_BEFORE_CJK_EXCL_PUNCT_RE = re.compile(rf"[ \t]+(?=[{CJK_EXCLUSIVE_PUNCT}])")
_SPACE_AFTER_CJK_EXCL_PUNCT_RE = re.compile(rf"(?<=[{CJK_EXCLUSIVE_PUNCT}])[ \t]+")
# Shared typographic punctuation: only strip spaces on a side touching CJK or CJK exclusive punct
_SPACE_CJK_BEFORE_SHARED_RE = re.compile(rf"(?<=[{CJK_CHAR}{CJK_EXCLUSIVE_PUNCT}])[ \t]+(?=[{SHARED_PUNCT}])")
_SPACE_SHARED_BEFORE_CJK_RE = re.compile(rf"(?<=[{SHARED_PUNCT}])[ \t]+(?=[{CJK_CHAR}{CJK_EXCLUSIVE_PUNCT}])")
_SPACE_BETWEEN_SHARED_AND_CJK_CLOSE_RE = re.compile(
    rf"(?<=[{CJK_CHAR}{CJK_EXCLUSIVE_PUNCT}])[ \t]+(?=[{SHARED_PUNCT}][{CJK_CHAR}{CJK_EXCLUSIVE_PUNCT}])"
)

CJK_STRICT_UNIT_CHARS = "年月日时分秒元万亿千百十个条项页章第款号倍度%％℃"
CJK_UNIT_CHARS = (
    CJK_STRICT_UNIT_CHARS
    + "份套张块组台件次名位家种类版级层盒箱斤克吨米升天周季岁届步篇册卷本句段行字辆架艘栋间户笔单股小时"
)
# Words where a character in CJK_UNIT_CHARS starts a normal compound noun, not a counter unit
_NON_UNIT_COMPOUNDS = ("家庭", "家具", "家电", "家乡", "家族", "版本", "版面", "版权", "类型", "种类")

_SPACE_DIGIT_CN_UNIT_RE = re.compile(rf"(?<=\d)[ \t]+(?=[{CJK_UNIT_CHARS}])")
_SPACE_CN_PREFIX_DIGIT_RE = re.compile(r"(?<=[第共约占达至从为于较比超逾含每近仅])[ \t]+(?=\d)")
_SPACE_CN_AROUND_PERCENT_RE = re.compile(r"(?<=[\d%％])[ \t]+(?=[%％])")
_SPACE_CJK_OPEN_BRACKET_RE = re.compile(rf"(?<=[{CJK_CHAR}])[ \t]+(?=[（(\[【《])")
_SPACE_CLOSE_BRACKET_CJK_RE = re.compile(rf"(?<=[）)\]】》])[ \t]+(?=[{CJK_CHAR}])")
# Asymmetric pdf2docx kerning artifact: CJK immediately followed by ASCII phrase (no leading space)
# and then a spurious single space before the following CJK char (e.g. "以PDF 格式" -> "以PDF格式"),
# excluding caption markers like "图1 离线..." / "表10 汇总...".
_ASYM_CJK_LATIN_SPACE_RE = re.compile(
    rf"(?<=[{CJK_CHAR}])([A-Za-z0-9][A-Za-z0-9._+/:\- ]{{0,32}}[A-Za-z0-9%])[ \t]+(?=[{CJK_CHAR}])"
)
_CAPTION_PREFIX_RE = re.compile(r"[图表附]\d+$")
_MULTI_SPACE_RE = re.compile(r"[ \t]{2,}")

# Half-width punctuation mistakenly placed directly between CJK chars in OCR
_OCR_HALF_COMMA_RE = re.compile(rf"(?<=[{CJK_CHAR}]),(?=[ \t]*[{CJK_CHAR}])")
_OCR_HALF_SEMICOLON_RE = re.compile(rf"(?<=[{CJK_CHAR}]);(?=[ \t]*[{CJK_CHAR}])")
_OCR_HALF_COLON_RE = re.compile(rf"(?<=[{CJK_CHAR}]):(?=[ \t]*[{CJK_CHAR}\d])")
_OCR_HALF_EXCL_RE = re.compile(rf"(?<=[{CJK_CHAR}])!")
_OCR_HALF_QUEST_RE = re.compile(rf"(?<=[{CJK_CHAR}])\?")

# Heading / list item starter patterns (should NOT be merged onto the previous paragraph)
HEADING_OR_LIST_START_RE = re.compile(
    r"^\s*("
    r"第[一二三四五六七八九十百千万0-9]+[章节条款部分篇编]"
    r"|[一二三四五六七八九十]+[、.．]"
    r"|（[一二三四五六七八九十0-9]+）"
    r"|\([一二三四五六七八九十0-9]+\)"
    r"|\d{1,3}(?:\.\d{1,3}){0,3}[、.．\s]"
    r"|[A-Za-z][\.、\)]\s"
    r"|[•▪●■◆➢❖✓✗☑☐☒\-—–·]\s*"
    r"|附[件录表图]\s*[一二三四五六七八九十0-9]*"
    r"|[图表]\s*\d+[-—.]?\d*"
    r"|注[：:\s]|备注[：:\s]|说明[：:\s]|日期[：:\s]|甲方|乙方|丙方|签字[：:\s]|盖章[：:\s]"
    r")"
)

# Key-value / form / contract metadata label line (e.g. "联系地址：...", "甲方（委托方）：...", "Date: ...")
LABEL_LINE_RE = re.compile(
    r"^\s*(?!https?://|ftp://)(?!\d{1,2}:\d{2})[^，。！？；,\.!?;:\n]{1,18}[：:](?!//)\s*\S"
)

SENTENCE_END_PUNCT = set("。！？；：….”’）)】》.!?;:")
SUBSET_PREFIX_RE = re.compile(r"^[A-Z]{6}\+")

_SYMBOL_FONT_KEYS = (
    "wingdings",
    "webdings",
    "symbol",
    "zapfdingbats",
    "mtextra",
    "marlett",
)

# Known PostScript / PDF / Linux font aliases -> exact Windows 11 font display names
_EA_FONT_ALIASES: list[tuple[tuple[str, ...], str]] = [
    (("fzxbsjw", "fzxiaobiaosong", "xiaobiaosong"), "方正小标宋简体"),
    (("fzfsjw", "fzfangsong"), "方正仿宋简体"),
    (("fzktjw", "fzkai"), "方正楷体简体"),
    (("fzssjw", "fzshusong"), "方正书宋简体"),
    (("fzhtjw", "fzhei"), "方正黑体简体"),
    (("fangsonggb2312", "fangsong_gb2312"), "仿宋_GB2312"),
    (("kaitigb2312", "kaiti_gb2312"), "楷体_GB2312"),
    (("stzhongsong", "zhongsong"), "华文中宋"),
    (("stsong",), "华文宋体"),
    (("stkaiti",), "华文楷体"),
    (("stfangsong",), "华文仿宋"),
    (("stxihei",), "华文细黑"),
    (("stxingkai",), "华文行楷"),
    (("stxinwei",), "华文新魏"),
    (("stlishu",), "华文隶书"),
    (("dengxian",), "等线"),
    (("youyuan",), "幼圆"),
    (("lisu",), "隶书"),
    (("nsimsun",), "新宋体"),
    (("simsun", "songti", "notoserifcjk", "sourcehanserif"), "宋体"),
    (("kaiti",), "楷体"),
    (("fangsong",), "仿宋"),
    (("simhei", "stheiti", "heiti"), "黑体"),
    (("microsoftyahei", "yahei", "notosanscjk", "sourcehansans", "pingfang", "droidsansfallback"), "微软雅黑"),
    (("pmingliu", "mingliu"), "新细明体"),
    (("dfkaisb", "biaukai"), "标楷体"),
]

_LATIN_FONT_ALIASES: list[tuple[tuple[str, ...], str]] = [
    (("cambriamath",), "Cambria Math"),
    (("cambria",), "Cambria"),
    (("calibrilight",), "Calibri Light"),
    (("calibri",), "Calibri"),
    (("segoeui",), "Segoe UI"),
    (("georgia",), "Georgia"),
    (("garamond",), "Garamond"),
    (("verdana",), "Verdana"),
    (("tahoma",), "Tahoma"),
    (("trebuchet",), "Trebuchet MS"),
    (("palatino",), "Palatino Linotype"),
    (("bookantiqua",), "Book Antiqua"),
    (("centurygothic",), "Century Gothic"),
    (("aptos",), "Aptos"),
    (("comicsans",), "Comic Sans MS"),
    (("impact",), "Impact"),
    (("lucidaconsole",), "Lucida Console"),
    (("consolas",), "Consolas"),
    (("couriernew", "courier", "nimbusmono", "liberationmono", "dejavusansmono"), "Courier New"),
    (("timesnewroman", "timesroman", "times", "nimbusroman", "liberationserif", "dejavuserif"), "Times New Roman"),
    (("arial", "helvetica", "nimbussans", "liberationsans"), "Arial"),
    (("dejavusans",), "Calibri"),
]

_SERIF_LATIN_HINTS = ("times", "cambria", "georgia", "garamond", "palatino", "serif", "antiqua", "baskerville")
_STYLE_SUFFIX_RE = re.compile(
    r"(?:--GB\d+-\d+|-GBK-EUC-[HV]|-UniGB-[A-Za-z0-9\-]+|-Identity-[HV]"
    r"|(?:,|-)(?:BoldItalic|BoldOblique|Bold|Italic|Oblique|Regular|Roman|Medium|Semibold|DemiBold|Light|Heavy|Black|Book|Normal))+$",
    re.IGNORECASE,
)


def is_cjk_char(ch: str) -> bool:
    if not ch:
        return False
    cp = ord(ch)
    return (
        0x4E00 <= cp <= 0x9FFF
        or 0x3400 <= cp <= 0x4DBF
        or 0xF900 <= cp <= 0xFAFF
        or 0x3000 <= cp <= 0x303F
        or 0xFF00 <= cp <= 0xFFEF
    )


def has_cjk_chars(text: str) -> bool:
    return any(0x4E00 <= ord(ch) <= 0x9FFF or 0x3400 <= ord(ch) <= 0x4DBF for ch in (text or ""))


def visual_width(text: str) -> int:
    """Return half-width character units (CJK/wide char = 2, ASCII/narrow = 1)."""
    w = 0
    for ch in text or "":
        if ch.isspace():
            w += 1
        elif unicodedata.east_asian_width(ch) in ("W", "F"):
            w += 2
        else:
            w += 1
    return w


def is_symbol_font(font_name: Optional[str]) -> bool:
    if not font_name:
        return False
    cleaned = SUBSET_PREFIX_RE.sub("", font_name.strip())
    low = cleaned.lower().replace(" ", "").replace("-", "").replace("_", "")
    return any(low.startswith(k) or k in low for k in _SYMBOL_FONT_KEYS)


def clean_symbol_font_name(font_name: str) -> str:
    """Strip PDF subset prefix & style suffix while keeping exact Windows symbol font name."""
    cleaned = SUBSET_PREFIX_RE.sub("", font_name.strip())
    cleaned = _STYLE_SUFFIX_RE.sub("", cleaned).strip()
    low = cleaned.lower().replace(" ", "").replace("-", "").replace("_", "")
    if low.startswith("wingdings3"):
        return "Wingdings 3"
    if low.startswith("wingdings2"):
        return "Wingdings 2"
    if low.startswith("wingdings"):
        return "Wingdings"
    if low.startswith("webdings"):
        return "Webdings"
    if low.startswith("symbol"):
        return "Symbol"
    if low.startswith("mtextra"):
        return "MT Extra"
    if low.startswith("marlett"):
        return "Marlett"
    return cleaned or "Symbol"


def map_symbol_font_text(text: str, font_name: str) -> Tuple[str, bool]:
    """Translate known Wingdings/Symbol PUA glyphs to universal Unicode.

    Returns (mapped_text, fully_mapped_to_unicode).
    If False, caller MUST preserve the symbol font on the run so unmapped glyphs render properly
    rather than turning into boxes in Calibri.
    """
    if not text:
        return "", True
    low = clean_symbol_font_name(font_name).lower().replace(" ", "")
    if "wingdings2" in low:
        table = WINGDINGS2_PUA_MAP
    elif "wingdings" in low:
        table = WINGDINGS_PUA_MAP
    elif "symbol" in low:
        table = SYMBOL_PUA_MAP
    else:
        table = {}

    out_chars: list[str] = []
    all_mapped = True
    for ch in text:
        cp = ord(ch)
        if ch.isspace():
            out_chars.append(ch)
        elif ch in table:
            out_chars.append(table[ch])
        elif 0xE000 <= cp <= 0xF8FF:
            # Unmapped PUA glyph -> must preserve original symbol font!
            out_chars.append(ch)
            all_mapped = False
        elif cp < 0x0100:
            # Symbol fonts map ASCII/Latin-1 codepoints to special glyphs (e.g. 'þ' -> ☑, 'a' -> α)
            # Only preserve symbol font instead of pretending it's Latin text
            out_chars.append(ch)
            all_mapped = False
        else:
            # Already a real Unicode symbol (e.g. ☑, •, α)
            out_chars.append(ch)

    return "".join(out_chars), all_mapped


def sanitize_text_chars(text: str, preserve_pua: bool = False) -> str:
    """Fix control chars, ligatures, non-breaking spaces, and PUA bullet glyphs.

    Preserves ideographic full-width space (U+3000) used intentionally for CJK alignment (e.g. 甲　方).
    """
    if not text:
        return ""
    if not preserve_pua:
        for src, dst in PUA_BULLET_MAP.items():
            if src in text:
                text = text.replace(src, dst)
    for src, dst in LIGATURE_MAP.items():
        if src in text:
            text = text.replace(src, dst)
    text = text.replace("\u00a0", " ")
    text = _ZERO_WIDTH_RE.sub("", text)
    text = _ILLEGAL_XML_RE.sub("", text)
    return text


def should_drop_space_around_digit_unit(full_text: str, space_start: int, space_end: int) -> bool:
    """Return True if space between digit and CJK unit is a spurious kerning break, False if symmetric/intentional."""
    if space_end >= len(full_text):
        return False
    next_ch = full_text[space_end]
    if next_ch not in CJK_UNIT_CHARS:
        return False
    # Never strip before common non-counter compound words (e.g. 家庭版, 版本)
    if full_text[space_end : space_end + 2] in _NON_UNIT_COMPOUNDS:
        return False

    # Find start of the preceding number token
    num_start = space_start
    while num_start > 0 and (full_text[num_start - 1].isdigit() or full_text[num_start - 1] in ".,"):
        num_start -= 1
    before_num = full_text[:num_start]

    # Guard 1: If the number follows a Latin word with a space (e.g. "Windows 11 家庭版", "Tesseract 5 版本"),
    # do NOT collapse only the right side into lopsided spacing.
    if re.search(r"[A-Za-z][A-Za-z0-9._+\-]*[ \t]+$", before_num):
        return False

    # Guard 2: If the number was symmetrically spaced after CJK (e.g. "使用 10 家供应商"),
    # only collapse strict date/percent/currency units unless the left side had no space.
    if re.search(rf"[{CJK_CHAR}][ \t]+$", before_num) and next_ch not in CJK_STRICT_UNIT_CHARS:
        return False

    return True


def should_drop_cjk_punct_space(prev_ch: str, next_ch: str) -> bool:
    """Return True if space between prev_ch and next_ch is an unwanted CJK/punctuation space."""
    if is_cjk_char(prev_ch) and is_cjk_char(next_ch):
        return True
    if prev_ch in CJK_EXCLUSIVE_PUNCT or next_ch in CJK_EXCLUSIVE_PUNCT:
        return True
    if (prev_ch in SHARED_PUNCT and is_cjk_char(next_ch)) or (
        is_cjk_char(prev_ch) and next_ch in SHARED_PUNCT
    ):
        return True
    return False


def clean_cjk_spaces(text: str, is_ocr: bool = False, strip_edges: bool = True) -> str:
    """Eliminate extraneous spaces between CJK chars & CJK punctuation while preserving English & symmetric spacing."""
    if not text:
        return ""
    text = sanitize_text_chars(text)

    if is_ocr:
        text = text.replace("\u3000", " ")
        text = _OCR_HALF_COMMA_RE.sub("，", text)
        text = _OCR_HALF_SEMICOLON_RE.sub("；", text)
        text = _OCR_HALF_COLON_RE.sub("：", text)
        text = _OCR_HALF_EXCL_RE.sub("！", text)
        text = _OCR_HALF_QUEST_RE.sub("？", text)

    # Iteratively collapse spaces between CJK characters (handles chains like "人 工 智 能")
    prev = None
    while prev != text:
        prev = text
        text = _SPACE_BETWEEN_CJK_RE.sub("", text)

    # Strip spaces around strictly CJK full-width punctuation
    text = _SPACE_BEFORE_CJK_EXCL_PUNCT_RE.sub("", text)
    text = _SPACE_AFTER_CJK_EXCL_PUNCT_RE.sub("", text)

    # Strip spaces around shared typographic punctuation (“”‘’—…·) ONLY when touching CJK
    prev = None
    while prev != text:
        prev = text
        text = _SPACE_CJK_BEFORE_SHARED_RE.sub("", text)
        text = _SPACE_SHARED_BEFORE_CJK_RE.sub("", text)

    # Context-aware digit + CJK unit space cleanup (never creates lopsided "Windows 11家庭版")
    text = _SPACE_DIGIT_CN_UNIT_RE.sub(
        lambda m: "" if should_drop_space_around_digit_unit(text, m.start(), m.end()) else m.group(0),
        text,
    )
    text = _SPACE_CN_PREFIX_DIGIT_RE.sub("", text)
    text = _SPACE_CN_AROUND_PERCENT_RE.sub("", text)
    text = _SPACE_CJK_OPEN_BRACKET_RE.sub("", text)
    text = _SPACE_CLOSE_BRACKET_CJK_RE.sub("", text)

    def _fix_asym(m: re.Match) -> str:
        start = m.start()
        prefix = text[max(0, start - 1) : start] + m.group(1)
        if _CAPTION_PREFIX_RE.search(prefix):
            return m.group(0)
        return m.group(1)

    text = _ASYM_CJK_LATIN_SPACE_RE.sub(_fix_asym, text)
    text = _MULTI_SPACE_RE.sub(" ", text)

    if strip_edges:
        text = text.strip(" \t\r\n")
    return text


def join_tokens_cjk(tokens: list[str], is_ocr: bool = False) -> str:
    """Join word/span tokens into a clean line without injecting spaces between CJK glyphs."""
    cleaned: list[str] = []
    for raw in tokens:
        t = sanitize_text_chars(raw).strip()
        if t:
            cleaned.append(t)
    if not cleaned:
        return ""

    out = [cleaned[0]]
    for tok in cleaned[1:]:
        prev_str = out[-1]
        prev_ch = prev_str[-1]
        curr_ch = tok[0]
        if is_cjk_char(prev_ch) or is_cjk_char(curr_ch):
            if is_cjk_char(prev_ch) and is_cjk_char(curr_ch):
                out.append(tok)
            elif prev_ch in "（([【《“‘" or curr_ch in "，。！？；：、）)]】》”’,.!?;:%％":
                out.append(tok)
            elif (prev_ch.isdigit() and curr_ch in CJK_STRICT_UNIT_CHARS) or (
                prev_ch in "第共约占达至从为于较比超逾" and curr_ch.isdigit()
            ):
                out.append(tok)
            elif prev_ch.isascii() and prev_ch.isalnum() and is_cjk_char(curr_ch):
                out.append(tok)
            elif is_cjk_char(prev_ch) and curr_ch.isascii() and curr_ch.isalnum():
                out.append(tok)
            else:
                out.append(tok)
        else:
            # Both ASCII / Latin (or shared punctuation next to Latin)
            if curr_ch in ",.!?;:)]}%" or prev_ch in "([{¥$￥@#/" or curr_ch == "/":
                out.append(tok)
            elif prev_ch in "“‘" or curr_ch in "”’":
                out.append(tok)
            else:
                out.append(" " + tok)

    return clean_cjk_spaces("".join(out), is_ocr=is_ocr, strip_edges=True)


def join_wrapped_lines(first: str, second: str) -> str:
    """Join two wrapped lines belonging to the same logical paragraph."""
    a = first.rstrip()
    b = second.lstrip()
    if not a:
        return b
    if not b:
        return a
    # Remove English hyphenation across line break (e.g. "inter-\nnational" -> "international")
    if a.endswith("-") and len(a) >= 2 and a[-2].isascii() and a[-2].isalpha() and b[0].isascii() and b[0].isalpha():
        return a[:-1] + b
    last_ch = a[-1]
    next_ch = b[0]
    if is_cjk_char(last_ch) or is_cjk_char(next_ch):
        return a + b
    return a + " " + b


def _clean_font_base(raw_font: str) -> str:
    cleaned = SUBSET_PREFIX_RE.sub("", raw_font.strip())
    cleaned = _STYLE_SUFFIX_RE.sub("", cleaned).strip()
    if cleaned.endswith("PSMT"):
        cleaned = cleaned[:-4].strip()
    elif cleaned.endswith("MT") and not cleaned.lower().startswith("mt"):
        cleaned = cleaned[:-2].strip()
    return cleaned


def _resolve_ea_font(raw: Optional[str]) -> Optional[str]:
    if not raw or not raw.strip():
        return None
    cleaned = _clean_font_base(raw)
    if not cleaned:
        return None
    # Preserve legitimate Chinese font names verbatim (e.g., 方正小标宋, 华文中宋, 等线, 宋体, 楷体_GB2312)
    if has_cjk_chars(cleaned):
        return cleaned
    low = cleaned.lower().replace(" ", "").replace("-", "").replace("_", "")
    for keys, target in _EA_FONT_ALIASES:
        if any(k in low for k in keys):
            return target
    return None


def _resolve_latin_font(raw: Optional[str]) -> Optional[str]:
    if not raw or not raw.strip():
        return None
    cleaned = _clean_font_base(raw)
    if not cleaned:
        return None
    if has_cjk_chars(cleaned):
        return None
    if is_symbol_font(cleaned):
        return clean_symbol_font_name(cleaned)
    low = cleaned.lower().replace(" ", "").replace("-", "").replace("_", "")
    # If raw was actually a PostScript CJK font name (e.g., SimSun, NotoSerifCJK), don't use it as Latin font
    for keys, _ in _EA_FONT_ALIASES:
        if any(k in low for k in keys):
            return None
    for keys, target in _LATIN_FONT_ALIASES:
        if any(k in low for k in keys):
            return target
    # Preserve unrecognized genuine Latin font names (e.g., Baskerville, Futura, Rockwell) instead of clobbering
    return cleaned


def normalize_ea_and_latin_fonts(
    raw_ea: Optional[str],
    raw_latin: Optional[str],
) -> Tuple[str, str]:
    """Resolve (east_asia_font, latin_font) preserving real CJK and Windows 11 Latin fonts."""
    ea = _resolve_ea_font(raw_ea) or _resolve_ea_font(raw_latin)
    latin = _resolve_latin_font(raw_latin) or _resolve_latin_font(raw_ea)

    if not ea:
        if latin and any(h in latin.lower() for h in _SERIF_LATIN_HINTS):
            ea = "宋体"
        else:
            ea = "微软雅黑"

    if not latin:
        ea_low = ea.lower()
        if any(k in ea for k in ("宋", "仿宋", "楷", "隶", "明")) or "serif" in ea_low:
            latin = "Times New Roman"
        else:
            latin = "Calibri"

    return (ea, latin)


def normalize_font_name(raw_font: str | None) -> Tuple[str, str]:
    """Return (east_asia_font, latin_font) suitable for Windows 11 Microsoft Word."""
    if not raw_font:
        return ("微软雅黑", "Calibri")
    return normalize_ea_and_latin_fonts(raw_font, raw_font)


def analyze_text_quality(text: str) -> Dict[str, float]:
    """Measure meaningful characters and garbled/corrupt character ratio."""
    if not text:
        return {"total": 0.0, "meaningful": 0.0, "garbled": 0.0, "garbled_ratio": 0.0}

    total = 0
    meaningful = 0
    garbled = 0

    for ch in text:
        if ch.isspace():
            continue
        total += 1
        cp = ord(ch)
        if ch == "\ufffd" or ch == "□":
            garbled += 1
        elif 0xE000 <= cp <= 0xF8FF:
            if ch in PUA_BULLET_MAP or ch in WINGDINGS_PUA_MAP or ch in WINGDINGS2_PUA_MAP or ch in SYMBOL_PUA_MAP:
                meaningful += 1
            else:
                garbled += 1
        elif cp < 0x20 or cp == 0x7F:
            garbled += 1
        else:
            cat = unicodedata.category(ch)
            if cat.startswith(("L", "N", "P", "S")):
                meaningful += 1
            else:
                garbled += 1

    ratio = (garbled / total) if total > 0 else 0.0
    return {
        "total": float(total),
        "meaningful": float(meaningful),
        "garbled": float(garbled),
        "garbled_ratio": ratio,
    }


def looks_like_heading_or_list(text: str) -> bool:
    return bool(HEADING_OR_LIST_START_RE.match(text or ""))


def looks_like_label_line(text: str) -> bool:
    """Return True for standalone metadata/form lines like '甲方（委托方）：...', '联系地址：...', 'Date: ...'."""
    return bool(LABEL_LINE_RE.match(text or ""))


def ends_with_sentence_punct(text: str) -> bool:
    s = (text or "").rstrip()
    return bool(s) and s[-1] in SENTENCE_END_PUNCT
