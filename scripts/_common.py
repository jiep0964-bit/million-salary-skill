"""Shared helpers for the million-salary-skill scripts.

Pure standard library except for the DOCX/PDF readers, which import
python-docx / pypdf lazily so that scripts that do not need them still run.
"""

from __future__ import annotations

import io
import re
import sys
import zipfile
from pathlib import Path

# ---------------------------------------------------------------------------
# Console: Windows terminals often default to a legacy code page; force UTF-8 so
# Chinese text and the few symbols we print never crash the script.
# ---------------------------------------------------------------------------


def utf8_stdout() -> None:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass


# ---------------------------------------------------------------------------
# XML namespaces used when walking DOCX parts
# ---------------------------------------------------------------------------

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    "v": "urn:schemas-microsoft-com:vml",
}


def wq(tag: str) -> str:
    """Qualified name for a w: tag, e.g. wq('p') -> '{ns}p'."""
    prefix, _, local = tag.rpartition(":")
    return "{%s}%s" % (NS[prefix or "w"], local)


W_P = wq("p")
W_R = wq("r")
W_T = wq("t")
W_TAB = wq("tab")
W_BR = wq("br")
W_CR = wq("cr")
W_TC = wq("tc")
W_TXBX = wq("txbxContent")
W_NUMPR = wq("numPr")
W_PPR = wq("pPr")
W_RPR = wq("rPr")
MC_FALLBACK = "{%s}Fallback" % NS["mc"]
MC_ALT = "{%s}AlternateContent" % NS["mc"]

# Runs holding these are anchors for shapes/images/fields: never delete them.
NON_TEXT_RUN_CHILDREN = {
    wq("drawing"),
    wq("pict"),
    wq("object"),
    wq("fldChar"),
    wq("instrText"),
    MC_ALT,
}

BULLET_GLYPHS = "•·●○■□◆◇▪▫►▶➢➤✓√✔-–—*"


def ancestors(el):
    a = el.getparent()
    while a is not None:
        yield a
        a = a.getparent()


def nearest_p(el):
    for a in ancestors(el):
        if a.tag == W_P:
            return a
    return None


def in_fallback(el) -> bool:
    return any(a.tag == MC_FALLBACK for a in ancestors(el))


def iter_paragraphs(root):
    """All w:p under root in document order, skipping VML fallback copies.

    Text boxes stored as mc:AlternateContent carry two copies of their text
    (wps Choice + VML Fallback). We only expose the Choice copy; docx_inplace
    re-syncs the Fallback after editing.
    """
    for p in root.iter(W_P):
        if in_fallback(p):
            continue
        yield p


def own_runs(p):
    """w:r elements that belong to paragraph p itself (not to a nested text box)."""
    return [r for r in p.iter(W_R) if nearest_p(r) is p and not in_fallback(r)]


def is_text_run(r) -> bool:
    for child in r.iter():
        if child.tag in NON_TEXT_RUN_CHILDREN:
            return False
    return True


def run_text(r) -> str:
    out = []
    for child in r.iter():
        if child.tag == W_T and child.text:
            out.append(child.text)
        elif child.tag == W_TAB and child.getparent() is r:
            out.append("\t")
        elif child.tag in (W_BR, W_CR) and child.getparent() is r:
            out.append("\n")
    return "".join(out)


def para_text(p) -> str:
    return "".join(run_text(r) for r in own_runs(p) if is_text_run(r))


def para_location(p) -> str:
    for a in ancestors(p):
        if a.tag == W_TXBX:
            return "textbox"
        if a.tag == W_TC:
            return "table"
    return "body"


def has_numbering(p) -> bool:
    ppr = p.find(W_PPR)
    return ppr is not None and ppr.find(W_NUMPR) is not None


def starts_with_bullet(text: str) -> bool:
    s = text.lstrip()
    return bool(s) and s[0] in BULLET_GLYPHS and (len(s) == 1 or not s[1].isdigit())


# ---------------------------------------------------------------------------
# Text extraction for any resume format
# ---------------------------------------------------------------------------


def docx_paragraphs(path):
    """Return (document, [ (p_element, text, location) ]) for a .docx file."""
    try:
        import docx  # type: ignore
    except ImportError:
        sys.exit("[ERROR] 需要 python-docx：pip install python-docx")
    document = docx.Document(str(path))
    items = []
    for p in iter_paragraphs(document.element.body):
        items.append((p, para_text(p), para_location(p)))
    return document, items


def docx_pages_hint(path):
    """Page count Word stored in docProps/app.xml at last save (may be stale)."""
    try:
        with zipfile.ZipFile(path) as z:
            xml = z.read("docProps/app.xml").decode("utf-8", "ignore")
    except (KeyError, zipfile.BadZipFile, FileNotFoundError):
        return None
    m = re.search(r"<Pages>(\d+)</Pages>", xml)
    return int(m.group(1)) if m else None


def pdf_lines(path):
    try:
        from pypdf import PdfReader  # type: ignore
    except ImportError:
        sys.exit("[ERROR] 读取 PDF 需要 pypdf：pip install pypdf")
    reader = PdfReader(str(path))
    lines = []
    for page in reader.pages:
        text = page.extract_text() or ""
        lines.extend(ln.rstrip() for ln in text.splitlines())
    return reader, lines


MD_PREFIX = re.compile(r"^\s{0,3}(#{1,6}\s+|[-*+]\s+|\d+[.)、]\s+|>\s*)")


def strip_markdown(line: str) -> str:
    s = MD_PREFIX.sub("", line)
    s = s.replace("**", "").replace("__", "")
    s = re.sub(r"`([^`]*)`", r"\1", s)
    s = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", s)
    return s.strip()


def extract_lines(path) -> list[str]:
    """Plain text lines of a resume in docx / pdf / md / txt form."""
    path = Path(path)
    suffix = path.suffix.lower()
    if suffix == ".docx":
        _, items = docx_paragraphs(path)
        lines = []
        for _, text, _ in items:
            lines.extend(text.split("\n"))
    elif suffix == ".pdf":
        _, lines = pdf_lines(path)
    else:
        raw = path.read_bytes()
        for enc in ("utf-8-sig", "gb18030"):
            try:
                content = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        else:
            content = raw.decode("utf-8", "replace")
        lines = content.splitlines()
    out = []
    for ln in lines:
        s = strip_markdown(ln) if suffix in (".md", ".markdown", ".txt", "") else ln.strip()
        s = s.strip()
        if s:
            out.append(s)
    return out


# ---------------------------------------------------------------------------
# Counting and number handling
# ---------------------------------------------------------------------------

CJK_RE = re.compile(r"[㐀-䶿一-鿿豈-﫿]")
LATIN_WORD_RE = re.compile(r"[A-Za-z][A-Za-z'\-]*")
NUMBER_RE = re.compile(r"\d+(?:[.,]\d+)*")


def count_words(text: str) -> int:
    """'字数' as Chinese editors count it: CJK chars + latin words + number groups."""
    return (
        len(CJK_RE.findall(text))
        + len(LATIN_WORD_RE.findall(text))
        + len(NUMBER_RE.findall(text))
    )


CN_DIGITS = {"零": 0, "〇": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5,
             "六": 6, "七": 7, "八": 8, "九": 9}
CN_UNITS = {"十": 10, "百": 100, "千": 1000}


def cn_to_int(s: str):
    """Convert simple Chinese numerals (< 10000) to int, e.g. 十二 -> 12, 两百 -> 200."""
    if not s or any(ch not in CN_DIGITS and ch not in CN_UNITS for ch in s):
        return None
    total, current = 0, 0
    for ch in s:
        if ch in CN_DIGITS:
            current = CN_DIGITS[ch]
        else:
            unit = CN_UNITS[ch]
            total += (current or 1) * unit
            current = 0
    return total + current


MEASURE_WORDS = "个名位家场篇份条次项人款页周天月年倍轮期门种类组版座所章节万亿千百台套张户"
CN_NUM_RE = re.compile(r"([零〇一二两三四五六七八九十百千]+)(?=[%s])" % MEASURE_WORDS)


def normalize_number(tok: str) -> str:
    tok = tok.replace(",", "")
    parts = tok.split(".")
    parts = [p.lstrip("0") or "0" for p in parts]
    if len(parts) == 2 and set(parts[1]) == {"0"}:
        parts = parts[:1]
    return ".".join(parts)


def numbers_in(text: str, include_cn: bool = True, min_cn: int = 2) -> set[str]:
    nums = {normalize_number(t) for t in NUMBER_RE.findall(text)}
    if include_cn:
        for m in CN_NUM_RE.finditer(text):
            v = cn_to_int(m.group(1))
            if v is not None and v >= min_cn:
                nums.add(str(v))
    return nums


DATE_RE = re.compile(
    r"((?:19|20)\d{2})\s*(?:[./\-年]\s*(\d{1,2})\s*月?)?(?=\D|$)"
)


def dates_in(text: str) -> set[str]:
    """Normalised dates such as '2024.6' or '2024' found in text."""
    out = set()
    for m in DATE_RE.finditer(text):
        year, month = m.group(1), m.group(2)
        if month and 1 <= int(month) <= 12:
            out.add(f"{year}.{int(month)}")
        else:
            out.add(year)
    return out


ORG_RE = re.compile(
    r"[一-鿿A-Za-z0-9（）()·&]{2,30}?"
    r"(?:有限责任公司|股份有限公司|有限公司|公司|集团|大学|学院|研究院|研究所|银行|证券|基金|医院|事务所|中心)"
)
EMAIL_RE = re.compile(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+")
PHONE_RE = re.compile(r"(?<!\d)(?:\+?86[-\s]?)?1[3-9]\d[-\s]?\d{4}[-\s]?\d{4}(?!\d)")


def read_text_file(path) -> str:
    raw = Path(path).read_bytes()
    for enc in ("utf-8-sig", "gb18030"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", "replace")


def load_json(path):
    import json

    return json.loads(read_text_file(path))
