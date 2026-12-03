#!/usr/bin/env python3
"""Rebuild a clean resume .docx from a JSON spec (fallback path when there is
no original Word file, e.g. the user only has a PDF or plain text).

Usage:
    python build_resume.py --spec spec.json --out 张三_行业研究_简历.docx [--check]

Spec: see assets/templates/resume_spec_example.json. Block types:
heading | entry (left text + right-aligned date) | bullet | kv | para | space.
Text may contain **bold** segments. The script only handles layout; content
decisions belong to the agent. --check runs page_check.py afterwards.
"""

from __future__ import annotations

import argparse
import re
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from _common import load_json, utf8_stdout  # noqa: E402

try:
    from docx import Document  # type: ignore
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT  # type: ignore
    from docx.oxml import OxmlElement  # type: ignore
    from docx.oxml.ns import qn  # type: ignore
    from docx.shared import Cm, Pt, RGBColor  # type: ignore
except ImportError:  # pragma: no cover
    sys.exit("[ERROR] 需要 python-docx：pip install python-docx")

PAGE_SIZES_CM = {"A4": (21.0, 29.7), "LETTER": (21.59, 27.94)}

DEFAULTS = {
    "cjk_font": "微软雅黑",
    "latin_font": "Calibri",
    "body_size": 10.5,
    "date_size": 10,
    "heading_size": 11,
    "name_size": 19,
    "contact_size": 9.5,
    "line_spacing": 1.15,
    "space_after": 2,
    "heading_space_before": 8,
    "heading_space_after": 3,
    "bullet_indent_cm": 0.42,
    "bullet_char": "·",
    "align": "left",
    "accent_color": None,
}

LIMITS = {"body_size": (9, 11), "line_spacing": (1.0, 1.25), "name_size": (16, 22), "heading_size": (10, 12)}


def _rgb(value):
    if not value:
        return None
    if isinstance(value, (list, tuple)) and len(value) == 3:
        return tuple(int(v) for v in value)
    if isinstance(value, str):
        s = value.lstrip("#")
        if len(s) == 6:
            return tuple(int(s[i : i + 2], 16) for i in (0, 2, 4))
    return None


def _hex(value):
    rgb = _rgb(value)
    return "{:02X}{:02X}{:02X}".format(*rgb) if rgb else "808080"


def set_run_font(run, cjk, latin, size=None, bold=None, color=None):
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if color is not None:
        run.font.color.rgb = RGBColor(*color)
    run.font.name = latin
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs"):
        rfonts.set(qn(attr), latin)
    rfonts.set(qn("w:eastAsia"), cjk)


BOLD_RE = re.compile(r"(\*\*[^*]+\*\*)")


def add_rich_text(paragraph, text, *, cjk, latin, size=None, bold=None, color=None):
    for part in BOLD_RE.split(text):
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            run = paragraph.add_run(part[2:-2])
            set_run_font(run, cjk, latin, size=size, bold=True, color=color)
        else:
            run = paragraph.add_run(part)
            set_run_font(run, cjk, latin, size=size, bold=bold, color=color)


def set_bottom_border(paragraph, sz_eighth_pt=6, color="808080"):
    ppr = paragraph._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(sz_eighth_pt))
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), color)
    pbdr.append(bottom)
    ppr.append(pbdr)


def build(spec, out_path):
    style = {**DEFAULTS, **spec.get("style", {})}
    for key, (lo, hi) in LIMITS.items():
        if not lo <= float(style[key]) <= hi:
            print(f"[WARN] style.{key}={style[key]} 超出建议范围 {lo}–{hi}", file=sys.stderr)
    page = spec.get("page", {})
    m = page.get("margins_cm", {})
    top, bottom = float(m.get("top", 1.9)), float(m.get("bottom", 1.7))
    left, right = float(m.get("left", 2.0)), float(m.get("right", 2.0))

    doc = Document()
    section = doc.sections[0]
    w_cm, h_cm = PAGE_SIZES_CM.get(str(page.get("size", "A4")).upper(), PAGE_SIZES_CM["A4"])
    section.page_width, section.page_height = Cm(w_cm), Cm(h_cm)
    section.top_margin, section.bottom_margin = Cm(top), Cm(bottom)
    section.left_margin, section.right_margin = Cm(left), Cm(right)
    content_w = w_cm - left - right

    normal = doc.styles["Normal"]
    normal.font.name = style["latin_font"]
    normal.font.size = Pt(style["body_size"])
    normal.font.color.rgb = RGBColor(0, 0, 0)
    rpr = normal.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs"):
        rfonts.set(qn(attr), style["latin_font"])
    rfonts.set(qn("w:eastAsia"), style["cjk_font"])
    pf = normal.paragraph_format
    pf.line_spacing = style["line_spacing"]
    pf.space_before = Pt(0)
    pf.space_after = Pt(style["space_after"])
    pf.widow_control = True

    common = {"cjk": style["cjk_font"], "latin": style["latin_font"]}
    accent = _rgb(style.get("accent_color"))
    align_map = {
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
    }

    header = spec.get("header") or {}
    photo = header.get("photo") or {}
    if photo.get("path") and Path(photo["path"]).exists():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_after = Pt(0)
        p.add_run().add_picture(photo["path"], width=Cm(float(photo.get("width_cm", 2.5))))
    elif photo.get("path"):
        print(f"[WARN] 找不到照片：{photo['path']}", file=sys.stderr)
    if header.get("name"):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(2)
        add_rich_text(p, header["name"], size=style["name_size"], bold=True, **common)
    if header.get("contact"):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(style["space_after"] + 2)
        add_rich_text(p, header["contact"], size=style["contact_size"], **common)

    for block in spec.get("blocks", []):
        kind = block.get("type", "para")
        p = doc.add_paragraph()
        f = p.paragraph_format
        if kind == "heading":
            f.space_before = Pt(block.get("space_before", style["heading_space_before"]))
            f.space_after = Pt(block.get("space_after", style["heading_space_after"]))
            f.keep_with_next = True
            add_rich_text(p, block.get("text", ""), size=style["heading_size"], bold=True, color=accent, **common)
            if block.get("border", True):
                set_bottom_border(p, 6, _hex(accent) if accent else "808080")
        elif kind == "entry":
            f.space_before = Pt(block.get("space_before", 2))
            f.space_after = Pt(block.get("space_after", style["space_after"]))
            f.keep_with_next = True
            f.tab_stops.add_tab_stop(Cm(content_w), WD_TAB_ALIGNMENT.RIGHT)
            add_rich_text(p, block.get("left", ""), size=style["body_size"], bold=block.get("bold_left", True), **common)
            if block.get("right"):
                p.add_run("\t")
                run = p.add_run(block["right"])
                set_run_font(run, size=style["date_size"], bold=False, **common)
        elif kind == "bullet":
            ind = style["bullet_indent_cm"]
            f.left_indent, f.first_line_indent = Cm(ind), Cm(-ind)
            f.space_after = Pt(block.get("space_after", style["space_after"]))
            p.alignment = align_map.get(block.get("align", style["align"]), WD_ALIGN_PARAGRAPH.LEFT)
            run = p.add_run(f"{block.get('bullet', style['bullet_char'])}\t")
            set_run_font(run, size=style["body_size"], **common)
            f.tab_stops.add_tab_stop(Cm(ind))
            add_rich_text(p, block.get("text", ""), size=style["body_size"], **common)
        elif kind == "kv":
            f.space_after = Pt(block.get("space_after", style["space_after"]))
            if block.get("label"):
                run = p.add_run(f"{block['label']}：")
                set_run_font(run, size=style["body_size"], bold=True, **common)
            add_rich_text(p, block.get("text", ""), size=style["body_size"], **common)
        elif kind == "space":
            f.space_after = Pt(block.get("pt", 4))
            f.line_spacing = 1
        else:
            f.space_before = Pt(block.get("space_before", 0))
            f.space_after = Pt(block.get("space_after", style["space_after"]))
            p.alignment = align_map.get(block.get("align", style["align"]), WD_ALIGN_PARAGRAPH.LEFT)
            add_rich_text(p, block.get("text", ""), size=block.get("size", style["body_size"]), bold=block.get("bold"), **common)

    doc.core_properties.title = (header.get("name") or "") + " 简历"
    doc.core_properties.author = header.get("name") or ""
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    return out_path


def main():
    utf8_stdout()
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--spec", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--check", action="store_true", help="生成后运行 page_check.py")
    args = ap.parse_args()
    spec = load_json(args.spec)
    out = build(spec, args.out)
    print(f"[OK] docx: {out}", flush=True)
    if args.check:
        cmd = [sys.executable, str(Path(__file__).with_name("page_check.py")), str(out)]
        if spec.get("page", {}).get("pages"):
            cmd += ["--expect", str(spec["page"]["pages"])]
        subprocess.run(cmd, check=False)


if __name__ == "__main__":
    main()
