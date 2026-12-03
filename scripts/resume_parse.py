#!/usr/bin/env python3
"""Parse a resume (.docx / .pdf / .md / .txt) into numbered paragraphs, a
layout profile and a facts list.

Usage:
    python resume_parse.py resume.docx --out parsed.json
    python resume_parse.py resume.docx --text        # numbered paragraphs only

The paragraph numbers ("i") are what docx_inplace.py uses to target edits.
"facts" is the facts_lock: dates, numbers, organisations, contact strings that
a rewrite must not invent or alter.
"""

from __future__ import annotations

import argparse
import json
import sys
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from _common import (  # noqa: E402
    EMAIL_RE,
    ORG_RE,
    PHONE_RE,
    W_RPR,
    dates_in,
    docx_pages_hint,
    docx_paragraphs,
    extract_lines,
    has_numbering,
    is_text_run,
    numbers_in,
    own_runs,
    pdf_lines,
    run_text,
    starts_with_bullet,
    utf8_stdout,
    wq,
)

EMU_PER_CM = 360000


def _run_props(r, styles_default):
    """Best-effort (east-asian font, latin font, size pt, bold) for a run."""
    rpr = r.find(W_RPR)
    east = latin = None
    size = None
    bold = False
    if rpr is not None:
        rf = rpr.find(wq("rFonts"))
        if rf is not None:
            east = rf.get(wq("eastAsia"))
            latin = rf.get(wq("ascii")) or rf.get(wq("hAnsi"))
        sz = rpr.find(wq("sz"))
        if sz is not None and sz.get(wq("val")):
            size = int(sz.get(wq("val"))) / 2
        b = rpr.find(wq("b"))
        if b is not None and b.get(wq("val"), "true") not in ("0", "false"):
            bold = True
    return (
        east or styles_default.get("east"),
        latin or styles_default.get("latin"),
        size or styles_default.get("size"),
        bold,
    )


def _style_defaults(document):
    out = {}
    try:
        normal = document.styles["Normal"]
        if normal.font.size:
            out["size"] = normal.font.size.pt
        if normal.font.name:
            out["latin"] = normal.font.name
        rpr = normal.element.find(W_RPR)
        if rpr is not None:
            rf = rpr.find(wq("rFonts"))
            if rf is not None and rf.get(wq("eastAsia")):
                out["east"] = rf.get(wq("eastAsia"))
        pf = normal.paragraph_format
        if pf.line_spacing is not None:
            ls = pf.line_spacing
            out["line_spacing"] = round(ls, 2) if isinstance(ls, float) else f"{ls.pt}pt"
    except KeyError:
        pass
    # docDefaults (style inheritance root)
    try:
        st = document.styles.element
        dd = st.find(wq("docDefaults"))
        if dd is not None:
            rpr = dd.find(wq("rPrDefault") + "/" + wq("rPr"))
            if rpr is not None:
                rf = rpr.find(wq("rFonts"))
                if rf is not None:
                    out.setdefault("east", rf.get(wq("eastAsia")))
                    out.setdefault("latin", rf.get(wq("ascii")))
                sz = rpr.find(wq("sz"))
                if sz is not None:
                    out.setdefault("size", int(sz.get(wq("val"))) / 2)
    except Exception:  # pragma: no cover - defensive
        pass
    return out


def parse_docx(path: Path):
    document, items = docx_paragraphs(path)
    defaults = _style_defaults(document)
    fonts, sizes = Counter(), Counter()
    paragraphs = []
    for i, (p, text, loc) in enumerate(items):
        runs = [r for r in own_runs(p) if is_text_run(r)]
        dom = None
        dom_len = -1
        for r in runs:
            t = run_text(r)
            east, latin, size, bold = _run_props(r, defaults)
            n = len(t.strip())
            if n:
                fonts[(east or "?") + " / " + (latin or "?")] += n
                if size:
                    sizes[size] += n
            if n > dom_len:
                dom, dom_len = (east, latin, size, bold), n
        style = None
        ppr = p.find(wq("pPr"))
        if ppr is not None:
            ps = ppr.find(wq("pStyle"))
            if ps is not None:
                style = ps.get(wq("val"))
        paragraphs.append(
            {
                "i": i,
                "text": text,
                "loc": loc,
                "style": style,
                "list": has_numbering(p) or starts_with_bullet(text),
                "bold": bool(dom and dom[3]),
                "size": dom[2] if dom else None,
                "empty": not text.strip(),
            }
        )

    sections = []
    for s in document.sections:
        def cm(v):
            return round(v / EMU_PER_CM, 2) if v is not None else None

        sections.append(
            {
                "page_w_cm": cm(s.page_width),
                "page_h_cm": cm(s.page_height),
                "margins_cm": {
                    "top": cm(s.top_margin),
                    "bottom": cm(s.bottom_margin),
                    "left": cm(s.left_margin),
                    "right": cm(s.right_margin),
                },
            }
        )
    header_text = []
    for s in document.sections:
        for part in (s.header, s.footer):
            try:
                t = " ".join(p.text for p in part.paragraphs if p.text.strip())
            except Exception:
                t = ""
            if t:
                header_text.append(t)

    layout = {
        "format": "docx",
        "pages_hint": docx_pages_hint(path),
        "sections": sections,
        "fonts_top": fonts.most_common(5),
        "sizes_top": sizes.most_common(6),
        "default": defaults,
        "has_tables": any(p["loc"] == "table" for p in paragraphs),
        "has_textboxes": any(p["loc"] == "textbox" for p in paragraphs),
        "header_footer_text": header_text,
    }
    return paragraphs, layout


def parse_pdf(path: Path):
    reader, lines = pdf_lines(path)
    paragraphs = [
        {"i": i, "text": t, "loc": "pdf", "list": starts_with_bullet(t), "empty": not t.strip()}
        for i, t in enumerate(lines)
    ]
    box = reader.pages[0].mediabox if reader.pages else None
    layout = {
        "format": "pdf",
        "pages": len(reader.pages),
        "page_w_cm": round(float(box.width) / 72 * 2.54, 2) if box else None,
        "page_h_cm": round(float(box.height) / 72 * 2.54, 2) if box else None,
        "note": "PDF 只能重建版式（build_resume.py），无法原位修改",
    }
    return paragraphs, layout


def parse_text(path: Path):
    lines = extract_lines(path)
    paragraphs = [
        {"i": i, "text": t, "loc": "text", "list": starts_with_bullet(t), "empty": False}
        for i, t in enumerate(lines)
    ]
    return paragraphs, {"format": path.suffix.lower().lstrip(".") or "txt"}


def collect_facts(paragraphs):
    full = "\n".join(p["text"] for p in paragraphs)
    orgs = sorted({m.group(0) for m in ORG_RE.finditer(full)})
    return {
        "dates": sorted(dates_in(full)),
        "numbers": sorted(numbers_in(full), key=lambda x: (len(x), x)),
        "organizations": orgs,
        "emails": sorted(set(EMAIL_RE.findall(full))),
        "phones": sorted(set(PHONE_RE.findall(full))),
        "note": "facts_lock：改写后不得出现这里没有的数字、日期、机构；联系方式只用于校验，不写进档案",
    }


def main():
    utf8_stdout()
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("resume")
    ap.add_argument("--out", help="write JSON here (default: print)")
    ap.add_argument("--text", action="store_true", help="print numbered paragraphs only")
    args = ap.parse_args()

    path = Path(args.resume)
    if not path.exists():
        sys.exit(f"[ERROR] 找不到文件：{path}")
    suffix = path.suffix.lower()
    if suffix == ".docx":
        paragraphs, layout = parse_docx(path)
    elif suffix == ".pdf":
        paragraphs, layout = parse_pdf(path)
    elif suffix in (".doc", ".wps", ".pages"):
        sys.exit("[ERROR] 不支持 .doc/.wps/.pages 格式，请另存为 .docx 后再试")
    else:
        paragraphs, layout = parse_text(path)

    if args.text:
        for p in paragraphs:
            if p.get("empty"):
                continue
            tag = p["loc"][0].upper() if p.get("loc") else "-"
            mark = "•" if p.get("list") else " "
            print(f"[{p['i']:>3}] {tag}{mark} {p['text']}")
        return

    result = {
        "source": str(path),
        "layout": layout,
        "paragraphs": paragraphs,
        "facts": collect_facts(paragraphs),
    }
    data = json.dumps(result, ensure_ascii=False, indent=2)
    if args.out:
        Path(args.out).parent.mkdir(parents=True, exist_ok=True)
        Path(args.out).write_text(data, encoding="utf-8")
        n = sum(1 for p in paragraphs if not p.get("empty"))
        print(f"[OK] {path.name}: {n} 段非空文字 → {args.out}")
        if layout.get("has_textboxes"):
            print("[INFO] 检测到文本框排版：docx_inplace.py 会同步兼容层副本")
    else:
        print(data)


if __name__ == "__main__":
    main()
