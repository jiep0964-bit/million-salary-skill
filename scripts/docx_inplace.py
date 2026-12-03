#!/usr/bin/env python3
"""Edit a resume .docx in place: replace / insert / delete paragraphs while
keeping every bit of original formatting (fonts, numbering, tables, text boxes,
page setup, photos).

Usage:
    python docx_inplace.py original.docx edits.json output.docx [--dry-run]

edits.json (paragraph numbers come from resume_parse.py and always refer to the
ORIGINAL file; all targets are resolved before anything changes):

    {"edits": [
      {"op": "replace", "index": 14, "text": "新的一条，可用 **加粗** 和 \\t 制表符"},
      {"op": "replace", "find": "负责用户调研", "text": "..."},
      {"op": "replace_span", "index": 2, "old": "产品经理", "new": "行业研究"},
      {"op": "insert_after", "index": 16, "text": "..."},
      {"op": "delete", "index": 17}
    ]}

Rules the script enforces:
  * the original file is never overwritten;
  * a leading bullet glyph (·, ●, Wingdings bullets ...) is preserved on replace;
  * runs that anchor pictures / text boxes are never removed;
  * text-box edits are mirrored into the VML fallback copy so Word, WPS and
    LibreOffice show the same text.
"""

from __future__ import annotations

import argparse
import copy
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from _common import (  # noqa: E402
    BULLET_GLYPHS,
    MC_ALT,
    NS,
    W_BR,
    W_CR,
    W_P,
    W_PPR,
    W_RPR,
    W_T,
    W_TAB,
    W_TC,
    W_TXBX,
    ancestors,
    is_text_run,
    iter_paragraphs,
    load_json,
    own_runs,
    para_text,
    run_text,
    utf8_stdout,
    wq,
)

try:
    import docx  # type: ignore
    from docx.oxml import OxmlElement  # type: ignore
    from docx.text.run import Run  # type: ignore
except ImportError:  # pragma: no cover
    sys.exit("[ERROR] 需要 python-docx：pip install python-docx")

XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
MC_CHOICE = "{%s}Choice" % NS["mc"]
MC_FALLBACK = "{%s}Fallback" % NS["mc"]
BOLD_RE = re.compile(r"(\*\*.+?\*\*)")
PARA_MARK_ONLY = {wq("ins"), wq("del"), wq("moveFrom"), wq("moveTo"), wq("rPrChange")}


class EditError(Exception):
    pass


def _short(s: str, n: int = 36) -> str:
    s = s.replace("\n", "⏎").replace("\t", "⇥")
    return s if len(s) <= n else s[: n - 1] + "…"


def _preserve(t_el):
    if t_el.text and (t_el.text[0].isspace() or t_el.text[-1].isspace()):
        t_el.set(XML_SPACE, "preserve")


def _set_run_text(r, text: str):
    """Replace the textual children of run r with text (keeps rPr)."""
    for child in list(r):
        if child.tag in (W_T, W_TAB, W_BR, W_CR):
            r.remove(child)
    Run(r, None).text = text


def _rpr_from_para_mark(p):
    ppr = p.find(W_PPR)
    mark = ppr.find(W_RPR) if ppr is not None else None
    if mark is None:
        return None
    rpr = OxmlElement("w:rPr")
    for child in mark:
        if child.tag not in PARA_MARK_ONLY:
            rpr.append(copy.deepcopy(child))
    return rpr


def _build_runs(text: str, base_rpr):
    parts = [s for s in BOLD_RE.split(text) if s]
    has_markup = any(BOLD_RE.fullmatch(s) for s in parts)
    runs = []
    for seg in parts or [""]:
        is_bold = bool(BOLD_RE.fullmatch(seg))
        content = seg[2:-2] if is_bold else seg
        r = OxmlElement("w:r")
        if base_rpr is not None:
            r.append(copy.deepcopy(base_rpr))
        run = Run(r, None)
        if has_markup:
            run.font.bold = is_bold
        run.text = content
        runs.append(r)
    return runs


def _top_container(p, el):
    node = el
    while node.getparent() is not p:
        node = node.getparent()
    return node


def replace_paragraph(p, new_text: str):
    runs = [r for r in own_runs(p) if is_text_run(r)]
    full = "".join(run_text(r) for r in runs)

    prefix = ""
    stripped = full.lstrip()
    if stripped and stripped[0] in BULLET_GLYPHS and not new_text.lstrip().startswith(stripped[0]):
        m = re.match(r"\s*[%s][ \t　]*" % re.escape(BULLET_GLYPHS), full)
        prefix = m.group(0) if m else ""

    keep, body = [], []
    pos = 0
    for r in runs:
        t = run_text(r)
        if pos >= len(prefix):
            body.append(r)
        elif pos + len(t) <= len(prefix):
            keep.append(r)
        else:
            cut = len(prefix) - pos
            pre = copy.deepcopy(r)
            _set_run_text(pre, t[:cut])
            r.addprevious(pre)
            keep.append(pre)
            body.append(r)
        pos += len(t)

    base = None
    best = -1
    for r in body:
        n = len(run_text(r).strip())
        if n > best:
            base, best = r, n
    if base is not None and base.find(W_RPR) is not None:
        base_rpr = base.find(W_RPR)
    else:
        base_rpr = _rpr_from_para_mark(p)

    if body:
        container = _top_container(p, body[0])
        idx = list(p).index(container)
    elif keep:
        container = _top_container(p, keep[-1])
        idx = list(p).index(container) + 1
    else:
        idx = len(p)
        # keep the new text before any trailing drawing-anchor runs
        for k, child in enumerate(p):
            if child.tag == wq("r"):
                idx = k
                break

    # Removing the body runs never shifts idx: they all sit at or after it, and
    # if the container was itself a run, idx is exactly where it used to be.
    for r in body:
        r.getparent().remove(r)
    for k, nr in enumerate(_build_runs(new_text, base_rpr)):
        p.insert(idx + k, nr)


def replace_span(p, old: str, new: str):
    segs = []
    for r in own_runs(p):
        if not is_text_run(r):
            continue
        for child in r.iter():
            if child.tag == W_T:
                segs.append((child, child.text or ""))
            elif child.tag == W_TAB and child.getparent() is r:
                segs.append((None, "\t"))
            elif child.tag in (W_BR, W_CR) and child.getparent() is r:
                segs.append((None, "\n"))
    full = "".join(t for _, t in segs)
    count = full.count(old)
    if count != 1:
        raise EditError(f"replace_span 的 old 在该段出现 {count} 次（需要恰好 1 次）：{_short(old)}")
    start = full.index(old)
    end = start + len(old)
    pos = 0
    inserted = False
    for el, t in segs:
        s, e = pos, pos + len(t)
        pos = e
        if e <= start or s >= end:
            continue
        if el is None:
            raise EditError("replace_span 不能跨越制表符或换行，请改用 replace")
        ls, le = max(start, s) - s, min(end, e) - s
        el.text = (t[:ls] + new + t[le:]) if not inserted else (t[:ls] + t[le:])
        inserted = True
        _preserve(el)


def _clean_clone(p):
    new_p = copy.deepcopy(p)
    for r in own_runs(new_p):
        if not is_text_run(r):
            r.getparent().remove(r)
    for tag in ("bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd"):
        for el in list(new_p.iter(wq(tag))):
            el.getparent().remove(el)
    for el in new_p.iter():
        for attr in ("{%s}paraId" % W14, "{%s}textId" % W14):
            if attr in el.attrib:
                del el.attrib[attr]
    ppr = new_p.find(W_PPR)
    if ppr is not None and ppr.find(wq("sectPr")) is not None:
        ppr.remove(ppr.find(wq("sectPr")))
    return new_p


def delete_paragraph(p):
    if any(not is_text_run(r) for r in own_runs(p)):
        raise EditError("该段锚定了图片或文本框，不能删除；可用 replace 把文字清空")
    ppr = p.find(W_PPR)
    if ppr is not None and ppr.find(wq("sectPr")) is not None:
        raise EditError("该段带有分节符，删除会破坏页面设置；可用 replace 把文字清空")
    parent = p.getparent()
    if parent.tag in (W_TC, W_TXBX) and len(parent.findall(W_P)) == 1:
        replace_paragraph(p, "")
        return "cleared"
    parent.remove(p)
    return "deleted"


def _txbx_of(el):
    for a in ancestors(el):
        if a.tag == W_TXBX:
            return a
    return None


def sync_textbox_fallbacks(body, touched) -> int:
    n = 0
    for alt in body.iter(MC_ALT):
        choice, fallback = alt.find(MC_CHOICE), alt.find(MC_FALLBACK)
        if choice is None or fallback is None:
            continue
        c_tx, f_tx = list(choice.iter(W_TXBX)), list(fallback.iter(W_TXBX))
        if not c_tx or len(c_tx) != len(f_tx):
            continue
        for c, f in zip(c_tx, f_tx):
            if c in touched:
                for ch in list(f):
                    f.remove(ch)
                for ch in c:
                    f.append(copy.deepcopy(ch))
                n += 1
    return n


def resolve(op, paragraphs, texts):
    if "index" in op:
        i = op["index"]
        if not isinstance(i, int) or not 0 <= i < len(paragraphs):
            raise EditError(f"index {i} 超出范围（0–{len(paragraphs) - 1}）")
        return i
    if "find" in op:
        hits = [i for i, t in enumerate(texts) if op["find"] in t]
        if len(hits) != 1:
            raise EditError(f"find「{_short(op['find'])}」匹配到 {len(hits)} 段（需要恰好 1 段）")
        return hits[0]
    raise EditError("每条操作需要 index 或 find")


def main():
    utf8_stdout()
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("original")
    ap.add_argument("edits")
    ap.add_argument("output")
    ap.add_argument("--dry-run", action="store_true", help="只检查能否定位，不写文件")
    args = ap.parse_args()

    src, out = Path(args.original), Path(args.output)
    if src.suffix.lower() != ".docx":
        sys.exit("[ERROR] 只能原位修改 .docx；PDF/文本请用 build_resume.py 重建")
    if out.resolve() == src.resolve():
        sys.exit("[ERROR] 输出路径不能与原件相同（原件只读）")

    spec = load_json(args.edits)
    ops = spec.get("edits", spec) if isinstance(spec, dict) else spec
    if not isinstance(ops, list) or not ops:
        sys.exit("[ERROR] edits.json 里没有操作")

    document = docx.Document(str(src))
    body = document.element.body
    paragraphs = list(iter_paragraphs(body))
    texts = [para_text(p) for p in paragraphs]

    plan, errors = [], []
    for k, op in enumerate(ops, 1):
        kind = op.get("op")
        if kind not in ("replace", "replace_span", "insert_after", "delete"):
            errors.append(f"#{k}: 未知操作 {kind!r}")
            continue
        try:
            i = resolve(op, paragraphs, texts)
        except EditError as e:
            errors.append(f"#{k} {kind}: {e}")
            continue
        if kind in ("replace", "insert_after") and not isinstance(op.get("text"), str):
            errors.append(f"#{k} {kind}: 缺少 text")
            continue
        if kind == "replace_span" and not (isinstance(op.get("old"), str) and isinstance(op.get("new"), str)):
            errors.append(f"#{k} replace_span: 需要 old 和 new")
            continue
        plan.append((k, kind, i, op))

    if errors:
        for e in errors:
            print(f"[ERROR] {e}")
        sys.exit(1)

    touched = set()
    last_inserted = {}
    results, failed = [], []
    for k, kind, i, op in plan:
        p = paragraphs[i]
        try:
            if kind == "replace":
                replace_paragraph(p, op["text"])
                results.append(f"[OK] #{k} replace  [{i}] {_short(texts[i])} → {_short(op['text'])}")
            elif kind == "replace_span":
                replace_span(p, op["old"], op["new"])
                results.append(f"[OK] #{k} span     [{i}] {_short(op['old'])} → {_short(op['new'])}")
            elif kind == "insert_after":
                anchor = last_inserted.get(i, p)
                new_p = _clean_clone(p)
                replace_paragraph(new_p, op["text"])
                anchor.addnext(new_p)
                last_inserted[i] = new_p
                results.append(f"[OK] #{k} insert   after [{i}] → {_short(op['text'])}")
            elif kind == "delete":
                how = delete_paragraph(p)
                verb = "deleted" if how == "deleted" else "cleared (表格/文本框里唯一的段落只清空文字)"
                results.append(f"[OK] #{k} delete   [{i}] {_short(texts[i])} ({verb})")
        except EditError as e:
            failed.append(f"[ERROR] #{k} {kind} [{i}]: {e}")
            continue
        tx = _txbx_of(p)
        if tx is not None:
            touched.add(tx)

    for line in results + failed:
        print(line)
    if failed:
        print("[ERROR] 有操作失败，未写出文件")
        sys.exit(1)
    if args.dry_run:
        print("[DRY-RUN] 全部可执行，未写文件")
        return

    synced = sync_textbox_fallbacks(body, touched)
    out.parent.mkdir(parents=True, exist_ok=True)
    document.save(str(out))
    print(f"[OK] 已写出 {out}（{len(results)} 项修改" + (f"，同步 {synced} 个文本框兼容层" if synced else "") + "）")
    print("[NEXT] 用 page_check.py 核对页数，用 resume_lint.py 复查新文件")


if __name__ == "__main__":
    main()
