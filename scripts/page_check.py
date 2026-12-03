#!/usr/bin/env python3
"""Count the pages of a .docx (and lines on its last page) the way a reader
will see them.

Usage:
    python page_check.py resume.docx [--expect 1] [--pdf out.pdf] [--json]

Tries, in order, and stops at the first that works:
  1. Microsoft Word or WPS via COM (Windows) -> exact page count + PDF export
  2. LibreOffice headless -> PDF
  3. A layout estimate from fonts, sizes and margins (marked "估算")
Exit code 1 when an exact method disagrees with --expect or the last page holds
1-3 lines only.
"""

from __future__ import annotations

import argparse
import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from _common import CJK_RE, docx_paragraphs, utf8_stdout, wq  # noqa: E402


def _ps_quote(s: str) -> str:
    return "'" + s.replace("'", "''") + "'"


def via_com(docx_path: Path, pdf_path: Path):
    if os.name != "nt":
        return None
    try:
        import winreg  # type: ignore
    except ImportError:
        return None
    for progid in ("Word.Application", "KWPS.Application", "WPS.Application"):
        try:
            winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, progid))
        except OSError:
            continue
        script = (
            "$ErrorActionPreference='Stop';"
            f"$w=New-Object -ComObject {progid};"
            "try{$w.Visible=$false}catch{};"
            "try{$w.DisplayAlerts=0}catch{};"
            "try{"
            f"$d=$w.Documents.Open({_ps_quote(str(docx_path))},$false,$true);"
            "$n=$d.ComputeStatistics(2);"
            f"try{{$d.ExportAsFixedFormat({_ps_quote(str(pdf_path))},17)}}catch{{}};"
            "$d.Close(0);Write-Output $n"
            "}finally{$w.Quit()}"
        )
        try:
            proc = subprocess.run(
                ["powershell", "-NoProfile", "-NonInteractive", "-Command", script],
                capture_output=True, text=True, errors="replace", timeout=180,
            )
        except (OSError, subprocess.TimeoutExpired):
            continue
        m = re.search(r"(\d+)\s*$", proc.stdout.strip())
        if proc.returncode == 0 and m:
            name = "Word" if progid.startswith("Word") else "WPS"
            return int(m.group(1)), name
    return None


def find_soffice():
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    for p in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ):
        if Path(p).exists():
            return p
    return None


def via_libreoffice(docx_path: Path, outdir: Path):
    soffice = find_soffice()
    if not soffice:
        return None
    try:
        subprocess.run(
            [soffice, "--headless", "--norestore", "--convert-to", "pdf", "--outdir", str(outdir), str(docx_path)],
            capture_output=True, text=True, errors="replace", timeout=180,
        )
    except (OSError, subprocess.TimeoutExpired):
        return None
    pdf = outdir / (docx_path.stem + ".pdf")
    return pdf if pdf.exists() else None


def analyse_pdf(pdf: Path):
    try:
        from pypdf import PdfReader  # type: ignore

        reader = PdfReader(str(pdf))
        last = reader.pages[-1].extract_text() or ""
        lines = [ln for ln in last.splitlines() if ln.strip()]
        return len(reader.pages), len(lines)
    except ImportError:
        data = pdf.read_bytes()
        return len(re.findall(rb"/Type\s*/Page[^s]", data)), None


def estimate(docx_path: Path):
    document, items = docx_paragraphs(docx_path)
    sec = document.sections[0]
    pt = 12700  # EMU per point
    width = (sec.page_width - sec.left_margin - sec.right_margin) / pt
    height = (sec.page_height - sec.top_margin - sec.bottom_margin) / pt
    normal = document.styles["Normal"]
    default_size = normal.font.size.pt if normal.font.size else 10.5
    ls = normal.paragraph_format.line_spacing
    ls = ls if isinstance(ls, float) else 1.15
    total = 0.0
    skipped = 0
    for p, text, loc in items:
        if loc == "textbox":
            skipped += 1
            continue
        size = default_size
        for sz in p.iter(wq("sz")):
            try:
                size = int(sz.get(wq("val"))) / 2
                break
            except (TypeError, ValueError):
                pass
        cell_factor = 0.5 if loc == "table" else 1.0
        em = sum(1.0 if CJK_RE.match(ch) else (0.3 if ch == " " else 0.55) for ch in text)
        cap = max(1.0, width * cell_factor / size)
        lines = max(1, math.ceil(em / cap)) if text.strip() else 1
        total += lines * size * 1.25 * ls + 2
    pages = max(1, math.ceil(total / height))
    fill = (total % height) / height if total % height else 1.0
    return pages, round(fill, 2), skipped


def main():
    utf8_stdout()
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("docx")
    ap.add_argument("--expect", type=int, help="原件页数")
    ap.add_argument("--pdf", help="把渲染出的 PDF 另存到这里（可用于截图目检）")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()

    src = Path(args.docx).resolve()
    if not src.exists():
        sys.exit(f"[ERROR] 找不到文件：{src}")
    result = {"file": str(src), "method": None, "pages": None, "last_page_lines": None, "warnings": []}

    with tempfile.TemporaryDirectory() as tmp:
        tmpdir = Path(tmp)
        pdf = tmpdir / (src.stem + ".pdf")
        com = via_com(src, pdf)
        if com:
            result["pages"], result["method"] = com
            if pdf.exists():
                _, result["last_page_lines"] = analyse_pdf(pdf)
        else:
            lo_pdf = via_libreoffice(src, tmpdir)
            if lo_pdf:
                pdf = lo_pdf
                result["pages"], result["last_page_lines"] = analyse_pdf(pdf)
                result["method"] = "LibreOffice"
        if result["method"] and args.pdf and pdf.exists():
            Path(args.pdf).parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(pdf, args.pdf)
            result["pdf"] = str(Path(args.pdf).resolve())

    if not result["method"]:
        pages, fill, skipped = estimate(src)
        result.update(method="估算", pages=pages, last_page_fill=fill)
        result["warnings"].append("本机没有 Word/WPS/LibreOffice，页数为估算值（±1 页），请用户打开确认")
        if skipped:
            result["warnings"].append(f"{skipped} 段在文本框里，估算未计入")

    exact = result["method"] != "估算"
    bad = False
    if args.expect and result["pages"] != args.expect:
        result["warnings"].append(f"页数 {result['pages']} ≠ 原件 {args.expect}：按 resume-format.md §4 调整")
        bad = exact
    lpl = result.get("last_page_lines")
    if result["pages"] and result["pages"] > 1 and lpl is not None and lpl <= 3:
        result["warnings"].append(f"末页只有 {lpl} 行（孤页），需要压缩或补内容")
        bad = True

    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        line = f"[CHECK] pages={result['pages']} method={result['method']}"
        if lpl is not None:
            line += f" last_page_lines={lpl}"
        if "last_page_fill" in result:
            line += f" last_page_fill≈{result['last_page_fill']}"
        print(line)
        for w in result["warnings"]:
            print(f"[WARN] {w}")
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()
