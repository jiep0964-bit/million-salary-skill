#!/usr/bin/env python3
"""Self-check an interview-prep Markdown file (references/interview-prep.md).

Usage:
    python prep_check.py 公司_岗位_面试准备.md [--json]

Checks: chapters 0-7 + appendix in order; question counts per chapter against
the matrix for the interview type (业务面 / HR 面 / 高管面) and version
(完整版 / 急救版); total and per-chapter word counts; per-question length;
heading depth <= 3; tables <= 4 columns; 【面经高频】 <= 5; 🔴/🔵 carry text
labels; every [n] citation exists in the appendix; no HTML / images; no
"据面经" when no interview reports were found.
Exit code 1 when any ERROR is found.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from _common import count_words, read_text_file, utf8_stdout  # noqa: E402

FULL = {
    "业务面": {3: (10, 12), 4: (8, 12), 5: (4, 6), 6: (1, 3)},
    "HR 面": {3: (4, 6), 4: (6, 8), 5: (8, 12), 6: (1, 2)},
    "高管面": {3: (6, 8), 4: (5, 7), 5: (6, 8), 6: (1, 3)},
}
EXPRESS = {
    "业务面": {3: (5, 6), 4: (4, 6), 5: (2, 3), 6: (1, 2)},
    "HR 面": {3: (2, 3), 4: (3, 4), 5: (4, 6), 6: (1, 1)},
    "高管面": {3: (3, 4), 4: (3, 4), 5: (3, 4), 6: (1, 2)},
}
TOTAL = {"完整版": (12000, 15000), "急救版": (4000, 6500)}
CHAPTER_WORDS = {
    "完整版": {0: (0, 350), 1: (1800, 3000), 2: (1000, 1300), 7: (400, 600)},
    "急救版": {0: (0, 350), 1: (600, 1000), 2: (450, 950), 7: (300, 600)},
}
QUESTION_WORDS = {4: (180, 250), 5: (220, 300), 6: (350, 450)}
CH_NAMES = {0: "使用说明", 1: "公司调研", 2: "自我介绍", 3: "业务题", 4: "简历深挖", 5: "行为题", 6: "Gap", 7: "反问"}

H2 = re.compile(r"^##\s+(.*)$")
H3 = re.compile(r"^###\s+(.*)$")
CITE = re.compile(r"\[(\d{1,2})\](?!\()")
EMOJI = re.compile(r"[\U0001F300-\U0001FAFF☀-➿]")


def clean(text: str) -> str:
    text = re.sub(r"!\[[^\]]*\]\([^)]*\)", "", text)
    text = re.sub(r"\[([^\]]+)\]\([^)]*\)", r"\1", text)
    text = CITE.sub("", text)
    text = EMOJI.sub("", text)
    text = re.sub(r"^\s*\|?[\s:|-]+\|?\s*$", "", text, flags=re.M)  # table separators
    text = re.sub(r"[#*>`|_~]", " ", text)
    return text


def detect_type(head: str):
    if re.search(r"高管面", head):
        return "高管面"
    if re.search(r"HR\s*面", head, re.I):
        return "HR 面"
    if re.search(r"业务面", head):
        return "业务面"
    return None


def split_chapters(lines):
    chapters = []  # (key, title, start, end)
    for i, ln in enumerate(lines):
        m = H2.match(ln)
        if not m:
            continue
        title = m.group(1).strip()
        num = re.match(r"(?:章\s*)?(\d)\b", title)
        key = int(num.group(1)) if num else ("appendix" if re.search(r"附录|参考来源", title) else title)
        chapters.append([key, title, i, len(lines)])
    for a, b in zip(chapters, chapters[1:]):
        a[3] = b[2]
    return chapters


def questions(lines, start, end):
    qs = []
    cur = None
    for i in range(start + 1, end):
        m = H3.match(lines[i])
        if m:
            if cur:
                qs.append(cur)
            cur = [m.group(1).strip(), []]
        elif cur:
            cur[1].append(lines[i])
    if cur:
        qs.append(cur)
    return qs


def check(md: str):
    errors, warns, info = [], [], {}
    lines = md.splitlines()
    head = "\n".join(lines[:6])
    itype = detect_type(head)
    version = "急救版" if "急救版" in head else "完整版"
    info.update(type=itype, version=version)
    if not lines or not lines[0].startswith("# "):
        errors.append("第一行应为 `# {公司} · {岗位} 面试准备`")
    if not itype:
        errors.append("文档头部没写面试类型（业务面 / HR 面 / 高管面），无法按矩阵检查题量")

    chapters = split_chapters(lines)
    keys = [c[0] for c in chapters]
    expected = list(range(8)) + ["appendix"]
    if [k for k in keys if k in expected] != expected:
        errors.append(f"章节应依次为 章 0–7 + 附录，实际：{keys}")
    extra = [k for k in keys if k not in expected]
    if extra:
        warns.append(f"多出的二级标题：{extra}（只允许章 0–7 和附录）")

    body_lines = []
    appendix_lines = []
    for key, title, s, e in chapters:
        (appendix_lines if key == "appendix" else body_lines).extend(lines[s:e])
    pre = lines[: chapters[0][2]] if chapters else lines
    body_text = "\n".join(pre + body_lines)
    total = count_words(clean(body_text))
    info["total_words"] = total
    lo, hi = TOTAL[version]
    by_chapter = {}
    for key, title, s, e in chapters:
        if isinstance(key, int):
            by_chapter[key] = count_words(clean("\n".join(lines[s + 1:e])))
    info["chapter_words"] = {CH_NAMES.get(k, k): v for k, v in by_chapter.items()}
    ch0 = next(("\n".join(lines[s:e]) for k, _, s, e in chapters if k == 0), "")
    boundary = "信息边界" in ch0
    if version == "完整版" and boundary:
        lo = 10500
    if total > hi:
        errors.append(f"全文 {total} 字，超过上限 {hi}：按 删低概率题 → 合并考点 → 压缩调研 顺序删减")
    elif total < lo:
        errors.append(f"全文 {total} 字，低于下限 {lo}" + ("" if boundary else "（材料确实不足可写到 10,500，并在章 0 标注信息边界）"))

    for k, (clo, chi) in CHAPTER_WORDS[version].items():
        if k in by_chapter and not clo <= by_chapter[k] <= chi:
            warns.append(f"章 {k} {CH_NAMES[k]} {by_chapter[k]} 字，建议 {clo}–{chi}")

    if itype:
        matrix = (EXPRESS if version == "急救版" else FULL)[itype]
        counts = {}
        for key, title, s, e in chapters:
            if key in matrix:
                qs = questions(lines, s, e)
                counts[key] = len(qs)
                qlo, qhi = matrix[key]
                if not qlo <= len(qs) <= qhi:
                    errors.append(f"章 {key} {CH_NAMES[key]} 有 {len(qs)} 题，{itype}{version}应为 {qlo}–{qhi} 题（每题用 ### 标题）")
                long_design = 0
                for q_title, q_lines in qs:
                    n = count_words(clean("\n".join(q_lines)))
                    if key == 3:
                        if n > 450 * 1.15:
                            warns.append(f"章 3 「{q_title[:20]}」{n} 字，超过方案题上限 450")
                        elif n > 300 * 1.15:
                            long_design += 1
                    elif key in QUESTION_WORDS:
                        qlo_w, qhi_w = QUESTION_WORDS[key]
                        if key == 6 and len(qs) == 1:
                            qlo_w, qhi_w = 400, 600
                        if n > qhi_w * 1.15 or n < qlo_w * 0.85:
                            warns.append(f"章 {key} 「{q_title[:20]}」{n} 字，建议 {qlo_w}–{qhi_w}")
                if long_design > 2:
                    warns.append(f"章 3 有 {long_design} 道题超过 300 字，方案/系统设计题最多 2 道")
        info["question_counts"] = {CH_NAMES[k]: v for k, v in counts.items()}
        if itype == "高管面":
            ch3 = next(("\n".join(lines[s:e]) for k, _, s, e in chapters if k == 3), "")
            if not re.search(r"90\s*天", ch3):
                warns.append("高管面的章 3 应包含「入职前 90 天怎么做」")

    ch2 = next(("\n".join(lines[s:e]) for k, _, s, e in chapters if k == 2), "")
    if ch2 and not re.search(r"1\s*分钟", ch2):
        warns.append("章 2 没找到 1 分钟版自我介绍")
    if ch2 and not re.search(r"3\s*[–~\-—到至]?\s*5?\s*分钟", ch2):
        warns.append("章 2 没找到 3–5 分钟版自我介绍")

    for i, ln in enumerate(lines, 1):
        if re.match(r"^#{4,}\s", ln):
            errors.append(f"第 {i} 行：标题超过三级（手机端只用 # / ## / ###）")
        if ln.lstrip().startswith("|") and not re.match(r"^\s*\|?[\s:|-]+\|?\s*$", ln):
            cells = [c for c in ln.strip().strip("|").split("|")]
            if len(cells) > 4:
                errors.append(f"第 {i} 行：表格 {len(cells)} 列，手机端最多 4 列")
        if re.search(r"<\s*[a-zA-Z/][^>]*>", ln):
            errors.append(f"第 {i} 行：含 HTML 标签")
        if "![" in ln:
            errors.append(f"第 {i} 行：含图片，文档应无外部依赖")
        if re.search(r"🔴(?!\s*\**\s*必背)", ln):
            errors.append(f"第 {i} 行：🔴 后面要带文字标签「必背」")
        if re.search(r"🔵(?!\s*\**\s*(加分|了解))", ln):
            errors.append(f"第 {i} 行：🔵 后面要带文字标签「加分」或「了解」")
        if len(ln) > 400 and not ln.lstrip().startswith("|"):
            warns.append(f"第 {i} 行有 {len(ln)} 字，手机上难读，拆成短段")

    hot = md.count("【面经高频】")
    info["hot_tags"] = hot
    if hot > 5:
        errors.append(f"【面经高频】标了 {hot} 处，最多 5 处")
    no_reports = bool(re.search(r"未检索到|面经未检索", ch0))
    if no_reports and re.search(r"据面经|面经显示|面经提到", body_text):
        errors.append("章 0 写了未检索到面经，正文却出现「据面经」类表述")
    if no_reports and hot:
        errors.append("未检索到面经却标了【面经高频】")

    cited = {int(n) for n in CITE.findall(body_text)}
    listed = set()
    for ln in appendix_lines:
        m = re.match(r"^\s*(?:[-*]\s*)?\[?(\d{1,2})[\].、)]", ln)
        if m:
            listed.add(int(m.group(1)))
    missing = sorted(cited - listed)
    if missing:
        errors.append(f"正文引用 {missing} 在附录里找不到")
    if len(listed) > 20:
        warns.append(f"附录 {len(listed)} 条来源，上限 20 条")
    if "appendix" in keys and not listed:
        warns.append("附录没有编号来源（格式：`[1] 名称｜机构｜日期｜链接`）")
    info["citations"] = {"cited": len(cited), "listed": len(listed)}
    return errors, warns, info


def main():
    utf8_stdout()
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("markdown")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()
    path = Path(args.markdown)
    if not path.exists():
        sys.exit(f"[ERROR] 找不到文件：{path}")
    errors, warns, info = check(read_text_file(path))
    if args.json:
        print(json.dumps({"errors": errors, "warnings": warns, **info}, ensure_ascii=False, indent=2))
    else:
        print(f"[INFO] 类型：{info.get('type')} · {info.get('version')} · 全文 {info.get('total_words')} 字")
        if info.get("question_counts"):
            print("[INFO] 题量：" + "，".join(f"{k} {v}" for k, v in info["question_counts"].items()))
        for e in errors:
            print(f"[ERROR] {e}")
        for w in warns:
            print(f"[WARN] {w}")
        print(f"[RESULT] {'未通过' if errors else '通过'} · ERROR {len(errors)} · WARN {len(warns)}")
    sys.exit(1 if errors else 0)


if __name__ == "__main__":
    main()
