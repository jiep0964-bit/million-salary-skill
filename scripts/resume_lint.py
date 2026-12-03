#!/usr/bin/env python3
"""Check a rewritten resume against the original for the skill's hard rules.

Usage:
    python resume_lint.py --original 原简历.docx --new 新稿.md [--confirmed confirmed.txt] [--json]

--original / --new accept .docx, .pdf, .md or .txt.
--confirmed: a text file of facts the user confirmed in this session (one per
line, e.g. "访谈 20 位用户"); numbers and dates in it count as allowed.

ERROR (must fix before delivery):
  new numbers or dates not in the original/confirmed facts; role-strength
  upgrades (参与 -> 负责/主导); changed email or phone; hard-banned buzzwords.
WARN (judge case by case):
  new organisation names, dropped dates, long sub-titles, near-copy bullets,
  uniform bullet lengths, repeated "通过…提升…" patterns, acronym overload,
  limited words used too often, concrete details inside 自我评价/技能.
Exit code 1 when any ERROR is found.
"""

from __future__ import annotations

import argparse
import json
import re
import statistics
import sys
from difflib import SequenceMatcher
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from _common import (  # noqa: E402
    EMAIL_RE,
    ORG_RE,
    PHONE_RE,
    dates_in,
    extract_lines,
    numbers_in,
    read_text_file,
    utf8_stdout,
)

HARD_BANNED = [
    "赋能", "抓手", "组合拳", "底层逻辑", "护城河", "生态位", "全方位", "多维度", "全链路",
    "精细化运营", "深度参与", "有效提升", "持续优化", "助力", "协同增效", "体系化",
    "方法论输出", "高度重视", "显著提升", "全面负责", "大幅改善", "打通壁垒",
]
LIMITED = ["闭环", "链路", "跑通", "沉淀", "复盘", "对齐", "洞察", "打法", "落地", "转化", "漏斗", "冷启动", "口径"]
COLLOQUIAL = ["跑了", "拉了", "盯了", "搞定", "自己找的活"]

ROLE_WORDS = {
    3: re.compile(r"主导|牵头|独立(?:完成|负责)|带领|统筹|全权|一手搭建|从\s*0\s*到\s*1"
                  r"|\b(?:led|spearheaded|headed|directed|owned)\b", re.I),
    2: re.compile(r"负责|承担|主责|独立(?!站|董事|开发者)|\b(?:managed|responsible for|drove|ran)\b", re.I),
    1: re.compile(r"参与|协助|配合|支持|跟进|辅助"
                  r"|\b(?:assisted|supported|participated|helped|contributed)\b", re.I),
}

BULLET_LINE = re.compile(r"^\s*(?:[-*+•·●▪◆]\s*|\d+[.)、]\s*)")
SECTION_LINE = re.compile(r"^\s*#{1,6}\s*(.+?)\s*$")
BOLD_LEAD = re.compile(r"^\s*(?:[-*+•·●]\s*)?\*\*([^*]+?)\*\*\s*[：:]?")
ACRONYM = re.compile(r"\b[A-Z]{2,}[a-z]?\b")
PATTERN_RESULT = re.compile(r"(通过|借助|基于).{2,40}(实现|提升|提高|增长|降低)")


def role_level(text: str) -> int:
    for lvl in (3, 2, 1):
        if ROLE_WORDS[lvl].search(text):
            return lvl
    return 0


def best_match(line: str, pool: list[str]):
    best, score = None, 0.0
    for cand in pool:
        s = SequenceMatcher(None, line, cand, autojunk=False).ratio()
        if s > score:
            best, score = cand, s
    return best, score


def raw_lines(path: Path) -> list[str]:
    """Lines keeping markdown markers (to detect bullets/sections) for md/txt."""
    if path.suffix.lower() in (".md", ".markdown", ".txt", ""):
        return [ln.rstrip() for ln in read_text_file(path).splitlines() if ln.strip()]
    return extract_lines(path)


def lint(original: Path, new: Path, confirmed: Path | None):
    orig_lines = extract_lines(original)
    new_plain = extract_lines(new)
    new_raw = raw_lines(new)
    orig_text = "\n".join(orig_lines)
    new_text = "\n".join(new_plain)
    conf_text = read_text_file(confirmed) if confirmed else ""
    allowed_text = orig_text + "\n" + conf_text

    errors, warns = [], []

    def where(token: str) -> str:
        for ln in new_plain:
            if token in ln:
                return ln if len(ln) <= 60 else ln[:59] + "…"
        return ""

    # 1. numbers & dates
    allowed_nums = numbers_in(allowed_text, min_cn=1)
    for d in dates_in(allowed_text):
        allowed_nums.update(d.split("."))
        allowed_nums.add(d)
    for n in sorted(numbers_in(new_text) - allowed_nums, key=lambda x: (len(x), x)):
        if n in ("0", "1"):
            continue
        errors.append(f"新增数字「{n}」原简历和已确认事实里都没有 → {where(n) or '(见全文)'}")
    orig_dates, new_dates = dates_in(allowed_text), dates_in(new_text)
    for d in sorted(new_dates - orig_dates):
        errors.append(f"日期「{d}」不在原简历里（时间属于身份字段，不能改）")
    for d in sorted(dates_in(orig_text) - new_dates):
        warns.append(f"原简历的日期「{d}」在新稿中消失：确认是有意删掉这段经历，而不是改了时间")

    # 2. identity fields
    for pat, label in ((EMAIL_RE, "邮箱"), (PHONE_RE, "电话")):
        o, n = set(pat.findall(orig_text)), set(pat.findall(new_text))
        if n - o:
            errors.append(f"{label}与原简历不一致：{', '.join(sorted(n - o))}")
    orig_orgs = {m.group(0) for m in ORG_RE.finditer(allowed_text)}
    for org in sorted({m.group(0) for m in ORG_RE.finditer(new_text)}):
        if not any(org in o or o in org for o in orig_orgs):
            warns.append(f"出现原简历没有的机构名「{org}」：若是求职意向里的目标公司可忽略，否则删除")

    # 3. role strength
    orig_pool = [ln for ln in orig_lines if len(ln) >= 6]
    orig_max = max((role_level(ln) for ln in orig_lines), default=0)
    bullets = [strip(ln) for ln in new_raw if BULLET_LINE.match(ln)]
    if not bullets:
        bullets = [ln for ln in new_plain if len(ln) >= 12]
    near_copies = 0
    for b in bullets:
        lvl = role_level(b)
        match, score = best_match(b, orig_pool)
        if lvl >= 2:
            matched = bool(match and score >= 0.3)
            ref = role_level(match) if matched else orig_max
            if lvl > ref:
                names = {3: "主导级", 2: "负责级", 1: "参与级", 0: "无角色词"}
                msg = (f"角色升级：{names[ref]} → {names[lvl]}「{b[:40]}」"
                       + (f"（最接近的原句：「{match[:30]}」）" if matched else "（全文最高只到这一级）"))
                # A neutral original line ("撰写活动规则") is ambiguous; flag, don't block.
                (warns if ref == 0 and matched else errors).append(msg)
        if score >= 0.8 and len(b) >= 12:
            near_copies += 1
            warns.append(f"与原句相似度 {score:.2f}，改写幅度不足（若是有意 KEEP 可忽略）：「{b[:40]}」")
    if bullets and near_copies / len(bullets) >= 0.6:
        errors.append(f"{near_copies}/{len(bullets)} 条与原文几乎相同：经历板块没有实质改写")

    # 4. words
    for w in HARD_BANNED:
        if w in new_text:
            errors.append(f"硬禁用词「{w}」→ {where(w)}")
    for w in COLLOQUIAL:
        if w in new_text:
            warns.append(f"口语化表达「{w}」，简历应为书面语 → {where(w)}")
    for w in LIMITED:
        c = new_text.count(w)
        if c > 2:
            warns.append(f"「{w}」出现 {c} 次，限量词每段最多 1 次，且要接具体对象")

    # 5. structure & rhythm (needs markdown bullets)
    section = ""
    group: list[str] = []
    groups: list[tuple[str, list[str]]] = []
    for ln in new_raw:
        m = SECTION_LINE.match(ln)
        if m:
            if group:
                groups.append((section, group))
            section, group = m.group(1), []
            continue
        if BULLET_LINE.match(ln):
            group.append(strip(ln))
        else:
            if group:
                groups.append((section, group))
            group = []
        lead = BOLD_LEAD.match(ln)
        if lead and "｜" not in ln and "|" not in ln and len(lead.group(1)) > 14:
            warns.append(f"小标题超过 14 字：「{lead.group(1)}」")
        hm = re.match(r"^\s*#{4,6}\s*(.+)$", ln)
        if hm and len(hm.group(1)) > 14:
            warns.append(f"小标题超过 14 字：「{hm.group(1)}」")
    if group:
        groups.append((section, group))

    for sec, g in groups:
        if len(g) >= 4:
            lens = [len(x) for x in g]
            mean = statistics.mean(lens)
            if mean and statistics.pstdev(lens) / mean < 0.12:
                warns.append(f"「{sec or '某段'}」{len(g)} 条长度几乎一样（{min(lens)}–{max(lens)} 字），像机器写的，长短错开")
        run = 0
        for b in g:
            run = run + 1 if PATTERN_RESULT.search(b) else 0
            if run == 3:
                warns.append(f"「{sec or '某段'}」连续 3 条都是「通过…实现/提升…」句式")
        if re.search(r"自我评价|个人评价|自我介绍|技能|专业技能", sec):
            for b in g:
                if numbers_in(b) - {"0", "1"} or ORG_RE.search(b):
                    warns.append(f"「{sec}」里出现了具体数字或机构，非经历板块只写能力，不复述经历：「{b[:30]}」")

    for ln in new_plain:
        acr = set(ACRONYM.findall(ln))
        if len(acr) >= 3:
            warns.append(f"一句话里有 {len(acr)} 个英文缩写（{', '.join(sorted(acr))}），建议 ≤2")

    return errors, warns, {"bullets_checked": len(bullets), "near_copies": near_copies}


def strip(line: str) -> str:
    return BULLET_LINE.sub("", line).replace("**", "").strip()


def main():
    utf8_stdout()
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--original", required=True)
    ap.add_argument("--new", required=True)
    ap.add_argument("--confirmed")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()

    for p in (args.original, args.new, args.confirmed):
        if p and not Path(p).exists():
            sys.exit(f"[ERROR] 找不到文件：{p}")
    errors, warns, stats = lint(Path(args.original), Path(args.new), Path(args.confirmed) if args.confirmed else None)

    if args.json:
        print(json.dumps({"errors": errors, "warnings": warns, **stats}, ensure_ascii=False, indent=2))
    else:
        for e in errors:
            print(f"[ERROR] {e}")
        for w in warns:
            print(f"[WARN] {w}")
        verdict = "未通过：先修 ERROR" if errors else "通过（WARN 逐条判断）"
        print(f"[RESULT] {verdict} · ERROR {len(errors)} · WARN {len(warns)} · 检查 {stats['bullets_checked']} 条")
    sys.exit(1 if errors else 0)


if __name__ == "__main__":
    main()
