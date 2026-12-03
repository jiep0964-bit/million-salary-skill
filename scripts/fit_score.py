#!/usr/bin/env python3
"""Reproducible job-fit score (references/fit-and-jobs.md §1).

Usage:
    python fit_score.py fit.json [--json]

Total = hard x25% + duties x30% + evidence x20% + insight x15% + expression x10%.
The agent makes the per-item judgements; this script does the arithmetic so the
same judgements always give the same score. Optional keys:
  "baseline": same structure for the original resume -> before/after delta
  "quick":    [{"company","title","hard","task","evidence"}] five-level (0/25/50/75/100)
              scores for the similar-jobs table (hard 40% + task 40% + evidence 20%)
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from _common import load_json, utf8_stdout  # noqa: E402

WEIGHTS = {"hard": 0.25, "duties": 0.30, "evidence": 0.20, "insight": 0.15, "expression": 0.10}
LABELS_JD = {"hard": "硬性门槛", "duties": "核心职责", "evidence": "证据强度", "insight": "行业认知", "expression": "表达呈现"}
DUTY_POINTS = {"强": 20, "中": 12, "弱": 5, "无": 0, "strong": 20, "medium": 12, "weak": 5, "none": 0}
TRI = {"是": 1.0, "部分": 0.5, "否": 0.0, True: 1.0, False: 0.0, "yes": 1.0, "partial": 0.5, "no": 0.0}
INSIGHT_ITEMS_JD = (("业务链条", 40), ("术语", 30), ("公司了解", 30))
INSIGHT_ITEMS_DIR = (("岗位族理解", 40), ("行业语言", 30), ("产出物意识", 30))
BANDS = [(85, "强匹配", "主投，重点准备面试"), (70, "较匹配", "值得投，按 Gap 补 1–2 项"),
         (55, "有机会", "可投，同步补经历/改叙事"), (40, "偏弱", "换更匹配的岗位或先补关键经历"),
         (0, "不建议主投", "说明原因并给替代方向")]


class FitError(Exception):
    pass


def _bool_items(d: dict, name: str, expected: int):
    if not isinstance(d, dict) or not d:
        raise FitError(f"{name} 需要是非空对象")
    if len(d) != expected:
        print(f"[WARN] {name} 应有 {expected} 项，实际 {len(d)} 项（按实际项数等比换算）", file=sys.stderr)
    vals = []
    for k, v in d.items():
        if v not in TRI:
            raise FitError(f"{name}.{k} 的取值 {v!r} 无效（用 true/false 或 是/部分/否）")
        vals.append(TRI[v])
    return vals


def score(fit: dict):
    mode = fit.get("mode", "jd")
    detail = {}

    hard = _bool_items(fit.get("hard"), "hard", 5)
    hs = 100 * sum(hard) / len(hard)
    detail["hard"] = (hs, f"{sum(1 for v in hard if v == 1)}/{len(hard)} 项满足")

    duties = fit.get("duties") or []
    if not duties:
        raise FitError("duties 不能为空（取 JD 前 5 条职责）")
    if len(duties) > 5:
        print("[WARN] duties 超过 5 条，只取前 5 条", file=sys.stderr)
        duties = duties[:5]
    pts, tally = [], {}
    for d in duties:
        lvl = d.get("level") if isinstance(d, dict) else d
        if lvl not in DUTY_POINTS:
            raise FitError(f"职责证据档位 {lvl!r} 无效（强/中/弱/无）")
        pts.append(DUTY_POINTS[lvl])
        tally[lvl] = tally.get(lvl, 0) + 1
    ds = 100 * sum(pts) / (20 * len(pts))
    detail["duties"] = (ds, f"前 {len(pts)} 条：" + " / ".join(f"{k} {v}" for k, v in tally.items()))

    ev = fit.get("evidence") or {}
    evals = _bool_items(ev, "evidence", 4)
    es = 100 * sum(evals) / len(evals)
    marks = " ".join(f"{k}{'✓' if TRI[v] == 1 else ('½' if TRI[v] == .5 else '✗')}" for k, v in ev.items())
    detail["evidence"] = (es, marks)

    items = INSIGHT_ITEMS_DIR if mode == "direction" else INSIGHT_ITEMS_JD
    ins = fit.get("insight") or {}
    total_w, got = 0, 0.0
    parts = []
    for key, w in items:
        if key not in ins:
            raise FitError(f"insight 缺少「{key}」（应为：{', '.join(k for k, _ in items)}）")
        v = ins[key]
        if v not in TRI:
            raise FitError(f"insight.{key} 的取值 {v!r} 无效（是/部分/否）")
        total_w += w
        got += w * TRI[v]
        parts.append(f"{key}{'✓' if TRI[v] == 1 else ('部分' if TRI[v] == .5 else '✗')}")
    detail["insight"] = (100 * got / total_w, " ".join(parts))

    ex = fit.get("expression") or {}
    xvals = _bool_items(ex, "expression", 4)
    detail["expression"] = (100 * sum(xvals) / len(xvals), f"{sum(1 for v in xvals if v == 1)}/{len(xvals)} 项达标")

    raw = sum(detail[k][0] * WEIGHTS[k] for k in WEIGHTS)
    return int(raw + 0.5 + 1e-9), raw, detail  # 四舍五入（不用银行家舍入）


def band(total: int):
    for lo, name, advice in BANDS:
        if total >= lo:
            return name, advice
    return BANDS[-1][1:]


def quick_score(q: dict) -> int:
    for k in ("hard", "task", "evidence"):
        if q.get(k) not in (0, 25, 50, 75, 100):
            raise FitError(f"quick 条目「{q.get('company', '?')}」的 {k} 必须是 0/25/50/75/100")
    return int(q["hard"] * 0.4 + q["task"] * 0.4 + q["evidence"] * 0.2 + 0.5)


def main():
    utf8_stdout()
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("fit_json")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()
    fit = load_json(args.fit_json)
    labels = dict(LABELS_JD)
    if fit.get("mode") == "direction":
        labels["insight"] = "方向匹配"
    title = "方向契合度" if fit.get("mode") == "direction" else "岗位契合度"

    try:
        total, raw, detail = score(fit)
        base = None
        if fit.get("baseline"):
            b = dict(fit["baseline"])
            b.setdefault("mode", fit.get("mode", "jd"))
            base = score(b)
        quick = [(q, quick_score(q)) for q in fit.get("quick", [])]
    except FitError as e:
        sys.exit(f"[ERROR] {e}")

    name, advice = band(total)
    if args.json:
        out = {
            "title": title, "total": total, "raw": round(raw, 2), "band": name, "advice": advice,
            "dimensions": {labels[k]: round(v[0], 1) for k, v in detail.items()},
        }
        if base:
            out["baseline_total"] = base[0]
            out["delta"] = total - base[0]
        if quick:
            out["quick"] = [{**q, "score": s} for q, s in sorted(quick, key=lambda x: -x[1])]
        print(json.dumps(out, ensure_ascii=False, indent=2))
        return

    target = f"（{fit['target']}）" if fit.get("target") else ""
    print(f"{title}{target}：{total} / 100（{name}，{advice}）")
    print()
    for k in WEIGHTS:
        s, note = detail[k]
        print(f"{labels[k]} {s:5.1f} ×{int(WEIGHTS[k] * 100)}% = {s * WEIGHTS[k]:5.2f}（{note}）")
    print(f"合计 {raw:.2f} → {total}")
    if base:
        btotal, _, bdetail = base
        diffs = sorted(
            ((labels[k], (detail[k][0] - bdetail[k][0]) * WEIGHTS[k]) for k in WEIGHTS),
            key=lambda x: -abs(x[1]),
        )
        src = "、".join(f"{lab} {d:+.1f}" for lab, d in diffs if abs(d) >= 0.05) or "无明显变化"
        print()
        print(f"版本对比：原版 {btotal} → 新版 {total}（{total - btotal:+d}），加权贡献：{src}")
        if total < btotal:
            print("[NOTE] 新版低于原版：说明原因（常见于原版更贴原方向），不要硬拗成提升")
    if quick:
        print()
        print("| 公司 | 官网岗位名 | 契合度 |")
        print("|------|------------|--------|")
        for q, s in sorted(quick, key=lambda x: -x[1]):
            print(f"| {q.get('company', '')} | {q.get('title', '')} | {s} |")


if __name__ == "__main__":
    main()
