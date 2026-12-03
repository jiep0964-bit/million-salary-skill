#!/usr/bin/env python3
"""Compare job offers: cash package, total package, housing fund, estimated
after-tax income (China IIT), hourly value and a weighted non-money score.

Usage:
    python offer_calc.py offers.json [--out offer对比.md] [--json]

See assets/templates/offer_input_example.json for every field. Tax notes:
  * salary + allowances + sign-on are 综合所得 (annual table, 60,000 basic
    deduction, minus personal social insurance / housing fund / special
    deductions);
  * year-end bonus (extra months + performance bonus) is computed both ways -
    taxed separately (全年一次性奖金单独计税, valid to 2027-12-31) and merged into
    综合所得 - and the cheaper one is reported;
  * equity vesting is taxed separately on the annual table (股权激励单独计税,
    valid to 2027-12-31).
Social-insurance / housing-fund caps differ by city and year: supply them;
none are built in. All results are estimates for side-by-side comparison.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from _common import load_json, utf8_stdout  # noqa: E402

INF = float("inf")
ANNUAL = [(36000, .03, 0), (144000, .10, 2520), (300000, .20, 16920), (420000, .25, 31920),
          (660000, .30, 52920), (960000, .35, 85920), (INF, .45, 181920)]
MONTHLY = [(3000, .03, 0), (12000, .10, 210), (25000, .20, 1410), (35000, .25, 2660),
           (55000, .30, 4410), (80000, .35, 7160), (INF, .45, 15160)]
# Bonus amounts where a little more pre-tax bonus means less after tax
# (separate taxation). Upper bounds solved from the bracket jump.
BONUS_TRAPS = [(36000, 38566.67), (144000, 160500), (300000, 318333.33),
               (420000, 447500), (660000, 706538.46), (960000, 1120000)]
POLICY_NOTE = "年终奖/股权激励单独计税政策有效期至 2027-12-31，之后以届时政策为准"


def annual_tax(x: float) -> float:
    if x <= 0:
        return 0.0
    for upper, rate, qd in ANNUAL:
        if x <= upper:
            return x * rate - qd
    return 0.0


def bonus_tax_separate(b: float) -> float:
    if b <= 0:
        return 0.0
    m = b / 12
    for upper, rate, qd in MONTHLY:
        if m <= upper:
            return b * rate - qd
    return 0.0


def wan(x) -> str:
    return "—" if x is None else f"{x / 10000:,.2f} 万"


def calc(o: dict, special_monthly: float):
    warns = []
    name = o.get("name", "未命名 offer")
    cur = (o.get("currency") or "CNY").upper()
    base = float(o["base_monthly"])
    paid = float(o.get("paid_months", 12))
    extra = float(o.get("extra_months", 0))
    bonus = float(o.get("bonus_amount") or 0) + base * float(o.get("bonus_months", 0))
    allowance = float(o.get("allowance_monthly", 0)) * 12
    sign_on = float(o.get("sign_on", 0))
    stock = o.get("stock") or {}
    s_total = float(stock.get("total", 0))
    s_years = float(stock.get("years", 4)) if s_total else 0
    sched = stock.get("schedule")
    stock_y1 = s_total * (float(sched[0]) / 100 if sched else (1 / s_years if s_years else 0))
    stock_avg = s_total / s_years if s_years else 0.0
    if sched and abs(sum(float(x) for x in sched) - 100) > 0.5:
        warns.append(f"{name}：股票归属比例合计不是 100%")

    cash_fixed = base * (paid + extra) + allowance
    cash_target = cash_fixed + bonus
    first_year = cash_target + sign_on + stock_y1
    steady = cash_target + stock_avg

    r = {
        "name": name, "currency": cur, "base_monthly": base,
        "months_desc": f"{paid:g}+{extra:g}" + (f"+绩效{o.get('bonus_months', 0):g}" if o.get("bonus_months") else ""),
        "cash_fixed": cash_fixed, "cash_target": cash_target, "sign_on": sign_on,
        "stock_y1": stock_y1, "stock_avg": stock_avg, "first_year": first_year, "steady": steady,
        "bonus_guaranteed": bool(o.get("bonus_guaranteed", False)),
    }
    if bonus and not o.get("bonus_guaranteed", False):
        warns.append(f"{name}：绩效奖金 {wan(bonus)} 不保底，按目标值计算")
    if s_total and o.get("stock_unlisted"):
        warns.append(f"{name}：未上市公司期权，变现时间和价格不确定")

    hours = o.get("hours_per_week")
    r["hourly"] = steady / (float(hours) * 50) if hours else None

    if cur != "CNY":
        warns.append(f"{name}：币种 {cur}，只计算税前，不估税")
        r.update(si=None, hf=None, hf_both=None, tax=None, tax_method="—", net_cash=None,
                 net_plus_hf=None, stock_net_y1=None)
        return r, warns

    si_base = o.get("si_base") or base
    hf_base = o.get("hf_base") or base
    if o.get("si_base_cap"):
        si_base = min(float(si_base), float(o["si_base_cap"]))
    elif not o.get("si_base"):
        warns.append(f"{name}：未提供社保缴费基数/上限，按月 base 全额计算（会高估扣除）")
    if o.get("hf_base_cap"):
        hf_base = min(float(hf_base), float(o["hf_base_cap"]))
    elif not o.get("hf_base"):
        warns.append(f"{name}：未提供公积金缴费基数/上限，按月 base 全额计算")
    si = float(si_base) * float(o.get("si_personal_rate", 0.105)) * 12
    hf = float(hf_base) * float(o.get("hf_rate", 0.07)) * 12
    special = float(o.get("special_deduction_monthly", special_monthly)) * 12

    comprehensive = base * paid + allowance + sign_on
    bonus_pool = base * extra + bonus
    deductions = 60000 + si + hf + special
    t_sep = annual_tax(comprehensive - deductions) + bonus_tax_separate(bonus_pool)
    t_merge = annual_tax(comprehensive + bonus_pool - deductions)
    if bonus_pool and t_sep <= t_merge:
        tax, method = t_sep, "奖金单独计税"
        for lo, hi in BONUS_TRAPS:
            if lo < bonus_pool <= hi:
                warns.append(
                    f"{name}：年终奖 {bonus_pool:,.0f} 元落在临界区间（{lo:,.0f}–{hi:,.0f}），"
                    f"降到 {lo:,.0f} 元税后反而更多，可协商把差额挪到月薪或签字费"
                )
    else:
        tax, method = t_merge, ("并入综合所得" if bonus_pool else "综合所得")
    stock_tax = annual_tax(stock_y1)

    net_cash = cash_target + sign_on - si - hf - tax
    r.update(si=si, hf=hf, hf_both=hf * 2, tax=tax, tax_method=method, net_cash=net_cash,
             net_plus_hf=net_cash + hf * 2, stock_net_y1=stock_y1 - stock_tax,
             tax_alt=t_merge if method == "奖金单独计税" else t_sep)
    return r, warns


def weighted(offers_in, weights):
    if not weights:
        return None
    total_w = sum(float(v) for v in weights.values())
    out = []
    for o in offers_in:
        sc = o.get("scores") or {}
        missing = [k for k in weights if k not in sc]
        if missing:
            out.append(None)
            continue
        out.append(sum(float(weights[k]) * float(sc[k]) for k in weights) / total_w)
    return out


def render(results, scores, warns):
    cols = [r["name"] for r in results]
    rows = [
        ("月 base", [f"{r['base_monthly']:,.0f}" for r in results]),
        ("薪数", [r["months_desc"] for r in results]),
        ("现金年包（保底）", [wan(r["cash_fixed"]) for r in results]),
        ("现金年包（含目标绩效）", [wan(r["cash_target"]) for r in results]),
        ("签字费", [wan(r["sign_on"]) if r["sign_on"] else "—" for r in results]),
        ("股票首年归属", [wan(r["stock_y1"]) if r["stock_y1"] else "—" for r in results]),
        ("**首年总包**", [f"**{wan(r['first_year'])}**" for r in results]),
        ("**稳态年包**（股票按年均摊）", [f"**{wan(r['steady'])}**" for r in results]),
        ("个人社保年缴", [wan(r["si"]) for r in results]),
        ("公积金双边年入", [wan(r["hf_both"]) for r in results]),
        ("个税估算（现金部分）", [wan(r["tax"]) + (f"（{r['tax_method']}）" if r["tax"] is not None else "") for r in results]),
        ("**税后现金到手（首年）**", [f"**{wan(r['net_cash'])}**" for r in results]),
        ("税后到手 + 公积金", [wan(r["net_plus_hf"]) for r in results]),
        ("股票首年税后（估）", [wan(r["stock_net_y1"]) if r["stock_y1"] else "—" for r in results]),
        ("时薪（稳态年包 / 工时）", [f"{r['hourly']:,.0f} 元" if r["hourly"] else "—" for r in results]),
    ]
    if scores:
        rows.append(("非货币因素加权分（1–5）", [f"{s:.2f}" if s is not None else "缺打分" for s in scores]))
    lines = ["| 项目 | " + " | ".join(cols) + " |", "|---|" + "---|" * len(cols)]
    for label, vals in rows:
        lines.append(f"| {label} | " + " | ".join(vals) + " |")
    lines.append("")
    lines.append(f"> 估算口径：{POLICY_NOTE}；社保公积金基数以当地当年标准为准；股票按授予估值计，未计股价波动。")
    for w in warns:
        lines.append(f"> ⚠️ {w}")
    return "\n".join(lines)


def main():
    utf8_stdout()
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("offers_json")
    ap.add_argument("--out")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()
    data = load_json(args.offers_json)
    offers = data.get("offers") if isinstance(data, dict) else data
    if not offers:
        sys.exit("[ERROR] offers 为空")
    special = float(data.get("special_deduction_monthly", 0)) if isinstance(data, dict) else 0.0
    results, warns = [], []
    for o in offers:
        if "base_monthly" not in o:
            sys.exit(f"[ERROR] {o.get('name', '某个 offer')} 缺少 base_monthly")
        r, w = calc(o, special)
        results.append(r)
        warns.extend(w)
    scores = weighted(offers, data.get("weights") if isinstance(data, dict) else None)

    if args.json:
        print(json.dumps({"offers": results, "weighted_scores": scores, "warnings": warns,
                          "policy": POLICY_NOTE}, ensure_ascii=False, indent=2))
        return
    table = render(results, scores, warns)
    print(table)
    if args.out:
        Path(args.out).parent.mkdir(parents=True, exist_ok=True)
        Path(args.out).write_text("# Offer 对比\n\n" + table + "\n", encoding="utf-8")
        print(f"\n[OK] 已写出 {args.out}")


if __name__ == "__main__":
    main()
