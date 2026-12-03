#!/usr/bin/env python3
"""One-command self test for every script in this skill.

Usage:
    python selftest.py            # needs python-docx; pypdf optional

Builds a fictional resume (with a table, a Wingdings bullet and a text box),
then exercises parse -> in-place edit -> lint -> page check, plus fit score,
offer calculator and interview-prep checker against known answers.
"""

from __future__ import annotations

import json
import subprocess
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
sys.path.insert(0, str(HERE))
from _common import utf8_stdout  # noqa: E402

PASSED, FAILED = [], []


def run(script, *args, expect=0):
    proc = subprocess.run([sys.executable, str(HERE / script), *map(str, args)],
                          capture_output=True, text=True, encoding="utf-8", errors="replace")
    if expect is not None and proc.returncode != expect:
        raise AssertionError(f"{script} 退出码 {proc.returncode}（期望 {expect}）\n{proc.stdout}\n{proc.stderr}")
    return proc.stdout + proc.stderr


def case(name):
    def deco(fn):
        try:
            fn()
            PASSED.append(name)
            print(f"  ✓ {name}")
        except Exception as e:  # noqa: BLE001
            FAILED.append(name)
            print(f"  ✗ {name}: {e}")
        return fn
    return deco


TEXTBOX_XML = """
<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
     xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
     xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
     xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
     xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
     xmlns:v="urn:schemas-microsoft-com:vml">
  <w:r><w:t>锚点段</w:t></w:r>
  <w:r><mc:AlternateContent>
    <mc:Choice Requires="wps"><w:drawing><wp:inline><a:graphic><a:graphicData>
      <wps:wsp><wps:txbx><w:txbxContent>
        <w:p><w:r><w:rPr><w:b/></w:rPr><w:t>侧栏技能：Excel</w:t></w:r></w:p>
      </w:txbxContent></wps:txbx></wps:wsp>
    </a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice>
    <mc:Fallback><w:pict><v:shape><v:textbox><w:txbxContent>
        <w:p><w:r><w:rPr><w:b/></w:rPr><w:t>侧栏技能：Excel</w:t></w:r></w:p>
    </w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback>
  </mc:AlternateContent></w:r>
</w:p>
"""


def build_fixture(tmp: Path) -> Path:
    spec = json.loads((ROOT / "assets/templates/resume_spec_example.json").read_text(encoding="utf-8"))
    spec["blocks"][5]["text"] = "参与竞品调研，输出竞品分析报告，提升用户体验。"
    spec["blocks"][6]["text"] = "负责用户调研，访谈 20 位用户，整理访谈纪要。"
    spec["blocks"].insert(8, {"type": "kv", "label": "求职意向", "text": "产品经理"})
    (tmp / "spec.json").write_text(json.dumps(spec, ensure_ascii=False), encoding="utf-8")
    run("build_resume.py", "--spec", tmp / "spec.json", "--out", tmp / "base.docx")

    import docx
    from docx.oxml import OxmlElement, parse_xml
    from docx.oxml.ns import qn

    d = docx.Document(str(tmp / "base.docx"))
    p = d.add_paragraph()
    r1 = p.add_run("")
    rpr = r1._element.get_or_add_rPr()
    rf = OxmlElement("w:rFonts")
    rf.set(qn("w:ascii"), "Wingdings")
    rf.set(qn("w:hAnsi"), "Wingdings")
    rpr.insert(0, rf)
    p.add_run("\t")
    body = p.add_run("协助运营同学整理周报数据。")
    body.font.size = docx.shared.Pt(10.5)
    table = d.add_table(rows=1, cols=2)
    table.cell(0, 0).text = "英语"
    table.cell(0, 1).text = "CET-6 560"
    d.element.body.insert(len(d.element.body) - 1, parse_xml(TEXTBOX_XML))
    out = tmp / "orig.docx"
    d.save(str(out))
    return out


def main():
    utf8_stdout()
    try:
        import docx  # noqa: F401
    except ImportError:
        sys.exit("[ERROR] 自测需要 python-docx：pip install python-docx")
    print("百万年薪 Skill · 脚本自测")
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        state = {}

        @case("build_resume 生成带表格/文本框/Wingdings 符号的示例简历")
        def _():
            state["orig"] = build_fixture(tmp)
            assert state["orig"].exists()

        @case("resume_parse 编号段落、识别表格和文本框且不重复")
        def _():
            run("resume_parse.py", state["orig"], "--out", tmp / "parsed.json")
            data = json.loads((tmp / "parsed.json").read_text(encoding="utf-8"))
            texts = [p["text"] for p in data["paragraphs"]]
            state["parsed"] = data
            assert texts.count("侧栏技能：Excel") == 1, "文本框文字应只出现一次"
            assert any(p["loc"] == "table" for p in data["paragraphs"])
            assert data["layout"]["has_textboxes"]
            assert "20" in data["facts"]["numbers"] and "2025.3" in data["facts"]["dates"]
            anchor = next(p for p in data["paragraphs"] if p["text"] == "锚点段")
            assert anchor["loc"] == "body", "锚点段不应包含文本框里的字"

        @case("docx_inplace 替换/局部替换/插入/删除，并保留符号、加粗和文本框兼容层")
        def _():
            paras = state["parsed"]["paragraphs"]
            def find(s):
                return next(p["i"] for p in paras if s in p["text"])
            wing = find("协助运营同学整理周报数据。")
            edits = {"edits": [
                {"op": "replace", "find": "参与竞品调研", "text": "参与竞品调研：对比 6 家同类产品的会员体系与定价，材料被组内用于改版讨论。"},
                {"op": "replace_span", "index": find("求职意向：产品经理"), "old": "产品经理", "new": "行业研究"},
                {"op": "insert_after", "index": find("负责用户调研"), "text": "跟进 2 个版本评审至上线。"},
                {"op": "replace", "index": wing, "text": "协助运营同学整理周报数据，核对口径。"},
                {"op": "replace", "find": "侧栏技能", "text": "**侧栏技能**：Excel、SQL"},
                {"op": "delete", "find": "访谈 20 位用户"},
            ]}
            # the delete above targets the same paragraph as insert_after's anchor: allowed, insert keeps position
            (tmp / "edits.json").write_text(json.dumps(edits, ensure_ascii=False), encoding="utf-8")
            out = run("docx_inplace.py", state["orig"], tmp / "edits.json", tmp / "new.docx")
            assert "同步 1 个文本框" in out, out
            import docx
            from _common import MC_ALT, W_TXBX, iter_paragraphs, para_text

            d = docx.Document(str(tmp / "new.docx"))
            texts = [para_text(p) for p in iter_paragraphs(d.element.body)]
            assert any(t == "·\t参与竞品调研：对比 6 家同类产品的会员体系与定价，材料被组内用于改版讨论。" for t in texts), "bullet 符号未保留"
            assert "求职意向：行业研究" in texts
            assert "·\t跟进 2 个版本评审至上线。" in texts, "插入段应继承 bullet 符号"
            assert not any("访谈 20 位用户" in t for t in texts), "删除失败"
            assert any(t == "\t协助运营同学整理周报数据，核对口径。" for t in texts), "Wingdings 符号未保留"
            alt = next(d.element.body.iter(MC_ALT))
            boxes = list(alt.iter(W_TXBX))
            assert len(boxes) == 2 and all("侧栏技能：Excel、SQL" in "".join(b.itertext()) for b in boxes), "文本框两份副本不一致"
            assert "锚点段" in texts, "锚点段被误删"
            kv = next(p for p in d.paragraphs if p.text.startswith("求职意向"))
            assert kv.runs[0].bold, "replace_span 不应改变加粗"
            state["new"] = tmp / "new.docx"

        @case("docx_inplace 拒绝覆盖原件、拒绝含糊定位")
        def _():
            (tmp / "bad.json").write_text(json.dumps({"edits": [{"op": "replace", "find": "用户", "text": "x"}]}, ensure_ascii=False), encoding="utf-8")
            out = run("docx_inplace.py", state["orig"], tmp / "bad.json", tmp / "x.docx", expect=1)
            assert "匹配到" in out
            out = run("docx_inplace.py", state["orig"], tmp / "bad.json", state["orig"], expect=1)
            assert "原件只读" in out

        @case("resume_lint 抓出新增数字、角色升级、禁用词、改日期")
        def _():
            bad = tmp / "bad.md"
            bad.write_text(
                "## 张三\n### 实习经历\n**某某科技** ｜ 产品经理实习生 ｜ 2025.03–2025.10\n"
                "- 主导竞品调研，赋能业务增长，覆盖 15 家竞品。\n- 负责用户调研，访谈 20 位用户，整理访谈纪要。\n",
                encoding="utf-8")
            out = run("resume_lint.py", "--original", state["orig"], "--new", bad, expect=1)
            for needle in ("新增数字「15」", "角色升级", "硬禁用词「赋能」", "日期「2025.10」"):
                assert needle in out, f"缺少：{needle}\n{out}"

        @case("resume_lint 合规改写通过（含用户确认的新数字）")
        def _():
            good = tmp / "good.md"
            good.write_text(
                "## 张三\n### 实习经历\n**某某科技** ｜ 产品经理实习生 ｜ 2025.03–2025.09\n"
                "- 参与竞品调研：对比 6 家同类产品的会员体系与定价，材料被组内用于改版讨论。\n"
                "- 负责用户访谈，与 20 位用户逐一沟通，按使用场景整理成纪要，供需求评审参考。\n"
                "- 协助运营同学整理周报数据，核对口径。\n",
                encoding="utf-8")
            conf = tmp / "confirmed.txt"
            conf.write_text("对比了 6 家同类产品\n", encoding="utf-8")
            out = run("resume_lint.py", "--original", state["orig"], "--new", good, "--confirmed", conf)
            assert "ERROR 0" in out, out

        @case("page_check 给出页数（Word/WPS/LibreOffice/估算之一）")
        def _():
            out = run("page_check.py", state["new"], "--json", expect=None)
            data = json.loads(out[out.index("{"):])
            assert data["pages"] and data["pages"] >= 1 and data["method"]
            state["page_method"] = data["method"]

        @case("fit_score 与手算一致：新版 77、原版 55、提升 +22")
        def _():
            out = run("fit_score.py", ROOT / "assets/templates/fit_input_example.json", "--json")
            data = json.loads(out)
            assert data["total"] == 77 and data["baseline_total"] == 55 and data["delta"] == 22, data
            assert data["quick"][0]["score"] == 80, data["quick"]

        @case("offer_calc 个税与到手和手算一致（A：税后现金 608,210 元）")
        def _():
            out = run("offer_calc.py", ROOT / "assets/templates/offer_input_example.json", "--json")
            data = json.loads(out)
            a = data["offers"][0]
            assert abs(a["first_year"] - 950000) < 1 and abs(a["steady"] - 870000) < 1
            assert abs(a["tax"] - 116190) < 1 and a["tax_method"] == "奖金单独计税", a
            assert abs(a["net_cash"] - 608210) < 1, a["net_cash"]
            assert data["weighted_scores"][0] is not None

        @case("offer_calc 识别年终奖临界区间")
        def _():
            spec = {"offers": [{"name": "T", "base_monthly": 20000, "extra_months": 0, "bonus_amount": 37000,
                                "si_base_cap": 30000, "hf_base_cap": 30000}]}
            (tmp / "trap.json").write_text(json.dumps(spec, ensure_ascii=False), encoding="utf-8")
            out = run("offer_calc.py", tmp / "trap.json", "--json")
            assert "临界区间" in out, out

        @case("prep_check 通过合规急救版文档，并拦下不合规文档")
        def _():
            filler = "这是用于检查字数统计的示例句子共十八个字。"  # 20 字
            def para(n):
                return (filler * (n // 20 + 1))[:n]
            parts = [
                "# 示例公司 · 产品经理 面试准备",
                "> 面试类型：业务面（一面）｜版本：急救版｜生成日期：2026-12-03｜信息来源：公开资料 + 简历",
                "## 0 使用说明与目录", "面经检索：找到 3 条（牛客）。" + para(100),
                "## 1 公司与岗位调研", para(780) + "[1]",
                "## 2 自我介绍", "### A 版 · 1 分钟", para(230), "### B 版 · 3–5 分钟", para(520),
                "## 3 业务能力考察",
            ]
            for i in range(5):
                parts += [f"### Q{i + 1} 问题【面经高频】" if i < 2 else f"### Q{i + 1} 问题", "- 🔴 必背", para(260)]
            parts.append("## 4 简历深挖")
            for i in range(4):
                parts += [f"### Q{i + 1} 追问", para(215)]
            parts.append("## 5 行为面试与个人特质")
            for i in range(2):
                parts += [f"### Q{i + 1} 行为题", para(260)]
            parts += ["## 6 Gap 质疑题", "### Q1 质疑", para(480),
                      "## 7 反问问题", para(420),
                      "## 附录 参考来源", "[1] 示例年报｜示例公司｜2026-03｜https://example.com"]
            good = tmp / "prep_good.md"
            good.write_text("\n\n".join(parts), encoding="utf-8")
            out = run("prep_check.py", good)
            assert "ERROR 0" in out, out
            bad = tmp / "prep_bad.md"
            bad.write_text(
                "# X · Y 面试准备\n> 面试类型：HR 面｜版本：完整版\n## 0 使用说明\n未检索到有效面经\n"
                "## 1 公司\n据面经显示……[3]\n#### 太深的标题\n| a | b | c | d | e |\n|---|---|---|---|---|\n🔴 重点\n",
                encoding="utf-8")
            out = run("prep_check.py", bad, expect=1)
            for needle in ("章节应依次为", "低于下限", "标题超过三级", "最多 4 列", "🔴 后面", "据面经", "[3]"):
                assert needle in out, f"缺少：{needle}\n{out}"

    print()
    print(f"结果：{len(PASSED)} 通过，{len(FAILED)} 失败" + (f"（页数检测方式：{state.get('page_method')}）" if state.get("page_method") else ""))
    sys.exit(1 if FAILED else 0)


if __name__ == "__main__":
    main()
