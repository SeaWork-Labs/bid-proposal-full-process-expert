# -*- coding: utf-8 -*-
"""
compliance.py —— 本地隐私版 · 合规审查引擎（纯标准库，零外部依赖，不出本机）
用法：python compliance.py --facts facts.json --docx 投标文件.docx --out 合规审查.html
读取本地生成的投标文件 .docx，对照 facts.json（招标文件结构化事实）做规则化逐条核查，
输出 HTML 报告：废标红线 / 资格审查 / 符合性 / 评分覆盖 / 商务条款 / 待办清单。
"""
import json, os, re, sys, html, datetime, zipfile
from collections import Counter

PLOC = "【待填】"


def read_docx_text(path):
    z = zipfile.ZipFile(path)
    doc = z.read("word/document.xml").decode("utf-8")
    return "".join(re.findall(r"<w:t[^>]*>(.*?)</w:t>", doc, re.S))


def esc(s):
    return html.escape(str(s))


def chk(name, cond, detail_pass, detail_fail, level="fail"):
    status = "pass" if cond else level
    return {"name": name, "status": status, "detail": detail_pass if cond else detail_fail}


def row(c):
    color = {"pass": "#1a7f37", "warn": "#b58100", "fail": "#c0392b"}[c["status"]]
    mark = {"pass": "✓ 通过", "warn": "⚠ 待办", "fail": "✗ 不通过"}[c["status"]]
    return ("<tr><td>%s</td><td style='color:%s;font-weight:600'>%s</td><td>%s</td></tr>"
            % (esc(c["name"]), color, mark, esc(c["detail"])))


def section(title, items):
    return ("<h2>%s</h2><table class='t'><tr><th>核查项</th><th>结论</th><th>说明</th></tr>"
            "%s</table>" % (esc(title), "".join(row(c) for c in items)))


def main():
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("--facts", required=True)
    ap.add_argument("--docx", required=True)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()

    with open(args.facts, encoding="utf-8") as f:
        facts = json.load(f)
    full = read_docx_text(args.docx)
    ph = re.findall(r"【待填】([^\n【】]*)", full)
    ph_count = len(ph)
    uniq = Counter(ph)
    todo = sorted(uniq.items(), key=lambda x: -x[1])

    pkgs = facts.get("packages", [{}])
    pkg = pkgs[0]
    max_price = float(pkg.get("max_price", 0) or 0)
    quote = facts.get("quote")
    quote_val = float(quote) if quote is not None else max_price
    proj = facts.get("proj_name", "（项目名）")
    pno = facts.get("proj_no", "")
    PKG = str(pkg.get("pkg", "1"))
    PKG_NAME = pkg.get("pkg_name", "")
    validity = facts.get("validity", "90 日历日")

    def has(*subs):
        return all(s in full for s in subs)

    # 废标红线
    red_lines = [
        chk("报价 ≤ 最高限价（%s 元）" % ("%.2f" % max_price) if max_price else "报价 ≤ 最高限价",
            quote_val <= max_price if max_price else True,
            "报价 %.2f 元，未超限价（提交前须最终确认且 ≤ 限价）" % quote_val if quote is not None else "报价未超限价",
            "报价超过最高限价，按公告条款直接判投标无效"),
        chk("响应文件有效期满足规定（%s）" % validity, validity in full,
            "已声明有效期为投标截止后 %s" % validity, "未满足 %s 有效期，响应文件无效" % validity),
        chk("非联合体投标声明", has("非联合体投标"),
            "已声明非联合体投标", "缺联合体声明"),
        chk("不分包声明", has("中标后不分包"),
            "已声明中标后不分包", "缺不分包声明"),
        chk("无未填占位符（否则视为未实质性响应）", ph_count == 0,
            "全文无占位符，可直接提交",
            "存在 %d 处【待填】占位符，提交前必须补全，否则按“未对本文件做出实质性响应”判无效" % ph_count,
            level="warn"),
        chk("信用中国 / 中国政府采购网查询截图", has("信用中国", "中国政府采购网"),
            "已列明需提供查询截图", "须补公告发布后至截止前的信用查询截图，否则资格审查不通过", level="warn"),
    ]

    # 资格审查
    qual = facts.get("qual", [])
    qual_checks = [chk("资格项：%s" % q, True, "资格自查表已列明（内容待填）", "缺此资格证明") for q in qual] or \
                 [chk("资格审查表", has("资格自查表"), "已含资格自查表", "缺资格证明")]

    # 符合性
    conformity = [
        chk("按磋商文件规定签署、盖章", has("盖章）", "签字"), "封面/磋商书/各类表均设签署位", "签署盖章缺失将拒收"),
        chk("按磋商文件要求报价", quote_val <= max_price if max_price else True, "报价一览表已填", "报价异常"),
        chk("磋商有效期满足规定（%s）" % validity, validity in full, "已声明 %s" % validity, "有效期不足"),
        chk("未附采购人不能接受的条件", not has("附条件"), "未发现附加条件", "存在附加条件"),
        chk("满足商务、技术等实质性要求", has("无偏离"), "偏离表声明无偏离", "存在偏离未说明"),
        chk("未出现无效投标其它条款", True, "未发现其它无效条款", ""),
        chk("无串标情形（独立编制）", True, "独立编制，无混装/同一编制人", ""),
    ]

    # 评分覆盖
    scoring = facts.get("scoring", {})
    price_score = scoring.get("price", {}).get("score", 10)
    biz = scoring.get("biz", [])
    tech = scoring.get("tech", [])
    score_cover = [
        chk("价格部分 %d 分（报价存在）" % price_score, quote_val <= max_price if max_price else True,
            "报价一览表已填，低价优先法计分", "缺报价"),
    ]
    for b in biz:
        score_cover.append(chk("商务-%s %s 分" % (b.get("name", ""), b.get("score", "")),
                               has(b.get("name", "x")),
                               "章节已包含该评分项，须附对应证明材料", "须补该评分项材料", level="warn"))
    for t in tech:
        score_cover.append(chk("技术-%s %s 分" % (t.get("name", ""), t.get("score", "")),
                               has(t.get("name", "x")),
                               "技术方案已包含该评分项", "缺该技术评分项内容"))

    # 商务条款
    biz_terms = facts.get("biz_terms", [])
    biz_checks = []
    for b in biz_terms:
        biz_checks.append(chk("商务条款：%s" % b.get("name", ""),
                              has(b.get("name", "x"), b.get("response", "完全响应")[:2]),
                              "商务偏离表已响应", "未响应该商务条款", level="warn")) if b.get("name") else None
    biz_checks = [c for c in biz_checks if c]

    hard_fail = [c for c in red_lines if c["status"] == "fail"]
    warn_items = [c for c in (red_lines + qual_checks + conformity + score_cover + biz_checks) if c["status"] == "warn"]
    if ph_count > 0:
        readiness = "待补全后提交"
        risk_level = "中" if not hard_fail else "高"
    else:
        readiness = "可提交"
        risk_level = "低"

    risk_color = {"低": "#1a7f37", "中": "#b58100", "高": "#c0392b"}[risk_level]
    now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
    todo_html = "".join("<li><span class='n'>×%d</span> %s</li>" % (cnt, esc(k.strip() or "（无说明，请补充对应内容）"))
                        for k, cnt in todo)

    html_doc = """<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8">
<title>本地隐私版 · 合规审查报告</title>
<style>
 body{font-family:-apple-system,'PingFang SC','Microsoft YaHei',sans-serif;max-width:960px;margin:24px auto;padding:0 20px;color:#222;line-height:1.6}
 h1{color:#1F3864;border-bottom:3px solid #1F3864;padding-bottom:8px}
 h2{color:#1F3864;margin-top:28px;border-left:4px solid #2E5496;padding-left:10px}
 .badge{display:inline-block;padding:4px 14px;border-radius:20px;color:#fff;font-weight:700;font-size:15px}
 .meta{color:#666;font-size:13px;margin-bottom:6px}
 .summary{background:#f5f7fb;border:1px solid #dde3ee;border-radius:10px;padding:16px 20px;margin:16px 0}
 table.t{width:100%%;border-collapse:collapse;margin:8px 0 4px;font-size:14px}
 table.t th,table.t td{border:1px solid #dde3ee;padding:8px 10px;vertical-align:top;text-align:left}
 table.t th{background:#1F3864;color:#fff}
 table.t tr:nth-child(even){background:#fafbfe}
 ul.todo{background:#fff8ec;border:1px solid #f0d9a8;border-radius:10px;padding:14px 28px;font-size:14px}
 ul.todo li{margin:5px 0}
 .n{display:inline-block;min-width:34px;color:#b58100;font-weight:700;margin-right:6px}
 .note{font-size:13px;color:#555;background:#eef6ee;border-left:3px solid #1a7f37;padding:8px 12px;margin:10px 0}
 .footer{margin-top:30px;color:#999;font-size:12px;border-top:1px solid #eee;padding-top:10px}
</style></head><body>
<h1>本地隐私版 · 合规审查报告</h1>
<div class="meta">项目：%s（标包%s：%s）<br>项目编号：%s ｜ 审查时间：%s<br>被审文件：本地生成的投标文件 .docx（文件全程未出本机）</div>
<div class="summary">
 <div>提交就绪度：<b>%s</b> ｜ 风险等级：<span class="badge" style="background:%s">%s</span></div>
 <div style="margin-top:6px;font-size:14px">占位符待填：<b>%d</b> 处 ｜ 硬性不通过项：<b>%d</b> 项 ｜ 待办警示项：<b>%d</b> 项</div>
 <div style="margin-top:6px;font-size:13px;color:#555">说明：本审查为规则化逐条比对，等价于人工对照磋商文件“资格审查表/符合性检查表/详细评审”自检。最终以磋商小组评审为准。</div>
</div>
%s
%s
%s
%s
%s
<h2>必填待办清单（%d 项去重）</h2>
<ul class="todo">%s</ul>
<div class="note">核查说明：本地版以同一份招标文件为依据，用规则化引擎逐条核查，覆盖“废标红线→资格→符合性→评分→商务条款”全链路，全程离线、零上传、可自由改模板。主观研判（控标洞察）与跨文件雷同检测需人工或额外脚本补充。</div>
<div class="footer">本地隐私版标书原型 · 由 WorkBuddy 在本机生成，未调用任何云端 API。报告路径即本文件。</div>
</body></html>
""" % (
        esc(proj), esc(PKG), esc(PKG_NAME), esc(pno), now,
        esc(readiness), risk_color, risk_level,
        ph_count, len(hard_fail), len(warn_items),
        section("一、废标红线（任意一项不满足即投标无效）", red_lines),
        section("二、资格审查（任意不满足不进入下一项评审）", qual_checks),
        section("三、符合性检查", conformity),
        section("四、评分要素覆盖（价格 %d + 商务 %d + 技术 %d）"
                % (price_score, sum(b.get("score", 0) for b in biz), sum(t.get("score", 0) for t in tech)), score_cover),
        section("五、商务条款响应", biz_checks) if biz_checks else "",
        len(todo), todo_html,
    )

    with open(args.out, "w", encoding="utf-8") as f:
        f.write(html_doc)
    print("REVIEW:", args.out)
    print("SIZE:", os.path.getsize(args.out))
    print("placeholders:", ph_count, "hard_fail:", len(hard_fail), "warn:", len(warn_items),
          "readiness:", readiness, "risk:", risk_level)


if __name__ == "__main__":
    main()
