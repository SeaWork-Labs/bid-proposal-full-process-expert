# -*- coding: utf-8 -*-
"""
interpret_html.py —— 本地隐私版 · 解读报告渲染（纯标准库）
用法：python interpret_html.py --facts interpret.json --out 解读报告.html
interpret.json 由助手读完招标文件、逐页精读后产出（8 维度 + 控标洞察）。
本脚本仅负责把结构化结果渲染为自包含 HTML，不联网、不出本机。
"""
import json, sys, os, html, datetime

DIMS = [
    ("proj_info", "项目信息"),
    ("qual", "合标项（资格要求）"),
    ("red_lines", "废标红线"),
    ("scoring", "评分标准"),
    ("key_reqs", "关键要求"),
    ("biz_terms", "商务条款"),
    ("quote_reqs", "报价要求"),
    ("background", "采购背景"),
]


def esc(s):
    return html.escape(str(s))


def block(title, items):
    if not items:
        return ""
    rows = []
    for it in items:
        if isinstance(it, dict):
            k = esc(it.get("k", it.get("name", "")))
            v = esc(it.get("v", it.get("value", "")))
            rows.append("<tr><td style='width:30%%'>%s</td><td>%s</td></tr>" % (k, v))
        else:
            rows.append("<tr><td colspan='2'>%s</td></tr>" % esc(it))
    return "<h2>%s</h2><table class='t'>%s</table>" % (esc(title), "".join(rows))


def main():
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("--facts", required=True)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()
    with open(args.facts, encoding="utf-8") as f:
        d = json.load(f)

    proj = d.get("proj_name", "（项目名）")
    pno = d.get("proj_no", "")
    now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")

    insight = d.get("insight", {})
    advice = insight.get("advice", "")
    risk = insight.get("risk", "")
    confidence = insight.get("confidence", "")
    signals = insight.get("signals", [])

    parts = []
    for key, title in DIMS:
        parts.append(block(title, d.get(key, [])))

    insight_html = ""
    if advice or risk or signals:
        insight_html = "<h2>控标洞察</h2><div class='insight'>"
        if advice:
            insight_html += "<p><b>参与建议：</b>%s</p>" % esc(advice)
        if risk:
            insight_html += "<p><b>控标风险：</b>%s</p>" % esc(risk)
        if confidence:
            insight_html += "<p><b>置信度：</b>%s</p>" % esc(confidence)
        if signals:
            insight_html += "<p><b>控标信号：</b></p><ul>%s</ul>" % "".join(
                "<li>%s</li>" % esc(s) for s in signals)
        insight_html += "</div>"

    html_doc = """<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8">
<title>本地隐私版 · 智能解读报告</title>
<style>
 body{font-family:-apple-system,'PingFang SC','Microsoft YaHei',sans-serif;max-width:920px;margin:24px auto;padding:0 20px;color:#222;line-height:1.6}
 h1{color:#1F3864;border-bottom:3px solid #1F3864;padding-bottom:8px}
 h2{color:#1F3864;margin-top:26px;border-left:4px solid #2E5496;padding-left:10px}
 .meta{color:#666;font-size:13px}
 table.t{width:100%%;border-collapse:collapse;margin:8px 0;font-size:14px}
 table.t th,table.t td{border:1px solid #dde3ee;padding:8px 10px;vertical-align:top;text-align:left}
 table.t tr:nth-child(even){background:#fafbfe}
 .insight{background:#f5f7fb;border:1px solid #dde3ee;border-radius:10px;padding:14px 18px}
 .footer{margin-top:30px;color:#999;font-size:12px;border-top:1px solid #eee;padding-top:10px}
</style></head><body>
<h1>本地隐私版 · 智能解读报告</h1>
<div class="meta">项目：%s<br>项目编号：%s ｜ 解读时间：%s ｜ 文件全程未出本机</div>
%s
%s
<div class="footer">本地隐私版标书原型 · 由 WorkBuddy 在本机生成，未调用任何云端 API。</div>
</body></html>""" % (esc(proj), esc(pno), now, "".join(parts), insight_html)

    with open(args.out, "w", encoding="utf-8") as f:
        f.write(html_doc)
    print("INTERPRET:", args.out)
    print("SIZE:", os.path.getsize(args.out))


if __name__ == "__main__":
    main()
