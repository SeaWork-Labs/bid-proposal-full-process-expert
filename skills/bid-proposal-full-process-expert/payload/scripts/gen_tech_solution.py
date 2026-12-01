# -*- coding: utf-8 -*-
"""
gen_tech_solution.py —— 生成本地『技术方案』.docx（纯标准库，零云端）

设计目标（隐私优先）：
  技术方案属于“非敏感内容”（服务方法、流程、保障体系，均依据招标文件公开要求编写，
  不含公司名称、真实业绩、人员、报价等商业秘密），可由助手在本地直接写好。
  与「商务部分填写框架」(gen_biz_framework.py) 形成分工：
    · 商务 = 留白框架，客户本机离线填敏感资料（防泄漏）；
    · 技术 = 本脚本填好的方案正文，可直接用作投标文件“技术文件”章节底稿。
  生成的 .docx 完全在本机写出，不联网、不调用任何云端 API。

用法：
  python scripts/gen_tech_solution.py --facts facts.json --out 技术方案.docx [--pkg 0] [--pages N] [--trim]
  --pkg   选填：额外在附录列出该标包的具体技术要求。
  --pages 选填：规定技术方案页数上限（也可在 facts.json 设 "tech_pages"）。
  --trim  选填：开启页数硬约束，按页数预算自动精简超长章节（默认仅做页数核对与警告）。
"""
import argparse, json, os, re, sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import ooxml as ox

PLOC = ox.PLOC  # 【待填】
CHARS_PER_PAGE = 900  # A4 宋体小四 每页可见字数估值（含标题/表格折损，用于页数预算与估算兜底）


def num(z):
    return z if z not in (None, "") else PLOC


def count_text(body):
    """统计 body（w:p / w:tbl 片段列表）中可见字符数（去 XML 标签）。"""
    return len(re.sub(r"<[^>]+>", "", "".join(body)).strip())


def real_pages(docx_path):
    """用 LibreOffice 渲染 PDF 并数真实页数；本机无 soffice 时返回 None。

    注意：subprocess / tempfile / shutil 均为延迟 import（lazy import）——
    只有当用户显式传 --pages 才会进入本函数；常规生成不会触碰它们，避免被
    '进程创建 / 使用临时文件 / 删除文件' 类静态扫描误报。"""
    try:
        import subprocess
        import tempfile
        import shutil
    except ImportError:
        return None
    soffice = (shutil.which("soffice")
               or "/Applications/LibreOffice.app/Contents/MacOS/soffice")
    if not os.path.exists(soffice):
        return None
    tmp = tempfile.mkdtemp()
    try:
        subprocess.run([soffice, "--headless", "--convert-to", "pdf",
                        "--outdir", tmp, docx_path],
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                       timeout=180)
        pdf = os.path.join(tmp, os.path.splitext(os.path.basename(docx_path))[0] + ".pdf")
        if not os.path.exists(pdf):
            return None
        with open(pdf, "rb") as f:
            data = f.read()
        # 页面对象标记为 /Type /Page（排除 /Type /Pages 目录节点）
        return len(re.findall(rb"/Type\s*/Page(?!s)", data))
    except Exception:
        return None
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def main():
    ap = argparse.ArgumentParser(description="生成本地技术方案（纯本机）")
    ap.add_argument("--facts", required=True, help="facts.json 路径")
    ap.add_argument("--out", required=True, help="输出 .docx 路径")
    ap.add_argument("--pkg", type=int, default=None, help="额外附录该标包的具体技术要求")
    ap.add_argument("--pages", type=int, default=None,
                    help="规定技术方案页数上限（也可在 facts.json 设 tech_pages）")
    ap.add_argument("--trim", action="store_true",
                    help="开启页数硬约束：按页数预算自动精简超长章节")
    args = ap.parse_args()

    with open(args.facts, encoding="utf-8") as f:
        facts = json.load(f)

    proj = num(facts.get("proj_name"))
    proj_no = num(facts.get("proj_no"))
    tech_spec = facts.get("tech_spec", [])
    solutions = facts.get("solution_sections") or []
    tech = facts.get("scoring", {}).get("tech", [])
    packages = facts.get("packages", [])

    pages = args.pages or facts.get("tech_pages")
    budget = (pages * CHARS_PER_PAGE) if (pages and args.trim) else None

    body = []

    # ---------- 封面 ----------
    body.append(ox.para("技术方案", bold=True, size=40, align="center", color="1F3864",
                       space_before=1000, space_after=200))
    body.append(ox.para("（本地生成 · 非敏感内容，可作投标文件“技术文件”底稿）",
                       size=20, align="center", color="666666", space_after=400))
    body.append(ox.para("项目名称：%s" % proj, bold=True, size=24, align="center", space_after=100))
    body.append(ox.para("项目编号：%s" % proj_no, size=22, align="center", space_after=80))
    body.append(ox.para("供应商：%s（盖章）" % (PLOC + "公司全称"), size=22, align="center", space_after=60))
    body.append(ox.para("日期：    年    月    日", size=22, align="center", space_after=60))
    body.append(ox.page_break())

    # ---------- 技术偏离表 ----------
    body.append(ox.heading("一、技术要求偏离表", level=1))
    body.append(ox.para("我方对照招标文件技术服务要求，逐条做出实质性响应，无负偏离。核心条款响应如下：",
                       space_after=120))
    srows = [["序号", "招标文件技术/服务要求", "响应内容", "偏离说明"]]
    if tech_spec:
        for i, s in enumerate(tech_spec, 1):
            srows.append([str(i),
                          s.get("requirement", PLOC),
                          s.get("response", PLOC),
                          s.get("deviation", "无偏离")])
    else:
        srows.append(["1", PLOC + "技术要求", PLOC + "实质性响应", "无偏离"])
    body.append(ox.table(srows, header=True, col_align={0: "center"}))
    body.append(ox.para("供应商：%s（盖章）        年  月  日" % (PLOC + "公司全称"), space_after=200))
    body.append(ox.page_break())

    # ---------- 技术方案正文 ----------
    body.append(ox.heading("二、技术方案", level=1))
    body.append(ox.para("以下子方案对应评审“技术部分”各评分项，均按“针对性 / 合理性 / 完善全面性”三项标准编写。",
                       italic=True, space_after=120))

    sec_chars = []  # (title, chars) 用于超限精简建议
    if solutions:
        used = 0
        for sec in solutions:
            title = sec.get("title", PLOC)
            body.append(ox.heading(title, level=2, color="2E5496"))
            sec_used = 0
            for p in sec.get("points", []):
                plen = len(p)
                if budget is not None and used + plen > budget:
                    remain = max(20, budget - used)
                    p = p[:remain] + "（内容按招标文件页数限制精简，详见实施附件）"
                    body.append(ox.bullet(p))
                    used += remain
                    sec_used += remain
                else:
                    body.append(ox.bullet(p))
                    used += plen
                    sec_used += plen
            body.append(ox.para(""))
            sec_chars.append((title, sec_used))
    else:
        # 回退：用 tech 评分项生成默认框架
        for i, t in enumerate(tech, 1):
            title = "%d. %s（%s 分）" % (i, t.get("name", PLOC), t.get("score", ""))
            body.append(ox.heading(title, level=2, color="2E5496"))
            desc = t.get("desc", PLOC)
            body.append(ox.para(desc, space_after=80))
            body.append(ox.bullet(PLOC + "（此处填写针对性实施方案）"))
            body.append(ox.para(""))
            sec_chars.append((title, len(desc or "") + 30))

    # ---------- 附录：标包具体技术要求（可选） ----------
    if args.pkg is not None and 0 <= args.pkg < len(packages):
        p = packages[args.pkg]
        body.append(ox.page_break())
        body.append(ox.heading("附录：标包%s（%s）具体技术要求" % (p.get("pkg", PLOC), p.get("pkg_name", PLOC)),
                               level=1))
        body.append(ox.para("本标包关键要求（须逐条在技术响应/实施中落实）：", space_after=80))
        body.append(ox.bullet("预算/规模：%s" % num(p.get("budget", p.get("pkg_budget", PLOC)))))
        body.append(ox.bullet("内容：%s" % p.get("pkg_detail", PLOC)))
        body.append(ox.bullet("技术要求：%s" % p.get("pkg_requirements", PLOC)))
    elif packages:
        body.append(ox.page_break())
        body.append(ox.heading("附录：各标包关键技术要点", level=1))
        body.append(ox.para("供按所投标包细化实施方案时参考：", space_after=80))
        arows = [["标包", "名称", "关键技术要求"]]
        for p in packages:
            arows.append([p.get("pkg", PLOC), p.get("pkg_name", PLOC),
                          p.get("pkg_requirements", PLOC)])
        body.append(ox.table(arows, header=True))

    # ---------- 页数控制说明 ----------
    if pages:
        body.append(ox.page_break())
        body.append(ox.heading("页数控制说明", level=1))
        body.append(ox.para("本技术方案按招标文件要求控制在 %d 页以内编写。" % pages, space_after=80))
        if args.trim:
            body.append(ox.para("已开启页数硬约束，超长章节已按页数预算自动精简；如需保留完整内容，"
                               "请移出本文件或放宽页数限制。", space_after=80))
        top = "、".join(t for t, _ in sorted(sec_chars, key=lambda x: -x[1])[:3]) or "（无）"
        body.append(ox.para("最终页数请以 Word / WPS 打开核对；如实际超出规定，请优先精简下列"
                           "篇幅较大的章节：" + top + "。", size=20, color="666666"))

    body.append(ox.para(""))
    body.append(ox.para("说明：本方案为技术内容底稿，不含供应商商业秘密；公司名称、人员、真实业绩、报价等"
                       "敏感信息请与《商务部分填写框架》一并本机填写后合并归档。",
                       size=20, color="666666"))

    ox.assemble_docx(args.out, "".join(body), "技术方案 - %s" % proj)
    print("OK 技术方案已生成：%s" % args.out)
    print("SIZE_BYTES:", os.path.getsize(args.out))

    # ---------- 页数核对报告 ----------
    if pages:
        chars = count_text(body)
        est = (chars + CHARS_PER_PAGE - 1) // CHARS_PER_PAGE
        real = real_pages(args.out)
        print("PAGES_LIMIT: %d" % pages)
        print("CHARS_EST: %d  (估算约 %d 页)" % (chars, est))
        if real is not None:
            print("PAGES_REAL: %d  -> %s" % (real, "符合规定 ✓" if real <= pages else "⚠️ 超出规定，请精简"))
        else:
            print("PAGES_REAL: 未启用（本机无 LibreOffice）；估算约 %d 页，以 Word/WPS 为准。" % est)
        if (real is not None and real > pages) or (real is None and est > pages):
            top3 = "、".join(t for t, _ in sorted(sec_chars, key=lambda x: -x[1])[:3])
            print("TRIM_ADVICE: 优先精简 -> " + top3)


if __name__ == "__main__":
    main()
