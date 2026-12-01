# -*- coding: utf-8 -*-
"""
gen_biz_framework.py —— 生成本地『商务部分填写框架』.docx（纯标准库，零云端）

设计目标（隐私优先）：
  只依据招标文件要求(facts.json)列出“供应商需要准备 / 填写的商务材料与空表”，
  **不写入任何供应商敏感数据**（公司名、业绩、人员、报价底稿等一律留空待本机手填）。
  生成的框架下载后完全离线填写，与 AI 推理流脱钩，避免商务资料外泄。

用法：
  python scripts/gen_biz_framework.py --facts facts.json --out 商务部分填写框架.docx [--pkg 0]
"""
import argparse, json, os, sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import ooxml as ox

PLOC = ox.PLOC  # 【待填】


def num(z):
    return z if z not in (None, "") else PLOC


def main():
    ap = argparse.ArgumentParser(description="生成本地商务部分填写框架（纯本机）")
    ap.add_argument("--facts", required=True, help="facts.json 路径")
    ap.add_argument("--out", required=True, help="输出 .docx 路径")
    ap.add_argument("--pkg", type=int, default=None,
                    help="仅列该标包(0基索引)；省略则列出全部标包")
    args = ap.parse_args()

    with open(args.facts, encoding="utf-8") as f:
        facts = json.load(f)

    proj = num(facts.get("proj_name"))
    proj_no = num(facts.get("proj_no"))
    pkg_list = facts.get("packages", [])
    if args.pkg is not None:
        pkg_list = [p for i, p in enumerate(pkg_list) if i == args.pkg] or pkg_list
    biz = facts.get("scoring", {}).get("biz", [])
    qual = facts.get("qual", [])
    specific_qual = facts.get("specific_qual", "无")
    biz_terms = facts.get("biz_terms", [])
    custom = facts.get("biz_framework", {}) or {}

    # 推断业绩 / 人员打分项
    perf = next((b for b in biz if "业绩" in b.get("name", "")), None)
    staff = next((b for b in biz if ("人员" in b.get("name", "") or "团队" in b.get("name", ""))), None)

    perf_rows = custom.get("perf_rows") or (max(3, min(8, int((perf or {}).get("score", 30) / 5))) if perf else 3)
    staff_rows = custom.get("staff_rows") or (max(6, min(10, int((staff or {}).get("score", 10)) + 4)) if staff else 6)

    body = []

    # ============ 封面 / 隐私声明 ============
    body.append(ox.heading("商务部分填写框架（本地离线填写）", level=1))
    body.append(ox.para("项目名称：%s" % proj, bold=True, size=22))
    body.append(ox.para("项目编号：%s" % proj_no, size=22))
    body.append(ox.para(""))
    body.append(ox.rich_para([
        ox.run("🔒 隐私说明：", bold=True, color="C0504D"),
        ox.run("本框架仅依据招标文件要求列出“需准备的商务材料与填写空表”，"
               "不含任何供应商敏感数据（公司信息、业绩、人员、报价底稿等均为空白待填）。"
               "请在本机离线填写后归档，切勿上传至任何云端。", color="333333"),
    ]))
    body.append(ox.para("填报方式：直接在下方各表格的【待填】处填写并保存；方框 □ 处用 ✔ 标记。"
                        "填妥后可作为投标商务文件的底稿，与本 skill 生成的投标文件(.docx)配套使用。",
               size=20, color="333333"))
    body.append(ox.page_break())

    # ============ 一、供应商基本信息（空表） ============
    body.append(ox.heading("一、供应商基本信息", level=2))
    body.append(ox.para("（以下为资格审查所需基本工商信息，请据实填写）", size=20, color="666666"))
    info_rows = [["项目", "内容"]]
    for label in ["公司名称（全称）", "统一社会信用代码", "法定代表人", "注册地址",
                  "联系电话 / 邮箱", "成立日期", "注册资本（万元）", "企业类型",
                  "开户银行及账号"]:
        info_rows.append([label, PLOC])
    body.append(ox.table(info_rows, header=True))

    # ============ 二、资格审查材料清单 ============
    body.append(ox.heading("二、资格审查材料清单", level=2))
    body.append(ox.para("逐条核对招标文件“供应商资格条件”，在“是否具备”处打 ✔，并准备对应证明材料。",
               size=20, color="666666"))
    qrows = [["序号", "资格要求（招标文件）", "是否具备(□)", "需提供材料（建议）", "备注"]]
    sugg = {
        "独立承担民事责任": "营业执照 / 事业单位法人证书副本复印件",
        "健全的财务会计": "2025 年度审计报告 或 基本户开户银行资信证明",
        "履行合同所必需": "设备清单 / 专业技术人员证书复印件",
        "税收": "近 12 个月纳税凭据（或免税证明）",
        "社会保障资金": "近 12 个月社保缴纳凭证（或免缴证明）",
        "重大违法": "参加采购活动前 3 年无重大违法记录书面声明",
        "其他条件": "相关行政许可 / 资质证书（如适用）",
    }
    for i, q in enumerate(qual, 1):
        hint = PLOC
        for k, v in sugg.items():
            if k in q:
                hint = v
                break
        qrows.append([str(i), q, "□", hint, PLOC])
    if specific_qual and specific_qual != "无":
        qrows.append([str(len(qual) + 1), "特定资格要求：%s" % specific_qual, "□", PLOC, PLOC])
    body.append(ox.table(qrows, header=True))
    body.append(ox.para("说明：如招标文件另有专项资质（如清洗/消杀/白蚁防治许可、人员上岗证等），请自行增行补充。",
               size=20, color="666666"))

    # ============ 三、类似业绩填写框架 ============
    body.append(ox.heading("三、类似业绩填写框架", level=2))
    if perf:
        body.append(ox.para("评分项：%s，%s 分。%s" % (perf.get("name", "类似业绩"),
                     perf.get("score", ""), perf.get("desc", "")), bold=True, size=20))
    else:
        body.append(ox.para("（招标文件未列明业绩打分项；下方为通用业绩留档表，供资格审查佐证使用）",
                   size=20, color="666666"))
    perf_rows_data = [["序号", "项目名称", "甲方（采购人）", "合同签订时间", "合同金额(元)", "服务内容/范围", "证明材料"]]
    for i in range(1, perf_rows + 1):
        perf_rows_data.append([str(i), PLOC, PLOC, PLOC, PLOC, PLOC, PLOC])
    body.append(ox.table(perf_rows_data, header=True))
    body.append(ox.para("建议：每类业绩附合同关键页 + 验收/履约证明复印件，按上表顺序编号装订。",
               size=20, color="666666"))

    # ============ 四、拟派项目人员填写框架 ============
    body.append(ox.heading("四、拟派项目人员填写框架", level=2))
    if staff:
        body.append(ox.para("评分项：%s，%s 分。%s" % (staff.get("name", "拟派人员"),
                     staff.get("score", ""), staff.get("desc", "")), bold=True, size=20))
    else:
        body.append(ox.para("（招标文件未列明人员打分项；下方为通用项目团队留档表）",
                   size=20, color="666666"))
    staff_rows_data = [["序号", "姓名", "拟任职务", "资质/证书名称", "证书编号", "从业年限", "备注"]]
    for i in range(1, staff_rows + 1):
        staff_rows_data.append([str(i), PLOC, PLOC, PLOC, PLOC, PLOC, PLOC])
    body.append(ox.table(staff_rows_data, header=True))
    body.append(ox.para("提示：人员证书、身份证、社保缴纳证明等复印件请与本表一并归档，供资格审查与打分佐证。",
               size=20, color="666666"))

    # ============ 五、商务条款响应与偏离表（空表） ============
    body.append(ox.heading("五、商务条款响应与偏离表（空表）", level=2))
    body.append(ox.para("“招标文件要求”列已据招标文件预填；请在“供应商响应 / 偏离 / 说明”列本机填写。",
               size=20, color="666666"))
    dev_rows = [["序号", "招标文件商务条款", "招标文件要求", "供应商响应", "偏离(无/正/负)", "说明"]]
    if biz_terms:
        for i, t in enumerate(biz_terms, 1):
            req = t.get("requirement", PLOC)
            dev_rows.append([str(i), t.get("name", PLOC), req, PLOC, PLOC, PLOC])
    else:
        for i, name in enumerate(["服务期", "履约保函/保证金", "代理服务费", "付款方式", "其他商务条款"], 1):
            dev_rows.append([str(i), name, PLOC, PLOC, PLOC, PLOC])
    body.append(ox.table(dev_rows, header=True))

    # ============ 六、报价填写框架 ============
    body.append(ox.heading("六、报价填写框架", level=2))
    fee_mode = facts.get("fee_mode")
    if fee_mode:
        body.append(ox.rich_para([
            ox.run("报价方式：", bold=True, color="C0504D"),
            ox.run(fee_mode, color="333333"),
        ]))
    body.append(ox.para("（报价属核心商务机密，请务必仅在本机填写，勿经任何 AI / 云端流转）",
               size=20, color="C0504D"))
    qrows2 = [["标包", "标包名称", "最高限价(元)", "我的报价(元)", "报价说明"]]
    if pkg_list:
        for p in pkg_list:
            mp = p.get("max_price", p.get("budget", PLOC))
            qrows2.append([p.get("pkg", PLOC), p.get("pkg_name", PLOC), num(mp), PLOC, PLOC])
    else:
        qrows2.append([PLOC, PLOC, PLOC, PLOC, PLOC])
    body.append(ox.table(qrows2, header=True))

    # ============ 七、需随附的承诺 / 声明清单 ============
    body.append(ox.heading("七、需随附的承诺 / 声明清单", level=2))
    body.append(ox.para("勾选本项目需提交的书面承诺/声明，逐一准备盖章件：", size=20, color="666666"))
    declares = [
        "具有独立承担民事责任能力的承诺",
        "具有良好的商业信誉和健全财务会计制度的承诺",
        "具有履行合同所必需的设备和专业技术能力的承诺",
        "有依法缴纳税收和社会保障资金的良好记录的承诺",
        "参加采购活动前 3 年内无重大违法记录的书面声明",
        "未被列入失信被执行人 / 重大税收违法 / 政府采购严重失信名单的声明",
        "不联合体、不分包（如招标文件要求）的承诺",
        "报价不超最高限价的承诺",
        "招标文件要求的其他专项承诺（如服务质量、安全文明作业等）",
    ]
    for d in declares:
        body.append(ox.bullet(d, bold_lead="□ "))

    # ============ 八、填报完成自检清单 ============
    body.append(ox.heading("八、填报完成自检清单", level=2))
    checks = [
        "供应商基本信息已全部填写，与营业执照一致",
        "资格清单每项均已打 ✔ 并附对应证明材料",
        "类似业绩表已填妥，数量满足满分要求，佐证齐全",
        "拟派人员表已填妥，人数/证书满足评分要求",
        "商务偏离表“供应商响应/偏离/说明”已填，无负偏离漏报",
        "报价已填且未超最高限价，分项合计与总价一致",
        "各项承诺/声明已盖章签字",
        "所有材料按要求装订、编页码、密封",
    ]
    for c in checks:
        body.append(ox.bullet(c, bold_lead="□ "))

    ox.assemble_docx(args.out, "".join(body),
                     "商务部分填写框架 - %s" % proj)
    print("OK 商务部分填写框架已生成：%s" % args.out)


if __name__ == "__main__":
    main()
