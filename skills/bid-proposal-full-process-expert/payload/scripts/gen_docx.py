# -*- coding: utf-8 -*-
"""
gen_docx.py —— 本地隐私版 · 投标文件生成器（纯标准库，零外部依赖）
用法：python gen_docx.py --facts facts.json --out 投标文件.docx [--pkg 0]
facts.json 由助手读完招标文件后产出（schema 见 references/facts-schema.md）。
生成的 .docx 完全在本机写出，不联网、不调用任何云端 API。
"""
import json, os, sys, re
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import ooxml as O

PLOC = O.PLOC

def g(facts, key, default=""):
    return facts.get(key, default)

def build(facts, pkg_idx=0):
    pkgs = facts.get("packages", [{"pkg": "1", "pkg_name": "（未填写标包名）",
                                    "max_price": 0.0, "budget": 0.0}])
    if not pkgs:
        pkgs = [{"pkg": "1", "pkg_name": "（未填写标包名）", "max_price": 0.0, "budget": 0.0}]
    pkg = pkgs[min(pkg_idx, len(pkgs) - 1)]
    PKG = str(pkg.get("pkg", "1"))
    PKG_NAME = pkg.get("pkg_name", "（未填写标包名）")
    MAX = float(pkg.get("max_price", 0) or 0)
    BUDGET = float(pkg.get("budget", MAX) or MAX)
    quote = facts.get("quote")
    if quote is None:
        quote = "%.2f" % MAX if MAX else PLOC + "投标总价"
    else:
        quote = "%.2f" % float(quote)

    proj = g(facts, "proj_name", PLOC + "项目名称")
    pno = g(facts, "proj_no", PLOC + "项目编号")
    buyer = g(facts, "buyer", PLOC + "采购人")
    agent = g(facts, "agent", PLOC + "代理机构")
    deadline = g(facts, "deadline", PLOC + "投标截止时间")
    service_period = g(facts, "service_period", PLOC + "服务期")
    validity = g(facts, "validity", "90 日历日")
    proxy_fee = g(facts, "proxy_fee", PLOC + "代理服务费")
    perf = g(facts, "performance_guarantee", PLOC + "履约保函")
    payment = g(facts, "payment", PLOC + "付款方式")

    qual = facts.get("qual", [PLOC + "资格项%d" % i for i in range(1, 7)])
    scoring = facts.get("scoring", {})
    biz = scoring.get("biz", [])
    tech = scoring.get("tech", [])
    price_score = scoring.get("price", {}).get("score", 10)
    price_method = scoring.get("price", {}).get("method", "低价优先法，价格权值 10%")
    biz_terms = facts.get("biz_terms", [])
    tech_spec = facts.get("tech_spec", [])
    tech_points = facts.get("tech_points", [])
    solutions = facts.get("solution_sections")

    body = []

    # ---------- 封面 ----------
    body.append(O.para("响应文件", bold=True, size=44, align="center", color="1F3864",
                       space_before=1200, space_after=200))
    body.append(O.para("（正本）", bold=True, size=28, align="center", color="1F3864", space_after=600))
    body.append(O.para(proj, bold=True, size=26, align="center", space_after=120))
    body.append(O.para("标包 %s：%s" % (PKG, PKG_NAME), bold=True, size=24, align="center", space_after=120))
    body.append(O.para("项目编号：%s" % pno, size=24, align="center", space_after=800))
    body.append(O.para("采购人：%s" % buyer, size=22, align="center", space_after=80))
    body.append(O.para("采购代理机构：%s" % agent, size=22, align="center", space_after=80))
    body.append(O.para("供应商：%s" % (PLOC + "公司全称"), size=22, align="center", space_after=80))
    body.append(O.para("日期：    年    月    日", size=22, align="center", space_after=80))
    body.append(O.page_break())

    # ---------- 资格自查表 ----------
    body.append(O.heading("资格自查表"))
    qrows = [["序号", "资格要求", "须提供的资料", "响应文件对应页码"]]
    for i, q in enumerate(qual, 1):
        qrows.append([str(i), q, PLOC + "（对应证明材料）", "见商务文件" + PLOC])
    qrows += [
        ["6-1", "单位负责人为同一人或存在直接控股/管理关系的不同供应商不得同投", "在《磋商书》中声明", "见一（一）"],
        ["6-2", "为本项目提供过整体设计/规范编制/项目管理/监理/检测等服务的不得再参加", "在《磋商书》中声明", "见一（一）"],
        ["6-3", "未被列入失信被执行人、重大税收违法、政府采购严重失信名单", "信用中国+中国政府采购网截图", "见商务文件" + PLOC],
        ["6-4", "不接受联合体、不允许中标后分包", "书面承诺及声明", "见商务文件（二）"],
        ["6-5", "特定资格要求", g(facts, "specific_qual", "无"), "—"],
    ]
    body.append(O.table(qrows, col_align={0: "center", 3: "center"}))
    body.append(O.page_break())

    # ---------- 评标导航表 ----------
    body.append(O.heading("评标导航表"))
    body.append(O.para("为方便评委评标，将评分标准与响应情况对应页码列示如下：", space_after=120))
    nrows = [["评审项目", "评分项", "分值", "评分标准（摘要）", "供应商响应", "对应页码"]]
    nrows.append(["报价部分", "磋商报价", str(price_score), price_method, "报价 %s 元" % quote, "见二、报价一览表"])
    for b in biz:
        nrows.append(["商务部分", b.get("name", PLOC), str(b.get("score", "")),
                      b.get("desc", ""), PLOC + "（见对应章节）", "见三（四）（五）"])
    for t in tech:
        nrows.append(["技术部分", t.get("name", PLOC), str(t.get("score", "")),
                      t.get("desc", ""), "见四（二）技术方案", "P" + PLOC])
    body.append(O.table(nrows, col_align={2: "center"}))
    body.append(O.page_break())

    # ---------- 一、磋商书及附件 ----------
    body.append(O.heading("一、磋商书及附件"))
    body.append(O.heading("（一）磋商书", level=2))
    body.append(O.rich_para([O.run("致："), O.run(buyer + "、" + agent, bold=True)]))
    body.append(O.para("根据贵方 %s（项目编号：%s）竞争性磋商邀请，签字代表 %s（职务：%s）经正式授权并代表供应商 %s（地址：%s）提交下述文件正本一份及副本贰份："
                       % (proj + " 标包%s" % PKG, pno, PLOC + "授权代表姓名", PLOC + "职务",
                          PLOC + "公司全称", PLOC + "公司地址"), space_after=80))
    for t in ["投标函及报价文件；", "资格证明文件；", "商务文件；", "技术文件；", "落实政府采购政策相关证明文件。"]:
        body.append(O.bullet(t))
    body.append(O.para("根据此函，签字代表宣布同意如下：", space_after=80))
    body.append(O.bullet("所附报价表中规定的投标总价为人民币（大写）%s（￥%s 元）。" % (PLOC + "金额大写", quote)))
    body.append(O.bullet("我方接受本磋商文件合同书格式及合同条款，并将按磋商文件规定履行合同责任和义务。"))
    body.append(O.bullet("我方已详细审查全部磋商文件，包括补遗书（如有），完全理解并放弃对不明及误解的权力。"))
    body.append(O.bullet("本投标有效期为投标截止日期后 %s。" % validity))
    body.append(O.bullet("我方同意提供贵方要求的与投标有关的一切数据或资料，理解贵方不一定接受最低价投标。"))
    body.append(O.bullet("本项目由成交人支付招标代理服务费，我方同意按前附表规定向采购代理机构支付。"))
    body.append(O.para("重要声明：", bold=True, space_after=60))
    body.append(O.bullet("与我方单位负责人为同一人的其他单位：□无；□有（%s）。" % PLOC))
    body.append(O.bullet("与我方存在直接控股、管理关系的其他单位：□无；□有（%s）。" % PLOC))
    body.append(O.bullet("参与本项目前是否提供过整体设计/规范编制/项目管理/监理/检测等服务：□无；□有（%s）。" % PLOC))
    body.append(O.bullet("我方在本响应文件中所提供的全部资料均真实有效，承诺对其真实性负责并承担相应后果。"))
    body.append(O.para("与我方有关的一切正式往来函件请发往：", space_after=60))
    body.append(O.table([
        ["地址", PLOC, "电话", PLOC],
        ["传真", PLOC, "电子函件", PLOC],
        ["投标人名称", PLOC + "（盖章）", "授权代表签字", PLOC],
        ["日期", "    年  月  日", "", ""],
    ]))
    body.append(O.page_break())

    body.append(O.heading("（二）法定代表人身份证明", level=2))
    body.append(O.table([
        ["供应商名称", PLOC, "单位性质", PLOC],
        ["地址", PLOC, "成立时间", PLOC],
        ["经营期限", PLOC, "", ""],
        ["姓名", PLOC, "性别", PLOC],
        ["年龄", PLOC, "职务", PLOC],
        ["说明", "系 %s 的法定代表人。特此证明。" % (PLOC + "公司全称"), "", ""],
        ["供应商名称", PLOC + "（盖章）", "日期", "    年  月  日"],
    ]))
    body.append(O.para("附：法定代表人身份证复印件", italic=True, space_after=120))
    body.append(O.page_break())

    body.append(O.heading("（三）法定代表人授权书", level=2))
    body.append(O.para("本人 %s 系 %s 的法定代表人，现委托 %s 为我方代理人。代理人根据授权，以我方名义签署、澄清、说明、补正、递交、撤回、修改 %s 响应文件、签订合同和处理有关事宜，其法律后果由我方承担。"
                       % (PLOC + "法定代表人姓名", PLOC + "公司全称", PLOC + "代理人姓名",
                          proj + " 标包%s" % PKG), space_after=80))
    body.append(O.bullet("委托期限：%s。" % validity))
    body.append(O.bullet("代理人无转委托权。"))
    body.append(O.table([
        ["供应商", PLOC + "（盖单位章）", "法定代表人", PLOC + "（签字或盖章）"],
        ["身份证号码", PLOC, "委托代理人", PLOC + "（签字）"],
        ["日期", "    年  月  日", "", ""],
    ]))
    body.append(O.para("附：法定代表人身份证明、授权代表人身份证复印件", italic=True, space_after=120))
    body.append(O.page_break())

    # ---------- 二、报价一览表 ----------
    body.append(O.heading("二、报价一览表"))
    body.append(O.para("项目名称：%s    项目编号：%s    货币单位：人民币" % (proj, pno), space_after=80))
    body.append(O.table([
        ["标包号", "磋商报价（元）", "服务期", "备注"],
        ["%s（%s）" % (PKG, PKG_NAME), quote, service_period, "可续签，最长不超过三年"],
    ], col_align={1: "center"}, header=True))
    body.append(O.para("供应商名称：%s（盖章）        日期：    年  月  日" % PLOC, space_after=200))
    body.append(O.heading("分项报价表", level=2))
    body.append(O.para("（包干价，包含完成本标包全部内容的所有费用；格式自拟，以下为示例结构）", italic=True, space_after=80))
    body.append(O.table([
        ["序号", "分项内容", "单位", "数量", "单价（元）", "合价（元）", "备注"],
        ["1", PLOC + "分项一", "项", PLOC, PLOC, PLOC, PLOC],
        ["2", PLOC + "分项二", "项", PLOC, PLOC, PLOC, PLOC],
        ["3", PLOC + "人工、设备、管理、税费", "项", "1", PLOC, PLOC, "包干"],
        ["", "合计", "", "", "", quote, ""],
    ], col_align={1: "center", 5: "center"}))
    if MAX:
        body.append(O.para("说明：报价不得超过最高限价 %s 元；本表合计应与报价一览表一致。" % ("%.2f" % MAX), space_after=120))
    body.append(O.page_break())

    # ---------- 三、商务文件 ----------
    body.append(O.heading("三、商务文件"))
    body.append(O.heading("（一）供应商基本情况表", level=2))
    body.append(O.table([
        ["供应商名称", PLOC, "邮政编码", PLOC],
        ["注册地址", PLOC, "成立时间", PLOC],
        ["企业资质", "等级：%s 证书号：%s 发证单位：%s" % (PLOC, PLOC, PLOC), "注册资本金", PLOC],
        ["营业执照注册号", PLOC, "现有员工总人数", PLOC],
        ["法定代表人", "姓名：%s 职务：%s 电话：%s" % (PLOC, PLOC, PLOC), "技术负责人", "姓名：%s 电话：%s" % (PLOC, PLOC)],
        ["联系方式", "联系人：%s 电话：%s" % (PLOC, PLOC), "开户银行", "名称：%s 账号：%s" % (PLOC, PLOC)],
        ["资金情况", "固定资产：%s 流动资产：%s" % (PLOC, PLOC), "经营范围", PLOC],
        ["组织结构框图", PLOC + "（后附）", "备注", PLOC],
    ]))
    body.append(O.para("说明：表后附营业执照复印件并加盖单位章。", italic=True, space_after=120))
    body.append(O.page_break())

    body.append(O.heading("（二）关于资格条件的有关承诺及声明", level=2))
    body.append(O.para("采购人和采购代理机构：", space_after=60))
    body.append(O.para("一、我方郑重承诺，我方满足以下规定且无纳税、社保等方面失信记录：", space_after=40))
    for t in ["具有良好的商业信誉和健全的财务会计制度；", "具有履行合同所必需的设备和专业技术能力；",
              "有依法缴纳税收和社会保障资金的良好记录；", "参加采购活动前三年内，在经营活动中没有重大违法记录；",
              "法律、行政法规规定的其他条件。"]:
        body.append(O.bullet(t))
    body.append(O.para("二、我方声明，参加本次采购活动前三年内，在经营活动中没有以下重大违法记录：", space_after=40))
    for t in ["因违法经营被追究过刑事责任；", "因违法经营被责令停产停业、吊销许可证或者执照；",
              "因违法经营被处以较大数额罚款等行政处罚。"]:
        body.append(O.bullet(t))
    body.append(O.para("三、我方承诺非联合体投标；中标后不分包。", space_after=60))
    body.append(O.para("我方保证上述承诺或声明内容客观、真实、准确，并愿意承担因提供虚假承诺或声明谋骗取中标、成交所引起的一切法律后果。特此声明！", space_after=60))
    body.append(O.para("供应商：%s（盖单位章）        年  月  日" % PLOC, space_after=120))
    body.append(O.page_break())

    body.append(O.heading("（三）资质证明文件", level=2))
    body.append(O.para("按《资格审查表》须提供（均须清晰扫描件/复印件并加盖单位章，注明资料来源）：", space_after=60))
    for i, q in enumerate(qual, 1):
        body.append(O.bullet("%s；" % q, bold_lead="%d. " % i))
    body.append(O.bullet("信用中国、中国政府采购网查询截图（公告后至截止前）；", bold_lead="%d. " % (len(qual) + 1)))
    body.append(O.para("（以上材料请按编号对应附于本节之后。）", italic=True, space_after=120))
    body.append(O.page_break())

    body.append(O.heading("（四）业绩证明文件", level=2))
    body.append(O.para("（须提供 2023-01-01 至今类似项目合同或中标通知书，复印件清晰且加盖公章）", italic=True, space_after=80))
    erows = [["序号", "签订时间", "项目名称", "服务内容", "甲方名称", "联系人/电话"]]
    for i in range(1, 7):
        erows.append([str(i), PLOC, PLOC, PLOC, PLOC, PLOC])
    body.append(O.table(erows, col_align={0: "center"}))
    body.append(O.page_break())

    body.append(O.heading("（五）拟派项目团队", level=2))
    body.append(O.para("（人员数量 >5 人得满分；须提供人员名单及劳动合同复印件并加盖公章）", italic=True, space_after=80))
    trows = [["序号", "姓名", "资格证书/学历", "工作年限", "职称", "项目经验", "拟任职务"]]
    for i in range(1, 7):
        trows.append([str(i), PLOC, PLOC, PLOC, PLOC, PLOC, PLOC if i != 1 else "项目负责人"])
    body.append(O.table(trows, col_align={0: "center"}))
    body.append(O.page_break())

    body.append(O.heading("（六）商务偏离表", level=2))
    body.append(O.para("我方对磋商文件商务基本要求提出遵守声明，无偏离。如后续确有偏差，将在此列明并附解决方案。", space_after=80))
    brows = [["序号", "磋商文件条款项", "磋商文件的商务条款", "响应文件的商务条款", "说明"]]
    if biz_terms:
        for i, b in enumerate(biz_terms, 1):
            brows.append([str(i), b.get("name", PLOC), b.get("requirement", PLOC),
                          b.get("response", "完全响应"), b.get("note", "无偏离")])
    else:
        brows.append(["1", PLOC + "商务条款", PLOC, "完全响应", "无偏离"])
    body.append(O.table(brows, col_align={0: "center"}))
    body.append(O.para("供应商：%s（盖章）        年  月  日" % PLOC, space_after=120))
    body.append(O.page_break())

    # ---------- 四、技术文件 ----------
    body.append(O.heading("四、技术文件"))
    body.append(O.heading("（一）技术要求偏离表", level=2))
    body.append(O.para("我方对照磋商文件技术服务要求，逐条做出实质性响应，无偏离。核心条款响应如下：", space_after=80))
    srows = [["序号", "磋商文件技术/服务要求", "响应内容对应简述", "偏离说明"]]
    if tech_spec:
        for i, s in enumerate(tech_spec, 1):
            srows.append([str(i), s.get("requirement", PLOC), s.get("response", PLOC), s.get("deviation", "无偏离")])
    else:
        srows.append(["1", PLOC + "技术要求", PLOC + "实质性响应", "无偏离"])
    body.append(O.table(srows, col_align={0: "center"}))
    body.append(O.para("供应商：%s（盖章）        年  月  日" % PLOC, space_after=200))

    body.append(O.heading("（二）技术方案", level=2))
    body.append(O.para("以下子方案对应评审“技术部分”各评分项，均按“针对性 / 合理性 / 完善全面性”三项标准编写。", italic=True, space_after=120))

    if solutions:
        for i, sec in enumerate(solutions, 1):
            body.append(O.heading("%d. %s" % (i, sec.get("title", PLOC)), level=3, color="2E5496"))
            for p in sec.get("points", []):
                body.append(O.bullet(p))
    else:
        # 默认 5 项技术方案，把 tech_points 作为质量/工艺依据织入
        tp = ("（依据关键工艺要求：" + "；".join(tech_points[:6]) + "）") if tech_points else ""
        defaults = [
            ("1. 服务方案（%d 分）" % (tech[0].get("score", 10) if tech else 10),
             ["针对本项目特点编制总体服务方案与各项安排细则" + tp,
              "依据现场条件制定合理、可实现的实施排期",
              "覆盖采购需求全部内容，无缺项、非直接复制需求"]),
            ("2. 工器具配置方案（%d 分）" % (tech[1].get("score", 10) if len(tech) > 1 else 10),
             ["按标包特点配置专用工器具清单",
              "建立工器具台账、定期检修与专人保管机制"]),
            ("3. 服务质量保证方案（%d 分）" % (tech[2].get("score", 10) if len(tech) > 2 else 10),
             ["明确质量标准与验收口径" + tp,
              "三级质检 + 影像台账 + 7×24 应急响应"]),
            ("4. 文明作业方案（%d 分）" % (tech[3].get("score", 10) if len(tech) > 3 else 10),
             ["围挡警示、错峰施工，不影响采购人正常办公/实验/就餐",
              "工完场清、设备复原、废弃物合规处置"]),
            ("5. 合理化建议（%d 分）" % (tech[4].get("score", 10) if len(tech) > 4 else 10),
             ["提出可落地的优化建议" + tp,
              "给出建议实施细则与预期效益"]),
        ]
        for title, pts in defaults:
            body.append(O.heading(title, level=3, color="2E5496"))
            for p in pts:
                body.append(O.bullet(p))
    body.append(O.page_break())

    # ---------- 落款 ----------
    body.append(O.heading("供应商声明与签署"))
    body.append(O.para("本响应文件所提供全部资料真实有效，我方对其真实性负责并承担相应法律后果。", space_after=80))
    body.append(O.para("供应商名称：%s（盖单位章）" % PLOC, space_after=40))
    body.append(O.para("法定代表人或授权代表（签字）：%s" % PLOC, space_after=40))
    body.append(O.para("日期：    年  月  日", space_after=40))

    return "".join(body), proj, buyer


def main():
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("--facts", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--pkg", type=int, default=0)
    args = ap.parse_args()

    with open(args.facts, encoding="utf-8") as f:
        facts = json.load(f)
    body, proj, buyer = build(facts, args.pkg)
    O.assemble_docx(args.out, body, "%s 标包%s 响应文件（本地隐私版）" % (proj, facts.get("packages", [{}])[0].get("pkg", "1")), buyer)
    print("GENERATED:", args.out)
    print("SIZE_BYTES:", os.path.getsize(args.out))
    print("PLACEHOLDER_COUNT:", body.count(PLOC))


if __name__ == "__main__":
    main()
