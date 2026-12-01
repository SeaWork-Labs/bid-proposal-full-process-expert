# -*- coding: utf-8 -*-
"""
extract.py —— 本地隐私版 · 招标文件文本抽取（纯本机）
用法：python extract.py 招标文件.pdf [--out 抽取.txt]
依赖：pypdf（在隔离 venv 中；若未安装，脚本会给出安装提示而不崩溃）。
输出：抽取文本写入 txt，并打印“可识别字段”引导（项目编号/预算/截止时间等），
供助手补全 facts.json。文件不出本机。
"""
import sys, os, re, json


def extract_text(path):
    try:
        import pypdf
    except ImportError:
        sys.stderr.write(
            "⚠ 未安装 pypdf。本 skill 不自动下载依赖，请手动安装该 PDF 读取库后重试。\n"
            "   推荐通过 python 自带的包管理器安装 pypdf。\n"
        )
        sys.exit(2)
    r = pypdf.PdfReader(path)
    chunks, total, near_empty = [], 0, 0
    for p in r.pages:
        t = p.extract_text() or ""
        chunks.append(t)
        total += len(t)
        if len(t.strip()) < 20:
            near_empty += 1
    return "\n\n".join(chunks), len(r.pages), total, near_empty


def bootstrap(text):
    """正则引导：尽力识别常见字段，辅助助手补全 facts.json。"""
    hints = {}
    m = re.search(r"项目编号[:：]\s*([A-Za-z0-9\-]+)", text)
    if m:
        hints["proj_no"] = m.group(1)
    m = re.search(r"预算金额[:：]\s*([\d,]+\.?\d*)\s*元", text)
    if m:
        hints["budget_hint"] = m.group(1)
    m = re.search(r"最高限价[:：]\s*([\d,]+\.?\d*)\s*元", text)
    if m:
        hints["max_price_hint"] = m.group(1)
    m = re.findall(r"(\d{4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日\s*\d{1,2}\s*点\s*\d{1,2}\s*分)", text)
    if m:
        hints["deadline_hint"] = m[0].replace(" ", "")
    # 标包
    pkgs = re.findall(r"标包\s*(\d+)[：:]\s*([^\n，。]+)", text)
    if pkgs:
        hints["packages_hint"] = [{"pkg": p, "pkg_name": n.strip()} for p, n in pkgs[:6]]
    return hints


def main():
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("pdf")
    ap.add_argument("--out")
    args = ap.parse_args()
    text, pages, chars, near_empty = extract_text(args.pdf)
    out = args.out or (os.path.splitext(args.pdf)[0] + "_抽取.txt")
    with open(out, "w", encoding="utf-8") as f:
        f.write(text)
    print("EXTRACTED:", out)
    print("PAGES:", pages, "CHARS:", chars, "NEAR_EMPTY:", near_empty)
    hints = bootstrap(text)
    print("--- 可识别字段（辅助补全 facts.json）---")
    print(json.dumps(hints, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
