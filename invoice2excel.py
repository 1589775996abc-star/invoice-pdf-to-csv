#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
发票 PDF 批量转 CSV + 对账校验（免费版，全本地处理，不联网）

免费版范围：单个文件夹（不递归子文件夹）或指定 PDF 文件，导出 CSV。
付费版另含：递归子文件夹、多文件夹批量、格式化 Excel（.xlsx）导出。

用法：
    python invoice2excel.py 发票文件夹 -o 汇总.csv
    python invoice2excel.py a.pdf b.pdf -o 汇总.csv

依赖：pdfplumber
安装：pip install pdfplumber

说明：只处理带文本层的电子发票 PDF。扫描件/拍照图片版发票没有文本层，
本工具提取不到字段，会在校验列明确标注，不会假装成功。
"""

import argparse
import csv
import re
import sys
from decimal import Decimal, InvalidOperation
from pathlib import Path

try:
    import pdfplumber
except ImportError:
    print("缺少依赖 pdfplumber，请先安装：\n    pip install pdfplumber", file=sys.stderr)
    sys.exit(2)


MONEY_RE = re.compile(r"[¥￥]?\s*(-?\d{1,3}(?:,\d{3})*(?:\.\d{1,2})|-?\d+(?:\.\d{1,2}))")


def to_decimal(s):
    if s is None:
        return None
    try:
        return Decimal(str(s).replace(",", "").replace("¥", "").replace("￥", "").strip())
    except (InvalidOperation, ValueError):
        return None


def first_match(patterns, text, group=1):
    for pat in patterns:
        m = re.search(pat, text)
        if m:
            return m.group(group).strip()
    return ""


def extract_fields(text):
    """从发票文本层里抽字段。版式多样，抽不到就留空并由校验环节标注。"""
    flat = re.sub(r"[ \t]+", " ", text)
    no_space = re.sub(r"\s+", "", text)

    invoice_no = first_match([
        r"发票号码[:：]?\s*(\d{8,20})",
        r"发票号[:：]?\s*(\d{8,20})",
    ], flat)
    if not invoice_no:
        # 数电发票常见 20 位号码，兜底找独立的 20 位数字串
        m = re.search(r"(?<!\d)(\d{20})(?!\d)", no_space)
        invoice_no = m.group(1) if m else ""

    date = first_match([
        r"开票日期[:：]?\s*(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日",
    ], flat)
    if date:
        m = re.search(r"开票日期[:：]?\s*(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日", flat)
        date = f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    else:
        m = re.search(r"开票日期[:：]?\s*(\d{4})[-/](\d{1,2})[-/](\d{1,2})", flat)
        date = f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}" if m else ""

    seller = first_match([
        r"销售方(?:信息)?\s*名称[:：]?\s*([^\n]{2,60})",
        r"销\s*售\s*方[^名]{0,10}名\s*称[:：]?\s*([^\n]{2,60})",
    ], flat)
    buyer = first_match([
        r"购买方(?:信息)?\s*名称[:：]?\s*([^\n]{2,60})",
        r"购\s*买\s*方[^名]{0,10}名\s*称[:：]?\s*([^\n]{2,60})",
    ], flat)
    # 名称后面常粘着统一社会信用代码/纳税人识别号，截断
    for sep in ("统一社会信用代码", "纳税人识别号", "地址", "电话", "开户行"):
        seller = seller.split(sep)[0].strip()
        buyer = buyer.split(sep)[0].strip()

    # 价税合计（小写）最可靠，优先取
    total = to_decimal(first_match([
        r"价税合计[^\n]{0,20}?小写[)）]?\s*[¥￥]?\s*([\d,]+\.\d{2})",
        r"价税合计[:：]?\s*[¥￥]\s*([\d,]+\.\d{2})",
    ], flat))

    amount = tax = None
    # 「合计」行通常并排金额和税额两个数
    for line in flat.splitlines():
        if "合计" in line and "价税" not in line:
            nums = [to_decimal(n) for n in MONEY_RE.findall(line)]
            nums = [n for n in nums if n is not None]
            if len(nums) >= 2:
                amount, tax = nums[-2], nums[-1]
                break
    if amount is None:
        amount = to_decimal(first_match([r"金\s*额[:：]?\s*[¥￥]?\s*([\d,]+\.\d{2})"], flat))
    if tax is None:
        tax = to_decimal(first_match([r"税\s*额[:：]?\s*[¥￥]?\s*([\d,]+\.\d{2})"], flat))
    # 兜底：有合计和其中一项，推算另一项并标注为推算
    inferred = ""
    if total is not None and amount is not None and tax is None:
        tax = total - amount
        inferred = "税额由价税合计-金额推算"
    elif total is not None and tax is not None and amount is None:
        amount = total - tax
        inferred = "金额由价税合计-税额推算"

    return {
        "invoice_no": invoice_no,
        "date": date,
        "seller": seller,
        "buyer": buyer,
        "amount": amount,
        "tax": tax,
        "total": total,
        "inferred": inferred,
    }


def parse_pdf(path):
    try:
        with pdfplumber.open(path) as pdf:
            text = "\n".join((page.extract_text() or "") for page in pdf.pages)
    except Exception as e:
        return None, f"PDF 读取失败：{e}"
    if len(re.sub(r"\s", "", text)) < 20:
        return None, "无文本层（疑似扫描件/图片版发票），无法提取"
    return extract_fields(text), ""


def validate(rows):
    seen = {}
    for r in rows:
        issues = []
        if r["error"]:
            issues.append(r["error"])
        if not r["invoice_no"]:
            issues.append("发票号码未提取到")
        elif r["invoice_no"] in seen:
            issues.append(f"发票号码重复（与 {seen[r['invoice_no']]} 相同）")
        else:
            seen[r["invoice_no"]] = r["file"]
        if not r["date"]:
            issues.append("开票日期未提取到")
        if not r["seller"]:
            issues.append("销售方未提取到")
        a, t, tot = r["amount"], r["tax"], r["total"]
        if a is None or t is None or tot is None:
            if not r["error"]:
                issues.append("金额/税额/价税合计有未提取项")
        elif abs((a + t) - tot) > Decimal("0.01"):
            issues.append(f"对账不平：金额+税额={a + t} ≠ 价税合计={tot}（差 {abs((a + t) - tot)}）")
        if r["inferred"]:
            issues.append(r["inferred"])
        r["issues"] = "；".join(issues) if issues else "✓ 通过"


HEADERS = ["文件名", "发票号码", "开票日期", "销售方", "购买方",
           "金额(不含税)", "税额", "价税合计", "校验结果"]


def row_values(r):
    def fmt(v):
        return float(v) if isinstance(v, Decimal) else (v or "")
    return [r["file"], r["invoice_no"], r["date"], r["seller"], r["buyer"],
            fmt(r["amount"]), fmt(r["tax"]), fmt(r["total"]), r["issues"]]


def totals(rows):
    def s(key):
        return sum((r[key] for r in rows if isinstance(r[key], Decimal)), Decimal("0"))
    return s("amount"), s("tax"), s("total")


def write_csv(rows, out):
    a, t, tot = totals(rows)
    with open(out, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(HEADERS)
        for r in rows:
            w.writerow(row_values(r))
        w.writerow(["合计", "", "", "", "", float(a), float(t), float(tot),
                    f"共 {len(rows)} 张，校验通过 {sum(1 for r in rows if r['issues'] == '✓ 通过')} 张"])


def collect_pdfs(inputs):
    """免费版：最多一个文件夹，且只处理该文件夹顶层 PDF（不递归）。"""
    dirs = [Path(i) for i in inputs if Path(i).is_dir()]
    if len(dirs) > 1:
        print("免费版只支持单个文件夹；多文件夹/递归子文件夹为付费版功能。", file=sys.stderr)
        sys.exit(2)
    files = []
    for item in inputs:
        p = Path(item)
        if p.is_dir():
            files += sorted(p.glob("*.pdf"))
            files += sorted(p.glob("*.PDF"))
        elif p.is_file():
            files.append(p)
        else:
            print(f"跳过不存在的路径：{item}", file=sys.stderr)
    seen, uniq = set(), []
    for f in files:
        if str(f) not in seen:
            seen.add(str(f))
            uniq.append(f)
    return uniq


def main():
    ap = argparse.ArgumentParser(description="发票 PDF 批量转 CSV + 对账校验（免费版，全本地，不联网）")
    ap.add_argument("inputs", nargs="+", help="发票 PDF 文件，或单个所在文件夹（免费版不递归）")
    ap.add_argument("-o", "--output", default="发票汇总.csv", help="输出 CSV 文件（免费版仅 CSV，付费版支持格式化 .xlsx）")
    args = ap.parse_args()

    files = collect_pdfs(args.inputs)
    if not files:
        print("没找到 PDF 文件，请检查路径。", file=sys.stderr)
        sys.exit(1)

    rows = []
    for f in files:
        fields, error = parse_pdf(f)
        base = {"file": f.name, "invoice_no": "", "date": "", "seller": "",
                "buyer": "", "amount": None, "tax": None, "total": None,
                "inferred": "", "error": error}
        if fields:
            base.update(fields)
        rows.append(base)
    validate(rows)

    out = Path(args.output)
    if out.suffix.lower() != ".csv":
        print("免费版仅导出 CSV；格式化 Excel（.xlsx）为付费版功能。请用 -o 汇总.csv", file=sys.stderr)
        sys.exit(2)
    write_csv(rows, out)

    ok = sum(1 for r in rows if r["issues"] == "✓ 通过")
    a, t, tot = totals(rows)
    print(f"处理 {len(rows)} 张发票，校验通过 {ok} 张，需人工核对 {len(rows) - ok} 张")
    print(f"汇总：金额 {a} + 税额 {t} = 价税合计 {tot}")
    for r in rows:
        if r["issues"] != "✓ 通过":
            print(f"  ⚠ {r['file']}：{r['issues']}")
    print(f"已导出：{out.resolve()}")


if __name__ == "__main__":
    main()
