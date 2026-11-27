"""Chinese Electronic Invoice PDF Parser & Duplicate Detector."""
from __future__ import annotations

import re
from collections import Counter
from pathlib import Path
from typing import Any


def extract_pdf_text(pdf_path: Path) -> str:
    try:
        from pypdf import PdfReader

        reader = PdfReader(str(pdf_path))
        return "\n".join((page.extract_text() or "") for page in reader.pages)
    except Exception:
        return ""


def parse_invoice_text(text: str, filename: str) -> dict[str, Any]:
    norm = re.sub(r"[ \t]+", " ", text)

    # 20-digit 数电发票 or 8-12 digit legacy 发票号码
    m_num = re.search(r"发票号码[：:\s]*(\d{8,20})", norm)
    if not m_num:
        m_num = re.search(r"\b(\d{20})\b", norm)
    inv_no = m_num.group(1) if m_num else ""

    m_date = re.search(r"开票日期[：:\s]*(\d{4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日|\d{4}-\d{2}-\d{2})", norm)
    inv_date = re.sub(r"\s+", "", m_date.group(1)) if m_date else ""

    m_buyer = re.search(r"购买方.*?名称[：:\s]*([^\n\r]+)", norm, flags=re.DOTALL)
    buyer = m_buyer.group(1).strip().split(" ")[0] if m_buyer else ""

    m_seller = re.search(r"销售方.*?名称[：:\s]*([^\n\r]+)", norm, flags=re.DOTALL)
    seller = m_seller.group(1).strip().split(" ")[0] if m_seller else ""

    # 价税合计 (小写)
    m_total = re.search(r"价税合计[^0-9¥￥]*[¥￥]?\s*(\d+(?:\.\d{1,2})?)", norm)
    if not m_total:
        m_total = re.search(r"[（(]小写[）)]\s*[¥￥]?\s*(\d+(?:\.\d{1,2})?)", norm)
    total_amt = float(m_total.group(1)) if m_total else 0.0

    m_tax = re.search(r"税\s*额[：:\s]*[¥￥]?\s*(\d+(?:\.\d{1,2})?)", norm)
    tax_amt = float(m_tax.group(1)) if m_tax else 0.0

    m_net = re.search(r"合\s*计[^0-9¥￥]*[¥￥]?\s*(\d+(?:\.\d{1,2})?)", norm)
    net_amt = float(m_net.group(1)) if m_net else round(max(0.0, total_amt - tax_amt), 2)

    return {
        "filename": filename,
        "invoice_no": inv_no,
        "date": inv_date,
        "buyer": buyer,
        "seller": seller,
        "net_amount": net_amt,
        "tax_amount": tax_amt,
        "total_amount": total_amt,
        "duplicate_count": 1,
        "status": "正常" if inv_no else "未识别发票号",
    }


def scan_invoice_folder(folder: Path) -> dict[str, Any]:
    pdfs = sorted(folder.rglob("*.pdf"))
    rows = [parse_invoice_text(extract_pdf_text(p), p.name) for p in pdfs]
    counts = Counter(r["invoice_no"] for r in rows if r["invoice_no"])
    dup_groups = 0
    for inv_no, cnt in counts.items():
        if cnt > 1:
            dup_groups += 1
    for r in rows:
        no = r["invoice_no"]
        if no and counts[no] > 1:
            r["duplicate_count"] = counts[no]
            r["status"] = f"⚠️ 疑似重复报销 ({counts[no]}次)"
    total_sum = round(sum(r["total_amount"] for r in rows), 2)
    return {
        "total_files": len(rows),
        "duplicate_groups": dup_groups,
        "total_amount": total_sum,
        "rows": rows,
    }
