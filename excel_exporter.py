"""Excel Exporter for Chinese Electronic Invoice Batch Summary."""
from __future__ import annotations

from collections import defaultdict
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Font, PatternFill


def export_invoices_to_excel(scan_result: dict[str, Any], out_path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "报销明细总表"

    headers = ["文件名", "发票号码", "开票日期", "购买方", "销售方", "不含税金额", "税额", "价税合计", "查重状态"]
    ws.append(headers)
    hdr_fill = PatternFill("solid", fgColor="1E293B")
    hdr_font = Font(bold=True, color="FFFFFF")
    dup_fill = PatternFill("solid", fgColor="FEE2E2")

    for col in range(1, len(headers) + 1):
        c = ws.cell(row=1, column=col)
        c.fill = hdr_fill
        c.font = hdr_font
        ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = 20

    rows = scan_result["rows"]
    for idx, r in enumerate(rows, start=2):
        ws.append([
            r["filename"],
            r["invoice_no"],
            r["date"],
            r["buyer"],
            r["seller"],
            r["net_amount"],
            r["tax_amount"],
            r["total_amount"],
            r["status"],
        ])
        if r["duplicate_count"] > 1:
            for col in range(1, len(headers) + 1):
                ws.cell(row=idx, column=col).fill = dup_fill

    last_row = len(rows) + 1
    sum_row = last_row + 1
    ws.append([
        "合计",
        f'=COUNTA(B2:B{last_row})',
        "",
        "",
        "",
        f"=SUM(F2:F{last_row})",
        f"=SUM(G2:G{last_row})",
        f"=SUM(H2:H{last_row})",
        f'=COUNTIF(I2:I{last_row},"*重复*")',
    ])
    for col in range(1, len(headers) + 1):
        ws.cell(row=sum_row, column=col).font = Font(bold=True)

    ws_dup = wb.create_sheet("重复发票预警")
    ws_dup.append(headers)
    for col in range(1, len(headers) + 1):
        ws_dup.cell(row=1, column=col).fill = hdr_fill
        ws_dup.cell(row=1, column=col).font = hdr_font
    for r in rows:
        if r["duplicate_count"] > 1:
            ws_dup.append([
                r["filename"], r["invoice_no"], r["date"], r["buyer"],
                r["seller"], r["net_amount"], r["tax_amount"], r["total_amount"], r["status"],
            ])

    ws_sel = wb.create_sheet("按销售方汇总")
    ws_sel.append(["销售方名称", "发票张数", "价税合计"])
    for col in range(1, 4):
        ws_sel.cell(row=1, column=col).fill = hdr_fill
        ws_sel.cell(row=1, column=col).font = hdr_font
    grouped: dict[str, list[float]] = defaultdict(list)
    for r in rows:
        grouped[r["seller"] or "未识别"].append(r["total_amount"])
    for seller, amts in grouped.items():
        ws_sel.append([seller, len(amts), round(sum(amts), 2)])

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return out_path
