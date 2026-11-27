#!/usr/bin/env python3
"""电子发票批量汇总与防重复报销助手 v1.0 (GUI + CLI + Self-Test)."""
from __future__ import annotations

import argparse
import json
import os
import sys
import tempfile
from pathlib import Path

from excel_exporter import export_invoices_to_excel
from invoice_parser import scan_invoice_folder


def _generate_sample_pdfs(target_dir: Path) -> None:
    from playwright.sync_api import sync_playwright

    target_dir.mkdir(parents=True, exist_ok=True)
    samples = [
        ("25317000000123456701", "2026年11月01日", "示例科技有限公司", "京东云计算有限公司", "100.00", "6.00", "106.00"),
        ("25317000000123456702", "2026年11月02日", "示例科技有限公司", "阿里云计算有限公司", "200.00", "12.00", "212.00"),
        ("25317000000123456703", "2026年11月03日", "示例科技有限公司", "滴滴出行科技有限公司", "50.00", "1.50", "51.50"),
        ("25317000000123456704", "2026年11月04日", "示例科技有限公司", "中国铁路网络有限公司", "300.00", "27.00", "327.00"),
        ("25317000000123456705", "2026年11月05日", "示例科技有限公司", "顺丰速运有限公司", "20.00", "1.20", "21.20"),
        ("25317000000123456706", "2026年11月06日", "示例科技有限公司", "华为云计算技术有限公司", "500.00", "30.00", "530.00"),
        ("25317000000123456707", "2026年11月07日", "示例科技有限公司", "腾讯云科技有限公司", "150.00", "9.00", "159.00"),
        ("25317000000123456708", "2026年11月08日", "示例科技有限公司", "美团企业版科技有限公司", "80.00", "4.80", "84.80"),
        ("25317000000123456709", "2026年11月09日", "示例科技有限公司", "携程商旅有限公司", "400.00", "24.00", "424.00"),
        ("25317000000123456710", "2026年11月10日", "示例科技有限公司", "北京百度网讯科技有限公司", "120.00", "7.20", "127.20"),
        # 2 intentional duplicates
        ("25317000000123456701", "2026年11月01日", "示例科技有限公司", "京东云计算有限公司", "100.00", "6.00", "106.00"),
        ("25317000000123456703", "2026年11月03日", "示例科技有限公司", "滴滴出行科技有限公司", "50.00", "1.50", "51.50"),
    ]
    with sync_playwright() as p:
        browser = p.chromium.launch(channel="msedge", headless=True)
        try:
            page = browser.new_page()
            for idx, (no, dt, buyer, seller, net, tax, tot) in enumerate(samples, start=1):
                html = f"""<html><body style="font-family:'Microsoft YaHei',sans-serif;padding:30px;">
                <h2>电子发票（普通发票）</h2>
                <p>发票号码：{no}</p>
                <p>开票日期：{dt}</p>
                <p>购买方名称：{buyer}</p>
                <p>销售方名称：{seller}</p>
                <p>合计：¥{net} 税额：¥{tax}</p>
                <p>价税合计（小写）：¥{tot}</p>
                </body></html>"""
                page.set_content(html)
                page.pdf(path=str(target_dir / f"invoice_{idx:02d}.pdf"), format="A4")
        finally:
            browser.close()


def run_self_test(report_file: Path | None = None) -> int:
    with tempfile.TemporaryDirectory() as td:
        tmp = Path(td)
        pdf_dir = tmp / "pdfs"
        _generate_sample_pdfs(pdf_dir)
        res = scan_invoice_folder(pdf_dir)
        out_xlsx = tmp / "报销汇总.xlsx"
        export_invoices_to_excel(res, out_xlsx)

        assert res["total_files"] == 12, f"Expected 12, got {res['total_files']}"
        assert res["duplicate_groups"] == 2, f"Expected 2 dup groups, got {res['duplicate_groups']}"
        assert abs(res["total_amount"] - 2200.20) < 0.01, f"Unexpected sum: {res['total_amount']}"
        assert out_xlsx.exists() and out_xlsx.stat().st_size > 4000

        receipt = {
            "passed": True,
            "total_files": res["total_files"],
            "duplicate_groups": res["duplicate_groups"],
            "total_amount": res["total_amount"],
        }
        if report_file is not None:
            report_file.parent.mkdir(parents=True, exist_ok=True)
            report_file.write_text(json.dumps(receipt, ensure_ascii=False, indent=2), encoding="utf-8")
        print("SELF_TEST_OK einvoice_extractor", json.dumps(receipt, ensure_ascii=False))
    return 0


def launch_gui() -> int:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root = tk.Tk()
    root.title("电子发票批量汇总与防重复报销助手 v1.0（本地离线版）")
    root.geometry("920x560")

    folder_var = tk.StringVar()
    out_var = tk.StringVar(value=str(Path.home() / "Desktop" / "电子发票报销汇总.xlsx"))
    status_var = tk.StringVar(value="请选择包含电子发票 PDF 的文件夹，点击「开始批量解析并查重」。")

    top = tk.Frame(root, padx=12, pady=10)
    top.pack(fill="x")
    tk.Label(top, text="发票文件夹：").grid(row=0, column=0, sticky="w")
    tk.Entry(top, textvariable=folder_var, width=62).grid(row=0, column=1, padx=6)
    tk.Button(top, text="浏览...", command=lambda: folder_var.set(filedialog.askdirectory() or folder_var.get())).grid(row=0, column=2)

    tk.Label(top, text="导出 Excel：").grid(row=1, column=0, sticky="w", pady=6)
    tk.Entry(top, textvariable=out_var, width=62).grid(row=1, column=1, padx=6, pady=6)
    tk.Button(top, text="另存为...", command=lambda: out_var.set(filedialog.asksaveasfilename(defaultextension=".xlsx") or out_var.get())).grid(row=1, column=2, pady=6)

    cols = ("filename", "invoice_no", "date", "seller", "total", "status")
    tree = ttk.Treeview(root, columns=cols, show="headings", height=16)
    for c, w in zip(cols, (160, 180, 110, 180, 90, 160)):
        tree.heading(c, text=c)
        tree.column(c, width=w)
    tree.pack(fill="both", expand=True, padx=12, pady=6)

    def run_scan() -> None:
        fd = folder_var.get().strip()
        if not fd or not Path(fd).exists():
            messagebox.showwarning("提示", "请先选择有效的发票文件夹！")
            return
        res = scan_invoice_folder(Path(fd))
        for item in tree.get_children():
            tree.delete(item)
        for r in res["rows"]:
            tree.insert("", "end", values=(r["filename"], r["invoice_no"], r["date"], r["seller"], r["total_amount"], r["status"]))
        out_p = Path(out_var.get().strip())
        export_invoices_to_excel(res, out_p)
        status_var.set(f"完成！共 {res['total_files']} 张发票，价税合计 ¥{res['total_amount']:.2f}，发现 {res['duplicate_groups']} 组疑似重复发票。已导出：{out_p}")
        messagebox.showinfo("导出成功", status_var.get())

    btns = tk.Frame(root, padx=12, pady=8)
    btns.pack(fill="x")
    tk.Button(btns, text="开始批量解析并查重", bg="#0284c7", fg="white", padx=14, pady=6, command=run_scan).pack(side="left")
    tk.Button(btns, text="打开导出 Excel", padx=12, pady=6, command=lambda: os.startfile(out_var.get()) if Path(out_var.get()).exists() else None).pack(side="left", padx=10)
    tk.Label(root, textvariable=status_var, fg="#0369a1", anchor="w", padx=12).pack(fill="x", pady=(0, 8))

    root.mainloop()
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="电子发票批量汇总与防重复报销助手 v1.0")
    parser.add_argument("--self-test", action="store_true")
    parser.add_argument("--save-samples", type=Path, default=None)
    parser.add_argument("--report-file", type=Path, default=None)
    parser.add_argument("--folder", type=Path, default=None)
    parser.add_argument("--out", type=Path, default=None)
    args = parser.parse_args()
    if args.save_samples:
        _generate_sample_pdfs(args.save_samples)
        print(f"SAVED_SAMPLES {args.save_samples}")
        return 0
    if args.self_test:
        return run_self_test(args.report_file)
    if args.folder:
        res = scan_invoice_folder(args.folder)
        out_p = args.out or (args.folder / "电子发票报销汇总.xlsx")
        export_invoices_to_excel(res, out_p)
        receipt = {"total_files": res["total_files"], "duplicate_groups": res["duplicate_groups"], "total_amount": res["total_amount"], "out": str(out_p)}
        if args.report_file:
            args.report_file.parent.mkdir(parents=True, exist_ok=True)
            args.report_file.write_text(json.dumps(receipt, ensure_ascii=False, indent=2), encoding="utf-8")
        print(json.dumps(receipt, ensure_ascii=False))
        return 0
    return launch_gui()


if __name__ == "__main__":
    sys.exit(main())
