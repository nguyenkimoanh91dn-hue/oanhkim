# -*- coding: utf-8 -*-
"""
Tách file học phí tổng thành từng file Excel theo LỚP (cột C).
- Hiện hộp thoại để chọn file nguồn và nơi lưu (tkinter).
- Tạo 1 thư mục mới gom toàn bộ file đã tạo.
- Tên file = tên lớp; dòng 1 (tiêu đề) được giữ nguyên từ A1 cho mọi file.
- Tạo thêm file TONG_KET_FILE.xlsx thống kê số file / số học sinh mỗi lớp.

Cài đặt:  pip install openpyxl
Chạy:     python tach_file_theo_lop.py
(Chạy không giao diện:  python tach_file_theo_lop.py --src file.xlsx --out thu_muc)
"""
import argparse
import os
import re
import sys
from collections import OrderedDict
from copy import copy
from datetime import datetime

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

NO_CLASS = "Chua_co_lop"


def clean_name(value):
    """Chuyển tên lớp thành tên file hợp lệ."""
    if value is None:
        return NO_CLASS
    s = str(value).strip()
    if not s or s.upper() in ("#N/A", "NONE", "NAN"):
        return NO_CLASS
    s = re.sub(r"[\\/:*?\"<>|\r\n\t]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip(" .")
    return s[:100] or NO_CLASS


def find_class_col(ws):
    for c in range(1, ws.max_column + 1):
        v = ws.cell(1, c).value
        if v and str(v).strip().upper() == "LỚP":
            return c
    return 3  # mặc định cột C


def split_workbook(src, out_parent, log=print):
    wb = load_workbook(src)  # giữ công thức/giá trị như file gốc
    ws = wb.worksheets[0]
    class_col = find_class_col(ws)
    max_col = ws.max_column

    groups = OrderedDict()
    for r in range(2, ws.max_row + 1):
        if all(ws.cell(r, c).value is None for c in range(1, max_col + 1)):
            continue
        name = clean_name(ws.cell(r, class_col).value)
        groups.setdefault(name, []).append(r)

    folder = os.path.join(
        out_parent, "File_theo_lop_" + datetime.now().strftime("%Y%m%d_%H%M%S")
    )
    os.makedirs(folder, exist_ok=True)

    widths = {c: ws.column_dimensions[get_column_letter(c)].width for c in range(1, max_col + 1)}
    summary = []
    for name, rows in groups.items():
        nwb = Workbook()
        nws = nwb.active
        nws.title = name[:31]
        # dòng 1 = tiêu đề, bắt đầu từ A1 (STT ở A1)
        for c in range(1, max_col + 1):
            src_cell = ws.cell(1, c)
            dst = nws.cell(1, c, src_cell.value)
            if src_cell.has_style:
                dst.font = copy(src_cell.font)
                dst.fill = copy(src_cell.fill)
                dst.border = copy(src_cell.border)
                dst.alignment = copy(src_cell.alignment)
                dst.number_format = src_cell.number_format
        for i, r in enumerate(rows, start=2):
            for c in range(1, max_col + 1):
                src_cell = ws.cell(r, c)
                dst = nws.cell(i, c, src_cell.value)
                if src_cell.has_style:
                    dst.font = copy(src_cell.font)
                    dst.border = copy(src_cell.border)
                    dst.alignment = copy(src_cell.alignment)
                    dst.number_format = src_cell.number_format
        for c, w in widths.items():
            if w:
                nws.column_dimensions[get_column_letter(c)].width = w
        nws.freeze_panes = "A2"
        nws.auto_filter.ref = f"A1:{get_column_letter(max_col)}{len(rows) + 1}"
        path = os.path.join(folder, name + ".xlsx")
        nwb.save(path)
        summary.append((name, len(rows), os.path.basename(path)))
        log(f"  ✔ {name}.xlsx  ({len(rows)} dòng)")

    # file tổng kết
    swb = Workbook()
    sws = swb.active
    sws.title = "Tổng kết"
    sws.append(["STT", "Tên lớp", "Số học sinh", "Tên file"])
    for i, (n, cnt, fn) in enumerate(summary, 1):
        sws.append([i, n, cnt, fn])
    last = len(summary) + 1
    sws.append([])
    sws.append(["", "TỔNG SỐ FILE ĐÃ TẠO", f"=COUNTA(B2:B{last})"])
    sws.append(["", "TỔNG SỐ HỌC SINH", f"=SUM(C2:C{last})"])
    for c in sws[1]:
        c.font = Font(bold=True, color="FFFFFF", name="Arial")
        c.fill = PatternFill("solid", fgColor="1F4E78")
        c.alignment = Alignment(horizontal="center")
    for col, w in zip("ABCD", (6, 30, 14, 40)):
        sws.column_dimensions[col].width = w
    for r in (last + 2, last + 3):
        sws.cell(r, 2).font = Font(bold=True)
        sws.cell(r, 3).font = Font(bold=True)
    swb.save(os.path.join(folder, "TONG_KET_FILE.xlsx"))
    return folder, summary


def run_gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
    import threading

    root = tk.Tk()
    root.title("Tách file học phí theo lớp")
    root.geometry("760x560")
    src_var, out_var = tk.StringVar(), tk.StringVar()
    status = tk.StringVar(value="Chọn file nguồn và nơi lưu, rồi bấm 'Tạo file'.")

    frm = ttk.Frame(root, padding=10)
    frm.pack(fill="both", expand=True)
    ttk.Label(frm, text="1. File học phí tổng:").grid(row=0, column=0, sticky="w")
    ttk.Entry(frm, textvariable=src_var, width=70).grid(row=1, column=0, sticky="we")
    ttk.Button(frm, text="Chọn file...", command=lambda: src_var.set(
        filedialog.askopenfilename(title="Chọn file học phí tổng",
                                   filetypes=[("Excel", "*.xlsx *.xlsm")]) or src_var.get()
    )).grid(row=1, column=1, padx=5)
    ttk.Label(frm, text="2. Nơi lưu (sẽ tạo thư mục mới bên trong):").grid(row=2, column=0, sticky="w", pady=(10, 0))
    ttk.Entry(frm, textvariable=out_var, width=70).grid(row=3, column=0, sticky="we")
    ttk.Button(frm, text="Chọn nơi lưu...", command=lambda: out_var.set(
        filedialog.askdirectory(title="Chọn nơi lưu") or out_var.get()
    )).grid(row=3, column=1, padx=5)

    cols = ("stt", "lop", "sohs", "file")
    tree = ttk.Treeview(frm, columns=cols, show="headings", height=14)
    for c, t, w in (("stt", "STT", 50), ("lop", "Lớp", 180), ("sohs", "Số HS", 70), ("file", "Tên file", 300)):
        tree.heading(c, text=t)
        tree.column(c, width=w)
    tree.grid(row=5, column=0, columnspan=2, sticky="nsew", pady=10)
    sb = ttk.Scrollbar(frm, command=tree.yview)
    sb.grid(row=5, column=2, sticky="ns")
    tree.configure(yscrollcommand=sb.set)
    frm.rowconfigure(5, weight=1)
    frm.columnconfigure(0, weight=1)
    ttk.Label(frm, textvariable=status, font=("Arial", 10, "bold")).grid(row=6, column=0, columnspan=2, sticky="w")

    state = {}

    def do_run():
        if not src_var.get() or not out_var.get():
            messagebox.showwarning("Thiếu thông tin", "Hãy chọn file nguồn và nơi lưu.")
            return
        try:
            status.set("Đang tạo file...")
            root.update_idletasks()
            folder, summary = split_workbook(src_var.get(), out_var.get(), log=lambda m: None)
        except Exception as e:  # noqa: BLE001
            messagebox.showerror("Lỗi", str(e))
            status.set("Có lỗi xảy ra.")
            return
        state["folder"] = folder
        tree.delete(*tree.get_children())
        for i, (n, cnt, fn) in enumerate(summary, 1):
            tree.insert("", "end", values=(i, n, cnt, fn))
        status.set(f"ĐÃ TẠO {len(summary)} FILE ({sum(x[1] for x in summary)} học sinh) trong: {folder}")
        messagebox.showinfo("Hoàn tất", f"Đã tạo {len(summary)} file.\nThư mục:\n{folder}")

    def open_folder():
        if state.get("folder"):
            try:
                os.startfile(state["folder"])  # Windows
            except Exception:  # noqa: BLE001
                import subprocess
                subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", state["folder"]])

    btn = ttk.Frame(frm)
    btn.grid(row=4, column=0, columnspan=2, pady=10, sticky="w")
    ttk.Button(btn, text="3. Tạo file theo lớp", command=do_run).pack(side="left")
    ttk.Button(btn, text="Mở thư mục kết quả", command=open_folder).pack(side="left", padx=10)
    root.mainloop()


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--src")
    ap.add_argument("--out")
    a = ap.parse_args()
    if a.src and a.out:
        f, s = split_workbook(a.src, a.out)
        print(f"Đã tạo {len(s)} file tại {f}")
    else:
        try:
            run_gui()
        except ImportError:
            print("Không có tkinter. Dùng: python tach_file_theo_lop.py --src <file> --out <thư mục>")
            sys.exit(1)
