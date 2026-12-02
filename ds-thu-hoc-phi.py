#aa
import re
import os
from pathlib import Path
from collections import defaultdict
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from openpyxl import load_workbook, Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter


# ==========================================
# CAU HINH
# ==========================================

HEADER_ROW = 1
CLASS_COL = 3       # Cot C = LOP
STT_COL = 1         # Cot A = STT

# Theo cau truc Book1.xlsx
# K:Q va S:T la cac cot tien
# R la so tin chi, khong phai tien
MONEY_COLS = list(range(11, 18)) + [19, 20]

OUTPUT_NAME = "Danh_sach_thu_tien_theo_lop.xlsx"


# ==========================================
# HAM HO TRO
# ==========================================

def clean_sheet_name(name):
    """Loai bo ky tu Excel khong cho phep."""
    name = str(name).strip()

    name = re.sub(r'[\\/*?:\[\]]', "_", name)

    if not name:
        name = "CHUA_XAC_DINH"

    return name[:31]


def unique_sheet_name(name, existing):
    """Dam bao ten Sheet khong trung nhau."""
    base = clean_sheet_name(name)
    candidate = base
    counter = 2

    existing_lower = {s.lower() for s in existing}

    while candidate.lower() in existing_lower:
        suffix = f"_{counter}"
        candidate = base[:31 - len(suffix)] + suffix
        counter += 1

    return candidate


def money_value(value):
    """Chi cong gia tri so thuc su trong Excel."""
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return value

    return 0


def style_worksheet(ws, money_cols, total_row=None):
    """Dinh dang Sheet Excel."""

    ws.freeze_panes = "D2"

    # Chi loc dong du lieu, khong gom dong tong
    last_data_row = (
        total_row - 1 if total_row else ws.max_row
    )

    if last_data_row >= 2:
        ws.auto_filter.ref = (
            f"A1:{get_column_letter(ws.max_column)}"
            f"{last_data_row}"
        )

    header_fill = PatternFill(
        "solid", fgColor="24476A"
    )

    alternate_fill = PatternFill(
        "solid", fgColor="F0F5FA"
    )

    total_fill = PatternFill(
        "solid", fgColor="D7EAD7"
    )

    thin_border = Border(
        bottom=Side(style="thin", color="DDDDDD")
    )

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = Font(
            name="Arial",
            size=10,
            bold=True,
            color="FFFFFF"
        )
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True
        )

    ws.row_dimensions[1].height = 45

    for row in ws.iter_rows(min_row=2):
        for cell in row:

            cell.font = Font(
                name="Arial", size=10
            )

            cell.border = thin_border

            if cell.row % 2 == 0:
                cell.fill = alternate_fill

            if cell.column in money_cols:
                cell.number_format = '#,##0.##'

            if cell.column == STT_COL:
                cell.alignment = Alignment(
                    horizontal="center"
                )

    if total_row:
        for cell in ws[total_row]:
            cell.fill = total_fill
            cell.font = Font(
                name="Arial",
                bold=True,
                size=10
            )

    # Tu dong dieu chinh do rong cot
    for col in ws.columns:
        letter = get_column_letter(col[0].column)

        max_length = max(
            (
                len(str(cell.value))
                for cell in col
                if cell.value is not None
            ),
            default=10
        )

        ws.column_dimensions[letter].width = min(
            max(max_length + 3, 13), 40
        )


# ==========================================
# GIAO DIEN TKINTER
# ==========================================

class StudentFeeApp:

    def __init__(self, root):

        self.root = root
        self.root.title(
            "Tach danh sach hoc sinh theo lop"
        )
        self.root.geometry("950x650")

        self.input_file = tk.StringVar()
        self.output_folder = tk.StringVar()

        self.build_ui()

    def build_ui(self):

        main = ttk.Frame(
            self.root, padding=20
        )
        main.pack(
            fill="both", expand=True
        )

        ttk.Label(
            main,
            text="PHAN LOAI HOC SINH THEO LOP",
            font=("Arial", 16, "bold")
        ).pack(pady=(0, 15))

        ttk.Label(
            main,
            text="File Excel tong:"
        ).pack(anchor="w")

        row1 = ttk.Frame(main)
        row1.pack(fill="x", pady=5)

        ttk.Entry(
            row1,
            textvariable=self.input_file
        ).pack(
            side="left",
            fill="x",
            expand=True
        )

        ttk.Button(
            row1,
            text="Chon file",
            command=self.select_file
        ).pack(side="left", padx=5)

        ttk.Label(
            main,
            text="Thu muc luu ket qua:"
        ).pack(anchor="w", pady=(12, 0))

        row2 = ttk.Frame(main)
        row2.pack(fill="x", pady=5)

        ttk.Entry(
            row2,
            textvariable=self.output_folder
        ).pack(
            side="left",
            fill="x",
            expand=True
        )

        ttk.Button(
            row2,
            text="Chon noi luu",
            command=self.select_folder
        ).pack(side="left", padx=5)

        ttk.Button(
            main,
            text="TAO FILE EXCEL NHIEU SHEET",
            command=self.process
        ).pack(
            fill="x",
            pady=20,
            ipady=8
        )

        ttk.Label(
            main,
            text="BANG TONG KET:",
            font=("Arial", 11, "bold")
        ).pack(anchor="w")

        columns = (
            "class",
            "students",
            "amount",
            "sheet"
        )

        self.tree = ttk.Treeview(
            main,
            columns=columns,
            show="headings",
            height=12
        )

        column_config = [
            ("class", "Lop", 150),
            ("students", "So sinh vien", 130),
            ("amount", "Tong cac khoan tien", 200),
            ("sheet", "Ten Sheet", 180)
        ]

        for key, title, width in column_config:
            self.tree.heading(
                key, text=title
            )
            self.tree.column(
                key, width=width
            )

        self.tree.pack(
            fill="both",
            expand=True
        )

        self.status = ttk.Label(
            main,
            text="Chua xu ly du lieu",
            font=("Arial", 11, "bold")
        )
        self.status.pack(pady=12)

    def select_file(self):

        path = filedialog.askopenfilename(
            title="Chon file Excel tong",
            filetypes=[
                ("Excel files", "*.xlsx")
            ]
        )

        if path:
            self.input_file.set(path)

    def select_folder(self):

        path = filedialog.askdirectory(
            title="Chon thu muc luu"
        )

        if path:
            self.output_folder.set(path)

    # ======================================
    # XU LY EXCEL
    # ======================================

    def process(self):

        source = self.input_file.get()
        destination = self.output_folder.get()

        if not source or not destination:
            messagebox.showwarning(
                "Thieu thong tin",
                "Vui long chon file Excel va noi luu."
            )
            return

        try:

            source_wb = load_workbook(
                source,
                read_only=True,
                data_only=True
            )

            source_ws = source_wb.active

            headers = [
                cell.value
                for cell in source_ws[HEADER_ROW]
            ]

            if str(headers[0]).strip().upper() != "STT":
                raise ValueError(
                    "O A1 phai la STT."
                )

            class_header = str(
                headers[CLASS_COL - 1]
            ).strip().upper()

            if class_header not in ("LỚP", "LOP"):
                raise ValueError(
                    "Cot C phai la cot LOP."
                )

            # Nhom hoc sinh theo lop
            grouped = defaultdict(list)

            for row in source_ws.iter_rows(
                min_row=HEADER_ROW + 1,
                values_only=True
            ):

                if not any(
                    value is not None
                    for value in row
                ):
                    continue

                class_value = row[CLASS_COL - 1]

                if (
                    class_value is None
                    or not str(class_value).strip()
                ):
                    class_name = "CHUA_XAC_DINH"
                else:
                    class_name = str(
                        class_value
                    ).strip()

                grouped[class_name].append(row)

            if not grouped:
                raise ValueError(
                    "Khong co du lieu hoc sinh."
                )

            # Tao mot workbook duy nhat
            output_wb = Workbook()

            summary_ws = output_wb.active
            summary_ws.title = "TONG KET"

            results = []

            # Tao tung Sheet lop
            for class_name in sorted(grouped):

                students = grouped[class_name]

                sheet_name = unique_sheet_name(
                    class_name,
                    output_wb.sheetnames
                )

                ws = output_wb.create_sheet(
                    title=sheet_name
                )

                # Giu nguyen dong tieu de
                ws.append(headers)

                totals = {
                    col: 0
                    for col in MONEY_COLS
                    if col <= len(headers)
                }

                # Danh lai STT tu 1
                for stt, original_row in enumerate(
                    students, start=1
                ):

                    row_data = list(original_row)

                    # Chi thay doi cot A
                    row_data[STT_COL - 1] = stt

                    ws.append(row_data)

                    # Tong tien tung cot
                    for col in totals:
                        if col <= len(original_row):
                            totals[col] += money_value(
                                original_row[col - 1]
                            )

                # Dong tong cong
                total_row = ws.max_row + 1

                ws.cell(
                    total_row,
                    4,
                    "TONG CONG"
                )

                for col, amount in totals.items():
                    ws.cell(
                        total_row,
                        col,
                        amount
                    )

                style_worksheet(
                    ws,
                    list(totals.keys()),
                    total_row=total_row
                )

                results.append({
                    "class": class_name,
                    "students": len(students),
                    "totals": totals,
                    "amount": sum(totals.values()),
                    "sheet": sheet_name
                })

            # ==================================
            # TAO SHEET TONG KET
            # ==================================

            valid_money_cols = [
                col for col in MONEY_COLS
                if col <= len(headers)
            ]

            summary_headers = [
                "LOP",
                "SO SINH VIEN"
            ]

            for col in valid_money_cols:
                summary_headers.append(
                    headers[col - 1]
                )

            summary_headers.extend([
                "TONG CAC KHOAN TIEN",
                "TEN SHEET"
            ])

            summary_ws.append(
                summary_headers
            )

            for result in results:

                values = [
                    result["class"],
                    result["students"]
                ]

                values.extend(
                    result["totals"][col]
                    for col in valid_money_cols
                )

                values.extend([
                    result["amount"],
                    result["sheet"]
                ])

                summary_ws.append(values)

            # Tong tat ca lop
            total_students = sum(
                r["students"]
                for r in results
            )

            grand_totals = {
                col: sum(
                    r["totals"][col]
                    for r in results
                )
                for col in valid_money_cols
            }

            grand_amount = sum(
                grand_totals.values()
            )

            summary_ws.append(
                ["TONG CONG", total_students]
                + [
                    grand_totals[col]
                    for col in valid_money_cols
                ]
                + [
                    grand_amount,
                    f"{len(results)} lop"
                ]
            )

            summary_money_cols = list(
                range(
                    3,
                    3 + len(valid_money_cols) + 1
                )
            )

            style_worksheet(
                summary_ws,
                summary_money_cols,
                total_row=summary_ws.max_row
            )

            # ==================================
            # LUU FILE
            # ==================================

            output_path = (
                Path(destination) / OUTPUT_NAME
            )

            # Khong ghi de file da co
            if output_path.exists():
                timestamp = datetime.now().strftime(
                    "%Y%m%d_%H%M%S"
                )
                output_path = (
                    Path(destination)
                    / f"Danh_sach_thu_tien_{timestamp}.xlsx"
                )

            output_wb.save(output_path)
            output_wb.close()
            source_wb.close()

            # ==================================
            # CAP NHAT GIAO DIEN
            # ==================================

            for item in self.tree.get_children():
                self.tree.delete(item)

            for result in results:
                self.tree.insert(
                    "",
                    "end",
                    values=(
                        result["class"],
                        result["students"],
                        f'{result["amount"]:,.0f}',
                        result["sheet"]
                    )
                )

            self.status.config(
                text=(
                    f"Hoan thanh: 1 file Excel | "
                    f"{len(results)} lop | "
                    f"{total_students} sinh vien | "
                    f"{grand_amount:,.0f} VND"
                )
            )

            messagebox.showinfo(
                "Thanh cong",
                f"Da tao 1 file Excel.\n"
                f"So Sheet lop: {len(results)}\n"
                f"Tong so Sheet: {len(results) + 1}\n"
                f"So sinh vien: {total_students}\n\n"
                f"File: {output_path}"
            )

            os.startfile(str(output_path))

        except Exception as exc:
            messagebox.showerror(
                "Loi xu ly",
                str(exc)
            )


# ==========================================
# CHAY CHUONG TRINH
# ==========================================

if __name__ == "__main__":

    root = tk.Tk()

    app = StudentFeeApp(root)

    root.mainloop()
