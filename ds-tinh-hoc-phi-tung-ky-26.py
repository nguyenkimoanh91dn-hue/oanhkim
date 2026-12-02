
import os
import re
from pathlib import Path
from collections import defaultdict
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


HEADER_ROW = 1
CLASS_COLUMN = 3  # Cot C = Lop


def safe_filename(name):
    name = str(name).strip()
    name = re.sub(r'[\\/:*?"<>|]', "_", name)
    name = name.rstrip(". ")
    return name or "Khong_ro_lop"


def money_value(value):
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value)

    if isinstance(value, str):
        text = value.strip().replace(" ", "")
        text = re.sub(r"[₫đĐ]", "", text)

        if not text:
            return 0

        # Ho tro so tien Viet Nam: 1.500.000
        if re.fullmatch(r"-?\d{1,3}(\.\d{3})+", text):
            text = text.replace(".", "")
        elif re.fullmatch(r"-?\d{1,3}(,\d{3})+", text):
            text = text.replace(",", "")
        else:
            text = text.replace(",", "")

        try:
            return float(text)
        except ValueError:
            return 0

    return 0


def format_sheet(ws, money_columns=None):
    money_columns = money_columns or []

    header_fill = PatternFill("solid", fgColor="24476A")
    header_font = Font(color="FFFFFF", bold=True)
    border = Border(
        bottom=Side(style="thin", color="DDDDDD")
    )

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True
        )

    ws.row_dimensions[1].height = 32

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.border = border

            if cell.row % 2 == 0:
                cell.fill = PatternFill(
                    "solid", fgColor="F0F5FA"
                )

            if cell.column in money_columns:
                cell.number_format = '#,##0.##'

    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        max_len = max(
            len(str(c.value or "")) for c in col
        )
        ws.column_dimensions[letter].width = min(
            max(max_len + 3, 13), 45
        )


class StudentFeeApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Tach danh sach thu tien theo lop")
        self.root.geometry("900x650")

        self.input_path = tk.StringVar()
        self.output_path = tk.StringVar()
        self.sheet_name = tk.StringVar()
        self.money_column = tk.StringVar()

        self.headers = []
        self.workbook = None

        self.build_ui()

    def build_ui(self):
        frame = ttk.Frame(self.root, padding=20)
        frame.pack(fill="both", expand=True)

        ttk.Label(
frame,
            text="PHAN LOAI VA TONG KET THU TIEN HOC SINH",
            font=("Arial", 15, "bold")
        ).pack(pady=10)

        ttk.Label(
            frame, text="File Excel tong:"
        ).pack(anchor="w")

        row1 = ttk.Frame(frame)
        row1.pack(fill="x", pady=5)

        ttk.Entry(
            row1, textvariable=self.input_path
        ).pack(side="left", fill="x", expand=True)

        ttk.Button(
            row1, text="Chon file",
            command=self.choose_file
        ).pack(side="left", padx=5)

        ttk.Label(
            frame, text="Thu muc luu ket qua:"
        ).pack(anchor="w", pady=(12, 0))

        row2 = ttk.Frame(frame)
        row2.pack(fill="x", pady=5)

        ttk.Entry(
            row2, textvariable=self.output_path
        ).pack(side="left", fill="x", expand=True)

        ttk.Button(
            row2, text="Chon thu muc",
            command=self.choose_folder
        ).pack(side="left", padx=5)

        ttk.Label(
            frame, text="Sheet chua danh sach:"
        ).pack(anchor="w", pady=(12, 0))

        self.sheet_combo = ttk.Combobox(
            frame,
            textvariable=self.sheet_name,
            state="readonly"
        )
        self.sheet_combo.pack(fill="x")
        self.sheet_combo.bind(
            "<<ComboboxSelected>>",
            lambda event: self.load_headers()
        )

        ttk.Label(
            frame,
            text="Chon cot tien can tinh tong:"
        ).pack(anchor="w", pady=(12, 0))

        self.money_combo = ttk.Combobox(
            frame,
            textvariable=self.money_column,
            state="readonly"
        )
        self.money_combo.pack(fill="x")

        ttk.Button(
            frame,
            text="TAO FILE EXCEL THEO TUNG LOP",
            command=self.process
        ).pack(fill="x", pady=20, ipady=8)

        ttk.Label(
            frame,
            text="Bang tong ket:"
        ).pack(anchor="w")

        columns = ("class", "students", "amount", "filename")

        self.tree = ttk.Treeview(
            frame, columns=columns,
            show="headings", height=12
        )

        for key, title, width in [
            ("class", "Lop", 120),
            ("students", "So hoc sinh", 120),
            ("amount", "Tong tien", 160),
            ("filename", "Ten file", 260)
        ]:
            self.tree.heading(key, text=title)
            self.tree.column(key, width=width)

        self.tree.pack(fill="both", expand=True)

        self.summary_label = ttk.Label(
            frame,
            text="Chua xu ly du lieu.",
            font=("Arial", 11, "bold")
        )
        self.summary_label.pack(pady=10)

    def choose_file(self):
        path = filedialog.askopenfilename(
            title="Chon file Excel tong",
            filetypes=[("Excel files", "*.xlsx")]
        )

        if not path:
            return

        self.input_path.set(path)

        try:
            if self.workbook:
self.workbook.close()

            self.workbook = load_workbook(
                path, read_only=True, data_only=True
            )

            self.sheet_combo["values"] = (
                self.workbook.sheetnames
            )
            self.sheet_name.set(
                self.workbook.sheetnames[0]
            )
            self.load_headers()

        except Exception as exc:
            messagebox.showerror("Loi", str(exc))

    def choose_folder(self):
        path = filedialog.askdirectory(
            title="Chon noi luu ket qua"
        )

        if path:
            self.output_path.set(path)

    def load_headers(self):
        if not self.workbook:
            return

        ws = self.workbook[self.sheet_name.get()]
        self.headers = [
            str(c.value).strip() if c.value is not None else ""
            for c in ws[HEADER_ROW]
        ]

        options = [
            f"{get_column_letter(i)} - {name}"
            for i, name in enumerate(self.headers, 1)
        ]

        self.money_combo["values"] = options

        # Uu tien cot co ten Tong tien / Thuc thu
        selected = ""
        for option in options:
            lower = option.lower()
            if any(word in lower for word in [
                "thuc thu", "tong tien", "so tien",
                "da thu", "thanh tien"
            ]):
                selected = option
                break

        self.money_column.set(selected)

    def process(self):
        source = self.input_path.get()
        destination = self.output_path.get()
        sheet = self.sheet_name.get()
        money_option = self.money_column.get()

        if not source or not destination:
            messagebox.showwarning(
                "Thieu thong tin",
                "Vui long chon file va thu muc luu."
            )
            return

        if not money_option:
            messagebox.showwarning(
                "Thieu cot tien",
                "Vui long chon cot tien can tinh tong."
            )
            return

        try:
            money_col = int(
                re.match(r"([A-Z]+)", money_option).group(1),
                36
            ) if False else self.column_index(
                money_option.split(" - ")[0]
            )

            wb = load_workbook(
                source, read_only=True, data_only=True
            )
            ws = wb[sheet]

            headers = [
                cell.value for cell in ws[HEADER_ROW]
            ]

            grouped = defaultdict(list)

            for row in ws.iter_rows(
                min_row=HEADER_ROW + 1,
                values_only=True
            ):
                if not any(v is not None for v in row):
                    continue

                class_name = row[CLASS_COLUMN - 1]

                if class_name is None or str(class_name).strip() == "":
                    continue

                grouped[str(class_name).strip()].append(row)

            if not grouped:
raise ValueError(
                    "Khong tim thay lop nao trong cot C."
                )

            timestamp = datetime.now().strftime(
                "%Y%m%d_%H%M%S"
            )

            folder = Path(destination) / (
                f"Danh_sach_thu_tien_{timestamp}"
            )
            folder.mkdir(parents=True, exist_ok=True)

            results = []
            used_names = set()

            for class_name in sorted(grouped):
                students = grouped[class_name]

                out_wb = Workbook()
                out_ws = out_wb.active
                out_ws.title = "Danh sach"

                out_ws.append(headers)

                total = 0

                for row in students:
                    out_ws.append(list(row))
                    total += money_value(
                        row[money_col - 1]
                    )

                format_sheet(
                    out_ws, money_columns=[money_col]
                )

                base = safe_filename(class_name)
                filename = base + ".xlsx"
                counter = 2

                while filename.lower() in used_names:
                    filename = f"{base}_{counter}.xlsx"
                    counter += 1

                used_names.add(filename.lower())

                out_wb.save(folder / filename)
                out_wb.close()

                results.append((
                    class_name,
                    len(students),
                    total,
                    filename
                ))

            # Tao file tong ket
            summary_wb = Workbook()
            summary_ws = summary_wb.active
            summary_ws.title = "Tong ket"

            summary_ws.append([
                "Lop", "So hoc sinh",
                "Tong tien thu", "Ten file"
            ])

            for result in results:
                summary_ws.append(list(result))

            total_students = sum(r[1] for r in results)
            total_amount = sum(r[2] for r in results)

            summary_ws.append([
                "TONG CONG",
                total_students,
                total_amount,
                f"{len(results)} file lop"
            ])

            format_sheet(
                summary_ws, money_columns=[3]
            )

            summary_wb.save(folder / "TONG_KET.xlsx")
            summary_wb.close()
            wb.close()

            # Cap nhat giao dien
            for item in self.tree.get_children():
                self.tree.delete(item)

            for name, count, amount, filename in results:
                self.tree.insert(
                    "", "end",
                    values=(
                        name,
                        count,
                        f"{amount:,.0f}",
                        filename
                    )
                )

            self.summary_label.config(
                text=(
                    f"Da tao {len(results)} file lop | "
f"{total_students} hoc sinh | "
                    f"Tong tien: {total_amount:,.0f} VND"
                )
            )

            messagebox.showinfo(
                "Hoan thanh",
                f"Da tao {len(results)} file lop.\n"
                f"Da tao 1 file tong ket.\n\n"
                f"Thu muc: {folder}"
            )

            os.startfile(folder)

        except Exception as exc:
            messagebox.showerror(
                "Loi xu ly", str(exc)
            )

    @staticmethod
    def column_index(letters):
        result = 0
        for char in letters.upper():
            result = result * 26 + ord(char) - ord("A") + 1
        return result


if __name__ == "__main__":
    root = tk.Tk()
    app = StudentFeeApp(root)
    root.mainloop()