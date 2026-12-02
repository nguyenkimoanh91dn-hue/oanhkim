#!/usr/bin/env python3
"""
TẠO PHIẾU LƯƠNG PDF - có giao diện (Tkinter)

Cài đặt (1 lần):   python -m pip install pandas openpyxl reportlab pypdf
Chạy:              python phieu_luong_gui.py
"""
import csv, math, os, re, sys, time
from datetime import datetime
import pandas as pd
from pypdf import PdfReader, PdfWriter
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (HRFlowable, Paragraph, SimpleDocTemplate,
                                Spacer, Table, TableStyle)

# ----------------------------------------------------------------- CẤU HÌNH
SHEET = 0                      # sheet chứa bảng lương
FIRST_ROW, LAST_ROW = 8, 44    # vùng dòng (0-based) chứa nhân viên; dòng không có mã NV sẽ bị bỏ qua
NGUOI_LAP = "Nguyễn Kim Oanh"
TRUONG = "TRƯỜNG CAO ĐẲNG CÔNG NGHỆ - NGOẠI THƯƠNG"
BO = "BỘ GIÁO DỤC VÀ ĐÀO TẠO"
ENCRYPT = True                 # đặt mật khẩu cho từng file PDF (mật khẩu = 6 số cuối tài khoản)

FONT_CANDIDATES = [            # (regular, bold) - cần font hỗ trợ tiếng Việt
    ("C:/Windows/Fonts/arial.ttf", "C:/Windows/Fonts/arialbd.ttf"),
    ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
    ("/Library/Fonts/Arial.ttf", "/Library/Fonts/Arial Bold.ttf"),
]

# Vị trí cột trong Excel (0-based)
COL = dict(stt=0, ma=1, tk=2, ten=4, pb=5, hs=6, bac=7, hd_lcb=11, hd_ht=12, hd_tong=13,
           ngay_cong=14, truc=15, vuot=16, luong_nc=17, kn=18, pcgd=19, pcct=20, com=21,
           tong_tn=22, bhxh=23, dp=24, thue=26, tru_khac=27, tong_kt=28, thuc_nhan=29)

# ----------------------------------------------------------------- TIỆN ÍCH
def register_font():
    for reg, bold in FONT_CANDIDATES:
        if os.path.exists(reg):
            pdfmetrics.registerFont(TTFont("VN", reg))
            pdfmetrics.registerFont(TTFont("VN-B", bold if os.path.exists(bold) else reg))
            return
    sys.exit("Không tìm thấy font tiếng Việt. Hãy sửa FONT_CANDIDATES trỏ tới file .ttf trên máy bạn.")

def clean(v):
    s = str(v).strip()
    return "" if s in ("nan", "None") else re.sub(r"\s+", " ", s)

def money(v):
    try:
        f = float(v)
        return "-" if math.isnan(f) or f == 0 else f"{int(round(f)):,}".replace(",", ".")
    except (TypeError, ValueError):
        return "-"

def style(size, bold=False, align=TA_LEFT, color=colors.black):
    return ParagraphStyle("s", fontName="VN-B" if bold else "VN", fontSize=size, textColor=color,
                          alignment=align, spaceAfter=2, leading=size * 1.35)

NAVY, LIGHT, SEC = colors.HexColor("#003366"), colors.HexColor("#E8F0FE"), colors.HexColor("#CFE2FF")

# ----------------------------------------------------------------- ĐỌC EXCEL
def read_employees(path):
    df = pd.read_excel(path, sheet_name=SHEET, header=None)
    out = []
    for i in range(FIRST_ROW, len(df)):
        r = df.iloc[i]
        if any("tổng cộng" in str(x).lower() for x in r[:6]):   # hết bảng
            break
        ma = clean(r[COL["ma"]])
        if not ma:                       # dòng tiêu đề nhóm
            continue
        out.append({k: r[c] for k, c in COL.items()} | {"ma": ma})
    return out

# ----------------------------------------------------------------- TẠO PDF
def build_slip(e, thang, path):
    doc = SimpleDocTemplate(path, pagesize=A4, leftMargin=1.5*cm, rightMargin=1.5*cm,
                            topMargin=1.5*cm, bottomMargin=1.5*cm)
    s = [Paragraph(BO, style(8)), Paragraph(TRUONG, style(9, True)),
         HRFlowable(width="100%", thickness=1.5, color=NAVY), Spacer(1, .25*cm),
         Paragraph(f"PHIẾU LƯƠNG THÁNG {thang}", style(14, True, TA_CENTER, NAVY)), Spacer(1, .3*cm)]

    info = Table([["Họ và tên:", clean(e["ten"]), "Mã NV:", e["ma"]],
                  ["Phòng/Ban:", clean(e["pb"]), "Tài khoản:", clean(e["tk"])],
                  ["Hệ số lương:", clean(e["hs"]), "Bậc:", clean(e["bac"])]],
                 colWidths=[3.2*cm, 7*cm, 3*cm, 4.8*cm])
    info.setStyle(TableStyle([("FONTNAME", (0, 0), (-1, -1), "VN"), ("FONTNAME", (0, 0), (0, -1), "VN-B"),
                              ("FONTNAME", (2, 0), (2, -1), "VN-B"), ("FONTSIZE", (0, 0), (-1, -1), 9),
                              ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                              ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4)]))
    s += [info, Spacer(1, .35*cm)]

    rows = [["CHỈ TIÊU", "SỐ TIỀN (VNĐ)"],
            ["I. THU NHẬP THEO HỢP ĐỒNG", ""],
            ["1. Lương cơ bản", money(e["hd_lcb"])],
            ["2. Hỗ trợ khác", money(e["hd_ht"])],
            ["3. Tổng lương theo hợp đồng", money(e["hd_tong"])],
            ["II. THU NHẬP THỰC TẾ", ""],
            ["4. Ngày công", clean(e["ngay_cong"])],
            ["5. Trực ngoài giờ", clean(e["truc"])],
            ["6. Công vượt chuyển tháng sau", clean(e["vuot"])],
            ["7. Lương theo ngày công", money(e["luong_nc"])],
            ["8. Kiêm nhiệm", money(e["kn"])],
            ["9. Phụ cấp giảng dạy / PC khác", money(e["pcgd"])],
            ["10. Phụ cấp coi thi, chấm thi", money(e["pcct"])],
            ["11. Cơm ca", money(e["com"])],
            ["Tổng thu nhập", money(e["tong_tn"])],
            ["III. CÁC KHOẢN KHẤU TRỪ", ""],
            ["12. BHXH - BHYT - BHTN", money(e["bhxh"])],
            ["13. Đoàn phí công đoàn", money(e["dp"])],
            ["14. Thuế TNCN", money(e["thue"])],
            ["15. Trừ khác", money(e["tru_khac"])],
            ["Tổng các khoản khấu trừ", money(e["tong_kt"])],
            ["TỔNG LƯƠNG THỰC NHẬN", money(e["thuc_nhan"])]]
    t = Table(rows, colWidths=[13*cm, 5*cm])
    st = [("BACKGROUND", (0, 0), (-1, 0), NAVY), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
          ("FONTNAME", (0, 0), (-1, 0), "VN-B"), ("FONTSIZE", (0, 0), (-1, 0), 10), ("ALIGN", (0, 0), (-1, 0), "CENTER"),
          ("BACKGROUND", (0, -1), (-1, -1), NAVY), ("TEXTCOLOR", (0, -1), (-1, -1), colors.white),
          ("FONTNAME", (0, -1), (-1, -1), "VN-B"), ("FONTSIZE", (0, -1), (-1, -1), 11),
          ("FONTNAME", (0, 1), (0, -2), "VN-B"), ("FONTNAME", (1, 1), (1, -2), "VN"), ("FONTSIZE", (0, 1), (-1, -2), 9),
          ("ALIGN", (1, 1), (1, -1), "RIGHT"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
          ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
          ("LEFTPADDING", (0, 0), (-1, -1), 8), ("RIGHTPADDING", (0, 0), (-1, -1), 8),
          ("GRID", (0, 0), (-1, -1), .5, colors.HexColor("#AAAAAA")),
          ("ROWBACKGROUNDS", (0, 2), (-1, -2), [colors.white, LIGHT])]
    for r in (1, 5, 15):
        st += [("BACKGROUND", (0, r), (-1, r), SEC), ("SPAN", (0, r), (1, r))]
    for r in (14, 20):
        st += [("BACKGROUND", (0, r), (-1, r), colors.HexColor("#F2F2F2"))]
    t.setStyle(TableStyle(st))
    s += [t, Spacer(1, .6*cm)]

    sig = Table([["NGƯỜI DUYỆT", "BAN GIÁM HIỆU", "PHÒNG NHÂN SỰ", "PHÒNG KẾ TOÁN", "NGƯỜI LẬP"],
                 [""] * 5, [""] * 5, ["", "", "", "", NGUOI_LAP], ["KÝ NHẬN", "", "", "", ""]],
                colWidths=[3.4*cm, 3.6*cm, 3.6*cm, 3.6*cm, 3.8*cm])
    sig.setStyle(TableStyle([("FONTNAME", (0, 0), (-1, 0), "VN-B"), ("FONTNAME", (0, 1), (-1, -1), "VN"),
                             ("FONTSIZE", (0, 0), (-1, -1), 8), ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                             ("VALIGN", (0, 0), (-1, -1), "TOP")]))
    s.append(sig)
    doc.build(s)

def protect(path, password):
    reader, writer = PdfReader(path), PdfWriter()
    for p in reader.pages:
        writer.add_page(p)
    writer.encrypt(password)
    with open(path, "wb") as f:
        writer.write(f)

def pdf_password(e):
    digits = re.sub(r"\D", "", clean(e["tk"]))
    return digits[-6:] if len(digits) >= 6 else e["ma"]

# ----------------------------------------------------------------- LÕI XỬ LÝ
def generate(excel, base_dir, thang, encrypt=True, combine=False, progress=None):
    """Tạo thư mục riêng trong base_dir, xuất phiếu từng người. Trả về (thư mục, danh sách kết quả)."""
    register_font()
    emps = read_employees(excel)
    if not emps:
        raise ValueError("Không đọc được nhân viên nào. Kiểm tra lại file Excel / bố cục cột.")

    folder = os.path.join(base_dir, "PhieuLuong_" + thang.replace("/", "-"))
    if os.path.exists(folder):                      # tránh lẫn với lần chạy trước
        folder += datetime.now().strftime("_%H%M%S")
    os.makedirs(folder)

    results, merged = [], PdfWriter()
    for i, e in enumerate(emps, 1):
        name = re.sub(r"[^\w\-]+", "_", clean(e["ten"]))
        path = os.path.join(folder, f"{e['ma'].replace(' ', '')}_{name}_{thang.replace('/', '-')}.pdf")
        pw = pdf_password(e) if encrypt else ""
        try:
            build_slip(e, thang, path)
            if combine:
                for p in PdfReader(path).pages:
                    merged.add_page(p)
            if encrypt:
                protect(path, pw)
            status = "Đã tạo"
        except Exception as ex:                      # một người lỗi không làm hỏng cả đợt
            status = f"Lỗi: {ex}"
        try:
            net = float(e["thuc_nhan"])
            net = 0 if math.isnan(net) else net
        except (TypeError, ValueError):
            net = 0
        row = dict(stt=i, ma=e["ma"], ten=clean(e["ten"]), thuc_nhan=net, file=os.path.basename(path),
                   mat_khau=pw, status=status)
        results.append(row)
        if progress:
            progress(i, len(emps), row)

    if combine:
        with open(os.path.join(folder, f"TatCa_{thang.replace('/', '-')}.pdf"), "wb") as f:
            merged.write(f)
    with open(os.path.join(folder, "tong_ket.csv"), "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["STT", "Mã NV", "Họ tên", "Thực nhận", "Tên file", "Mật khẩu PDF", "Trạng thái"])
        for r in results:
            w.writerow([r["stt"], r["ma"], r["ten"], int(round(r["thuc_nhan"])), r["file"], r["mat_khau"], r["status"]])
    return folder, results

# ----------------------------------------------------------------- GIAO DIỆN
def run_gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root = tk.Tk()
    root.title("Tạo phiếu lương PDF")
    root.geometry("980x640")
    root.minsize(860, 560)

    excel_var, out_var = tk.StringVar(), tk.StringVar()
    now = datetime.now()
    thang_var = tk.StringVar(value=f"{now.month:02d}/{now.year}")
    enc_var, comb_var = tk.BooleanVar(value=True), tk.BooleanVar(value=False)
    state = {"folder": None}

    frm = ttk.Frame(root, padding=12)
    frm.pack(fill="x")
    frm.columnconfigure(1, weight=1)

    def pick_excel():
        p = filedialog.askopenfilename(title="Chọn file bảng lương",
                                       filetypes=[("Excel", "*.xlsx *.xlsm *.xls"), ("Tất cả", "*.*")])
        if p:
            excel_var.set(p)
            if not out_var.get():
                out_var.set(os.path.dirname(p))      # mặc định lưu cạnh file Excel

    def pick_out():
        p = filedialog.askdirectory(title="Chọn nơi lưu (sẽ tạo thư mục con chứa phiếu lương)")
        if p:
            out_var.set(p)

    ttk.Label(frm, text="File Excel:").grid(row=0, column=0, sticky="w", pady=4)
    ttk.Entry(frm, textvariable=excel_var).grid(row=0, column=1, sticky="ew", padx=6)
    ttk.Button(frm, text="Chọn file...", command=pick_excel).grid(row=0, column=2)

    ttk.Label(frm, text="Nơi lưu:").grid(row=1, column=0, sticky="w", pady=4)
    ttk.Entry(frm, textvariable=out_var).grid(row=1, column=1, sticky="ew", padx=6)
    ttk.Button(frm, text="Chọn thư mục...", command=pick_out).grid(row=1, column=2)

    opt = ttk.Frame(frm)
    opt.grid(row=2, column=0, columnspan=3, sticky="w", pady=4)
    ttk.Label(opt, text="Tháng/Năm:").pack(side="left")
    ttk.Entry(opt, textvariable=thang_var, width=9).pack(side="left", padx=(6, 18))
    ttk.Checkbutton(opt, text="Đặt mật khẩu PDF (6 số cuối tài khoản)", variable=enc_var).pack(side="left", padx=(0, 18))
    ttk.Checkbutton(opt, text="Tạo thêm 1 file gộp tất cả (không mật khẩu)", variable=comb_var).pack(side="left")

    btns = ttk.Frame(frm)
    btns.grid(row=3, column=0, columnspan=3, sticky="w", pady=(8, 0))
    run_btn = ttk.Button(btns, text="▶  Tạo phiếu lương")
    run_btn.pack(side="left")
    open_btn = ttk.Button(btns, text="Mở thư mục kết quả", state="disabled")
    open_btn.pack(side="left", padx=10)

    prog = ttk.Progressbar(root, mode="determinate")
    prog.pack(fill="x", padx=12, pady=(10, 4))
    summary = tk.StringVar(value="Chọn file Excel rồi bấm \"Tạo phiếu lương\".")
    ttk.Label(root, textvariable=summary, font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=12, pady=(0, 6))

    cols = ("stt", "ma", "ten", "net", "file", "pw", "st")
    heads = ("STT", "Mã NV", "Họ tên", "Thực nhận", "Tên file", "Mật khẩu", "Trạng thái")
    widths = (45, 70, 180, 100, 300, 80, 90)
    box = ttk.Frame(root)
    box.pack(fill="both", expand=True, padx=12, pady=(0, 12))
    tree = ttk.Treeview(box, columns=cols, show="headings")
    for c, h, w in zip(cols, heads, widths):
        tree.heading(c, text=h)
        tree.column(c, width=w, anchor="e" if c == "net" else "w")
    tree.tag_configure("err", foreground="#B00020")
    sb = ttk.Scrollbar(box, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=sb.set)
    tree.pack(side="left", fill="both", expand=True)
    sb.pack(side="right", fill="y")

    def on_progress(i, n, row):
        prog["maximum"], prog["value"] = n, i
        tree.insert("", "end", tags=("err",) if row["status"].startswith("Lỗi") else (),
                    values=(row["stt"], row["ma"], row["ten"], f"{int(round(row['thuc_nhan'])):,}".replace(",", "."),
                            row["file"], row["mat_khau"], row["status"]))
        tree.yview_moveto(1)
        summary.set(f"Đang xử lý {i}/{n} ...")
        root.update_idletasks()

    def open_folder():
        if not state["folder"]:
            return
        if sys.platform.startswith("win"):
            os.startfile(state["folder"])
        elif sys.platform == "darwin":
            os.system(f'open "{state["folder"]}"')
        else:
            os.system(f'xdg-open "{state["folder"]}"')
    open_btn.configure(command=open_folder)

    def run():
        excel, out, thang = excel_var.get().strip(), out_var.get().strip(), thang_var.get().strip()
        if not os.path.isfile(excel):
            return messagebox.showwarning("Thiếu thông tin", "Hãy chọn file Excel bảng lương.")
        if not os.path.isdir(out):
            return messagebox.showwarning("Thiếu thông tin", "Hãy chọn thư mục lưu hợp lệ.")
        if not re.fullmatch(r"(0?[1-9]|1[0-2])/\d{4}", thang):
            return messagebox.showwarning("Sai định dạng", "Tháng/Năm phải có dạng 10/2026.")
        tree.delete(*tree.get_children())
        run_btn.configure(state="disabled")
        open_btn.configure(state="disabled")
        root.update_idletasks()
        try:
            folder, results = generate(excel, out, thang, enc_var.get(), comb_var.get(), on_progress)
        except Exception as ex:
            summary.set("Có lỗi, chưa tạo được phiếu.")
            messagebox.showerror("Lỗi", str(ex))
            run_btn.configure(state="normal")
            return
        ok = sum(r["status"] == "Đã tạo" for r in results)
        bad = len(results) - ok
        total = sum(r["thuc_nhan"] for r in results)
        state["folder"] = folder
        summary.set(f"TỔNG KẾT: đọc {len(results)} nhân viên  |  tạo thành công {ok} file  |  lỗi {bad}  |  "
                    f"tổng thực nhận {int(round(total)):,} đ".replace(",", "."))
        run_btn.configure(state="normal")
        open_btn.configure(state="normal")
        messagebox.showinfo("Hoàn tất",
                            f"Đã tạo {ok}/{len(results)} phiếu lương.\n\nThư mục:\n{folder}\n\n"
                            "Bảng tổng kết (kèm mật khẩu) lưu trong file tong_ket.csv cùng thư mục.")
    run_btn.configure(command=run)
    root.mainloop()

if __name__ == "__main__":
    run_gui()
