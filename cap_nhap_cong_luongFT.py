#!/usr/bin/env python3
"""
CẬP NHẬT NGÀY CÔNG từ BẢNG CHẤM CÔNG vào BẢNG LƯƠNG (có giao diện Tkinter)

Cài đặt (1 lần):   python -m pip install openpyxl
Chạy:              python cap_nhat_cong.py

Cách hoạt động
  * Đọc sheet chấm công (ví dụ T10-2026): lấy cột "Tổng công" của từng người.
  * Ghép với bảng lương theo thứ tự ưu tiên:
        1. Liên kết cũ trong ô NGÀY CÔNG của bảng lương (='[1]T10-2026'!$AL$12) - đáng tin nhất
        2. Tên trùng khớp (bỏ dấu, bỏ khoảng trắng thừa)
        3. Tên gần giống  -> chỉ gợi ý, MẶC ĐỊNH KHÔNG GHI, bạn tự tick nếu đúng
  * Hiện bảng xem trước (số cũ - số mới), bạn tick những dòng muốn ghi.
  * Trước khi ghi: tự sao lưu file lương. Chỉ sửa đúng ô NGÀY CÔNG của các dòng đã tick,
    mọi thứ khác (công thức, định dạng, hình ảnh, ghi chú) giữ nguyên.
  * Sau khi ghi: MỞ file lương bằng Excel và bấm Lưu một lần để Excel tính lại lương.
"""
import difflib, html, os, re, shutil, sys, unicodedata, zipfile
import xml.etree.ElementTree as ET
from datetime import datetime

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter

FUZZY_CUTOFF = 0.85


# ----------------------------------------------------------------- TIỆN ÍCH
def norm(s):
    """Chuẩn hóa tên để so sánh: bỏ dấu, chữ thường, gộp khoảng trắng."""
    s = unicodedata.normalize("NFD", str(s or "").lower().replace("đ", "d"))
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", s).strip()


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).strip().replace(",", "."))
    except ValueError:
        return None


def fmt_num(v):
    if v is None:
        return ""
    return str(int(v)) if float(v).is_integer() else (f"{v:.2f}".rstrip("0").rstrip("."))


def sheet_names(path):
    wb = openpyxl.load_workbook(path, read_only=True)
    names = list(wb.sheetnames)
    wb.close()
    return names


def real_sheet(names, wanted):
    for n in names:
        if n == wanted or n.strip() == str(wanted).strip():
            return n
    raise KeyError(f"Không có sheet '{wanted}'")


def month_sheet_guess(names, thang):
    """'10/2026' -> sheet 'T10-2026' nếu có."""
    m = re.fullmatch(r"\s*0?(\d{1,2})/(\d{4})\s*", thang or "")
    if m:
        want = f"t{int(m.group(1))}-{m.group(2)}"
        for n in names:
            if norm(n).replace(" ", "") == want:
                return n
    return names[0]


def find_header(ws, text, exact=True, max_row=15):
    """Tìm ô tiêu đề; trả về (hàng, cột) hoặc (None, None)."""
    t = norm(text)
    for pass_exact in ([True, False] if exact else [False]):
        for r in range(1, max_row + 1):
            for c in range(1, ws.max_column + 1):
                v = norm(ws.cell(r, c).value)
                if v and ((v == t) if pass_exact else (t in v)):
                    return r, c
    return None, None


# ----------------------------------------------------------------- ĐỌC FILE
def read_attendance(path, sheet):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[real_sheet(wb.sheetnames, sheet)]
    hr, name_col = find_header(ws, "Họ và tên")
    tr, total_col = find_header(ws, "Tổng công")
    if not name_col or not total_col:
        raise ValueError("Sheet chấm công không có cột 'Họ và tên' hoặc 'Tổng công'.")
    rows = []
    for r in range(max(hr, tr) + 1, ws.max_row + 1):
        a = ws.cell(r, 1).value
        if isinstance(a, str) and "tong so" in norm(a):
            break
        name = ws.cell(r, name_col).value
        if name in (None, "") or to_num(a) is None:      # bỏ dòng tiêu đề nhóm
            continue
        rows.append(dict(row=r, name=str(name).strip(), dept=str(ws.cell(r, 3).value or "").strip(),
                         total=to_num(ws.cell(r, total_col).value)))
    return dict(rows=rows, total_col=get_column_letter(total_col), sheet=ws.title)


LINK_RE = re.compile(r"'?\[\d+\]([^'!]+)'?!\$?([A-Z]+)\$?(\d+)")


def read_payroll(path, sheet):
    wbf = openpyxl.load_workbook(path)
    wbv = openpyxl.load_workbook(path, data_only=True)
    name_ = real_sheet(wbf.sheetnames, sheet)
    wf, wv = wbf[name_], wbv[name_]
    _, ma_col = find_header(wf, "Mã nhân viên")
    _, name_col = find_header(wf, "Họ và tên")
    hr, cong_col = find_header(wf, "Ngày công")
    if not (ma_col and name_col and cong_col):
        raise ValueError("Sheet lương không có đủ cột 'Mã nhân viên', 'Họ và tên', 'Ngày công'.")
    rows = []
    for r in range(hr + 2, wf.max_row + 1):
        if "tong cong" in norm(wf.cell(r, 1).value):
            break
        ma = str(wf.cell(r, ma_col).value or "").strip()
        if not ma:
            continue
        raw = wf.cell(r, cong_col).value
        link = None
        if isinstance(raw, str) and raw.startswith("="):
            m = LINK_RE.search(raw)
            if m:
                link = dict(sheet=m.group(1).strip(), col=m.group(2), row=int(m.group(3)))
        rows.append(dict(row=r, ma=ma, name=str(wf.cell(r, name_col).value or "").strip(),
                         current=to_num(wv.cell(r, cong_col).value), formula=raw if link else None, link=link))
    return dict(rows=rows, cong_col=get_column_letter(cong_col), sheet=name_)


# ----------------------------------------------------------------- GHÉP & XEM TRƯỚC
def build_preview(att, pay):
    att_rows = att["rows"]
    by_row = {a["row"]: a for a in att_rows}
    by_norm = {}
    for a in att_rows:
        by_norm.setdefault(norm(a["name"]), []).append(a)
    att_sheet_key = norm(att["sheet"]).replace(" ", "")
    used = set()
    found = {}                                   # hàng lương -> (dòng chấm công, cách ghép, ghi chú)

    # Vòng 1: liên kết cũ và tên trùng khớp (đáng tin)
    for p in pay["rows"]:
        a, how, note = None, "", ""
        lk = p["link"]
        if lk and norm(lk["sheet"]).replace(" ", "") == att_sheet_key and lk["col"] == att["total_col"] \
                and lk["row"] in by_row and lk["row"] not in used:
            a, how = by_row[lk["row"]], "liên kết cũ"
        elif lk and norm(lk["sheet"]).replace(" ", "") != att_sheet_key:
            note = f"đang liên kết tới sheet '{lk['sheet']}' (khác tháng?)"
        if a is None:
            cands = [x for x in by_norm.get(norm(p["name"]), []) if x["row"] not in used]
            if len(cands) == 1:
                a, how = cands[0], "tên khớp"
            elif len(by_norm.get(norm(p["name"]), [])) > 1:
                note = (note + "; " if note else "") + "tên trùng nhiều người trong chấm công"
        if a is not None:
            used.add(a["row"])
        found[p["row"]] = (a, how, note)

    # Vòng 2: tên gần giống - chỉ xét người chưa được ghép, và phải trùng tên gọi (từ cuối)
    for p in pay["rows"]:
        a, how, note = found[p["row"]]
        if a is not None:
            continue
        pool = {k: [x for x in v if x["row"] not in used] for k, v in by_norm.items()}
        pool = {k: v for k, v in pool.items() if len(v) == 1 and k.split(" ")[-1:] == norm(p["name"]).split(" ")[-1:]}
        close = difflib.get_close_matches(norm(p["name"]), list(pool), n=1, cutoff=FUZZY_CUTOFF)
        if close:
            a, how = pool[close[0]][0], "gần giống"
            used.add(a["row"])
            found[p["row"]] = (a, how, note)

    out = []
    for p in pay["rows"]:
        a, how, note = found[p["row"]]
        row = dict(kind="pay", prow=p["row"], ma=p["ma"], name=p["name"], current=p["current"],
                   att_name="", new=None, how=how or "không ghép được", apply=False, note=note, state="none")
        if a is None:
            row["note"] = (note + "; " if note else "") + "không có trong bảng chấm công"
        else:
            row.update(att_name=a["name"], new=a["total"])
            if a["total"] is None:
                row.update(state="blank", note=(note + "; " if note else "") + "chấm công để trống - giữ nguyên")
            elif p["current"] is not None and abs(p["current"] - a["total"]) < 1e-9:
                row["state"] = "same"
            else:
                row["state"] = "diff"                # mặc định KHÔNG tick: người dùng tự chọn dòng cần ghi
                if how == "gần giống":
                    row["note"] = (note + "; " if note else "") + "tên gần giống - kiểm tra rồi tự tick"
        out.append(row)

    for a in att_rows:
        if a["row"] not in used:
            out.append(dict(kind="att", prow=None, ma="", name="", current=None, att_name=a["name"], new=a["total"],
                            how="chỉ có trong chấm công", apply=False, state="attonly",
                            note=f"{a['dept']} - không thấy trong bảng lương"))
    return out


# ----------------------------------------------------------------- GHI VÀO FILE LƯƠNG
def _first_sheet_part(zf, sheet_name):
    wbxml = zf.read("xl/workbook.xml").decode("utf-8")
    rels = zf.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    for tag in re.findall(r"<sheet\b[^>]*>", wbxml):
        nm = re.search(r'\bname="([^"]*)"', tag)
        rid = re.search(r'\br:id="([^"]*)"', tag)
        if nm and rid and html.unescape(nm.group(1)).strip() == sheet_name.strip():
            for rel in re.findall(r"<Relationship\b[^>]*>", rels):
                if re.search(r'\bId="%s"' % re.escape(rid.group(1)), rel):
                    tgt = re.search(r'\bTarget="([^"]*)"', rel).group(1)
                    return tgt.lstrip("/") if tgt.startswith("/") else "xl/" + tgt
    raise KeyError(f"Không tìm thấy sheet '{sheet_name}' trong file lương")


def patch_workbook(src, dst, sheet_name, col_letter, updates):
    """Ghi các giá trị mới vào cột `col_letter` (updates: {hàng: số}). Trả về (đã ghi, bỏ qua)."""
    done, skipped = [], []
    with zipfile.ZipFile(src) as zin:
        part = _first_sheet_part(zin, sheet_name)
        sheet = zin.read(part).decode("utf-8")
        for r, val in sorted(updates.items()):
            pat = re.compile(r'<c r="%s%d"(?P<attrs>[^>]*?)(?:/>|>(?P<body>.*?)</c>)' % (col_letter, r), re.S)
            m = pat.search(sheet)
            if not m:
                skipped.append((r, "không tìm thấy ô")); continue
            body = m.group("body") or ""
            if re.search(r"<f\b[^>]*\b(t=\"shared\"|si=)", body):
                skipped.append((r, "ô dùng công thức dùng chung")); continue
            attrs = re.sub(r'\s+t="[^"]*"', "", m.group("attrs"))
            new = f'<c r="{col_letter}{r}"{attrs}><v>{fmt_num(val)}</v></c>'
            sheet = sheet[:m.start()] + new + sheet[m.end():]
            done.append(r)

        wbxml = zin.read("xl/workbook.xml").decode("utf-8")
        if "<calcPr" in wbxml and "fullCalcOnLoad" not in wbxml:
            wbxml = re.sub(r"<calcPr\b", '<calcPr fullCalcOnLoad="1"', wbxml, count=1)
        rels = zin.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        rels = re.sub(r'<Relationship\b[^>]*relationships/calcChain"[^>]*/>', "", rels)
        ctypes = zin.read("[Content_Types].xml").decode("utf-8")
        ctypes = re.sub(r'<Override\b[^>]*calcChain[^>]*/>', "", ctypes)
        for text in (sheet, wbxml, rels, ctypes):          # kiểm tra XML hợp lệ trước khi ghi
            ET.fromstring(text.encode("utf-8"))

        replaced = {part: sheet, "xl/workbook.xml": wbxml, "xl/_rels/workbook.xml.rels": rels,
                    "[Content_Types].xml": ctypes}
        with zipfile.ZipFile(dst, "w") as zout:
            for zi in zin.infolist():
                if zi.filename == "xl/calcChain.xml":      # Excel tự dựng lại
                    continue
                data = replaced[zi.filename].encode("utf-8") if zi.filename in replaced else zin.read(zi.filename)
                zout.writestr(zi, data, compress_type=zi.compress_type)
    return done, skipped


def verify_only_changed(before, after, sheet_name, col_letter, rows):
    """So sánh MỌI ô của sheet trước/sau; chỉ các ô <cột><dòng> trong `rows` được phép khác."""
    allowed = {f"{col_letter}{r}" for r in rows}
    wb1, wb2 = openpyxl.load_workbook(before), openpyxl.load_workbook(after)
    w1, w2 = wb1[real_sheet(wb1.sheetnames, sheet_name)], wb2[real_sheet(wb2.sheetnames, sheet_name)]
    bad = []
    for r in range(1, max(w1.max_row, w2.max_row) + 1):
        for c in range(1, max(w1.max_column, w2.max_column) + 1):
            ref = f"{get_column_letter(c)}{r}"
            if w1.cell(r, c).value != w2.cell(r, c).value and ref not in allowed:
                bad.append(ref)
    wb1.close(); wb2.close()
    return bad


def apply_updates(payroll_path, sheet_name, col_letter, updates):
    """Sao lưu rồi ghi đè file lương. Trả về (đường dẫn sao lưu, đã ghi, bỏ qua)."""
    folder, base = os.path.split(os.path.abspath(payroll_path))
    stem, ext = os.path.splitext(base)
    backup = os.path.join(folder, f"{stem}_saoluu_{datetime.now():%Y%m%d_%H%M%S}{ext}")
    shutil.copy2(payroll_path, backup)
    tmp = os.path.join(folder, f"{stem}.~tmp{ext}")
    try:
        done, skipped = patch_workbook(payroll_path, tmp, sheet_name, col_letter, updates)
        wb = openpyxl.load_workbook(tmp, data_only=False)          # kiểm tra file mới mở được
        ws = wb[real_sheet(wb.sheetnames, sheet_name)]
        for r in done:
            got = to_num(ws[f"{col_letter}{r}"].value)
            if got is None or abs(got - updates[r]) > 1e-9:
                raise ValueError(f"Kiểm tra lại thất bại ở dòng {r}")
        wb.close()
        extra = verify_only_changed(backup, tmp, sheet_name, col_letter, done)
        if extra:                                            # có ô ngoài danh sách bị đổi -> hủy, giữ file gốc
            raise ValueError("Phát hiện ô ngoài danh sách đã chọn bị thay đổi (" + ", ".join(extra[:5]) +
                             "). Đã hủy, file lương không bị sửa.")
        os.replace(tmp, payroll_path)
    except Exception:
        if os.path.exists(tmp):
            os.remove(tmp)
        raise
    return backup, done, skipped


# ----------------------------------------------------------------- GIAO DIỆN
def run_gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root = tk.Tk()
    root.title("Cập nhật ngày công từ bảng chấm công vào bảng lương")
    root.geometry("1180x700")
    root.minsize(980, 560)

    att_var, pay_var = tk.StringVar(), tk.StringVar()
    att_sheet, pay_sheet = tk.StringVar(), tk.StringVar()
    now = datetime.now()
    thang_var = tk.StringVar(value=f"{now.month:02d}/{now.year}")
    S = {"rows": [], "pay": None, "att": None, "names_att": [], "names_pay": []}

    frm = ttk.Frame(root, padding=12)
    frm.pack(fill="x")
    frm.columnconfigure(1, weight=1)

    def load_sheets(path, combo, var, names_key, guess=True):
        try:
            names = sheet_names(path)
        except Exception as ex:
            messagebox.showerror("Lỗi", f"Không mở được file:\n{ex}")
            return
        S[names_key] = names
        combo["values"] = names
        var.set(month_sheet_guess(names, thang_var.get()) if guess else names[0])

    def pick_att():
        p = filedialog.askopenfilename(title="Chọn file bảng chấm công",
                                       filetypes=[("Excel", "*.xlsx *.xlsm"), ("Tất cả", "*.*")])
        if p:
            att_var.set(p)
            load_sheets(p, att_combo, att_sheet, "names_att")

    def pick_pay():
        p = filedialog.askopenfilename(title="Chọn file bảng lương",
                                       filetypes=[("Excel", "*.xlsx *.xlsm"), ("Tất cả", "*.*")])
        if p:
            pay_var.set(p)
            load_sheets(p, pay_combo, pay_sheet, "names_pay", guess=False)

    ttk.Label(frm, text="Bảng chấm công:").grid(row=0, column=0, sticky="w", pady=4)
    ttk.Entry(frm, textvariable=att_var).grid(row=0, column=1, sticky="ew", padx=6)
    ttk.Button(frm, text="Chọn file...", command=pick_att).grid(row=0, column=2)
    ttk.Label(frm, text="Sheet:").grid(row=0, column=3, padx=(10, 2))
    att_combo = ttk.Combobox(frm, textvariable=att_sheet, width=14, state="readonly")
    att_combo.grid(row=0, column=4)

    ttk.Label(frm, text="File bảng lương:").grid(row=1, column=0, sticky="w", pady=4)
    ttk.Entry(frm, textvariable=pay_var).grid(row=1, column=1, sticky="ew", padx=6)
    ttk.Button(frm, text="Chọn file...", command=pick_pay).grid(row=1, column=2)
    ttk.Label(frm, text="Sheet:").grid(row=1, column=3, padx=(10, 2))
    pay_combo = ttk.Combobox(frm, textvariable=pay_sheet, width=14, state="readonly")
    pay_combo.grid(row=1, column=4)

    opt = ttk.Frame(frm)
    opt.grid(row=2, column=0, columnspan=5, sticky="w", pady=4)
    ttk.Label(opt, text="Tháng/Năm:").pack(side="left")
    ttk.Entry(opt, textvariable=thang_var, width=9).pack(side="left", padx=(6, 12))
    ttk.Label(opt, text="(dùng để tự chọn sheet chấm công, ví dụ 10/2026 -> T10-2026)").pack(side="left")

    def on_month(*_):
        if S["names_att"]:
            att_sheet.set(month_sheet_guess(S["names_att"], thang_var.get()))
    thang_var.trace_add("write", on_month)

    btns = ttk.Frame(frm)
    btns.grid(row=3, column=0, columnspan=5, sticky="w", pady=(6, 0))
    prev_btn = ttk.Button(btns, text="1. Xem trước")
    prev_btn.pack(side="left")
    apply_btn = ttk.Button(btns, text="2. Ghi vào file lương", state="disabled")
    apply_btn.pack(side="left", padx=10)
    ttk.Button(btns, text="Chọn tất cả", command=lambda: set_all(True)).pack(side="left")
    ttk.Button(btns, text="Bỏ chọn tất cả", command=lambda: set_all(False)).pack(side="left", padx=6)
    ttk.Label(btns, text="Mặc định CHƯA tick dòng nào. Bấm vào dòng MÀU VÀNG để tick/bỏ tick (hoặc nhấn phím cách)"
              ).pack(side="left", padx=10)

    summary = tk.StringVar(value="Chọn 2 file rồi bấm \"Xem trước\".")
    ttk.Label(root, textvariable=summary, font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=12, pady=(8, 4))

    cols = ("ap", "dong", "ma", "ten", "tencc", "how", "cu", "moi", "note")
    heads = ("Ghi", "Dòng", "Mã NV", "Họ tên (bảng lương)", "Họ tên (chấm công)", "Cách ghép",
             "Công hiện tại", "Công mới", "Ghi chú")
    widths = (55, 50, 70, 170, 170, 130, 95, 80, 330)
    box = ttk.Frame(root)
    box.pack(fill="both", expand=True, padx=12, pady=(0, 12))
    tree = ttk.Treeview(box, columns=cols, show="headings", selectmode="browse")
    for c, h, w in zip(cols, heads, widths):
        tree.heading(c, text=h)
        tree.column(c, width=w, anchor="center" if c in ("ap", "dong", "cu", "moi") else "w")
    tree.tag_configure("diff", background="#FFF4CC")
    tree.tag_configure("fuzzy", background="#FFE0B2")
    tree.tag_configure("none", background="#FBE3E3")
    tree.tag_configure("attonly", background="#E3EEFB")
    sb = ttk.Scrollbar(box, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=sb.set)
    tree.pack(side="left", fill="both", expand=True)
    sb.pack(side="right", fill="y")

    def refresh_summary():
        pays = [r for r in S["rows"] if r["kind"] == "pay"]
        matched = sum(r["state"] in ("same", "diff", "blank") for r in pays)
        diff = sum(r["state"] == "diff" for r in pays)
        sel = sum(r["apply"] for r in S["rows"])
        summary.set(f"Ghép được {matched}/{len(pays)} người trong bảng lương  |  công khác nhau: {diff}  |  "
                    f"sẽ ghi: {sel} dòng  |  chỉ có trong chấm công: "
                    f"{sum(r['kind'] == 'att' for r in S['rows'])}")

    def draw():
        tree.delete(*tree.get_children())
        for i, r in enumerate(S["rows"]):
            tag = r["state"] if r["state"] in ("diff", "none", "attonly") else ""
            if r["how"] == "gần giống":
                tag = "fuzzy"
            can = r["state"] == "diff"
            tree.insert("", "end", iid=str(i), tags=(tag,) if tag else (),
                        values=(("☑" if r["apply"] else "☐") if can else "", r["prow"] or "", r["ma"], r["name"],
                                r["att_name"], r["how"], fmt_num(r["current"]), fmt_num(r["new"]), r["note"]))
        refresh_summary()

    def toggle(iid, value=None):
        r = S["rows"][int(iid)]
        if r["state"] != "diff":
            return
        r["apply"] = (not r["apply"]) if value is None else value
        tree.set(iid, "ap", "☑" if r["apply"] else "☐")

    def on_click(ev):
        if tree.identify_region(ev.x, ev.y) not in ("cell", "tree"):
            return                                    # bấm vào tiêu đề cột thì bỏ qua
        iid = tree.identify_row(ev.y)
        if iid:
            toggle(iid)
            refresh_summary()
    tree.bind("<Button-1>", on_click, add="+")

    def on_space(_ev):
        for iid in tree.selection():
            toggle(iid)
        refresh_summary()
        return "break"
    tree.bind("<space>", on_space)

    def set_all(value):
        for i, r in enumerate(S["rows"]):
            if r["state"] == "diff" and r["how"] != "gần giống":
                toggle(str(i), value)
        refresh_summary()

    def preview():
        a, p = att_var.get().strip(), pay_var.get().strip()
        if not os.path.isfile(a) or not os.path.isfile(p):
            return messagebox.showwarning("Thiếu thông tin", "Hãy chọn đủ file chấm công và file lương.")
        try:
            S["att"] = read_attendance(a, att_sheet.get())
            S["pay"] = read_payroll(p, pay_sheet.get())
            S["rows"] = build_preview(S["att"], S["pay"])
        except Exception as ex:
            return messagebox.showerror("Lỗi", str(ex))
        draw()
        apply_btn.configure(state="normal")

    def do_apply():
        ups = {r["prow"]: r["new"] for r in S["rows"] if r["apply"] and r["state"] == "diff"}
        if not ups:
            return messagebox.showinfo("Không có gì để ghi", "Chưa tick dòng nào cần ghi.")
        names = "\n".join(f"  - {r['name']}: {fmt_num(r['current'])} -> {fmt_num(r['new'])}"
                          for r in S["rows"] if r["prow"] in ups)
        if not messagebox.askyesno("Xác nhận", f"Ghi {len(ups)} dòng vào file lương?\n\n{names}\n\n"
                                               "Tất cả những người còn lại giữ nguyên.\nFile gốc được sao lưu tự động trước khi ghi."):
            return
        try:
            backup, done, skipped = apply_updates(pay_var.get().strip(), S["pay"]["sheet"],
                                                  S["pay"]["cong_col"], ups)
        except PermissionError:
            return messagebox.showerror("Lỗi", "Không ghi được file. Hãy ĐÓNG file lương trong Excel rồi thử lại.")
        except Exception as ex:
            return messagebox.showerror("Lỗi", f"Chưa ghi được, file gốc không bị thay đổi.\n\n{ex}")
        msg = (f"Đã ghi {len(done)}/{len(ups)} dòng (đã kiểm tra: không ô nào khác bị thay đổi).\n\nBản sao lưu:\n{backup}\n\n"
               "QUAN TRỌNG: mở file lương bằng Excel và bấm Lưu (Ctrl+S) một lần để tính lại lương "
               "trước khi tạo phiếu lương.")
        if skipped:
            msg += "\n\nKhông ghi được: " + ", ".join(f"dòng {r} ({why})" for r, why in skipped)
        messagebox.showinfo("Hoàn tất", msg)
        preview()                                       # đọc lại để thấy kết quả

    prev_btn.configure(command=preview)
    apply_btn.configure(command=do_apply)
    root.mainloop()


if __name__ == "__main__":
    run_gui()