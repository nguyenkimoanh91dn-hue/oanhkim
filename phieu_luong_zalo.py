#!/usr/bin/env python3
"""
Tạo phiếu lương PDF riêng cho từng nhân viên từ bảng lương Excel và (tuỳ chọn) gửi qua Zalo OA.

Cài đặt:
    pip install pandas openpyxl reportlab pypdf requests

Cách dùng:
    # 1) Chỉ tạo PDF (an toàn, không gửi gì cả)
    python phieu_luong_zalo.py luong_t10_1.xlsx --thang 10/2026

    # 2) Tạo PDF + gửi Zalo (cần zalo_map.csv và biến môi trường ZALO_OA_ACCESS_TOKEN)
    python phieu_luong_zalo.py luong_t10_1.xlsx --thang 10/2026 --send

File zalo_map.csv (UTF-8) gồm 2 cột:
    ma_nv,zalo_user_id
    FT126,1234567890123456789
"""
import argparse, csv, math, os, re, sys, time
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
    for i in range(FIRST_ROW, min(LAST_ROW, len(df))):
        r = df.iloc[i]
        ma = clean(r[COL["ma"]])
        if not ma:                       # dòng tiêu đề nhóm / tổng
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

# ----------------------------------------------------------------- GỬI ZALO OA
# Dùng Zalo Official Account API. Xem tài liệu mới nhất tại https://developers.zalo.me
# vì địa chỉ API / hạn mức có thể thay đổi. Chỉ gửi được cho người đã quan tâm (follow) OA,
# và tin nhắn tư vấn (cs) thường chỉ gửi được trong khoảng thời gian ngắn sau khi họ tương tác.
UPLOAD_URL = "https://openapi.zalo.me/v2.0/oa/upload/file"
SEND_URL = "https://openapi.zalo.me/v3.0/oa/message/cs"

def zalo_send_file(access_token, user_id, pdf_path):
    import requests
    h = {"access_token": access_token}
    with open(pdf_path, "rb") as f:
        up = requests.post(UPLOAD_URL, headers=h, files={"file": f}, timeout=60).json()
    token = (up.get("data") or {}).get("token")
    if not token:
        return False, f"upload lỗi: {up}"
    body = {"recipient": {"user_id": user_id},
            "message": {"attachment": {"type": "file", "payload": {"token": token}}}}
    res = requests.post(SEND_URL, headers=h, json=body, timeout=60).json()
    return res.get("error") == 0, res

def load_map(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        return {row["ma_nv"].strip(): row["zalo_user_id"].strip() for row in csv.DictReader(f)}

# ----------------------------------------------------------------- MAIN
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("excel")
    ap.add_argument("--thang", required=True, help="ví dụ 10/2026")
    ap.add_argument("--out", default="phieu_luong")
    ap.add_argument("--send", action="store_true", help="gửi qua Zalo OA (mặc định chỉ tạo PDF)")
    ap.add_argument("--map", default="zalo_map.csv")
    args = ap.parse_args()

    register_font()
    os.makedirs(args.out, exist_ok=True)
    emps = read_employees(args.excel)
    print(f"Đọc được {len(emps)} nhân viên")

    token = os.environ.get("ZALO_OA_ACCESS_TOKEN", "")
    zmap = {}
    if args.send:
        if not token:
            sys.exit("Thiếu biến môi trường ZALO_OA_ACCESS_TOKEN")
        zmap = load_map(args.map)

    ok = fail = skip = 0
    for e in emps:
        name = re.sub(r"[^\w\-]+", "_", clean(e["ten"]))
        path = os.path.join(args.out, f"{e['ma'].replace(' ', '')}_{name}_{args.thang.replace('/', '-')}.pdf")
        build_slip(e, args.thang, path)
        if ENCRYPT:
            protect(path, pdf_password(e))
        print(f"✔ {path}")

        if args.send:
            uid = zmap.get(e["ma"])
            if not uid:
                print(f"   ⚠ {e['ma']} {clean(e['ten'])}: chưa có zalo_user_id, bỏ qua")
                skip += 1
                continue
            success, info = zalo_send_file(token, uid, path)
            print(f"   {'→ đã gửi Zalo' if success else '✘ gửi lỗi: ' + str(info)}")
            ok, fail = ok + success, fail + (not success)
            time.sleep(1)                # tránh bị giới hạn tốc độ

    if args.send:
        print(f"\nGửi thành công {ok} | lỗi {fail} | thiếu Zalo ID {skip}")
    elif ENCRYPT:
        print("\nMật khẩu mở PDF của mỗi người = 6 số cuối tài khoản ngân hàng (không có thì dùng mã NV).")

if __name__ == "__main__":
    main()
