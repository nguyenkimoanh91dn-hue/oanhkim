"""
CHƯƠNG TRÌNH TÍNH LƯƠNG GROSS -> NET
------------------------------------
Áp dụng theo quy định tại Việt Nam:
- Bảo hiểm xã hội (BHXH): 8% lương đóng bảo hiểm
- Bảo hiểm y tế (BHYT): 1.5% lương đóng bảo hiểm
- Bảo hiểm thất nghiệp (BHTN): 1% lương đóng bảo hiểm
- Giảm trừ gia cảnh: 11.000.000đ/tháng cho bản thân
- Giảm trừ người phụ thuộc: 4.400.000đ/người/tháng
- Thuế TNCN tính theo biểu lũy tiến từng phần (7 bậc)

Lưu ý: Mức lương đóng bảo hiểm tối đa = 20 lần lương cơ sở (hiện ~2.340.000đ
=> mức trần ~46.800.000đ). Số liệu có thể thay đổi theo thời điểm, bạn nên
kiểm tra lại quy định mới nhất trước khi dùng để tính lương thật.
"""

# ====== CÁC HẰNG SỐ CÓ THỂ THAY ĐỔI THEO QUY ĐỊNH MỚI ======
TY_LE_BHXH = 0.08
TY_LE_BHYT = 0.015
TY_LE_BHTN = 0.01
LUONG_CO_SO = 2_340_000
MUC_TRAN_DONG_BH = LUONG_CO_SO * 20  # mức lương tối đa để tính bảo hiểm

GIAM_TRU_BAN_THAN = 11_000_000
GIAM_TRU_NGUOI_PHU_THUOC = 4_400_000

# Biểu thuế lũy tiến từng phần: (mức thu nhập tính thuế tối đa, thuế suất %)
BIEU_THUE = [
    (5_000_000, 0.05),
    (10_000_000, 0.10),
    (18_000_000, 0.15),
    (32_000_000, 0.20),
    (52_000_000, 0.25),
    (80_000_000, 0.30),
    (float("inf"), 0.35),
]


def tinh_bao_hiem(luong_gross: float) -> float:
    """Tính tổng số tiền bảo hiểm phải đóng (BHXH + BHYT + BHTN)."""
    luong_dong_bh = min(luong_gross, MUC_TRAN_DONG_BH)
    return luong_dong_bh * (TY_LE_BHXH + TY_LE_BHYT + TY_LE_BHTN)


def tinh_thue_tncn(thu_nhap_tinh_thue: float) -> float:
    """Tính thuế TNCN theo biểu lũy tiến từng phần."""
    if thu_nhap_tinh_thue <= 0:
        return 0

    thue = 0.0
    muc_truoc = 0
    for muc_toi_da, thue_suat in BIEU_THUE:
        if thu_nhap_tinh_thue > muc_truoc:
            phan_tinh = min(thu_nhap_tinh_thue, muc_toi_da) - muc_truoc
            thue += phan_tinh * thue_suat
            muc_truoc = muc_toi_da
        else:
            break
    return thue


def tinh_luong_net(luong_gross: float, so_nguoi_phu_thuoc: int = 0) -> dict:
    """Tính chi tiết lương Net từ lương Gross."""
    bao_hiem = tinh_bao_hiem(luong_gross)
    thu_nhap_truoc_thue = luong_gross - bao_hiem

    giam_tru = GIAM_TRU_BAN_THAN + so_nguoi_phu_thuoc * GIAM_TRU_NGUOI_PHU_THUOC
    thu_nhap_tinh_thue = max(0, thu_nhap_truoc_thue - giam_tru)

    thue_tncn = tinh_thue_tncn(thu_nhap_tinh_thue)
    luong_net = thu_nhap_truoc_thue - thue_tncn

    return {
        "luong_gross": luong_gross,
        "bao_hiem": bao_hiem,
        "thu_nhap_truoc_thue": thu_nhap_truoc_thue,
        "giam_tru": giam_tru,
        "thu_nhap_tinh_thue": thu_nhap_tinh_thue,
        "thue_tncn": thue_tncn,
        "luong_net": luong_net,
    }


def dinh_dang_tien(so_tien: float) -> str:
    """Định dạng số tiền theo kiểu Việt Nam, ví dụ: 15.000.000 đ"""
    return f"{so_tien:,.0f}".replace(",", ".") + " đ"


def in_ket_qua(ket_qua: dict) -> None:
    print("\n" + "=" * 45)
    print("KẾT QUẢ TÍNH LƯƠNG")
    print("=" * 45)
    print(f"Lương Gross:            {dinh_dang_tien(ket_qua['luong_gross'])}")
    print(f"Bảo hiểm (8%+1.5%+1%): -{dinh_dang_tien(ket_qua['bao_hiem'])}")
    print(f"Thu nhập trước thuế:    {dinh_dang_tien(ket_qua['thu_nhap_truoc_thue'])}")
    print(f"Giảm trừ gia cảnh:     -{dinh_dang_tien(ket_qua['giam_tru'])}")
    print(f"Thu nhập tính thuế:     {dinh_dang_tien(ket_qua['thu_nhap_tinh_thue'])}")
    print(f"Thuế TNCN:             -{dinh_dang_tien(ket_qua['thue_tncn'])}")
    print("-" * 45)
    print(f"LƯƠNG NET:              {dinh_dang_tien(ket_qua['luong_net'])}")
    print("=" * 45)


def main():
    print("=== CHƯƠNG TRÌNH TÍNH LƯƠNG GROSS -> NET ===\n")
    try:
        luong_gross_str = input("Nhập lương Gross (VNĐ, ví dụ 20000000): ")
        luong_gross = float(luong_gross_str.replace(".", "").replace(",", ""))

        so_nguoi_phu_thuoc_str = input("Số người phụ thuộc (Enter nếu không có): ")
        so_nguoi_phu_thuoc = int(so_nguoi_phu_thuoc_str) if so_nguoi_phu_thuoc_str.strip() else 0

        ket_qua = tinh_luong_net(luong_gross, so_nguoi_phu_thuoc)
        in_ket_qua(ket_qua)

    except ValueError:
        print("Lỗi: Vui lòng nhập đúng định dạng số!")


if __name__ == "__main__":
    main()
