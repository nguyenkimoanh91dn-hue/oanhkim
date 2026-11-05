import re
import unicodedata
from copy import copy
from pathlib import Path
from tkinter import Tk, filedialog, messagebox

from openpyxl import load_workbook


# ============================================================
# CẤU HÌNH TÊN SHEET
# ============================================================

SHEET_SAO_KE = "SaoKe"
SHEET_HOC_PHI = "HocPhi"
SHEET_CHUNG_TU = "ChungTu"
SHEET_ERROR = "LoiXuLy"

# Dòng 1 là tiêu đề, dữ liệu bắt đầu từ dòng 2
DATA_START_ROW = 2


# ============================================================
# CỘT TRONG SHEET SAOKE
# ============================================================

# A: Ngày giao dịch
SAOKE_DATE_COL = 1

# B: Số chứng từ
SAOKE_DOCUMENT_COL = 2

# C: Ghi nợ
SAOKE_DEBIT_COL = 3

# D: Ghi có
SAOKE_CREDIT_COL = 4

# E: Nội dung giao dịch
SAOKE_CONTENT_COL = 5


# ============================================================
# CỘT TRONG SHEET HOCPHI
# ============================================================

# D: Mã học viên
HOCPHI_CODE_COL = 4

# E: Tên học viên hoặc thông tin học viên
HOCPHI_NAME_COL = 5


# ============================================================
# CỘT TRONG SHEET CHUNGTU
# ============================================================

# A: Ngày giao dịch
CHUNGTU_DATE_COL = 1

# B: Lấy cột D của sheet HocPhi
CHUNGTU_CODE_COL = 2

# C: Lấy cột E của sheet HocPhi
CHUNGTU_NAME_COL = 3

# D: Để trống
CHUNGTU_BLANK_D_COL = 4

# E: Để trống
CHUNGTU_BLANK_E_COL = 5

# F: Số tiền ghi có, lấy từ cột D sheet SaoKe
CHUNGTU_AMOUNT_COL = 6

# G: Nội dung thu tiền không dấu
CHUNGTU_DESCRIPTION_COL = 7


# True: xóa dữ liệu cũ trong sheet ChungTu trước khi ghi
# False: ghi tiếp xuống cuối sheet ChungTu
CLEAR_OLD_DATA = True


# ============================================================
# XÓA DẤU TIẾNG VIỆT
# ============================================================

def remove_vietnamese_accents(value):
    """
    Ví dụ:
        Thu học phí kỳ 1
    thành:
        thu hoc phi ky 1
    """
    if value is None:
        return ""

    text = str(value).strip()

    text = text.replace("đ", "d")
    text = text.replace("Đ", "D")

    normalized_text = unicodedata.normalize("NFD", text)

    result = "".join(
        character
        for character in normalized_text
        if unicodedata.category(character) != "Mn"
    )

    return result.lower().strip()


# ============================================================
# CHUẨN HÓA MÃ HỌC VIÊN
# ============================================================

def normalize_student_code(value):
    """
    Các mã dưới đây đều được chuyển thành k19tx11056:

        K19TX1.1+056
        K19TX11-056
        k19tx11056
        K19TX1.1 056
    """
    if value is None:
        return ""

    text = remove_vietnamese_accents(value)

    # Chỉ giữ chữ cái và chữ số
    text = re.sub(r"[^a-z0-9]", "", text)

    return text


# ============================================================
# LẤY MÃ HỌC VIÊN TỪ NỘI DUNG SAO KÊ
# ============================================================

def extract_student_code(transaction_content):
    """
    Ví dụ nội dung:

    MBVCB.14986428429.vu duc hong-022090000380-17/08/1990-
    K19TX1.1-24NTX0056-0876189930...

    Lấy:
        K19TX1.1-24NTX0056

    Chuyển thành:
        k19tx11056

    Quy tắc:
        K19TX1.1 -> k19tx11
        24NTX0056 -> lấy 3 số cuối là 056
    """
    if transaction_content is None:
        return None

    text = str(transaction_content).strip()

    pattern = re.compile(
        r"\b"
        r"([A-Za-z]\d{1,4}[A-Za-z]{1,8}\d+(?:\.\d+)?)"
        r"\s*[-–—]\s*"
        r"(\d{1,6}[A-Za-z]{1,8}\d+)"
        r"\b",
        re.IGNORECASE
    )

    match = pattern.search(text)

    if not match:
        return None

    first_part = match.group(1)
    second_part = match.group(2)

    # K19TX1.1 -> k19tx11
    first_part = normalize_student_code(first_part)

    # 24NTX0056 -> 240056
    numbers = re.sub(r"\D", "", second_part)

    if len(numbers) < 3:
        return None

    # Lấy 3 số cuối
    last_three_digits = numbers[-3:]

    return first_part + last_three_digits


# ============================================================
# LẤY NỘI DUNG THU TIỀN
# ============================================================

def extract_payment_description(transaction_content):
    """
    Kết quả ví dụ:

        thu hoc phi ky 1
        thu hoc phi ky 2
        thu hoc phi ky 3
        thu tien thi lai
        thu tien hoc lai
    """
    if transaction_content is None:
        return ""

    text = remove_vietnamese_accents(transaction_content)

    # Chuẩn hóa khoảng trắng
    text = re.sub(r"\s+", " ", text).strip()

    # Học phí kỳ 1 đến kỳ 7
    tuition_patterns = [
        r"thu\s+(?:tien\s+)?hoc\s+phi\s+(?:ky|ki)\s*([1-7])",
        r"hoc\s+phi\s+(?:ky|ki)\s*([1-7])",
        r"(?:ky|ki)\s*([1-7])\s+hoc\s+phi",
        r"thu\s+(?:tien\s+)?(?:ky|ki)\s*([1-7])",
    ]

    for pattern in tuition_patterns:
        match = re.search(pattern, text)

        if match:
            period = match.group(1)
            return f"thu hoc phi ky {period}"

    if re.search(r"\bthi\s+lai\b", text):
        return "thu tien thi lai"

    if re.search(r"\bhoc\s+lai\b", text):
        return "thu tien hoc lai"

    if re.search(r"\ble\s+phi\s+thi\b", text):
        return "thu le phi thi"

    if re.search(r"\bbao\s+luu\b", text):
        return "thu tien bao luu"

    if re.search(r"\bxet\s+tuyen\b", text):
        return "thu phi xet tuyen"

    if "hoc phi" in text:
        return "thu hoc phi"

    return ""


# ============================================================
# CHUYỂN SỐ TIỀN THÀNH DẠNG SỐ
# ============================================================

def convert_amount_to_number(value):
    """
    Hỗ trợ:

        1000000
        1,000,000
        1.000.000
        1 000 000
    """
    if value is None or value == "":
        return None

    if isinstance(value, (int, float)):
        return value

    text = str(value).strip()
    text = text.replace(" ", "")

    if "." in text and "," in text:
        if text.rfind(".") > text.rfind(","):
            # Ví dụ 1,000,000.50
            text = text.replace(",", "")
        else:
            # Ví dụ 1.000.000,50
            text = text.replace(".", "")
            text = text.replace(",", ".")

    elif "," in text:
        parts = text.split(",")

        if all(part.isdigit() for part in parts):
            if len(parts[-1]) == 3:
                text = "".join(parts)
            else:
                text = text.replace(",", ".")

    elif "." in text:
        parts = text.split(".")

        if len(parts) > 2 and all(part.isdigit() for part in parts):
            text = "".join(parts)

        elif (
            len(parts) == 2
            and parts[0].isdigit()
            and parts[1].isdigit()
            and len(parts[1]) == 3
        ):
            text = "".join(parts)

    text = re.sub(r"[^0-9.\-]", "", text)

    try:
        number = float(text)

        if number.is_integer():
            return int(number)

        return number

    except ValueError:
        return value


# ============================================================
# TẠO DANH SÁCH HỌC VIÊN TỪ SHEET HOCPHI
# ============================================================

def build_student_lookup(hoc_phi_sheet):
    student_lookup = {}
    duplicate_students = []

    for row_number in range(
        DATA_START_ROW,
        hoc_phi_sheet.max_row + 1
    ):
        original_code = hoc_phi_sheet.cell(
            row=row_number,
            column=HOCPHI_CODE_COL
        ).value

        student_name = hoc_phi_sheet.cell(
            row=row_number,
            column=HOCPHI_NAME_COL
        ).value

        normalized_code = normalize_student_code(original_code)

        if not normalized_code:
            continue

        student_information = {
            "original_code": original_code,
            "student_name": student_name,
            "source_row": row_number
        }

        if normalized_code in student_lookup:
            duplicate_students.append({
                "code": original_code,
                "first_row": student_lookup[
                    normalized_code
                ]["source_row"],
                "duplicate_row": row_number
            })
        else:
            student_lookup[normalized_code] = student_information

    return student_lookup, duplicate_students


# ============================================================
# XÓA DỮ LIỆU CŨ TRONG SHEET CHUNGTU
# ============================================================

def clear_chung_tu_data(chung_tu_sheet):
    if chung_tu_sheet.max_row < DATA_START_ROW:
        return

    for row in chung_tu_sheet.iter_rows(
        min_row=DATA_START_ROW,
        max_row=chung_tu_sheet.max_row,
        min_col=1,
        max_col=7
    ):
        for cell in row:
            cell.value = None


# ============================================================
# TẠO TIÊU ĐỀ SHEET CHUNGTU
# ============================================================

def create_chung_tu_headers(chung_tu_sheet):
    headers = {
        1: "Ngay giao dich",
        2: "Ma hoc vien",
        3: "Ten hoc vien",
        4: "",
        5: "",
        6: "So tien",
        7: "Noi dung"
    }

    for column_number, header_text in headers.items():
        cell = chung_tu_sheet.cell(
            row=1,
            column=column_number
        )

        if cell.value is None:
            cell.value = header_text


# ============================================================
# COPY ĐỊNH DẠNG DÒNG
# ============================================================

def copy_row_format(sheet, source_row, destination_row):
    if source_row > sheet.max_row:
        return

    for column_number in range(1, 8):
        source_cell = sheet.cell(
            row=source_row,
            column=column_number
        )

        destination_cell = sheet.cell(
            row=destination_row,
            column=column_number
        )

        if source_cell.has_style:
            destination_cell.font = copy(source_cell.font)
            destination_cell.fill = copy(source_cell.fill)
            destination_cell.border = copy(source_cell.border)
            destination_cell.alignment = copy(
                source_cell.alignment
            )
            destination_cell.number_format = (
                source_cell.number_format
            )
            destination_cell.protection = copy(
                source_cell.protection
            )


# ============================================================
# ĐỘ RỘNG CỘT
# ============================================================

def set_column_widths(chung_tu_sheet):
    chung_tu_sheet.column_dimensions["A"].width = 15
    chung_tu_sheet.column_dimensions["B"].width = 25
    chung_tu_sheet.column_dimensions["C"].width = 35
    chung_tu_sheet.column_dimensions["D"].width = 12
    chung_tu_sheet.column_dimensions["E"].width = 12
    chung_tu_sheet.column_dimensions["F"].width = 18
    chung_tu_sheet.column_dimensions["G"].width = 30


# ============================================================
# TẠO SHEET LỖI
# ============================================================

def create_error_sheet(
    workbook,
    no_code_rows,
    student_not_found_rows,
    empty_description_rows,
    duplicate_students
):
    if SHEET_ERROR in workbook.sheetnames:
        del workbook[SHEET_ERROR]

    error_sheet = workbook.create_sheet(SHEET_ERROR)

    headers = [
        "Loai loi",
        "Dong SaoKe",
        "Ma da lay",
        "Noi dung SaoKe",
        "Ghi chu"
    ]

    for column_number, header in enumerate(
        headers,
        start=1
    ):
        error_sheet.cell(
            row=1,
            column=column_number
        ).value = header

    output_row = 2

    for item in no_code_rows:
        error_sheet.cell(output_row, 1).value = (
            "Khong tim thay ma hoc vien"
        )
        error_sheet.cell(output_row, 2).value = item["row"]
        error_sheet.cell(output_row, 3).value = ""
        error_sheet.cell(output_row, 4).value = item["content"]
        error_sheet.cell(output_row, 5).value = (
            "Kiem tra dinh dang ma trong noi dung SaoKe"
        )
        output_row += 1

    for item in student_not_found_rows:
        error_sheet.cell(output_row, 1).value = (
            "Khong tim thay hoc vien trong HocPhi"
        )
        error_sheet.cell(output_row, 2).value = item["row"]
        error_sheet.cell(output_row, 3).value = (
            item["normalized_code"]
        )
        error_sheet.cell(output_row, 4).value = item["content"]
        error_sheet.cell(output_row, 5).value = (
            "Ma lay duoc khong khop cot D sheet HocPhi"
        )
        output_row += 1

    for item in empty_description_rows:
        error_sheet.cell(output_row, 1).value = (
            "Khong xac dinh duoc noi dung thu"
        )
        error_sheet.cell(output_row, 2).value = item["row"]
        error_sheet.cell(output_row, 3).value = (
            item["normalized_code"]
        )
        error_sheet.cell(output_row, 4).value = item["content"]
        error_sheet.cell(output_row, 5).value = (
            "Van ghi vao ChungTu nhung cot G de trong"
        )
        output_row += 1

    for item in duplicate_students:
        error_sheet.cell(output_row, 1).value = (
            "Ma hoc vien bi trung"
        )
        error_sheet.cell(output_row, 2).value = ""
        error_sheet.cell(output_row, 3).value = item["code"]
        error_sheet.cell(output_row, 4).value = ""
        error_sheet.cell(output_row, 5).value = (
            f"Trung dong {item['first_row']} "
            f"va dong {item['duplicate_row']} trong HocPhi"
        )
        output_row += 1

    error_sheet.column_dimensions["A"].width = 35
    error_sheet.column_dimensions["B"].width = 15
    error_sheet.column_dimensions["C"].width = 25
    error_sheet.column_dimensions["D"].width = 100
    error_sheet.column_dimensions["E"].width = 60

    error_sheet.freeze_panes = "A2"


# ============================================================
# XỬ LÝ FILE EXCEL
# ============================================================

def process_excel_file(input_file):
    input_path = Path(input_file)

    keep_vba = input_path.suffix.lower() == ".xlsm"

    workbook = load_workbook(
        input_path,
        keep_vba=keep_vba
    )

    required_sheets = [
        SHEET_SAO_KE,
        SHEET_HOC_PHI
    ]

    missing_sheets = [
        sheet_name
        for sheet_name in required_sheets
        if sheet_name not in workbook.sheetnames
    ]

    if missing_sheets:
        available_sheets = ", ".join(workbook.sheetnames)

        raise ValueError(
            "Khong tim thay sheet: "
            + ", ".join(missing_sheets)
            + "\n\nCac sheet dang co trong file:\n"
            + available_sheets
            + "\n\nTen sheet can dung la:\n"
            + "SaoKe, HocPhi, ChungTu"
        )

    saoke_sheet = workbook[SHEET_SAO_KE]
    hoc_phi_sheet = workbook[SHEET_HOC_PHI]

    if SHEET_CHUNG_TU in workbook.sheetnames:
        chung_tu_sheet = workbook[SHEET_CHUNG_TU]
    else:
        chung_tu_sheet = workbook.create_sheet(
            SHEET_CHUNG_TU
        )

    create_chung_tu_headers(chung_tu_sheet)

    if CLEAR_OLD_DATA:
        clear_chung_tu_data(chung_tu_sheet)
        output_row = DATA_START_ROW
    else:
        output_row = max(
            chung_tu_sheet.max_row + 1,
            DATA_START_ROW
        )

    student_lookup, duplicate_students = (
        build_student_lookup(hoc_phi_sheet)
    )

    processed_count = 0
    skipped_no_credit_count = 0

    no_code_rows = []
    student_not_found_rows = []
    empty_description_rows = []

    for source_row in range(
        DATA_START_ROW,
        saoke_sheet.max_row + 1
    ):
        transaction_date = saoke_sheet.cell(
            row=source_row,
            column=SAOKE_DATE_COL
        ).value

        credit_amount = saoke_sheet.cell(
            row=source_row,
            column=SAOKE_CREDIT_COL
        ).value

        transaction_content = saoke_sheet.cell(
            row=source_row,
            column=SAOKE_CONTENT_COL
        ).value

        # Bỏ qua dòng trống hoàn toàn
        if (
            transaction_date is None
            and credit_amount in (None, "")
            and transaction_content in (None, "")
        ):
            continue

        numeric_credit_amount = convert_amount_to_number(
            credit_amount
        )

        # Chỉ xử lý dòng có tiền ở cột D
        if numeric_credit_amount in (None, "", 0, 0.0):
            skipped_no_credit_count += 1
            continue

        content_text = (
            str(transaction_content).strip()
            if transaction_content is not None
            else ""
        )

        normalized_student_code = extract_student_code(
            content_text
        )

        if not normalized_student_code:
            no_code_rows.append({
                "row": source_row,
                "content": content_text
            })
            continue

        student_information = student_lookup.get(
            normalized_student_code
        )

        if not student_information:
            student_not_found_rows.append({
                "row": source_row,
                "normalized_code": normalized_student_code,
                "content": content_text
            })
            continue

        payment_description = extract_payment_description(
            content_text
        )

        if not payment_description:
            empty_description_rows.append({
                "row": source_row,
                "normalized_code": normalized_student_code,
                "content": content_text
            })

        # Copy định dạng từ dòng 2 nếu có
        if chung_tu_sheet.max_row >= 2:
            copy_row_format(
                chung_tu_sheet,
                source_row=2,
                destination_row=output_row
            )

        # A: Ngày giao dịch từ SaoKe
        date_cell = chung_tu_sheet.cell(
            row=output_row,
            column=CHUNGTU_DATE_COL
        )
        date_cell.value = transaction_date
        date_cell.number_format = "dd/mm/yyyy"

        # B: Cột D từ HocPhi
        chung_tu_sheet.cell(
            row=output_row,
            column=CHUNGTU_CODE_COL
        ).value = student_information["original_code"]

        # C: Cột E từ HocPhi
        chung_tu_sheet.cell(
            row=output_row,
            column=CHUNGTU_NAME_COL
        ).value = student_information["student_name"]

        # D và E để trống
        chung_tu_sheet.cell(
            row=output_row,
            column=CHUNGTU_BLANK_D_COL
        ).value = None

        chung_tu_sheet.cell(
            row=output_row,
            column=CHUNGTU_BLANK_E_COL
        ).value = None

        # F: Tiền ghi có từ cột D SaoKe
        amount_cell = chung_tu_sheet.cell(
            row=output_row,
            column=CHUNGTU_AMOUNT_COL
        )
        amount_cell.value = numeric_credit_amount
        amount_cell.number_format = "#,##0"

        # G: Nội dung thu không dấu
        chung_tu_sheet.cell(
            row=output_row,
            column=CHUNGTU_DESCRIPTION_COL
        ).value = payment_description

        output_row += 1
        processed_count += 1

    set_column_widths(chung_tu_sheet)
    chung_tu_sheet.freeze_panes = "A2"

    create_error_sheet(
        workbook=workbook,
        no_code_rows=no_code_rows,
        student_not_found_rows=student_not_found_rows,
        empty_description_rows=empty_description_rows,
        duplicate_students=duplicate_students
    )

    output_file = input_path.with_name(
        f"{input_path.stem}_da_xu_ly{input_path.suffix}"
    )

    workbook.save(output_file)

    return {
        "output_file": output_file,
        "processed_count": processed_count,
        "skipped_no_credit_count": skipped_no_credit_count,
        "no_code_count": len(no_code_rows),
        "student_not_found_count": len(
            student_not_found_rows
        ),
        "empty_description_count": len(
            empty_description_rows
        ),
        "duplicate_count": len(duplicate_students)
    }


# ============================================================
# GIAO DIỆN CHỌN FILE
# ============================================================

def select_and_process_file():
    root = Tk()
    root.withdraw()
    root.attributes("-topmost", True)

    selected_file = filedialog.askopenfilename(
        title="Chon file Excel can xu ly",
        filetypes=[
            ("Excel files", "*.xlsx *.xlsm"),
            ("Excel Workbook", "*.xlsx"),
            ("Excel Macro Workbook", "*.xlsm"),
            ("Tat ca file", "*.*")
        ]
    )

    if not selected_file:
        root.destroy()
        return

    try:
        result = process_excel_file(selected_file)

        message = (
            "Da xu ly xong file Excel.\n\n"
            f"So giao dich da ghi vao ChungTu: "
            f"{result['processed_count']}\n"
            f"Dong bo qua vi khong co tien ghi co: "
            f"{result['skipped_no_credit_count']}\n"
            f"Dong khong tim thay ma trong SaoKe: "
            f"{result['no_code_count']}\n"
            f"Ma khong tim thay trong HocPhi: "
            f"{result['student_not_found_count']}\n"
            f"Dong khong xac dinh duoc noi dung thu: "
            f"{result['empty_description_count']}\n"
            f"Ma hoc vien bi trung trong HocPhi: "
            f"{result['duplicate_count']}\n\n"
            f"File ket qua:\n"
            f"{result['output_file']}"
        )

        messagebox.showinfo(
            "Hoan thanh",
            message,
            parent=root
        )

    except PermissionError:
        messagebox.showerror(
            "Khong the luu file",
            "Hay dong file Excel dang mo roi chay lai.",
            parent=root
        )

    except Exception as error:
        messagebox.showerror(
            "Co loi xay ra",
            str(error),
            parent=root
        )

    finally:
        root.destroy()


# ============================================================
# CHẠY CHƯƠNG TRÌNH
# ============================================================

if __name__ == "__main__":
    select_and_process_file()
