"""
TaskTienich.py - Các hàm tiện ích cho xử lý dữ liệu
Chứa các hàm được di chuyển từ Nhap02.py để tái sử dụng
"""

import unicodedata


def format_ngaydoc(lineEdit, text):
    """Tự động định dạng text thành XX-XX-YYYY"""
    # Tạm thời ngắt kết nối để tránh vòng lặp vô hạn
    lineEdit.textChanged.disconnect(lambda: format_ngaydoc(lineEdit, lineEdit.text()))

    # Lấy vị trí con trỏ hiện tại
    cursor_pos = lineEdit.cursorPosition()

    # Loại bỏ tất cả dấu gạch ngang để chỉ giữ lại số
    clean_text = text.replace("-", "")

    # Giới hạn tối đa 8 chữ số
    clean_text = clean_text[:8]

    # Định dạng text
    formatted = ""
    if len(clean_text) > 0:
        formatted = clean_text[:2]  # 2 ký tự đầu
    if len(clean_text) > 2:
        formatted += "-" + clean_text[2:4]  # 2 ký tự tiếp theo
    if len(clean_text) > 4:
        formatted += "-" + clean_text[4:]  # Phần còn lại

    # Cập nhật text nếu có thay đổi
    if formatted != text:
        lineEdit.setText(formatted)

        # Điều chỉnh vị trí con trỏ
        # Đếm số dấu gạch ngang trước vị trí con trỏ cũ
        dashes_before = text[:cursor_pos].count("-")
        dashes_after = formatted[:cursor_pos].count("-")

        # Điều chỉnh vị trí con trỏ dựa trên sự thay đổi số dấu gạch ngang
        new_pos = cursor_pos + (dashes_after - dashes_before)
        lineEdit.setCursorPosition(min(new_pos, len(formatted)))

    # Kết nối lại signal
    lineEdit.textChanged.connect(lambda: format_ngaydoc(lineEdit, lineEdit.text()))


def toggle_century(lineEdit, century_prefix_attr='century_prefix'):
    """Chuyển đổi giữa thế kỷ 19xx và 20xx"""
    text = lineEdit.text()
    clean_text = text.replace("-", "")

    # Lấy century_prefix từ parent window nếu có
    parent = lineEdit.parent()
    while parent:
        if hasattr(parent, century_prefix_attr):
            break
        parent = parent.parent() if hasattr(parent, 'parent') else None

    if len(clean_text) == 6:
        # Nếu đang là 6 số -> LUÔN mở rộng thành 19xx khi nhấn ` lần đầu
        new_century = "19"
        if parent and hasattr(parent, century_prefix_attr):
            setattr(parent, century_prefix_attr, "19")
        print("🔄 Chuyển sang thế kỷ 19xx")

        # Mở rộng 6 số thành 8 số: ddmmyy -> ddmm19yy
        new_text = clean_text[:4] + new_century + clean_text[4:6]
        formatted_new = new_text[:2] + "-" + new_text[2:4] + "-" + new_text[4:]
        lineEdit.setText(formatted_new)
        print(f"🔄 Mở rộng từ {clean_text} (mặc định 20xx) thành {new_text} -> {formatted_new}")
    elif len(clean_text) == 8:
        # Nếu đang là 8 số -> kiểm tra và chuyển đổi
        century = clean_text[4:6]
        if century == "20":
            # Chuyển từ 20xx sang 19xx
            new_text = clean_text[:4] + "19" + clean_text[6:8]
            formatted_new = new_text[:2] + "-" + new_text[2:4] + "-" + new_text[4:]
            lineEdit.setText(formatted_new)
            if parent and hasattr(parent, century_prefix_attr):
                setattr(parent, century_prefix_attr, "19")
            print(f"🔄 Chuyển từ 20xx sang 19xx: {formatted_new}")
        elif century == "19":
            # Chuyển từ 19xx sang 20xx
            new_text = clean_text[:4] + "20" + clean_text[6:8]
            formatted_new = new_text[:2] + "-" + new_text[2:4] + "-" + new_text[4:]
            lineEdit.setText(formatted_new)
            if parent and hasattr(parent, century_prefix_attr):
                setattr(parent, century_prefix_attr, "20")
            print(f"🔄 Chuyển từ 19xx sang 20xx: {formatted_new}")
        else:
            print(f"⚠️  Không thể chuyển đổi thế kỷ cho: {clean_text}")
    else:
        print(f"⚠️  Không thể chuyển đổi thế kỷ - cần 6 hoặc 8 số (hiện có {len(clean_text)} số)")


def format_ngaysinh(lineEdit, text):
    """Tự động định dạng ngày sinh học sinh thành XX-XX-YYYY"""
    # Tạm thời ngắt kết nối để tránh vòng lặp vô hạn
    lineEdit.textChanged.disconnect(lambda: format_ngaysinh(lineEdit, lineEdit.text()))

    # Lấy vị trí con trỏ hiện tại
    cursor_pos = lineEdit.cursorPosition()

    # Loại bỏ tất cả dấu gạch ngang để chỉ giữ lại số
    clean_text = text.replace("-", "")

    # Giới hạn tối đa 8 chữ số
    clean_text = clean_text[:8]

    # Định dạng text
    formatted = ""
    if len(clean_text) > 0:
        formatted = clean_text[:2]  # 2 ký tự đầu
    if len(clean_text) > 2:
        formatted += "-" + clean_text[2:4]  # 2 ký tự tiếp theo
    if len(clean_text) > 4:
        formatted += "-" + clean_text[4:]  # Phần còn lại

    # Cập nhật text nếu có thay đổi
    if formatted != text:
        lineEdit.setText(formatted)

        # Điều chỉnh vị trí con trỏ
        dashes_before = text[:cursor_pos].count("-")
        dashes_after = formatted[:cursor_pos].count("-")

        new_pos = cursor_pos + (dashes_after - dashes_before)
        lineEdit.setCursorPosition(min(new_pos, len(formatted)))

    # Kết nối lại signal
    lineEdit.textChanged.connect(lambda: format_ngaysinh(lineEdit, lineEdit.text()))


def toggle_century_ngaysinh(lineEdit, century_prefix_attr='century_prefix_nshs'):
    """Chuyển đổi giữa thế kỷ 19xx và 20xx cho ngày sinh học sinh"""
    text = lineEdit.text()
    clean_text = text.replace("-", "")

    # Lấy century_prefix từ parent window nếu có
    parent = lineEdit.parent()
    while parent:
        if hasattr(parent, century_prefix_attr):
            break
        parent = parent.parent() if hasattr(parent, 'parent') else None

    if len(clean_text) == 6:
        # Nếu đang là 6 số -> LUÔN mở rộng thành 19xx khi nhấn ` lần đầu
        new_century = "19"
        if parent and hasattr(parent, century_prefix_attr):
            setattr(parent, century_prefix_attr, "19")
        print("🔄 Ngày sinh HS: Chuyển sang thế kỷ 19xx")

        # Mở rộng 6 số thành 8 số: ddmmyy -> ddmm19yy
        new_text = clean_text[:4] + new_century + clean_text[4:6]
        formatted_new = new_text[:2] + "-" + new_text[2:4] + "-" + new_text[4:]
        lineEdit.setText(formatted_new)
        print(f"🔄 Mở rộng từ {clean_text} (mặc định 20xx) thành {new_text} -> {formatted_new}")
    elif len(clean_text) == 8:
        # Nếu đang là 8 số -> kiểm tra và chuyển đổi
        century = clean_text[4:6]
        if century == "20":
            # Chuyển từ 20xx sang 19xx
            new_text = clean_text[:4] + "19" + clean_text[6:8]
            formatted_new = new_text[:2] + "-" + new_text[2:4] + "-" + new_text[4:]
            lineEdit.setText(formatted_new)
            if parent and hasattr(parent, century_prefix_attr):
                setattr(parent, century_prefix_attr, "19")
            print(f"🔄 Ngày sinh HS: Chuyển từ 20xx sang 19xx: {formatted_new}")
        elif century == "19":
            # Chuyển từ 19xx sang 20xx
            new_text = clean_text[:4] + "20" + clean_text[6:8]
            formatted_new = new_text[:2] + "-" + new_text[2:4] + "-" + new_text[4:]
            lineEdit.setText(formatted_new)
            if parent and hasattr(parent, century_prefix_attr):
                setattr(parent, century_prefix_attr, "20")
            print(f"🔄 Ngày sinh HS: Chuyển từ 19xx sang 20xx: {formatted_new}")
        else:
            print(f"⚠️  Không thể chuyển đổi thế kỷ cho ngày sinh: {clean_text}")
    else:
        print(f"⚠️  Không thể chuyển đổi thế kỷ - cần 6 hoặc 8 số (hiện có {len(clean_text)} số)")


def remove_accents(text):
    """Chuyển đổi ký tự có dấu tiếng Việt thành không dấu"""
    # Bảng chuyển đổi các ký tự đặc biệt tiếng Việt
    vietnamese_map = {
        'à': 'a', 'á': 'a', 'ả': 'a', 'ã': 'a', 'ạ': 'a',
        'ă': 'a', 'ằ': 'a', 'ắ': 'a', 'ẳ': 'a', 'ẵ': 'a', 'ặ': 'a',
        'â': 'a', 'ầ': 'a', 'ấ': 'a', 'ẩ': 'a', 'ẫ': 'a', 'ậ': 'a',
        'đ': 'd',
        'è': 'e', 'é': 'e', 'ẻ': 'e', 'ẽ': 'e', 'ẹ': 'e',
        'ê': 'e', 'ề': 'e', 'ế': 'e', 'ể': 'e', 'ễ': 'e', 'ệ': 'e',
        'ì': 'i', 'í': 'i', 'ỉ': 'i', 'ĩ': 'i', 'ị': 'i',
        'ò': 'o', 'ó': 'o', 'ỏ': 'o', 'õ': 'o', 'ọ': 'o',
        'ô': 'o', 'ồ': 'o', 'ố': 'o', 'ổ': 'o', 'ỗ': 'o', 'ộ': 'o',
        'ơ': 'o', 'ờ': 'o', 'ớ': 'o', 'ở': 'o', 'ỡ': 'o', 'ợ': 'o',
        'ù': 'u', 'ú': 'u', 'ủ': 'u', 'ũ': 'u', 'ụ': 'u',
        'ư': 'u', 'ừ': 'u', 'ứ': 'u', 'ử': 'u', 'ữ': 'u', 'ự': 'u',
        'ỳ': 'y', 'ý': 'y', 'ỷ': 'y', 'ỹ': 'y', 'ỵ': 'y',
        'À': 'A', 'Á': 'A', 'Ả': 'A', 'Ã': 'A', 'Ạ': 'A',
        'Ă': 'A', 'Ằ': 'A', 'Ắ': 'A', 'Ẳ': 'A', 'Ẵ': 'A', 'Ặ': 'A',
        'Â': 'A', 'Ầ': 'A', 'Ấ': 'A', 'Ẩ': 'A', 'Ẫ': 'A', 'Ậ': 'A',
        'Đ': 'D',
        'È': 'E', 'É': 'E', 'Ẻ': 'E', 'Ẽ': 'E', 'Ẹ': 'E',
        'Ê': 'E', 'Ề': 'E', 'Ế': 'E', 'Ể': 'E', 'Ễ': 'E', 'Ệ': 'E',
        'Ì': 'I', 'Í': 'I', 'Ỉ': 'I', 'Ĩ': 'I', 'Ị': 'I',
        'Ò': 'O', 'Ó': 'O', 'Ỏ': 'O', 'Õ': 'O', 'Ọ': 'O',
        'Ô': 'O', 'Ồ': 'O', 'Ố': 'O', 'Ổ': 'O', 'Ỗ': 'O', 'Ộ': 'O',
        'Ơ': 'O', 'Ờ': 'O', 'Ớ': 'O', 'Ở': 'O', 'Ỡ': 'O', 'Ợ': 'O',
        'Ù': 'U', 'Ú': 'U', 'Ủ': 'U', 'Ũ': 'U', 'Ụ': 'U',
        'Ư': 'U', 'Ừ': 'U', 'Ứ': 'U', 'Ử': 'U', 'Ữ': 'U', 'Ự': 'U',
        'Ỳ': 'Y', 'Ý': 'Y', 'Ỷ': 'Y', 'Ỹ': 'Y', 'Ỵ': 'Y',
    }

    # Thay thế các ký tự tiếng Việt
    result = ''
    for char in text:
        if char in vietnamese_map:
            result += vietnamese_map[char]
        else:
            result += char

    return result


def process_hoten(lineEdit, text, labels_dict):
    """Xử lý tên học sinh: chuyển không dấu, viết hoa, tách họ tên

    Args:
        lineEdit: QLineEdit widget chứa tên
        text: Text cần xử lý
        labels_dict: Dictionary chứa các label để cập nhật
            Keys: 'chuan', 'tach_ten', 'tach_ho', 'tach_lot', 'ghep'
    """
    try:
        # Ngắt kết nối tạm thời để tránh vòng lặp
        lineEdit.textChanged.disconnect(lambda: process_hoten(lineEdit, lineEdit.text(), labels_dict))

        # Lấy vị trí con trỏ hiện tại
        cursor_pos = lineEdit.cursorPosition()

        # Chuyển không dấu và viết hoa
        text_no_accent = remove_accents(text)
        text_upper = text_no_accent.upper()

        # Cập nhật text nếu có thay đổi
        if text_upper != text:
            lineEdit.setText(text_upper)
            # Giữ vị trí con trỏ
            lineEdit.setCursorPosition(cursor_pos)

        # Tách các từ (loại bỏ khoảng trắng thừa)
        words = text_upper.split()
        words = [w for w in words if w]  # Loại bỏ chuỗi rỗng

        # Tạo chuỗi trim (tên chuẩn hóa)
        ten_chuan = " ".join(words)
        if 'chuan' in labels_dict and labels_dict['chuan']:
            labels_dict['chuan'].setText(ten_chuan)

        # Xử lý dựa trên số từ
        if len(words) == 0:
            # Không có gì -> màu trắng, xóa labels
            lineEdit.setStyleSheet("background-color: white;")
            if 'tach_ten' in labels_dict and labels_dict['tach_ten']:
                labels_dict['tach_ten'].setText("")
            if 'tach_ho' in labels_dict and labels_dict['tach_ho']:
                labels_dict['tach_ho'].setText("")
            if 'tach_lot' in labels_dict and labels_dict['tach_lot']:
                labels_dict['tach_lot'].setText("")
            if 'ghep' in labels_dict and labels_dict['ghep']:
                labels_dict['ghep'].setText("")
            print("📝 Tên HS: Trống -> màu trắng")
        elif len(words) == 1:
            # 1 từ -> màu vàng, chỉ có tên
            lineEdit.setStyleSheet("background-color: yellow;")
            if 'tach_ten' in labels_dict and labels_dict['tach_ten']:
                labels_dict['tach_ten'].setText(words[0])
            if 'tach_ho' in labels_dict and labels_dict['tach_ho']:
                labels_dict['tach_ho'].setText("")
            if 'tach_lot' in labels_dict and labels_dict['tach_lot']:
                labels_dict['tach_lot'].setText("")
            if 'ghep' in labels_dict and labels_dict['ghep']:
                labels_dict['ghep'].setText(words[0])
            print(f"📝 Tên HS: 1 từ '{words[0]}' -> màu vàng")
        elif len(words) == 2:
            # 2 từ -> màu vàng, họ + tên
            lineEdit.setStyleSheet("background-color: yellow;")
            if 'tach_ho' in labels_dict and labels_dict['tach_ho']:
                labels_dict['tach_ho'].setText(words[0])
            if 'tach_ten' in labels_dict and labels_dict['tach_ten']:
                labels_dict['tach_ten'].setText(words[1])
            if 'tach_lot' in labels_dict and labels_dict['tach_lot']:
                labels_dict['tach_lot'].setText("")
            ten_ghep = f"{words[0]}<<{words[1]}"
            if 'ghep' in labels_dict and labels_dict['ghep']:
                labels_dict['ghep'].setText(ten_ghep)
            print(f"📝 Tên HS: 2 từ '{words[0]} {words[1]}' -> màu vàng")
        else:  # >= 3 từ
            # 3+ từ -> màu xanh, họ + họ lót + tên
            lineEdit.setStyleSheet("background-color: lightgreen;")
            if 'tach_ho' in labels_dict and labels_dict['tach_ho']:
                labels_dict['tach_ho'].setText(words[0])
            if 'tach_ten' in labels_dict and labels_dict['tach_ten']:
                labels_dict['tach_ten'].setText(words[-1])
            if 'tach_lot' in labels_dict and labels_dict['tach_lot']:
                labels_dict['tach_lot'].setText(" ".join(words[1:-1]))

            # Tạo chuỗi ghép: HO<<LOT1<LOT2<...<TEN
            ten_ghep = words[0] + "<<"
            ten_ghep += "<".join(words[1:])
            if 'ghep' in labels_dict and labels_dict['ghep']:
                labels_dict['ghep'].setText(ten_ghep)

            print(f"📝 Tên HS: {len(words)} từ -> màu xanh")

        # Kết nối lại signal
        lineEdit.textChanged.connect(lambda: process_hoten(lineEdit, lineEdit.text(), labels_dict))

    except Exception as e:
        # Xử lý lỗi
        print(f"⚠️  Lỗi khi xử lý tên học sinh: {e}")
        import traceback
        traceback.print_exc()
        lineEdit.setStyleSheet("background-color: white;")
        # Kết nối lại signal
        lineEdit.textChanged.connect(lambda: process_hoten(lineEdit, lineEdit.text(), labels_dict))