from datetime import datetime


def kiem_tra_ngay(chuoi_ngay):
    """
    Kiểm tra chuỗi có phải là ngày hợp lệ theo định dạng ddmmyyyy hay không

    Args:
        chuoi_ngay (str): Chuỗi ngày cần kiểm tra theo định dạng ddmmyyyy

    Returns:
        tuple hoặc None: Nếu hợp lệ trả về (dd, mm, yy, mmm, date_format1, date_format2)
                        Nếu không hợp lệ trả về None
    """
    # Kiểm tra độ dài chuỗi
    if not isinstance(chuoi_ngay, str) or len(chuoi_ngay) != 8:
        return None

    # Kiểm tra chuỗi có phải toàn số không
    if not chuoi_ngay.isdigit():
        return None

    # Tách ngày, tháng, năm
    try:
        dd = chuoi_ngay[0:2]
        mm = chuoi_ngay[2:4]
        yyyy = chuoi_ngay[4:8]

        ngay = int(dd)
        thang = int(mm)
        nam = int(yyyy)

        # Validate ngày tháng năm
        date_obj = datetime(nam, thang, ngay)

    except (ValueError, IndexError):
        return None

    # Nếu hợp lệ, tạo các format cần thiết
    yy = yyyy[2:4]  # 2 chữ số năm cuối

    # Tên tháng viết tắt (mmm)
    ten_thang_viet_tat = date_obj.strftime('%b')

    # Định dạng "January 01, 2002"
    dinh_dang_1 = date_obj.strftime('%B %d, %Y')

    # Định dạng "The first of January in Two thousand and two"
    dinh_dang_2 = _chuyen_ngay_thanh_chu(ngay, thang, nam)

    return (dd, mm, yy, ten_thang_viet_tat, dinh_dang_1, dinh_dang_2)


def _so_thu_tu(so):
    """Chuyển số thành dạng thứ tự: 1 -> first, 2 -> second, etc."""
    thu_tu_dac_biet = {
        1: 'first', 2: 'second', 3: 'third', 4: 'fourth', 5: 'fifth',
        6: 'sixth', 7: 'seventh', 8: 'eighth', 9: 'ninth', 10: 'tenth',
        11: 'eleventh', 12: 'twelfth', 13: 'thirteenth', 14: 'fourteenth',
        15: 'fifteenth', 16: 'sixteenth', 17: 'seventeenth', 18: 'eighteenth',
        19: 'nineteenth', 20: 'twentieth', 21: 'twenty-first', 22: 'twenty-second',
        23: 'twenty-third', 24: 'twenty-fourth', 25: 'twenty-fifth',
        26: 'twenty-sixth', 27: 'twenty-seventh', 28: 'twenty-eighth',
        29: 'twenty-ninth', 30: 'thirtieth', 31: 'thirty-first'
    }
    return thu_tu_dac_biet.get(so, str(so))


def _doc_nam(nam):
    """Đọc năm thành chữ tiếng Anh"""
    if nam == 2000:
        return "Two thousand"
    elif 2000 < nam < 2010:
        return f"Two thousand and {_doc_so_don_gian(nam % 2000)}"
    elif 2010 <= nam < 2100:
        return f"Twenty {_doc_so_don_gian(nam % 2000)}"
    elif 1900 <= nam < 2000:
        thap_nien = nam // 100
        so_con_lai = nam % 100
        if so_con_lai == 0:
            return f"{_doc_so_don_gian(thap_nien)} hundred"
        else:
            return f"{_doc_so_don_gian(thap_nien)} {_doc_so_don_gian(so_con_lai)}"
    else:
        # Xử lý các năm khác
        nghin = nam // 1000
        tram = (nam % 1000) // 100
        chuc_don_vi = nam % 100

        ket_qua = []
        if nghin > 0:
            ket_qua.append(_doc_so_don_gian(nghin) + " thousand")
        if tram > 0:
            ket_qua.append(_doc_so_don_gian(tram) + " hundred")
        if chuc_don_vi > 0:
            if nghin > 0 or tram > 0:
                ket_qua.append("and")
            ket_qua.append(_doc_so_don_gian(chuc_don_vi))

        return " ".join(ket_qua)


def _doc_so_don_gian(so):
    """Đọc số từ 0-99 thành chữ"""
    don_vi = ['', 'one', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight', 'nine']
    tu_10_den_19 = ['ten', 'eleven', 'twelve', 'thirteen', 'fourteen', 'fifteen',
                     'sixteen', 'seventeen', 'eighteen', 'nineteen']
    chuc = ['', '', 'twenty', 'thirty', 'forty', 'fifty', 'sixty', 'seventy', 'eighty', 'ninety']

    if so == 0:
        return 'zero'
    elif so < 10:
        return don_vi[so]
    elif 10 <= so < 20:
        return tu_10_den_19[so - 10]
    else:
        hang_chuc = so // 10
        hang_don_vi = so % 10
        if hang_don_vi == 0:
            return chuc[hang_chuc]
        else:
            return f"{chuc[hang_chuc]}-{don_vi[hang_don_vi]}"


def _chuyen_ngay_thanh_chu(ngay, thang, nam):
    """Chuyển ngày thành dạng 'The first of January in Two thousand and two'"""
    ten_thang = [
        '', 'January', 'February', 'March', 'April', 'May', 'June',
        'July', 'August', 'September', 'October', 'November', 'December'
    ]

    thu_tu_ngay = _so_thu_tu(ngay)
    ten_thang_day_du = ten_thang[thang]
    nam_bang_chu = _doc_nam(nam)

    return f"The {thu_tu_ngay} of {ten_thang_day_du} in {nam_bang_chu}"


# Test hàm (có thể comment lại khi sử dụng trong form)
if __name__ == '__main__':
    # Test cases
    test_cases = ['01012002', '29022000', '31122023', '15081995', '99991999', '12345678']

    for test in test_cases:
        ket_qua = kiem_tra_ngay(test)
        if ket_qua:
            dd, mm, yy, mmm, format1, format2 = ket_qua
            print(f"\nChuỗi: {test}")
            print(f"dd: {dd}, mm: {mm}, yy: {yy}")
            print(f"mmm: {mmm}")
            print(f"Format 1: {format1}")
            print(f"Format 2: {format2}")
        else:
            print(f"\nChuỗi: {test} - KHÔNG HỢP LỆ")