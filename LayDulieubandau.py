import gspread
from google.oauth2.service_account import Credentials
import os

# Cấu hình và cache toàn cục
SHEET_ID = "1LJbx05soe2EoQetj2tsYKcrXcyE7kYC5QS3ETVaznu0"
JSON_CREDENTIALS = os.path.join(os.path.dirname(__file__), 'nhaplieuapihienportal.json')

_CACHE = {
    "loaded": False,
    "AgencyList": None,
    "AgencyListFull": None,  # Toàn bộ dữ liệu AgencyList (tất cả cột)
    "ApiList": None,
    "PromptBHB": None,
    "HB_namtruonglop": None,
    "GeminiModel": None,  # Mô hình Gemini từ ô B1
    "GeminiApiKey": None,  # API key từ ô A1
    "PromptGeneral": None,
    "PromptBHB_full": None,
    "PromptHB_namtruonglop": None,
    "PromptHB_lop10": None,
    "HB_bangdiem": None,  # Prompt cho bảng điểm (dùng chung cho lớp 10, 11, 12)
    "HB_xeploai": None,  # Prompt cho bảng xếp loại (dùng chung cho lớp 10, 11, 12)
    "CustomDict": None,  # Từ điển tùy chỉnh từ sheet CustomDict
    "Keythamchieu": None,  # Dữ liệu tham chiếu từ sheet Keythamchieu
}

def load_initial_data(force: bool = False):
    """
    Đọc dữ liệu từ Google Sheets một lần và lưu vào cache.
    - AgencyList: lấy cột B
    - ApiList: lấy toàn bộ bản ghi (dựa theo header hàng đầu)
    - PromptBHB: lấy toàn bộ bản ghi (dựa theo header hàng đầu)
    """
    global _CACHE
    if _CACHE.get("loaded") and not force:
        return

    # Kiểm tra credentials
    if not os.path.exists(JSON_CREDENTIALS):
        print(f"❌ Lỗi: Không tìm thấy file {JSON_CREDENTIALS}")
        print("Vui lòng đảm bảo file nhaplieuapihienportal.json nằm cùng thư mục với file này")
        raise FileNotFoundError(JSON_CREDENTIALS)

    # Thiết lập phạm vi
    scope = [
        'https://www.googleapis.com/auth/spreadsheets',
        'https://www.googleapis.com/auth/drive'
    ]

    # Xác thực và mở spreadsheet
    print("🔐 Đang xác thực với Google Sheets...")
    credentials = Credentials.from_service_account_file(JSON_CREDENTIALS, scopes=scope)
    client = gspread.authorize(credentials)

    print("📂 Đang mở Google Sheet...")
    spreadsheet = client.open_by_key(SHEET_ID)

    # AgencyList (cột B)
    try:
        ws_agency = spreadsheet.worksheet("AgencyList")
        agency_list = ws_agency.col_values(2)
    except gspread.exceptions.WorksheetNotFound:
        print("❌ Lỗi: Không tìm thấy worksheet 'AgencyList'")
        agency_list = []

    # ApiList (records)
    try:
        ws_api = spreadsheet.worksheet("ApiList")
        api_list = ws_api.get_all_records()

        # Đọc API key từ A1 và mô hình Gemini từ B1
        try:
            gemini_api_key = ws_api.acell('A1').value
            gemini_model = ws_api.acell('B1').value
            if gemini_api_key:
                print(f"✅ Đã đọc Gemini API key từ A1: {gemini_api_key[:10]}...{gemini_api_key[-5:] if len(gemini_api_key) >= 5 else ''}")
            if gemini_model:
                print(f"✅ Đã đọc Gemini Model từ B1: {gemini_model}")
        except Exception as e:
            print(f"⚠️  Không thể đọc API key hoặc model từ sheet ApiList: {e}")
            gemini_api_key = None
            gemini_model = None
    except gspread.exceptions.WorksheetNotFound:
        print("❌ Lỗi: Không tìm thấy worksheet 'ApiList'")
        api_list = []
        gemini_api_key = None
        gemini_model = None

    # PromptBHB (records) - sử dụng get_all_values() để tránh lỗi duplicate headers
    try:
        ws_prompt = spreadsheet.worksheet("PromptBHB")
        # Đọc tất cả giá trị và chuyển thành list of dicts thủ công
        all_values = ws_prompt.get_all_values()
        if all_values and len(all_values) > 11:  # Có ít nhất header + 1 dòng data (sau dòng 11)
            # Lấy header từ dòng 11 (index 10)
            headers = all_values[10]
            # Lấy data từ dòng 12 trở đi (index 11+)
            data_rows = all_values[11:]

            # Chuyển thành list of dicts
            prompt_bhb = []
            for row in data_rows:
                # Đảm bảo row có đủ số cột như headers
                while len(row) < len(headers):
                    row.append("")
                row_dict = {}
                for i, header in enumerate(headers):
                    if i < len(row):
                        row_dict[header] = row[i]
                prompt_bhb.append(row_dict)
            print(f"✅ Đã đọc sheet PromptBHB: {len(prompt_bhb)} dòng data")
        else:
            print("⚠️  Sheet PromptBHB không có đủ dữ liệu (cần ít nhất 12 dòng)")
            prompt_bhb = []
    except gspread.exceptions.WorksheetNotFound:
        print("❌ Lỗi: Không tìm thấy worksheet 'PromptBHB'")
        prompt_bhb = []
    except Exception as e:
        print(f"❌ Lỗi khi đọc sheet PromptBHB: {e}")
        prompt_bhb = []

    # HB_namtruonglop (3 rows x 4 cols)
    try:
        ws_hb = spreadsheet.worksheet("HB_namtruonglop")
        hb_values = ws_hb.get("A1:D3")
        # Đảm bảo đủ 3 dòng
        while len(hb_values) < 3:
            hb_values.append(["", "", "", ""])
        # Đảm bảo mỗi dòng có đủ 4 cột
        for i in range(len(hb_values)):
            while len(hb_values[i]) < 4:
                hb_values[i].append("")
    except gspread.exceptions.WorksheetNotFound:
        print("❌ Lỗi: Không tìm thấy worksheet 'HB_namtruonglop'")
        hb_values = [["", "", "", ""], ["", "", "", ""], ["", "", "", ""]]

    # PromptGeneral
    try:
        ws_prompt_general = spreadsheet.worksheet("PromptGeneral")
        all_values = ws_prompt_general.get_all_values()
        prompt_parts = []
        for row in all_values:
            for cell in row:
                if cell and str(cell).strip():
                    prompt_parts.append(str(cell).strip())
        prompt_general = " ".join(prompt_parts)
        print(f"✅ Đã đọc PromptGeneral: {len(prompt_general)} ký tự")
    except gspread.exceptions.WorksheetNotFound:
        print("❌ Lỗi: Không tìm thấy worksheet 'PromptGeneral'")
        prompt_general = ""

    # PromptBHB_full (A1:J10 là prompt, từ dòng 11 là data)
    try:
        ws_prompt_bhb_full = spreadsheet.worksheet("PromptBHB")
        all_values = ws_prompt_bhb_full.get_all_values()
        prompt_rows = all_values[:10] if len(all_values) >= 10 else all_values
        data_description_rows = all_values[10:] if len(all_values) > 10 else []

        prompt_parts = []
        for row in prompt_rows:
            for cell in row[:10]:
                if cell and str(cell).strip():
                    prompt_parts.append(str(cell).strip())
        prompt_text = " ".join(prompt_parts)

        data_fields = []
        if data_description_rows:
            for row in data_description_rows:
                if row and str(row[0]).strip():
                    key = str(row[0]).strip()
                    desc_parts = [str(cell).strip() for cell in row[1:10] if cell and str(cell).strip()]
                    description = " ".join(desc_parts)
                    data_fields.append({"key": key, "description": description})

        prompt_bhb_full = {"prompt": prompt_text, "data_fields": data_fields}
        print(f"✅ Đã đọc PromptBHB_full: {len(prompt_text)} ký tự, {len(data_fields)} data fields")
    except gspread.exceptions.WorksheetNotFound:
        print("❌ Lỗi: Không tìm thấy worksheet 'PromptBHB' (full)")
        prompt_bhb_full = {"prompt": "", "data_fields": []}

    # PromptHB_namtruonglop
    try:
        ws_prompt_hb_nam = spreadsheet.worksheet("HB_namtruonglop")
        all_values = ws_prompt_hb_nam.get_all_values()
        prompt_rows = all_values[:10] if len(all_values) >= 10 else all_values
        data_description_rows = all_values[10:] if len(all_values) > 10 else []

        prompt_parts = []
        for row in prompt_rows:
            for cell in row[:10]:
                if cell and str(cell).strip():
                    prompt_parts.append(str(cell).strip())
        prompt_text = " ".join(prompt_parts)

        data_fields = []
        if data_description_rows:
            for row in data_description_rows:
                if row and str(row[0]).strip():
                    key = str(row[0]).strip()
                    desc_parts = [str(cell).strip() for cell in row[1:10] if cell and str(cell).strip()]
                    description = " ".join(desc_parts)
                    data_fields.append({"key": key, "description": description})

        prompt_hb_nam = {"prompt": prompt_text, "data_fields": data_fields}
        print(f"✅ Đã đọc PromptHB_namtruonglop: {len(prompt_text)} ký tự, {len(data_fields)} data fields")
    except Exception as e:
        print(f"❌ Lỗi đọc PromptHB_namtruonglop: {e}")
        prompt_hb_nam = {"prompt": "", "data_fields": []}

    # PromptHB_lop10
    try:
        ws_prompt_hb_lop10 = spreadsheet.worksheet("HB_lop10")
        all_values = ws_prompt_hb_lop10.get_all_values()
        prompt_rows = all_values[:10] if len(all_values) >= 10 else all_values
        data_description_rows = all_values[10:] if len(all_values) > 10 else []

        prompt_parts = []
        for row in prompt_rows:
            for cell in row[:10]:
                if cell and str(cell).strip():
                    prompt_parts.append(str(cell).strip())
        prompt_text = " ".join(prompt_parts)

        data_fields = []
        if data_description_rows:
            for row in data_description_rows:
                if row and str(row[0]).strip():
                    key = str(row[0]).strip()
                    desc_parts = [str(cell).strip() for cell in row[1:10] if cell and str(cell).strip()]
                    description = " ".join(desc_parts)
                    data_fields.append({"key": key, "description": description})

        prompt_hb_lop10 = {"prompt": prompt_text, "data_fields": data_fields}
        print(f"✅ Đã đọc PromptHB_lop10: {len(prompt_text)} ký tự, {len(data_fields)} data fields")
    except gspread.exceptions.WorksheetNotFound:
        print("❌ Lỗi: Không tìm thấy worksheet 'HB_lop10'")
        prompt_hb_lop10 = {"prompt": "", "data_fields": []}

    # PromptHB_bangdiem (dùng chung cho lớp 10, 11, 12)
    try:
        ws_prompt_hb_bangdiem = spreadsheet.worksheet("HB_bangdiem")
        all_values = ws_prompt_hb_bangdiem.get_all_values()
        prompt_rows = all_values[:10] if len(all_values) >= 10 else all_values
        data_description_rows = all_values[10:] if len(all_values) > 10 else []

        prompt_parts = []
        for row in prompt_rows:
            for cell in row[:10]:
                if cell and str(cell).strip():
                    prompt_parts.append(str(cell).strip())
        prompt_text = " ".join(prompt_parts)

        data_fields = []
        if data_description_rows:
            for row in data_description_rows:
                if row and str(row[0]).strip():
                    key = str(row[0]).strip()
                    desc_parts = [str(cell).strip() for cell in row[1:10] if cell and str(cell).strip()]
                    description = " ".join(desc_parts)
                    data_fields.append({"key": key, "description": description})

        prompt_hb_bangdiem = {"prompt": prompt_text, "data_fields": data_fields}
        print(f"✅ Đã đọc PromptHB_bangdiem: {len(prompt_text)} ký tự, {len(data_fields)} data fields")
    except gspread.exceptions.WorksheetNotFound:
        print("⚠️  Không tìm thấy worksheet 'HB_bangdiem' - sẽ sử dụng HB_lop10 làm mặc định")
        prompt_hb_bangdiem = prompt_hb_lop10  # Fallback sang HB_lop10
    except Exception as e:
        print(f"❌ Lỗi đọc PromptHB_bangdiem: {e}")
        prompt_hb_bangdiem = {"prompt": "", "data_fields": []}

    # CustomDict (2 cột: Vietnamese | English)
    try:
        ws_custom_dict = spreadsheet.worksheet("CustomDict")
        all_values = ws_custom_dict.get_all_values()

        custom_dict = {}
        # Bỏ qua dòng header (nếu có)
        data_rows = all_values[1:] if len(all_values) > 1 else []

        for row in data_rows:
            if len(row) >= 2:
                vi_term = str(row[0]).strip()
                en_term = str(row[1]).strip()
                if vi_term and en_term:
                    custom_dict[vi_term] = en_term

        print(f"✅ Đã đọc CustomDict: {len(custom_dict)} cặp từ")
    except gspread.exceptions.WorksheetNotFound:
        print("⚠️  Không tìm thấy worksheet 'CustomDict' - bỏ qua")
        custom_dict = {}
    except Exception as e:
        print(f"❌ Lỗi đọc CustomDict: {e}")
        custom_dict = {}

    # PromptHB_xeploai (dùng chung cho lớp 10, 11, 12)
    try:
        ws_prompt_hb_xeploai = spreadsheet.worksheet("HB_xeploai")
        all_values = ws_prompt_hb_xeploai.get_all_values()
        prompt_rows = all_values[:10] if len(all_values) >= 10 else all_values
        data_description_rows = all_values[10:] if len(all_values) > 10 else []

        prompt_parts = []
        for row in prompt_rows:
            for cell in row[:10]:
                if cell and str(cell).strip():
                    prompt_parts.append(str(cell).strip())
        prompt_text = " ".join(prompt_parts)

        data_fields = []
        if data_description_rows:
            for row in data_description_rows:
                if row and str(row[0]).strip():
                    key = str(row[0]).strip()
                    desc_parts = [str(cell).strip() for cell in row[1:10] if cell and str(cell).strip()]
                    description = " ".join(desc_parts)
                    data_fields.append({"key": key, "description": description})

        prompt_hb_xeploai = {"prompt": prompt_text, "data_fields": data_fields}
        print(f"✅ Đã đọc PromptHB_xeploai: {len(prompt_text)} ký tự, {len(data_fields)} data fields")
    except gspread.exceptions.WorksheetNotFound:
        print("⚠️  Không tìm thấy worksheet 'HB_xeploai' - bỏ qua")
        prompt_hb_xeploai = {"prompt": "", "data_fields": []}
    except Exception as e:
        print(f"❌ Lỗi đọc PromptHB_xeploai: {e}")
        prompt_hb_xeploai = {"prompt": "", "data_fields": []}

    # AgencyList full data (lưu toàn bộ để tránh phải đọc lại)
    try:
        agencylist_full = ws_agency.get_all_values()
        print(f"✅ Đã đọc toàn bộ AgencyList: {len(agencylist_full)} dòng, {len(agencylist_full[0]) if agencylist_full else 0} cột")
    except Exception as e:
        print(f"❌ Lỗi đọc AgencyList full data: {e}")
        agencylist_full = []

    # Keythamchieu (3 cột: key, mô tả cột 2, mô tả cột 3)
    try:
        ws_keythamchieu = spreadsheet.worksheet("Keythamchieu")
        all_values = ws_keythamchieu.get_all_values()

        keythamchieu_data = []
        # Bỏ qua dòng header (nếu có)
        data_rows = all_values[1:] if len(all_values) > 1 else []

        for row in data_rows:
            if len(row) >= 3:
                key = str(row[0]).strip()
                desc_col2 = str(row[1]).strip() if len(row) > 1 else ""
                desc_col3 = str(row[2]).strip() if len(row) > 2 else ""
                if key:  # Chỉ thêm nếu key không rỗng
                    keythamchieu_data.append([key, desc_col2, desc_col3])

        print(f"✅ Đã đọc Keythamchieu: {len(keythamchieu_data)} dòng")
    except gspread.exceptions.WorksheetNotFound:
        print("⚠️  Không tìm thấy worksheet 'Keythamchieu' - bỏ qua")
        keythamchieu_data = []
    except Exception as e:
        print(f"❌ Lỗi đọc Keythamchieu: {e}")
        keythamchieu_data = []

    # Lưu cache
    _CACHE["AgencyList"] = agency_list
    _CACHE["AgencyListFull"] = agencylist_full  # Thêm full data vào cache
    _CACHE["ApiList"] = api_list
    _CACHE["PromptBHB"] = prompt_bhb
    _CACHE["HB_namtruonglop"] = hb_values
    _CACHE["GeminiApiKey"] = gemini_api_key
    _CACHE["GeminiModel"] = gemini_model
    _CACHE["PromptGeneral"] = prompt_general
    _CACHE["PromptBHB_full"] = prompt_bhb_full
    _CACHE["PromptHB_namtruonglop"] = prompt_hb_nam
    _CACHE["PromptHB_lop10"] = prompt_hb_lop10
    _CACHE["HB_bangdiem"] = prompt_hb_bangdiem
    _CACHE["HB_xeploai"] = prompt_hb_xeploai
    _CACHE["CustomDict"] = custom_dict
    _CACHE["Keythamchieu"] = keythamchieu_data
    _CACHE["loaded"] = True

    print("✅ Đã tải dữ liệu ban đầu từ Google Sheets (1 lần duy nhất).")
    print(f"📦 Cache chứa {len([k for k, v in _CACHE.items() if v is not None and k != 'loaded'])} loại dữ liệu")

def get_agency_list():
    load_initial_data()
    return _CACHE["AgencyList"]

def get_api_list():
    load_initial_data()
    return _CACHE["ApiList"]

def get_prompt_bhb():
    load_initial_data()
    return _CACHE["PromptBHB"]

def get_prompt_general():
    """Lấy PromptGeneral từ cache"""
    load_initial_data()
    return _CACHE["PromptGeneral"]

def get_prompt_bhb_full():
    """Lấy PromptBHB (full) từ cache"""
    load_initial_data()
    return _CACHE["PromptBHB_full"]

def get_prompt_hb_namtruonglop():
    """Lấy PromptHB_namtruonglop từ cache"""
    load_initial_data()
    return _CACHE["PromptHB_namtruonglop"]

def get_prompt_hb_bangdiem():
    """Lấy prompt từ Google Sheet HB_bangdiem (dùng chung cho cả 3 bảng điểm)

    Returns:
        dict: {"prompt": str, "data_fields": list} hoặc {}
    """
    load_initial_data()
    return _CACHE["HB_bangdiem"]

def get_prompt_hb_lop10():
    """Lấy PromptHB_lop10 từ cache"""
    load_initial_data()
    return _CACHE["PromptHB_lop10"]

def get_hb_namtruonglop():
    """Lấy dữ liệu từ sheet HB_namtruonglop (3 dòng x 4 cột) - sử dụng cache"""
    load_initial_data()
    return _CACHE["HB_namtruonglop"]

def get_gemini_api_key():
    """Lấy Gemini API key từ cache (ô A1 của sheet ApiList)"""
    load_initial_data()
    return _CACHE["GeminiApiKey"]

def get_gemini_model():
    """Lấy Gemini Model từ cache (ô B1 của sheet ApiList)"""
    load_initial_data()
    return _CACHE["GeminiModel"]

def get_custom_dict():
    """Lấy CustomDict từ cache (từ điển tùy chỉnh từ sheet CustomDict)"""
    load_initial_data()
    return _CACHE["CustomDict"]

def get_prompt_hb_xeploai():
    """Lấy prompt từ Google Sheet HB_xeploai (dùng chung cho cả 3 bảng xếp loại)

    Returns:
        dict: {"prompt": str, "data_fields": list} hoặc {}
    """
    load_initial_data()
    return _CACHE["HB_xeploai"]

def get_agencylist_full_data():
    """Lấy toàn bộ dữ liệu từ sheet AgencyList (bao gồm tất cả các cột) dưới dạng list of lists - SỬ DỤNG CACHE"""
    load_initial_data()
    return _CACHE.get("AgencyListFull", [])

def get_keythamchieu():
    """Lấy dữ liệu Keythamchieu từ cache

    Returns:
        list: Danh sách các dòng, mỗi dòng có 3 phần tử [key, desc_col2, desc_col3]
    """
    load_initial_data()
    return _CACHE.get("Keythamchieu", [])

def layagencylist():
    """
    Đọc dữ liệu từ cột B của sheet AgencyList trong Google Sheets
    và hiển thị thông báo (sử dụng cache đã tải sẵn)
    """
    try:
        # Đảm bảo dữ liệu đã được tải sẵn (cache)
        column_b_values = get_agency_list()

        print("✅ Đã kết nối thành công đến sheet AgencyList")

        # Hiển thị thông báo
        print("\n" + "="*50)
        print("📋 DỮ LIỆU TỪ CỘT B - SHEET AGENCYLIST")
        print("="*50)

        if not column_b_values:
            print("⚠️  Cột B không có dữ liệu")
        else:
            print(f"📌 Tổng số dòng: {len(column_b_values)}\n")
            for index, value in enumerate(column_b_values, start=1):
                if value:
                    print(f"Dòng {index}: {value}")
                else:
                    print(f"Dòng {index}: (Trống)")

        print("="*50)
        print("✅ Hoàn thành!")

        return column_b_values

    except Exception as e:
        print(f"❌ Đã xảy ra lỗi: {str(e)}")
        print("\nGợi ý:")
        print("1. Kiểm tra file nhaplieuapihienportal.json có đúng định dạng không")
        print("2. Đảm bảo service account đã được chia sẻ quyền truy cập vào Google Sheet")
        print("3. Kiểm tra kết nối internet")

if __name__ == "__main__":
    print("🚀 Bắt đầu chương trình đọc dữ liệu từ Google Sheets\n")
    layagencylist()