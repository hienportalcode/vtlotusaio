import gspread
from google.oauth2.service_account import Credentials
import os
import sys

def get_base_path():
    """Xác định đường dẫn cơ sở cho cả development và PyInstaller

    Returns:
        str: Đường dẫn thư mục chứa file hoặc _MEIPASS khi chạy từ .exe
    """
    if getattr(sys, 'frozen', False):
        # Chạy từ file .exe (PyInstaller)
        # Thử _MEIPASS trước (nơi PyInstaller giải nén files)
        base_path = getattr(sys, '_MEIPASS', os.path.dirname(sys.executable))

        # Fallback: Tìm trong thư mục chứa file .exe
        exe_dir = os.path.dirname(sys.executable)

        return base_path, exe_dir
    else:
        # Chạy từ script Python
        script_dir = os.path.dirname(os.path.abspath(__file__))
        return script_dir, script_dir

def get_credentials_path():
    """Tìm file credentials ở các vị trí có thể

    Returns:
        str: Đường dẫn đầy đủ đến file credentials
    """
    credential_filename = 'nhaplieuapihienportal.json'

    # Lấy các đường dẫn có thể
    primary_path, fallback_path = get_base_path()

    # Thử tìm trong _MEIPASS hoặc thư mục script
    credentials_path = os.path.join(primary_path, credential_filename)
    if os.path.exists(credentials_path):
        return credentials_path

    # Fallback: Tìm trong thư mục chứa file .exe
    if primary_path != fallback_path:
        credentials_path = os.path.join(fallback_path, credential_filename)
        if os.path.exists(credentials_path):
            return credentials_path

    # Fallback cuối: Trả về đường dẫn mặc định (sẽ raise FileNotFoundError sau)
    return os.path.join(primary_path, credential_filename)

# Cấu hình và cache toàn cục
SHEET_ID = "1LJbx05soe2EoQetj2tsYKcrXcyE7kYC5QS3ETVaznu0"
JSON_CREDENTIALS = get_credentials_path()

_CACHE = {
    "loaded": False,
    "all_sheets": {},  # Lưu TOÀN BỘ dữ liệu các sheets: {sheet_name: data}
    "sheet_names": [],  # Danh sách tên các sheets
    }





def list_available_sheets():
    """Liệt kê tất cả các sheets đã tải trong cache

    Returns:
        list: Danh sách tên các sheets
    """
    load_initial_data()
    return _CACHE["sheet_names"]

def get_sheet_data(sheet_name: str):
    """Lấy dữ liệu của một sheet cụ thể từ cache

    Args:
        sheet_name: Tên sheet cần lấy dữ liệu

    Returns:
        list of lists: Dữ liệu của sheet (tất cả ô) hoặc None nếu không tìm thấy
    """
    load_initial_data()
    return _CACHE["all_sheets"].get(sheet_name)

def get_all_sheets_data():
    """Lấy toàn bộ dữ liệu tất cả các sheets

    Returns:
        dict: {sheet_name: data_as_list_of_lists}
    """
    load_initial_data()
    return _CACHE["all_sheets"]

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
        primary_path, fallback_path = get_base_path()
        print(f"❌ Lỗi: Không tìm thấy file credentials")
        print(f"   Đã tìm tại: {JSON_CREDENTIALS}")
        if getattr(sys, 'frozen', False):
            print(f"   Đang chạy từ .exe")
            print(f"   _MEIPASS: {primary_path}")
            print(f"   EXE dir: {fallback_path}")
        else:
            print(f"   Đang chạy từ script Python")
            print(f"   Script dir: {primary_path}")
        print("\n💡 Giải pháp:")
        print("   1. Đảm bảo file 'nhaplieuapihienportal.json' nằm CÙNG THƯ MỤC với:")
        if getattr(sys, 'frozen', False):
            print(f"      - File .exe: {sys.executable}")
        else:
            print(f"      - File script: {__file__}")
        print("   2. Nếu dùng PyInstaller, thêm vào file .spec:")
        print("      datas=[('nhaplieuapihienportal.json', '.')],")
        print("   3. Hoặc copy file credentials vào thư mục chứa .exe")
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

    # === LẤY TOÀN BỘ CÁC SHEETS ===
    print("\n📊 Đang lấy TOÀN BỘ các sheets...")
    try:
        all_worksheets = spreadsheet.worksheets()
        sheet_names = []
        all_sheets_data = {}

        for ws in all_worksheets:
            sheet_name = ws.title
            sheet_names.append(sheet_name)

            # Lấy toàn bộ dữ liệu từ sheet
            sheet_data = ws.get_all_values()
            all_sheets_data[sheet_name] = sheet_data

            # In thông tin tóm tắt
            rows = len(sheet_data)
            cols = len(sheet_data[0]) if sheet_data else 0
            print(f"   ✓ {sheet_name}: {rows} dòng x {cols} cột")

        # Lưu vào cache
        _CACHE["all_sheets"] = all_sheets_data
        _CACHE["sheet_names"] = sheet_names

        print(f"\n✅ Đã tải {len(sheet_names)} sheets: {', '.join(sheet_names)}")
    except Exception as e:
        print(f"⚠️  Lỗi khi lấy toàn bộ sheets: {e}")
        _CACHE["all_sheets"] = {}
        _CACHE["sheet_names"] = []

    # Đánh dấu đã load xong
    _CACHE["loaded"] = True
    print("✅ Đã tải toàn bộ dữ liệu từ Google Sheets vào cache.")


def get_prompt_general():
    """Lấy PromptGeneral - nối tất cả cell trong sheet"""
    load_initial_data()

    prompt_data = _CACHE.get("all_sheets", {}).get("PromptGeneral", [])
    if not prompt_data:
        return ""

    # Nối tất cả cell không rỗng
    prompt_parts = []
    for row in prompt_data:
        for cell in row:
            if cell and str(cell).strip():
                prompt_parts.append(str(cell).strip())

    prompt_text = " ".join(prompt_parts)
    print(f"✅ PromptGeneral: {len(prompt_text)} ký tự")
    return prompt_text

def get_gemini_api_key():
    """Lấy Gemini API key từ ô A1 của sheet ApiList"""
    load_initial_data()

    api_data = _CACHE.get("all_sheets", {}).get("ApiList", [])
    if not api_data or len(api_data) < 1:
        return None

    # Lấy ô A1 (row 0, col 0)
    api_key = api_data[0][0] if len(api_data[0]) > 0 else None

    if api_key:
        print(f"✅ API key: {api_key[:10]}...{api_key[-5:] if len(api_key) >= 5 else ''}")

    return api_key

def get_gemini_model():
    """Lấy Gemini Model từ ô B1 của sheet ApiList"""
    load_initial_data()

    api_data = _CACHE.get("all_sheets", {}).get("ApiList", [])
    if not api_data or len(api_data) < 1:
        return None

    # Lấy ô B1 (row 0, col 1)
    model = api_data[0][1] if len(api_data[0]) > 1 else None

    if model:
        print(f"✅ Gemini Model: {model}")

    return model

def get_custom_dict():
    """Lấy CustomDict từ sheet CustomDict (2 cột: Vietnamese | English)"""
    load_initial_data()

    dict_data = _CACHE.get("all_sheets", {}).get("CustomDict", [])
    if not dict_data or len(dict_data) < 2:
        return {}

    # Bỏ qua dòng header (dòng 1)
    custom_dict = {}
    for row in dict_data[1:]:
        if len(row) >= 2:
            vi_term = str(row[0]).strip()
            en_term = str(row[1]).strip()
            if vi_term and en_term:
                custom_dict[vi_term] = en_term

    print(f"✅ CustomDict: {len(custom_dict)} cặp từ")
    return custom_dict

def get_menuphai_full_data():
    """Lấy toàn bộ dữ liệu từ sheet MenuPhai (list of lists)"""
    load_initial_data()
    return _CACHE.get("all_sheets", {}).get("MenuPhai", [])

def get_all_sheet_names():
    """Lấy danh sách tất cả sheet names từ cache
    Returns: list of sheet names
    """
    load_initial_data()
    return _CACHE.get("sheet_names", [])

def get_doclist():
    """Lấy danh sách tài liệu từ sheet DocList (3 cột: doc_code | doc_name | prompt)

    Returns:
        list of dict: [{"doc_code": "...", "doc_name": "...", "prompt": "..."}, ...]
    """
    load_initial_data()

    doclist_data = _CACHE.get("all_sheets", {}).get("DocList", [])
    if not doclist_data or len(doclist_data) < 2:
        return []

    # Bỏ qua dòng header (dòng 1)
    doclist = []
    for row in doclist_data[1:]:
        if len(row) >= 3:
            doc_code = str(row[0]).strip()
            doc_name = str(row[1]).strip()
            prompt = str(row[2]).strip()
            if doc_code or doc_name:  # Chỉ cần 1 trong 2 có dữ liệu
                doclist.append({
                    "doc_code": doc_code,
                    "doc_name": doc_name,
                    "prompt": prompt
                })
        elif len(row) >= 2:
            # Fallback cho format cũ (2 cột)
            doc_name = str(row[0]).strip()
            prompt = str(row[1]).strip()
            if doc_name:
                doclist.append({
                    "doc_code": "",
                    "doc_name": doc_name,
                    "prompt": prompt
                })

    print(f"✅ DocList: {len(doclist)} tài liệu")
    return doclist

def get_agencylist_full_data():
    """Lấy toàn bộ dữ liệu từ sheet AgencyList (bao gồm tất cả các cột) dưới dạng list of lists"""
    load_initial_data()

    agencylist_data = _CACHE.get("all_sheets", {}).get("AgencyList", [])

    if agencylist_data:
        print(f"✅ Đã lấy toàn bộ AgencyList từ cache: {len(agencylist_data)} dòng")
        if len(agencylist_data) > 0:
            print(f"   Số cột: {len(agencylist_data[0])}")
            # In thử vài giá trị cột C để kiểm tra
            if len(agencylist_data) > 1:
                for i, row in enumerate(agencylist_data[1:6]):  # In 5 dòng đầu
                    if len(row) >= 3:
                        print(f"   Dòng {i+2}, Cột C: '{row[2]}'")
    else:
        print("⚠️  Không có dữ liệu AgencyList trong cache")

    return agencylist_data


if __name__ == "__main__":
    print("🚀 Bắt đầu chương trình đọc dữ liệu từ Google Sheets\n")

    # Demo 1: Liệt kê tất cả sheets
    print("\n" + "="*70)
    print("📋 DANH SÁCH TẤT CẢ CÁC SHEETS")
    print("="*70)
    sheets = list_available_sheets()
    for idx, sheet_name in enumerate(sheets, start=1):
        print(f"   {idx}. {sheet_name}")

    # Demo 2: Lấy dữ liệu một sheet cụ thể
    print("\n" + "="*70)
    print("📊 VÍ DỤ: LẤY DỮ LIỆU SHEET 'AgencyList'")
    print("="*70)
    agency_data = get_sheet_data("AgencyList")
    if agency_data:
        print(f"   Số dòng: {len(agency_data)}")
        print(f"   Số cột: {len(agency_data[0]) if agency_data else 0}")
        print(f"   Dòng đầu tiên: {agency_data[0] if agency_data else 'N/A'}")

    # Demo 3: Cách cũ vẫn hoạt động
    print("\n" + "="*70)
    print("✅ CÁCH CŨ VẪN HOẠT ĐỘNG (TƯƠNG THÍCH NGƯỢC)")
    print("="*70)
