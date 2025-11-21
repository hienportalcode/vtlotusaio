import os
import io
import base64
from PIL import Image
import google.generativeai as genai
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
import json
import re
import gspread
from google.oauth2.service_account import Credentials
from pandas.core.window import doc

# Cấu hình Google Sheets API (giống LayDulieubandau.py)
SCOPES = [
    'https://www.googleapis.com/auth/spreadsheets',
    'https://www.googleapis.com/auth/drive'
]

# Đường dẫn đến file credentials JSON (giống LayDulieubandau.py)
CREDENTIALS_FILE = os.path.join(os.path.dirname(__file__), 'nhaplieuapi.json')

# ID của Google Sheet (giống LayDulieubandau.py)
SHEET_ID = "1Cn3u_4Al-NxgBMLTBv7Y2CGUZGQcN1VMhCrse9DJyTE"

# Tên các sheet con (worksheet) trong file Google Sheet
API_SHEET_NAME = "ApiList"  # Sheet chứa API key ở ô A1
CUSTOMER_SHEET_NAME = "AgencyList"  # Sheet chứa dữ liệu khách hàng (giống LayDulieubandau.py)

# Cấu hình DPI cho PDF
# Lưu ý: DPI cao hơn = chất lượng tốt hơn nhưng ảnh lớn hơn
# Gemini API giới hạn 16383px nên cần cân bằng giữa chất lượng và kích thước
PDF_DPI = 300  # Độ phân giải tốt cho OCR mà không quá lớn

# Model Gemini sử dụng - thử các model theo thứ tự
GEMINI_MODELS = [
    "gemini-2.5-pro",            # Model chính (Gemini 2.5 Pro - chất lượng cao nhất)
    "gemini-2.5-flash",          # Fallback 1 (Gemini 2.5 Flash - nhanh)
    "gemini-2.0-flash-exp",      # Fallback 2 (Gemini 2.0 experimental)
    "gemini-1.5-pro-latest",     # Fallback 3 (Pro 1.5 - stable)
    "gemini-1.5-flash-latest",   # Fallback 4 (Flash 1.5 - stable)
    "gemini-1.5-flash",          # Fallback 5 (Flash 1.5)
    "gemini-1.5-pro",            # Fallback 6 (Pro 1.5)
    "gemini-pro-vision",         # Fallback 7 (Legacy vision)
    "gemini-pro"                 # Fallback 8 (Legacy text)
]

def pdf_to_images(pdf_path, dpi=PDF_DPI):
    """
    Chuyển đổi PDF thành danh sách ảnh với độ phân giải cao
    Sử dụng PyMuPDF (fitz) - không cần Poppler

    Args:
        pdf_path: Đường dẫn đến file PDF
        dpi: Độ phân giải (mặc định 300 DPI)

    Returns:
        List các ảnh PIL Image
    """
    try:
        # Sử dụng PyMuPDF (fitz) để chuyển PDF thành ảnh
        import fitz  # PyMuPDF

        print(f"📖 Đang mở file PDF: {os.path.basename(pdf_path)}")

        # Mở file PDF
        pdf_document = fitz.open(pdf_path)
        page_count = pdf_document.page_count
        print(f"📄 Tổng số trang: {page_count}")

        images = []

        # Tính toán zoom factor từ DPI
        # 72 DPI là mặc định của PDF, nếu muốn 300 DPI thì zoom = 300/72
        zoom = dpi / 72.0
        mat = fitz.Matrix(zoom, zoom)

        print(f"🔄 Đang chuyển đổi với độ phân giải {dpi} DPI (zoom: {zoom:.2f}x)...")

        # Chuyển từng trang thành ảnh
        for page_num in range(page_count):
            print(f"   ⏳ Đang xử lý trang {page_num + 1}/{page_count}...", end='\r')

            # Lấy trang
            page = pdf_document[page_num]

            # Render trang thành pixmap (ảnh)
            pix = page.get_pixmap(matrix=mat)

            # Chuyển pixmap thành PIL Image
            img_data = pix.tobytes("png")
            img = Image.open(io.BytesIO(img_data))

            images.append(img)

        # Đóng PDF
        pdf_document.close()

        print(f"\n✅ Đã chuyển đổi {len(images)} trang từ PDF")
        return images

    except ImportError:
        print("❌ Lỗi: Cần cài đặt thư viện PyMuPDF")
        print("Chạy lệnh: pip install PyMuPDF")
        print("Lưu ý: PyMuPDF không cần cài đặt thêm công cụ bên ngoài")
        return []
    except Exception as e:
        print(f"\n❌ Lỗi khi chuyển đổi PDF: {str(e)}")
        import traceback
        traceback.print_exc()
        return []


def merge_images_vertically(images, max_height=15000):
    """
    Ghép nhiều ảnh thành một ảnh duy nhất theo chiều dọc
    Tự động chia thành nhiều phần nếu quá dài

    Args:
        images: List các ảnh PIL Image
        max_height: Chiều cao tối đa cho ảnh ghép (mặc định 15000px)

    Returns:
        Ảnh PIL Image đã ghép (hoặc list ảnh nếu chia thành nhiều phần)
    """
    if not images:
        return None

    print(f"🔗 Đang ghép {len(images)} ảnh...")

    # Tìm chiều rộng lớn nhất
    max_width = max(img.width for img in images)
    print(f"   📏 Chiều rộng tối đa: {max_width}px")

    # Tính tổng chiều cao
    total_height = sum(img.height for img in images)
    print(f"   📏 Tổng chiều cao: {total_height}px")

    # Kiểm tra xem có cần chia thành nhiều phần không
    if total_height > max_height:
        print(f"   ⚠️  Ảnh quá dài ({total_height}px), đang chia thành nhiều phần...")

        # Chia ảnh thành các nhóm theo chiều cao
        current_group = []
        current_height = 0
        groups = []

        for img in images:
            if current_height + img.height > max_height and current_group:
                # Lưu nhóm hiện tại
                groups.append(current_group)
                current_group = [img]
                current_height = img.height
            else:
                current_group.append(img)
                current_height += img.height

        # Lưu nhóm cuối cùng
        if current_group:
            groups.append(current_group)

        print(f"   ✂️  Đã chia thành {len(groups)} nhóm")

        # Ghép từng nhóm
        merged_images = []
        for i, group in enumerate(groups):
            group_height = sum(img.height for img in group)
            merged = Image.new('RGB', (max_width, group_height), 'white')

            current_y = 0
            for img in group:
                x_offset = (max_width - img.width) // 2
                merged.paste(img, (x_offset, current_y))
                current_y += img.height

            merged_images.append(merged)
            print(f"      Nhóm {i+1}/{len(groups)}: {max_width}x{group_height}px")

        return merged_images
    else:
        # Ghép tất cả vào một ảnh
        merged_image = Image.new('RGB', (max_width, total_height), 'white')

        current_y = 0
        for i, img in enumerate(images):
            print(f"   ⏳ Đang ghép trang {i+1}/{len(images)}...", end='\r')
            # Căn giữa nếu ảnh nhỏ hơn chiều rộng max
            x_offset = (max_width - img.width) // 2
            merged_image.paste(img, (x_offset, current_y))
            current_y += img.height

        print(f"\n✅ Đã ghép {len(images)} ảnh thành một ảnh {max_width}x{total_height}px")
        return merged_image


def image_to_base64(image):
    """
    Chuyển đổi PIL Image thành chuỗi base64

    Args:
        image: PIL Image

    Returns:
        Chuỗi base64
    """
    buffered = io.BytesIO()
    image.save(buffered, format="PNG")
    return base64.b64encode(buffered.getvalue()).decode()


def optimize_image_for_api(image, max_dimension=2048, quality=85):
    """
    Tối ưu hóa ảnh để gửi lên API (giảm kích thước nhưng giữ chất lượng)

    Args:
        image: PIL Image
        max_dimension: Kích thước tối đa cho chiều dài/rộng
        quality: Chất lượng JPEG (1-100)

    Returns:
        PIL Image đã tối ưu
    """
    # Tính toán kích thước mới nếu ảnh quá lớn
    width, height = image.size

    if width > max_dimension or height > max_dimension:
        # Tính tỷ lệ thu nhỏ
        ratio = min(max_dimension / width, max_dimension / height)
        new_width = int(width * ratio)
        new_height = int(height * ratio)

        print(f"   📐 Giảm kích thước ảnh: {width}x{height} → {new_width}x{new_height}")

        # Resize với thuật toán LANCZOS (chất lượng cao)
        image = image.resize((new_width, new_height), Image.Resampling.LANCZOS)

    return image


def resize_for_gemini_api(image, max_dimension=16000):
    """
    Resize ảnh để phù hợp với giới hạn của Gemini API (16383 pixels)
    Giữ tỷ lệ khung hình và chất lượng

    Args:
        image: PIL Image
        max_dimension: Kích thước tối đa (mặc định 16000 để an toàn)

    Returns:
        PIL Image đã resize
    """
    width, height = image.size

    # Kiểm tra xem có vượt giới hạn không
    if width <= max_dimension and height <= max_dimension:
        print(f"   ✅ Kích thước ảnh OK: {width}x{height} (trong giới hạn {max_dimension}px)")
        return image

    # Tính tỷ lệ thu nhỏ
    ratio = min(max_dimension / width, max_dimension / height)
    new_width = int(width * ratio)
    new_height = int(height * ratio)

    print(f"   📐 Resize ảnh để phù hợp Gemini API:")
    print(f"      Kích thước gốc: {width}x{height} pixels")
    print(f"      Kích thước mới: {new_width}x{new_height} pixels")
    print(f"      Tỷ lệ: {ratio:.2%}")

    # Resize với thuật toán LANCZOS (chất lượng cao nhất)
    resized_image = image.resize((new_width, new_height), Image.Resampling.LANCZOS)

    print(f"   ✅ Đã resize thành công")

    return resized_image


def split_image_if_too_large(image, max_height=10000):
    """
    Chia ảnh thành nhiều phần nếu quá dài

    Args:
        image: PIL Image
        max_height: Chiều cao tối đa cho mỗi phần

    Returns:
        List các PIL Image
    """
    width, height = image.size

    if height <= max_height:
        return [image]

    # Tính số phần cần chia
    num_parts = (height + max_height - 1) // max_height
    print(f"   ✂️  Chia ảnh thành {num_parts} phần (ảnh quá dài: {height}px)")

    parts = []
    for i in range(num_parts):
        top = i * max_height
        bottom = min((i + 1) * max_height, height)

        # Cắt phần ảnh
        part = image.crop((0, top, width, bottom))
        parts.append(part)
        print(f"      Phần {i+1}/{num_parts}: {top}-{bottom}px")

    return parts

# ============================================================================
# HÀM XỬ LÝ GOOGLE SHEETS
# ============================================================================


def get_google_sheets_client():
    """
    Tạo và trả về spreadsheet đã kết nối (giống LayDulieubandau.py)

    Returns:
        gspread.Spreadsheet hoặc None nếu lỗi
    """
    try:
        # Kiểm tra file credentials
        if not os.path.exists(CREDENTIALS_FILE):
            print(f"❌ Lỗi: Không tìm thấy file {CREDENTIALS_FILE}")
            print("Vui lòng đảm bảo file nhaplieuapi.json nằm cùng thư mục với file này")
            print("\nHướng dẫn tạo credentials:")
            print("1. Truy cập https://console.cloud.google.com/")
            print("2. Tạo Service Account và tải credentials JSON")
            print("3. Chia sẻ Google Sheet với email service account")
            return None

        # Xác thực (giống LayDulieubandau.py)
        print("🔐 Đang xác thực với Google Sheets...")
        credentials = Credentials.from_service_account_file(CREDENTIALS_FILE, scopes=SCOPES)
        client = gspread.authorize(credentials)

        # Mở Google Sheet theo ID (giống LayDulieubandau.py)
        print(f"📂 Đang mở Google Sheet (ID: {SHEET_ID})...")
        spreadsheet = client.open_by_key(SHEET_ID)

        print("✅ Đã kết nối thành công đến Google Sheet")
        return spreadsheet

    except gspread.exceptions.SpreadsheetNotFound:
        print("❌ Lỗi: Không tìm thấy Google Sheet")
        print(f"Vui lòng kiểm tra SHEET_ID: {SHEET_ID}")
        return None
    except Exception as e:
        print(f"❌ Lỗi khi kết nối Google Sheets: {str(e)}")
        print("\nGợi ý:")
        print("1. Kiểm tra file nhaplieuapi.json có đúng định dạng không")
        print("2. Đảm bảo service account đã được chia sẻ quyền truy cập vào Google Sheet")
        print("3. Kiểm tra kết nối internet")
        return None


def get_gemini_api_key_from_sheet():
    """
    Đọc Gemini API key từ cache (ô A1 của sheet ApiList)
    Dữ liệu đã được tải sẵn một lần duy nhất bởi load_initial_data()

    Returns:
        API key (string) hoặc None nếu lỗi
    """
    try:
        from LayDulieubandau import get_gemini_api_key

        print(f"\n📥 Đang lấy API key từ cache...")
        api_key = get_gemini_api_key()

        if not api_key or api_key.strip() == "":
            print(f"❌ Lỗi: Không tìm thấy API key trong cache")
            print(f"Vui lòng kiểm tra ô A1 trong sheet 'ApiList'")
            return None

        api_key = api_key.strip()
        print(f"✅ Đã lấy API key từ cache: {api_key[:10]}...{api_key[-5:]}")

        return api_key

    except Exception as e:
        print(f"❌ Lỗi khi lấy API key từ cache: {str(e)}")
        import traceback
        traceback.print_exc()
        return None


def get_gemini_model_from_sheet():
    """
    Đọc Gemini Model từ cache (ô B1 của sheet ApiList)
    Dữ liệu đã được tải sẵn một lần duy nhất bởi load_initial_data()

    Returns:
        Model name (string) hoặc None nếu lỗi (fallback về GEMINI_MODELS[0])
    """
    try:
        from LayDulieubandau import get_gemini_model

        print(f"\n📥 Đang lấy Gemini Model từ cache...")
        model_name = get_gemini_model()

        if not model_name or model_name.strip() == "":
            print(f"⚠️  Không tìm thấy model trong cache, sử dụng model mặc định")
            return None

        model_name = model_name.strip()
        print(f"✅ Đã lấy Gemini Model từ cache: {model_name}")

        return model_name

    except Exception as e:
        print(f"⚠️  Lỗi khi lấy model từ cache: {str(e)}")
        return None


def get_customer_data_from_sheet():
    """
    Đọc dữ liệu khách hàng từ cột B của sheet AgencyList (giống LayDulieubandau.py)

    Returns:
        List chứa dữ liệu cột B hoặc None nếu lỗi
    """
    try:
        print(f"\n📥 Đang đọc dữ liệu khách hàng từ sheet '{CUSTOMER_SHEET_NAME}'...")

        # Kết nối Google Sheets
        spreadsheet = get_google_sheets_client()
        if not spreadsheet:
            return None

        # Lấy worksheet AgencyList
        try:
            worksheet = spreadsheet.worksheet(CUSTOMER_SHEET_NAME)
            print(f"✅ Đã kết nối thành công đến sheet {CUSTOMER_SHEET_NAME}")
        except gspread.exceptions.WorksheetNotFound:
            print(f"⚠️  Lỗi: Không tìm thấy sheet '{CUSTOMER_SHEET_NAME}'")
            print(f"Sheet này chứa dữ liệu khách hàng để tham khảo khi xử lý (tùy chọn)")
            return []

        # Đọc tất cả giá trị từ cột B (giống LayDulieubandau.py)
        print(f"📊 Đang đọc dữ liệu từ cột B...")
        column_b_values = worksheet.col_values(2)  # Cột B là cột thứ 2

        if not column_b_values:
            print("⚠️  Cột B không có dữ liệu")
            return []

        print(f"✅ Đã đọc {len(column_b_values)} dòng dữ liệu từ cột B (danh sách đại lý)")

        return column_b_values

    except Exception as e:
        print(f"⚠️  Lỗi khi đọc dữ liệu khách hàng: {str(e)}")
        import traceback
        traceback.print_exc()
        return []

# ============================================================================
# HÀM XỬ LÝ GEMINI API
# ============================================================================


def ocr_and_translate_with_gemini(image, api_key, customer_data=None, custom_dict=None):
    """
    Gửi ảnh đến Gemini API để OCR và dịch cả 2 ngôn ngữ cùng lúc

    Args:
        image: PIL Image
        api_key: Gemini API key
        customer_data: Dữ liệu khách hàng từ Google Sheet (optional)
        custom_dict: Từ điển tùy chỉnh từ CustomDict sheet (optional)

    Returns:
        Tuple (vietnamese_result, english_result) - cả 2 đều là JSON string
    """
    # Cấu hình API key động
    genai.configure(api_key=api_key)

    # Thêm thông tin khách hàng vào prompt nếu có
    customer_context = ""
    if customer_data and len(customer_data) > 0:
        customer_list = ", ".join(str(c) for c in customer_data[:10])
        customer_context = "\n\nThông tin khách hàng có sẵn: " + customer_list + "\n(Sử dụng để tham khảo nếu cần)"

    # Thêm CustomDict vào prompt nếu có
    custom_dict_context = ""
    if custom_dict and len(custom_dict) > 0:
        dict_entries = []
        for vi_term, en_term in custom_dict.items():
            dict_entries.append(f"  • {vi_term} → {en_term}")
        dict_text = "\n".join(dict_entries)

        custom_dict_context = f"""

=== TỪ ĐIỂN TÙY CHỈNH (BẮT BUỘC) ===
Các từ/cụm từ tiếng Việt sau đây PHẢI được dịch CHÍNH XÁC theo từ điển này:

{dict_text}

QUAN TRỌNG: 
- Bất kỳ từ/cụm từ tiếng Việt nào xuất hiện trong danh sách trên PHẢI dịch đúng theo từ điển
- Không được thay đổi hoặc sáng tạo cách dịch khác
- Đây là quy tắc ưu tiên cao nhất, không được vi phạm
"""
        print(f"📚 Đã thêm CustomDict với {len(custom_dict)} cặp từ vào prompt")

    # Chuỗi JSON mẫu (không dùng f-string để tránh xung đột)
    json_example = """{
    "vietnamese": {
        "pages": [
            {
                "page_number": 1,
                "content": [
                    {
                        "type": "paragraph",
                        "text": "Nội dung đoạn văn tiếng Việt",
                        "alignment": "left"
                    },
                    {
                        "type": "table",
                        "rows": [
                            ["Ô 1", "Ô 2", "Ô 3"],
                            ["Ô 4", "Ô 5", "Ô 6"]
                        ]
                    },
                    {
                        "type": "heading",
                        "text": "Tiêu đề tiếng Việt",
                        "level": 1
                    }
                ]
            }
        ]
    },
    "english": {
        "pages": [
            {
                "page_number": 1,
                "content": [
                    {
                        "type": "paragraph",
                        "text": "Paragraph content in English",
                        "alignment": "left"
                    },
                    {
                        "type": "table",
                        "rows": [
                            ["Cell 1", "Cell 2", "Cell 3"],
                            ["Cell 4", "Cell 5", "Cell 6"]
                        ]
                    },
                    {
                        "type": "heading",
                        "text": "Heading in English",
                        "level": 1
                    }
                ]
            }
        ]
    }
}"""

    prompt = """Hãy đọc và chuyển đổi toàn bộ nội dung trong ảnh này thành văn bản có cấu trúc.
Sau đó dịch sang tiếng Anh với CÙNG CẤU TRÚC và ĐỊNH DẠNG.
""" + customer_context + custom_dict_context + """

Trả về kết quả dưới dạng JSON với CẢ 2 BẢN DỊCH như sau:
""" + json_example + """

YÊU CẦU QUAN TRỌNG:
1. Phân trang đúng như tài liệu gốc
2. Nhận diện và giữ CHÍNH XÁC cấu trúc bảng (số hàng, số cột, nội dung từng ô)
3. Phân biệt rõ: tiêu đề (heading), đoạn văn (paragraph), bảng (table), danh sách (list)
4. Bản "vietnamese" giữ nguyên nội dung tiếng Việt gốc
5. Bản "english" dịch TOÀN BỘ sang tiếng Anh
6. HAI BẢN PHẢI CÓ CÙNG CẤU TRÚC: cùng số trang, cùng thứ tự phần tử, cùng số hàng/cột trong bảng
7. alignment có thể là: left, center, hoặc right
8. type có thể là: paragraph, table, heading, hoặc list
9. Với bảng, đảm bảo từng ô được dịch chính xác, giữ nguyên vị trí

CHÚ Ý ĐẶC BIỆT VỀ BẢNG:
- Đếm chính xác số hàng và số cột
- Mỗi ô trong bảng tiếng Việt phải có ô tương ứng ở vị trí giống hệt trong bảng tiếng Anh
- Không được bỏ sót hoặc thêm hàng/cột
- Giữ nguyên định dạng merge cell nếu có
"""

    print("📤 Đang gửi yêu cầu đến Gemini API...")
    print(f"   Kích thước ảnh: {image.size[0]}x{image.size[1]} pixels")
    print(f"   Yêu cầu: OCR + Dịch cả 2 ngôn ngữ trong 1 lần gọi")

    # Lấy model chính từ Google Sheet (ô B1)
    primary_model = get_gemini_model_from_sheet()

    # Tạo danh sách model để thử: model chính trước, sau đó các model fallback
    models_to_try = []
    if primary_model:
        models_to_try.append(primary_model)
        print(f"   🎯 Model chính từ Google Sheet (B1): {primary_model}")

    # Thêm các model fallback
    for model in GEMINI_MODELS:
        if model not in models_to_try:
            models_to_try.append(model)

    print(f"   📋 Danh sách model sẽ thử ({len(models_to_try)} model): {', '.join(models_to_try[:3])}...")

    # Thử các model theo thứ tự
    last_error = None
    for model_name in models_to_try:
        try:
            print(f"   Đang thử model: {model_name}...")

            # Khởi tạo model Gemini
            model = genai.GenerativeModel(model_name)

            # Gửi request đến Gemini
            response = model.generate_content([prompt, image])

            # Kiểm tra response có text không
            if response.text:
                print(f"✅ Đã nhận kết quả từ Gemini API (model: {model_name})")
                print(f"   Độ dài response: {len(response.text)} ký tự")

                # Log 300 ký tự đầu để kiểm tra
                preview = response.text[:300].replace('\n', ' ')
                print(f"   Preview: {preview}...")

                return response.text
            else:
                print(f"⚠️  Model {model_name} trả về response rỗng, thử model tiếp theo...")
                continue

        except Exception as e:
            error_msg = str(e)
            print(f"⚠️  Model {model_name} thất bại: {error_msg[:100]}")
            last_error = e

            # Nếu là lỗi 404 (model không tồn tại), thử model tiếp theo
            if "404" in error_msg or "not found" in error_msg.lower():
                continue
            # Nếu là lỗi khác (API key, quota, etc), không thử nữa
            else:
                print(f"❌ Lỗi nghiêm trọng, dừng thử các model khác")
                break

    # Nếu tất cả model đều thất bại
    print(f"❌ Tất cả {len(GEMINI_MODELS)} model đều thất bại")
    if last_error:
        print(f"❌ Lỗi cuối cùng: {str(last_error)}")
        import traceback
        traceback.print_exc()

    return None

# ============================================================================
# HÀM XỬ LÝ KẾT QUẢ VÀ TẠO FILE WORD
# ============================================================================


def parse_gemini_response(response_text):
    """
    Parse kết quả từ Gemini thành cấu trúc dữ liệu (cả 2 bản dịch)

    Args:
        response_text: Chuỗi JSON từ Gemini

    Returns:
        Tuple (vietnamese_data, english_data) - 2 dict chứa dữ liệu có cấu trúc
    """
    try:
        print("\n🔍 Đang parse response từ Gemini...")
        print(f"   Độ dài response: {len(response_text)} ký tự")

        # Tìm JSON trong response (có thể có markdown code block)
        json_match = re.search(r'```json\s*(.*?)\s*```', response_text, re.DOTALL)
        if json_match:
            json_text = json_match.group(1)
            print("   ✓ Tìm thấy JSON trong code block")
        else:
            json_text = response_text
            print("   ✓ Sử dụng toàn bộ response làm JSON")

        # Log 500 ký tự đầu của JSON để debug
        print(f"   JSON preview (500 ký tự đầu):\n{json_text[:500]}\n")

        data = json.loads(json_text)

        # Kiểm tra cấu trúc dữ liệu
        if not isinstance(data, dict):
            raise ValueError(f"Response phải là dict, nhận được: {type(data)}")

        # Tách 2 bản dịch
        vietnamese_data = data.get("vietnamese", {})
        english_data = data.get("english", {})

        # Validate cấu trúc
        if not vietnamese_data or not english_data:
            print(f"⚠️  Cảnh báo: Thiếu dữ liệu - vietnamese: {bool(vietnamese_data)}, english: {bool(english_data)}")

        # Đảm bảo có cấu trúc pages
        if "pages" not in vietnamese_data:
            vietnamese_data["pages"] = []
        if "pages" not in english_data:
            english_data["pages"] = []

        vn_pages = len(vietnamese_data.get('pages', []))
        en_pages = len(english_data.get('pages', []))

        print(f"✅ Parse thành công:")
        print(f"   - Tiếng Việt: {vn_pages} trang")
        print(f"   - Tiếng Anh: {en_pages} trang")

        return vietnamese_data, english_data

    except json.JSONDecodeError as e:
        print(f"\n❌ LỖI PARSE JSON")
        print(f"   Chi tiết: {str(e)}")
        print(f"   Vị trí lỗi: dòng {e.lineno}, cột {e.colno}")
        print(f"\n   Response text (1000 ký tự đầu):")
        print(f"   {response_text[:1000]}")
        print("\n   Đang tạo fallback structure...")

        # Fallback: tạo cấu trúc đơn giản cho cả 2 ngôn ngữ
        fallback_structure = {
            "pages": [
                {
                    "page_number": 1,
                    "content": [
                        {
                            "type": "paragraph",
                            "text": response_text[:5000],  # Giới hạn 5000 ký tự
                            "alignment": "left"
                        }
                    ]
                }
            ]
        }

        return fallback_structure, fallback_structure

    except Exception as e:
        print(f"\n❌ LỖI KHÔNG XÁC ĐỊNH KHI PARSE")
        print(f"   Loại lỗi: {type(e).__name__}")
        print(f"   Chi tiết: {str(e)}")
        import traceback
        traceback.print_exc()

        # Fallback: tạo cấu trúc đơn giản
        fallback_structure = {
            "pages": [
                {
                    "page_number": 1,
                    "content": [
                        {
                            "type": "paragraph",
                            "text": "Lỗi khi parse dữ liệu từ Gemini. Vui lòng kiểm tra lại.",
                            "alignment": "left"
                        }
                    ]
                }
            ]
        }

        return fallback_structure, fallback_structure


def create_word_document(data, output_path):
    """
    Tạo file Word từ dữ liệu có cấu trúc

    Args:
        data: Dict chứa dữ liệu có cấu trúc
        output_path: Đường dẫn file Word đầu ra

    Returns:
        True nếu thành công, False nếu lỗi
    """
    try:
        print(f"\n📝 Đang tạo file Word: {os.path.basename(output_path)}")

        # Validate dữ liệu đầu vào
        if not data:
            print("❌ Lỗi: Dữ liệu đầu vào rỗng")
            return False

        if not isinstance(data, dict):
            print(f"❌ Lỗi: Dữ liệu phải là dict, nhận được: {type(data)}")
            return False

        pages = data.get("pages", [])
        if not pages:
            print("⚠️  Cảnh báo: Không có trang nào trong dữ liệu")
            # Tạo trang trống
            pages = [{
                "page_number": 1,
                "content": [{
                    "type": "paragraph",
                    "text": "(Không có nội dung)",
                    "alignment": "left"
                }]
            }]

        print(f"   Số trang: {len(pages)}")

        doc = Document()

        # Thiết lập font mặc định cho tiếng Việt
        style = doc.styles['Normal']
        style.font.name = 'Arial'
        style.font.size = Pt(11)

        # Validate và chuẩn hóa dữ liệu trước khi xử lý
        print(f"   🔍 Đang validate và chuẩn hóa dữ liệu...")
        validated_pages = []

        for page_idx, page in enumerate(pages):
            if not isinstance(page, dict):
                print(f"      ⚠️  Bỏ qua trang {page_idx + 1}: không phải dict")
                continue

            # Validate content
            content_list = page.get("content", [])
            if not isinstance(content_list, list):
                print(f"      ⚠️  Trang {page_idx + 1}: content không phải list")
                continue

            # Validate từng item trong content
            validated_content = []
            for item_idx, item in enumerate(content_list):
                if not isinstance(item, dict):
                    print(f"      ⚠️  Trang {page_idx + 1}, item {item_idx + 1}: không phải dict, bỏ qua")
                    continue

                # Nếu là bảng, validate cấu trúc rows
                if item.get("type") == "table":
                    rows = item.get("rows", [])
                    if not isinstance(rows, list) or not rows:
                        print(f"      ⚠️  Trang {page_idx + 1}, item {item_idx + 1}: bảng không hợp lệ, bỏ qua")
                        continue

                    # Kiểm tra mỗi row phải là list
                    valid_rows = []
                    for row_idx, row in enumerate(rows):
                        if isinstance(row, list):
                            valid_rows.append(row)
                        else:
                            print(f"      ⚠️  Trang {page_idx + 1}, bảng item {item_idx + 1}, hàng {row_idx + 1}: không phải list, bỏ qua")

                    if valid_rows:
                        item["rows"] = valid_rows
                        validated_content.append(item)
                    else:
                        print(f"      ⚠️  Trang {page_idx + 1}, item {item_idx + 1}: bảng không có hàng hợp lệ, bỏ qua")
                else:
                    validated_content.append(item)

            if validated_content:
                page["content"] = validated_content
                validated_pages.append(page)

        print(f"   ✅ Đã validate: {len(validated_pages)}/{len(pages)} trang hợp lệ")

        # Duyệt qua các trang đã validate
        for page_idx, page in enumerate(validated_pages):
            page_number = page.get("page_number", page_idx + 1)
            print(f"   Đang xử lý trang {page_number}...")

            # Thêm số trang nếu không phải trang đầu
            if page_number > 1:
                doc.add_page_break()

            # Duyệt qua nội dung của trang
            content_list = page.get("content", [])
            if not content_list:
                print(f"   ⚠️  Trang {page_number} không có nội dung")
                continue

            print(f"      - Số phần tử: {len(content_list)}")

            for item_idx, item in enumerate(content_list):
                try:
                    if not isinstance(item, dict):
                        print(f"      ⚠️  Bỏ qua phần tử {item_idx + 1}: không phải dict")
                        continue

                    item_type = item.get("type", "paragraph")
                    print(f"      Xử lý item {item_idx + 1}/{len(content_list)}: type={item_type}")

                    if item_type == "heading":
                        # Thêm tiêu đề
                        level = item.get("level", 1)
                        text = item.get("text", "")
                        if text:
                            heading = doc.add_heading(text, level=min(level, 9))

                    elif item_type == "paragraph":
                        # Thêm đoạn văn
                        text = item.get("text", "")
                        if text:
                            alignment = item.get("alignment", "left")

                            paragraph = doc.add_paragraph(text)
                            if alignment == "center":
                                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                            elif alignment == "right":
                                paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT

                    elif item_type == "table":
                        # Thêm bảng
                        rows_data = item.get("rows", [])
                        if rows_data:
                            # Tìm số cột tối đa trong tất cả các hàng
                            max_cols = max(len(row) for row in rows_data) if rows_data else 0
                            num_rows = len(rows_data)

                            if max_cols == 0:
                                print(f"      ⚠️  Bỏ qua bảng trống")
                                continue

                            print(f"      📊 Tạo bảng: {num_rows} hàng x {max_cols} cột")

                            # Chuẩn hóa dữ liệu: đảm bảo mọi hàng đều có đủ số cột
                            normalized_rows = []
                            for row_idx, row_data in enumerate(rows_data):
                                # Chuyển tất cả về string và thêm ô trống nếu thiếu
                                normalized_row = [str(cell) if cell is not None else "" for cell in row_data]

                                # Thêm ô trống nếu hàng này ít cột hơn max
                                while len(normalized_row) < max_cols:
                                    normalized_row.append("")

                                # Cắt bỏ các cột thừa (nếu có)
                                normalized_row = normalized_row[:max_cols]

                                normalized_rows.append(normalized_row)

                                # Log warning nếu số cột không khớp
                                if len(row_data) != max_cols:
                                    print(f"      ⚠️  Hàng {row_idx + 1}: có {len(row_data)} cột, đã chuẩn hóa thành {max_cols} cột")

                            # Tạo bảng Word
                            try:
                                table = doc.add_table(rows=num_rows, cols=max_cols)
                                table.style = 'Table Grid'

                                # Điền dữ liệu vào bảng
                                for i, row_data in enumerate(normalized_rows):
                                    row = table.rows[i]
                                    for j, cell_text in enumerate(row_data):
                                        if j < len(row.cells):  # Kiểm tra an toàn
                                            row.cells[j].text = cell_text
                                        else:
                                            print(f"      ⚠️  Không thể điền ô [{i},{j}]: vượt quá số cột")

                                print(f"      ✅ Đã tạo bảng thành công")

                            except Exception as table_error:
                                print(f"      ❌ Lỗi khi tạo bảng: {table_error}")
                                # Thêm thông báo lỗi vào document thay vì bảng
                                error_para = doc.add_paragraph(f"[Lỗi: Không thể tạo bảng - {str(table_error)}]")
                                error_para.runs[0].italic = True

                except Exception as item_error:
                    print(f"      ❌ Lỗi khi xử lý item {item_idx + 1} (type={item.get('type', 'unknown')}): {item_error}")
                    # Thêm thông báo lỗi vào document
                    error_para = doc.add_paragraph(f"[Lỗi: Không thể xử lý phần tử - {str(item_error)}]")
                    error_para.runs[0].italic = True
                    continue

        # Lưu file
        print(f"   💾 Đang lưu file...")
        doc.save(output_path)
        print(f"✅ Đã tạo file Word thành công: {os.path.basename(output_path)}")
        return True

    except Exception as e:
        print(f"\n❌ LỖI KHI TẠO FILE WORD")
        print(f"   File: {output_path}")
        print(f"   Loại lỗi: {type(e).__name__}")
        print(f"   Chi tiết: {str(e)}")
        import traceback
        traceback.print_exc()
        return False

# ============================================================================
# HÀM CHÍNH
# ============================================================================


def process_with_geminitool(file_path_label):
    """
    Hàm chính xử lý khi nhấn button Geminitool

    Args:
        file_path_label: Label chứa đường dẫn file PDF (hoặc chuỗi đường dẫn)
    """
    try:
        # Lấy đường dẫn file PDF
        if hasattr(file_path_label, 'cget'):
            # Nếu là Label widget
            pdf_path = file_path_label.cget("text")
        else:
            # Nếu là string
            pdf_path = str(file_path_label)

        # Kiểm tra file tồn tại
        if not os.path.exists(pdf_path):
            print(f"Lỗi: Không tìm thấy file {pdf_path}")
            return False

        print(f"Bắt đầu xử lý file: {pdf_path}")

        # Bước 0: Đọc API key và dữ liệu từ Google Sheet
        print("\n[0/8] Đang đọc API key và dữ liệu từ Google Sheet...")
        api_key = get_gemini_api_key_from_sheet()
        if not api_key:
            print("\n❌ Lỗi: Không thể lấy API key từ Google Sheet")
            print("Vui lòng kiểm tra:")
            print("- File nhaplieuapi.json có tồn tại và đúng định dạng")
            print(f"- Google Sheet (ID: {SHEET_ID}) đã được chia sẻ với service account")
            print(f"- Sheet '{API_SHEET_NAME}' tồn tại và ô A1 chứa Gemini API key hợp lệ")
            return False

        # Đọc dữ liệu khách hàng từ cột B của AgencyList (optional)
        customer_data = get_customer_data_from_sheet()
        if customer_data:
            print(f"✅ Đã tải {len(customer_data)} đại lý từ cột B của sheet '{CUSTOMER_SHEET_NAME}'")

        # Đọc CustomDict từ cache
        from LayDulieubandau import get_custom_dict
        custom_dict = get_custom_dict()
        if custom_dict:
            print(f"✅ Đã tải CustomDict: {len(custom_dict)} cặp từ")
            # In ra vài cặp đầu để kiểm tra
            sample_items = list(custom_dict.items())[:5]
            for vi, en in sample_items:
                print(f"   • {vi} → {en}")
            if len(custom_dict) > 5:
                print(f"   ... và {len(custom_dict) - 5} cặp khác")
        else:
            print("⚠️  CustomDict trống hoặc không khả dụng")

        # Bước 1: Chuyển PDF thành ảnh
        print("\n[1/8] Đang chuyển đổi PDF thành ảnh...")
        images = pdf_to_images(pdf_path, dpi=300)
        if not images:
            print("Lỗi: Không thể chuyển đổi PDF")
            return False

        # Bước 2: Ghép ảnh thành 1 ảnh duy nhất
        print("\n[2/7] Đang ghép tất cả các trang thành 1 ảnh duy nhất...")
        merged_image = merge_images_vertically(images, max_height=50000)  # Tăng max_height để ghép tất cả

        # Đảm bảo merged_image là 1 ảnh duy nhất
        if isinstance(merged_image, list):
            print(f"⚠️  Ảnh quá lớn, đã chia thành {len(merged_image)} phần")
            print("⚠️  Đang ghép lại thành 1 ảnh duy nhất (có thể mất thời gian)...")

            # Ghép tất cả thành 1 ảnh duy nhất
            total_height = sum(img.height for img in merged_image)
            max_width = max(img.width for img in merged_image)

            final_image = Image.new('RGB', (max_width, total_height), 'white')
            current_y = 0
            for img in merged_image:
                x_offset = (max_width - img.width) // 2
                final_image.paste(img, (x_offset, current_y))
                current_y += img.height

            merged_image = final_image
            print(f"✅ Đã ghép thành 1 ảnh duy nhất: {max_width}x{total_height}px")

        if not merged_image:
            print("❌ Lỗi: Không thể ghép ảnh")
            return False

        print(f"✅ Đã tạo 1 ảnh duy nhất từ {len(images)} trang PDF")

        # Bước 3: Resize ảnh để phù hợp với giới hạn của Gemini API
        print("\n[3/7] Đang kiểm tra và resize ảnh cho Gemini API...")
        print(f"⚠️  Lưu ý: Gemini API giới hạn kích thước ảnh tối đa 16383 pixels")

        final_image = resize_for_gemini_api(merged_image, max_dimension=16000)

        if not final_image:
            print("❌ Lỗi: Không thể resize ảnh")
            return False

        # Bước 4: Gửi 1 ảnh duy nhất đến Gemini để OCR + Dịch cả 2 ngôn ngữ
        print("\n[4/7] Đang gửi ảnh đến Gemini API (OCR + Dịch cả tiếng Việt và tiếng Anh)...")
        print("⏳ Quá trình này có thể mất vài phút tùy kích thước ảnh...")

        if custom_dict:
            print(f"📚 Sẽ sử dụng CustomDict ({len(custom_dict)} cặp từ) khi dịch")

        result = ocr_and_translate_with_gemini(final_image, api_key, customer_data=customer_data, custom_dict=custom_dict)
        if not result:
            print("❌ Lỗi: Không nhận được kết quả từ Gemini")
            return False

        # Bước 5: Parse kết quả thành 2 bản dịch
        print("\n[5/7] Đang xử lý kết quả từ Gemini...")
        vietnamese_data, english_data = parse_gemini_response(result)

        # Bước 6: Tạo 2 file Word với định dạng giống hệt nhau
        print("\n[6/7] Đang tạo 2 file Word (tiếng Việt và tiếng Anh)...")
        pdf_dir = os.path.dirname(pdf_path)
        pdf_name = os.path.splitext(os.path.basename(pdf_path))[0]

        vietnamese_output = os.path.join(pdf_dir, f"{pdf_name}_Vietnamese.docx")
        english_output = os.path.join(pdf_dir, f"{pdf_name}_English.docx")

        print("   📝 Đang tạo file tiếng Việt...")
        if not create_word_document(vietnamese_data, vietnamese_output):
            print("❌ Lỗi: Không thể tạo file Word tiếng Việt")
            return False

        print("   📝 Đang tạo file tiếng Anh...")
        if not create_word_document(english_data, english_output):
            print("❌ Lỗi: Không thể tạo file Word tiếng Anh")
            return False

        # Bước 7: Tổng kết
        print("\n[7/7] Hoàn thành xử lý")
        print("\n" + "="*70)
        print("🎉 HOÀN THÀNH!")
        print("="*70)
        print(f"📌 Google Sheet ID: {SHEET_ID}")
        print(f"📌 API Key: Đã đọc từ sheet '{API_SHEET_NAME}' (ô A1)")
        if customer_data:
            print(f"📌 Dữ liệu đại lý: {len(customer_data)} mục từ cột B của sheet '{CUSTOMER_SHEET_NAME}'")
        print(f"\n📄 File tiếng Việt:")
        print(f"   {vietnamese_output}")
        print(f"\n📄 File tiếng Anh:")
        print(f"   {english_output}")
        print("="*70)

        return True

    except Exception as e:
        print("\n" + "="*70)
        print("❌ LỖI TRONG QUÁ TRÌNH XỬ LÝ")
        print("="*70)
        print(f"Lỗi: {str(e)}")
        print("\n📋 Chi tiết lỗi:")
        import traceback
        traceback.print_exc()
        print("="*70)
        return False


# ============================================================================
# MAIN - CHẠY THỬ NGHIỆM
# ============================================================================

if __name__ == "__main__":
    print("="*70)
    print("MODULE XỬ LÝ PDF BẰNG GEMINI API")
    print("="*70)
    print("\n📚 Hướng dẫn sử dụng:")
    print("1. Chuẩn bị:")
    print("   - File nhaplieuapi.json (credentials) - cùng file với LayDulieubandau.py")
    print(f"   - Google Sheet ID: {SHEET_ID}")
    print(f"   - Tạo sheet '{API_SHEET_NAME}' với Gemini API key ở ô A1")
    print(f"   - Sheet '{CUSTOMER_SHEET_NAME}' chứa danh sách đại lý ở cột B (tùy chọn)")
    print("   - Cài đặt: pip install PyMuPDF python-docx google-generativeai gspread pillow")
    print("   - Lưu ý: PyMuPDF không cần cài đặt thêm công cụ bên ngoài (không cần Poppler)")
    print(f"\n   - Gemini models sẽ thử theo thứ tự: {', '.join(GEMINI_MODELS)}")
    print("\n2. Sử dụng trong code:")
    print("   from XulybangGemini import process_with_geminitool")
    print("   process_with_geminitool(label_FileBHB)")
    print("\n3. Test:")
    print("   Đặt file PDF tên 'test.pdf' cùng thư mục và chạy file này")
    print("="*70)

    # Test với file PDF mẫu
    test_pdf_path = "test.pdf"

    if os.path.exists(test_pdf_path):
        print(f"\n✅ Tìm thấy file test: {test_pdf_path}")
        print("🚀 Bắt đầu xử lý...\n")
        result = process_with_geminitool(test_pdf_path)

        if result:
            print("\n✅ Test thành công!")
        else:
            print("\n❌ Test thất bại!")
    else:
        print(f"\n⚠️  Không tìm thấy file test: {test_pdf_path}")
        print("Vui lòng tạo file 'test.pdf' để chạy thử nghiệm")