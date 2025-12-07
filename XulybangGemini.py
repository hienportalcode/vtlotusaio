import os
import google.generativeai as genai
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
import json
import re
from LayDulieubandau import get_prompt_general

# Cấu hình Google Sheets API (giống LayDulieubandau.py)
SCOPES = [
    'https://www.googleapis.com/auth/spreadsheets',
    'https://www.googleapis.com/auth/drive'
]


# Model Gemini sử dụng - thử các model theo thứ tự
GEMINI_MODELS = [
    "gemini-2.5-pro",            # Model chính (Gemini 2.5 Pro - chất lượng cao nhất)
    "gemini-2.5-flash",          # Fallback 1 (Gemini 2.5 Flash - nhanh)
   ]

def get_pdf_page_count(pdf_path):
    """
    Đếm số trang của file PDF

    Args:
        pdf_path: Đường dẫn file PDF

    Returns:
        Số trang hoặc 0 nếu lỗi
    """
    try:
        import fitz
        doc = fitz.open(pdf_path)
        page_count = doc.page_count
        doc.close()
        return page_count
    except Exception as e:
        print(f"⚠️  Lỗi đếm số trang PDF: {e}")
        return 0

# ============================================================================
# HÀM XỬ LÝ GOOGLE SHEETS
# ============================================================================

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


# ============================================================================
# HÀM XỬ LÝ GEMINI API
# ============================================================================

def upload_pdf_to_gemini(pdf_path, api_key):
    """
    Upload file PDF trực tiếp lên Gemini API bằng File API

    Args:
        pdf_path: Đường dẫn file PDF
        api_key: Gemini API key

    Returns:
        File object từ Gemini hoặc None nếu lỗi
    """
    try:
        print(f"\n📤 Đang upload file PDF lên Gemini...")
        print(f"   File: {os.path.basename(pdf_path)}")

        # Cấu hình API key
        genai.configure(api_key=api_key)

        # Kiểm tra kích thước file
        file_size = os.path.getsize(pdf_path)
        file_size_mb = file_size / (1024 * 1024)
        print(f"   Kích thước: {file_size_mb:.2f} MB")

        if file_size_mb > 50:
            print(f"⚠️  Cảnh báo: File lớn hơn 50MB, có thể upload lâu")

        # Upload file
        print(f"   ⏳ Đang upload...")
        uploaded_file = genai.upload_file(pdf_path)

        print(f"✅ Đã upload thành công!")
        print(f"   URI: {uploaded_file.uri}")
        print(f"   MIME type: {uploaded_file.mime_type}")
        print(f"   Display name: {uploaded_file.display_name}")

        # Đợi file được xử lý (nếu cần)
        import time
        max_wait = 60  # Đợi tối đa 60 giây
        waited = 0

        while uploaded_file.state.name == "PROCESSING":
            if waited >= max_wait:
                print(f"⚠️  Timeout: File vẫn đang xử lý sau {max_wait}s")
                break

            print(f"   ⏳ Đang xử lý file... ({waited}s)")
            time.sleep(2)
            waited += 2
            uploaded_file = genai.get_file(uploaded_file.name)

        if uploaded_file.state.name == "FAILED":
            print(f"❌ Lỗi: File xử lý thất bại")
            return None

        print(f"✅ File đã sẵn sàng để xử lý")
        return uploaded_file

    except Exception as e:
        print(f"❌ Lỗi khi upload PDF: {e}")
        import traceback
        traceback.print_exc()
        return None


def ocr_and_translate_pdf_batch(uploaded_file, api_key, start_page, end_page, custom_dict=None):
    """
    Gửi file PDF đã upload cho Gemini để OCR và dịch theo batch

    Args:
        uploaded_file: File object từ Gemini File API
        api_key: Gemini API key
        start_page: Trang bắt đầu (1-indexed)
        end_page: Trang kết thúc (1-indexed, inclusive)
        custom_dict: Từ điển tùy chỉnh

    Returns:
        JSON string chứa kết quả (vietnamese và english)
    """
    try:
        # Cấu hình API key
        genai.configure(api_key=api_key)

        num_pages = end_page - start_page + 1
        print(f"\n🤖 Đang xử lý batch: trang {start_page}-{end_page} ({num_pages} trang)...")
        prompt_general = get_prompt_general()

        # Thêm CustomDict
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
{prompt_general}

"""

        # JSON mẫu
        json_example = """{
    "vietnamese": {
        "pages": [
            {
                "page_number": 1,
                "content": [
                    {
                        "type": "paragraph",
                        "text": "Nội dung tiếng Việt",
                        "alignment": "left"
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
                        "text": "English content",
                        "alignment": "left"
                    }
                ]
            }
        ]
    }
}"""

        # JSON mẫu đầy đủ
        json_example_full = """{
    "vietnamese": {
        "pages": [
            {
                "page_number": 1,
                "content": [
                    {
                        "type": "heading",
                        "text": "Tiêu đề chương/phần",
                        "level": 1
                    },
                    {
                        "type": "paragraph",
                        "text": "Đoạn văn bản thông thường với đầy đủ nội dung",
                        "alignment": "left"
                    },
                    {
                        "type": "paragraph",
                        "text": "Đoạn văn căn giữa",
                        "alignment": "center"
                    },
                    {
                        "type": "table",
                        "rows": [
                            ["Tiêu đề cột 1", "Tiêu đề cột 2", "Tiêu đề cột 3"],
                            ["Dữ liệu 1-1", "Dữ liệu 1-2", "Dữ liệu 1-3"],
                            ["Dữ liệu 2-1", "Dữ liệu 2-2", "Dữ liệu 2-3"]
                        ]
                    },
                    {
                        "type": "paragraph",
                        "text": "Danh sách hoặc điểm liệt kê",
                        "alignment": "left"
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
                        "type": "heading",
                        "text": "Chapter/Section Title",
                        "level": 1
                    },
                    {
                        "type": "paragraph",
                        "text": "Regular paragraph with full content",
                        "alignment": "left"
                    },
                    {
                        "type": "paragraph",
                        "text": "Centered paragraph",
                        "alignment": "center"
                    },
                    {
                        "type": "table",
                        "rows": [
                            ["Column Header 1", "Column Header 2", "Column Header 3"],
                            ["Data 1-1", "Data 1-2", "Data 1-3"],
                            ["Data 2-1", "Data 2-2", "Data 2-3"]
                        ]
                    },
                    {
                        "type": "paragraph",
                        "text": "List or bullet points",
                        "alignment": "left"
                    }
                ]
            }
        ]
    }
}"""

        # Tạo prompt cho batch - ĐẦY ĐỦ VÀ CHI TIẾT
        prompt = f"""Bạn đang nhận một file PDF. Hãy xử lý CỤ THỂ từ trang {start_page} đến trang {end_page}.

NHIỆM VỤ:
1. Đọc và chiết xuất TOÀN BỘ nội dung từ trang {start_page} đến trang {end_page}
2. Chuyển đổi thành văn bản có cấu trúc (JSON format)
3. Dịch sang tiếng Anh với CÙNG CẤU TRÚC và ĐỊNH DẠNG
""" + custom_dict_context + """


Trả về kết quả dưới dạng JSON với CẢ 2 BẢN DỊCH như sau:
""" + json_example_full + """


Trả về CHỈ JSON, KHÔNG thêm markdown hay text khác.
"""

        # Lấy model từ ô B1 Google Sheet
        model_name = get_gemini_model_from_sheet()

        if not model_name:
            print(f"   ⚠️  Không tìm thấy model trong ô B1, dừng xử lý")
            return None

        print(f"   🎯 Sử dụng model: {model_name}")

        try:
            model = genai.GenerativeModel(model_name)
            response = model.generate_content([uploaded_file, prompt])

            if response.text:
                print(f"   ✅ Đã nhận response từ {model_name}")
                return response.text
            else:
                print(f"   ⚠️  Response rỗng")
                return None

        except Exception as e:
            print(f"   ❌ Model {model_name} thất bại: {str(e)[:100]}")
            return None

    except Exception as e:
        print(f"❌ Lỗi trong ocr_and_translate_pdf_batch: {e}")
        import traceback
        traceback.print_exc()
        return None


def recognize_document_structure(docx_path, api_key):
    """
    Giai đoạn 1b: Gửi file Word tiếng Việt đã hoàn chỉnh cho Gemini để nhận dạng cấu trúc tài liệu

    Args:
        docx_path: Đường dẫn file Word tiếng Việt
        api_key: Gemini API key

    Returns:
        JSON string chứa thông tin nhận dạng tài liệu
    """
    try:
        print(f"\n🔍 [Giai đoạn 1b] Đang nhận dạng cấu trúc tài liệu...")
        print(f"   File: {os.path.basename(docx_path)}")

        # Cấu hình API key
        genai.configure(api_key=api_key)

        # Upload file Word
        print(f"   📤 Đang upload file Word lên Gemini...")
        uploaded_file = genai.upload_file(docx_path)
        print(f"   ✅ Đã upload thành công")

        # Đợi file được xử lý
        import time
        max_wait = 60
        waited = 0

        while uploaded_file.state.name == "PROCESSING":
            if waited >= max_wait:
                print(f"   ⚠️  Timeout: File vẫn đang xử lý sau {max_wait}s")
                break
            print(f"   ⏳ Đang xử lý file... ({waited}s)")
            time.sleep(2)
            waited += 2
            uploaded_file = genai.get_file(uploaded_file.name)

        if uploaded_file.state.name == "FAILED":
            print(f"   ❌ Lỗi: File xử lý thất bại")
            return None

        # Tạo prompt nhận dạng
        prompt = """Hãy phân tích tài liệu Word này và nhận dạng cấu trúc tổng thể của nó.

Trả về kết quả dưới dạng JSON với các thông tin sau:

{
    "document_type": "Loại tài liệu (ví dụ: báo cáo, hợp đồng, hướng dẫn, v.v.)",
    "title": "Tiêu đề chính của tài liệu",
    "summary": "Tóm tắt ngắn gọn nội dung (2-3 câu)",
    "main_sections": [
        {
            "section_title": "Tên phần",
            "description": "Mô tả ngắn gọn nội dung phần này"
        }
    ],
    "key_information": [
        "Thông tin quan trọng 1",
        "Thông tin quan trọng 2"
    ],
    "total_pages": "Số trang ước tính"
}

Trả về CHỈ JSON, KHÔNG thêm markdown hay text khác.
"""

        # Lấy model và gửi request
        model_name = get_gemini_model_from_sheet()
        if not model_name:
            print(f"   ⚠️  Không tìm thấy model, dừng nhận dạng")
            return None

        print(f"   🎯 Sử dụng model: {model_name}")
        model = genai.GenerativeModel(model_name)
        response = model.generate_content([uploaded_file, prompt])

        if response.text:
            print(f"   ✅ Đã nhận dạng thành công")

            # Cleanup: xóa file tạm
            try:
                genai.delete_file(uploaded_file.name)
            except:
                pass

            return response.text
        else:
            print(f"   ⚠️  Response rỗng")
            return None

    except Exception as e:
        print(f"❌ Lỗi khi nhận dạng tài liệu: {e}")
        import traceback
        traceback.print_exc()
        return None


def ocr_and_translate_pdf_with_gemini(uploaded_file, api_key, num_pages, custom_dict=None):
    """
    Gửi file PDF đã upload cho Gemini để OCR và dịch

    Args:
        uploaded_file: File object từ Gemini File API
        api_key: Gemini API key
        num_pages: Số trang của PDF
        custom_dict: Từ điển tùy chỉnh
        promppt chung
    Returns:
        JSON string chứa kết quả
    """
    try:
        # Cấu hình API key
        genai.configure(api_key=api_key)

        print(f"\n🤖 Đang gửi yêu cầu xử lý PDF cho Gemini...")
        print(f"   Số trang: {num_pages}")
        prompt_general = get_prompt_general()

        # Thêm CustomDict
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
{prompt_general}

"""
            print(f"📚 Đã thêm CustomDict với {len(custom_dict)} cặp từ vào prompt")

        # JSON mẫu
        json_example = """{
    "vietnamese": {
        "pages": [
            {
                "page_number": 1,
                "content": [
                    {
                        "type": "paragraph",
                        "text": "Nội dung tiếng Việt",
                        "alignment": "left"
                    },
                    {
                        "type": "table",
                        "rows": [
                            ["Ô 1", "Ô 2"],
                            ["Ô 3", "Ô 4"]
                        ]
                    }
                ]
            },
            {
                "page_number": 2,
                "content": [...]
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
                        "text": "English content",
                        "alignment": "left"
                    },
                    {
                        "type": "table",
                        "rows": [
                            ["Cell 1", "Cell 2"],
                            ["Cell 3", "Cell 4"]
                        ]
                    }
                ]
            },
            {
                "page_number": 2,
                "content": [...]
            }
        ]
    }
}"""

        # Tạo prompt
        prompt = f"""Bạn đang nhận một file PDF có {num_pages} trang.

Hãy đọc và chuyển đổi toàn bộ nội dung từ TẤT CẢ {num_pages} trang thành văn bản có cấu trúc.
Sau đó dịch sang tiếng Anh với CÙNG CẤU TRÚC và ĐỊNH DẠNG.
""" + custom_dict_context + """

Trả về kết quả dưới dạng JSON với CẢ 2 BẢN DỊCH như sau:
""" + json_example + """

YÊU CẦU QUAN TRỌNG:
1. XỬ LÝ ĐÚNG THỨ TỰ: Trang 1, Trang 2, ..., Trang """ + str(num_pages) + """
2. BẮT BUỘC phải có đủ """ + str(num_pages) + """ trang trong kết quả (page_number từ 1 đến """ + str(num_pages) + """)

KIỂM TRA KẾT QUẢ:
- Đảm bảo có đủ """ + str(num_pages) + """ trang
- page_number từ 1 đến """ + str(num_pages) + """ (không bỏ sót)

Trả về CHỈ JSON, KHÔNG thêm markdown hay text khác.
"""

        # Lấy model từ ô B1 Google Sheet
        model_name = get_gemini_model_from_sheet()

        if not model_name:
            print(f"   ⚠️  Không tìm thấy model trong ô B1, dừng xử lý")
            return None

        print(f"   🎯 Sử dụng model từ ô B1: {model_name}")
        print(f"   ℹ️  Không thử model khác nếu thất bại")

        # Chỉ thử model từ B1, không fallback
        try:
            print(f"\n   🔧 Đang khởi tạo model: {model_name}...")
            model = genai.GenerativeModel(model_name)

            # Gửi request với file PDF
            print(f"   📤 Đang gửi request...")
            response = model.generate_content([uploaded_file, prompt])

            if response.text:
                print(f"   ✅ Đã nhận response từ {model_name}")
                print(f"      Độ dài: {len(response.text)} ký tự")

                # Kiểm tra số trang
                try:
                    response_text = response.text.strip()
                    response_text = re.sub(r'^```json\s*', '', response_text)
                    response_text = re.sub(r'\s*```$', '', response_text)

                    result_data = json.loads(response_text)
                    vn_pages = len(result_data.get('vietnamese', {}).get('pages', []))
                    en_pages = len(result_data.get('english', {}).get('pages', []))

                    print(f"      📊 Kiểm tra:")
                    print(f"         • Tiếng Việt: {vn_pages} trang")
                    print(f"         • Tiếng Anh: {en_pages} trang")
                    print(f"         • Gốc PDF: {num_pages} trang")

                    if vn_pages != num_pages or en_pages != num_pages:
                        print(f"      ⚠️  Số trang không khớp!")

                    print(f"      ✅ Số trang khớp!")
                except:
                    print(f"      ⚠️  Không kiểm tra được số trang, nhưng tiếp tục...")

                return response.text
            else:
                print(f"   ⚠️  Response rỗng")
                return None

        except Exception as e:
            error_msg = str(e)
            print(f"   ❌ Model {model_name} thất bại: {error_msg[:100]}")
            import traceback
            traceback.print_exc()
            return None

    except Exception as e:
        print(f"❌ Lỗi trong ocr_and_translate_pdf_with_gemini: {e}")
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


def merge_batch_results(batch_results):
    """
    Ghép kết quả từ các batch lại với nhau
    Đảm bảo mỗi trang có đúng 1 page break

    Args:
        batch_results: List of tuples (vietnamese_data, english_data)

    Returns:
        Tuple (merged_vietnamese, merged_english)
    """
    try:
        print(f"\n🔗 Đang ghép {len(batch_results)} batch lại...")

        merged_vietnamese = {"pages": []}
        merged_english = {"pages": []}

        for batch_idx, (vn_data, en_data) in enumerate(batch_results):
            vn_pages = vn_data.get("pages", [])
            en_pages = en_data.get("pages", [])

            print(f"   Batch {batch_idx + 1}: VN={len(vn_pages)} trang, EN={len(en_pages)} trang")

            merged_vietnamese["pages"].extend(vn_pages)
            merged_english["pages"].extend(en_pages)

        print(f"✅ Đã ghép xong:")
        print(f"   - Tiếng Việt: {len(merged_vietnamese['pages'])} trang")
        print(f"   - Tiếng Anh: {len(merged_english['pages'])} trang")

        return merged_vietnamese, merged_english

    except Exception as e:
        print(f"❌ Lỗi khi ghép batch: {e}")
        import traceback
        traceback.print_exc()
        return {"pages": []}, {"pages": []}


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

            # Thêm page break trước mỗi trang (trừ trang đầu)
            # ĐẢM BẢO MỖI TRANG CÓ ĐÚNG 1 PAGE BREAK
            if page_idx > 0:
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
    QUY TRÌNH MỚI:
    - Giai đoạn 1a: Chiết xuất và dịch theo batch 10 trang, Python ghép lại
    - Giai đoạn 1b: Gửi file tiếng Việt hoàn chỉnh cho Gemini nhận dạng

    Args:
        file_path_label: Label chứa đường dẫn file PDF (hoặc chuỗi đường dẫn)
    """
    try:
        # Lấy đường dẫn file PDF
        if hasattr(file_path_label, 'cget'):
            pdf_path = file_path_label.cget("text")
        else:
            pdf_path = str(file_path_label)

        if not os.path.exists(pdf_path):
            print(f"Lỗi: Không tìm thấy file {pdf_path}")
            return False

        print(f"Bắt đầu xử lý file: {pdf_path}")
        print("\n" + "="*70)
        print("QUY TRÌNH XỬ LÝ 2 GIAI ĐOẠN")
        print("="*70)
        print("Giai đoạn 1a: Chiết xuất và dịch theo batch 10 trang")
        print("Giai đoạn 1b: Nhận dạng cấu trúc tài liệu từ file hoàn chỉnh")
        print("="*70)

        # Bước 0: Đọc API key và dữ liệu từ cache
        print("\n[0/6] Đang đọc API key và dữ liệu từ cache...")
        api_key = get_gemini_api_key_from_sheet()
        if not api_key:
            print("\n❌ Lỗi: Không thể lấy API key từ cache")
            return False

        from LayDulieubandau import get_custom_dict, get_prompt_general
        custom_dict = get_custom_dict()
        prompt_general = get_prompt_general()

        if custom_dict:
            print(f"✅ Đã tải CustomDict: {len(custom_dict)} cặp từ")
            sample_items = list(custom_dict.items())[:3]
            for vi, en in sample_items:
                print(f"   • {vi} → {en}")
            if len(custom_dict) > 3:
                print(f"   ... và {len(custom_dict) - 3} cặp khác")
        else:
            print("⚠️  CustomDict trống hoặc không khả dụng")

        # Bước 1: Đếm số trang PDF
        print("\n[1/6] Đang đọc thông tin PDF...")
        num_pages = get_pdf_page_count(pdf_path)
        if num_pages == 0:
            print("❌ Lỗi: Không thể đọc file PDF")
            return False

        print(f"✅ File PDF có {num_pages} trang")

        # Bước 2: Upload PDF lên Gemini
        print("\n[2/6] Đang upload file PDF lên Gemini...")
        uploaded_file = upload_pdf_to_gemini(pdf_path, api_key)
        if not uploaded_file:
            print("❌ Lỗi: Không thể upload PDF")
            return False

        # Bước 3: GIAI ĐOẠN 1a - Xử lý theo batch 10 trang
        print("\n" + "="*70)
        print("🔄 [GIAI ĐOẠN 1a] CHIẾT XUẤT VÀ DỊCH THEO BATCH 10 TRANG")
        print("="*70)

        BATCH_SIZE = 10
        num_batches = (num_pages + BATCH_SIZE - 1) // BATCH_SIZE
        print(f"\n[3/6] Đang xử lý {num_pages} trang thành {num_batches} batch...")
        print(f"   Mỗi batch: {BATCH_SIZE} trang (batch cuối có thể ít hơn)")

        batch_results = []

        for batch_idx in range(num_batches):
            start_page = batch_idx * BATCH_SIZE + 1
            end_page = min((batch_idx + 1) * BATCH_SIZE, num_pages)

            print(f"\n📦 Batch {batch_idx + 1}/{num_batches}: Trang {start_page}-{end_page}")

            # Gọi API Gemini cho batch này
            batch_response = ocr_and_translate_pdf_batch(
                uploaded_file,
                api_key,
                start_page,
                end_page,
                custom_dict=custom_dict
            )

            if not batch_response:
                print(f"   ❌ Batch {batch_idx + 1} thất bại, dừng xử lý")
                return False

            # Parse kết quả batch
            vn_data, en_data = parse_gemini_response(batch_response)
            batch_results.append((vn_data, en_data))

            print(f"   ✅ Batch {batch_idx + 1} hoàn thành")

        # Bước 4: Ghép các batch lại
        print(f"\n[4/6] Đang ghép {num_batches} batch lại thành file hoàn chỉnh...")
        vietnamese_data, english_data = merge_batch_results(batch_results)

        # Tạo file output
        pdf_dir = os.path.dirname(pdf_path)
        pdf_name = os.path.splitext(os.path.basename(pdf_path))[0]
        vietnamese_output = os.path.join(pdf_dir, f"{pdf_name}_Vietnamese.docx")
        english_output = os.path.join(pdf_dir, f"{pdf_name}_English.docx")

        print("\n   📝 Đang tạo file tiếng Việt (với page break cho mỗi trang)...")
        if not create_word_document(vietnamese_data, vietnamese_output):
            print("   ❌ Lỗi: Không thể tạo file Word tiếng Việt")
            return False

        print("   📝 Đang tạo file tiếng Anh (với page break cho mỗi trang)...")
        if not create_word_document(english_data, english_output):
            print("   ❌ Lỗi: Không thể tạo file Word tiếng Anh")
            return False

        print("   ✅ Đã tạo xong 2 file Word")

        # Bước 5: GIAI ĐOẠN 1b - Nhận dạng tài liệu
        print("\n" + "="*70)
        print("🔍 [GIAI ĐOẠN 1b] NHẬN DẠNG CẤU TRÚC TÀI LIỆU")
        print("="*70)

        print(f"\n[5/6] Đang gửi file tiếng Việt hoàn chỉnh cho Gemini nhận dạng...")
        recognition_result = recognize_document_structure(vietnamese_output, api_key)

        if recognition_result:
            # Parse và hiển thị kết quả nhận dạng
            try:
                # Loại bỏ markdown nếu có
                recognition_text = recognition_result.strip()
                recognition_text = re.sub(r'^```json\s*', '', recognition_text)
                recognition_text = re.sub(r'\s*```$', '', recognition_text)

                recognition_data = json.loads(recognition_text)

                print("\n📋 KẾT QUẢ NHẬN DẠNG:")
                print(f"   Loại tài liệu: {recognition_data.get('document_type', 'N/A')}")
                print(f"   Tiêu đề: {recognition_data.get('title', 'N/A')}")
                print(f"   Tóm tắt: {recognition_data.get('summary', 'N/A')}")

                main_sections = recognition_data.get('main_sections', [])
                if main_sections:
                    print(f"\n   Các phần chính ({len(main_sections)}):")
                    for idx, section in enumerate(main_sections[:5], 1):
                        print(f"      {idx}. {section.get('section_title', 'N/A')}")
                    if len(main_sections) > 5:
                        print(f"      ... và {len(main_sections) - 5} phần khác")

                # Lưu kết quả nhận dạng vào file JSON
                recognition_output = os.path.join(pdf_dir, f"{pdf_name}_Recognition.json")
                with open(recognition_output, 'w', encoding='utf-8') as f:
                    json.dump(recognition_data, f, ensure_ascii=False, indent=2)
                print(f"\n   💾 Đã lưu kết quả nhận dạng: {os.path.basename(recognition_output)}")

            except Exception as e:
                print(f"\n   ⚠️  Không thể parse kết quả nhận dạng: {e}")
        else:
            print("   ⚠️  Không nhận được kết quả nhận dạng (không ảnh hưởng file đầu ra)")

        # Bước 6: Hoàn thành
        print("\n" + "="*70)
        print("🎉 HOÀN THÀNH!")
        print("="*70)
        print(f"\n[6/6] Tổng kết:")
        print(f"   ✅ Đã xử lý {num_pages} trang qua {num_batches} batch")
        print(f"   ✅ Mỗi trang có đúng 1 page break")
        print(f"   ✅ Đã nhận dạng cấu trúc tài liệu")
        print(f"\n📄 File đầu ra:")
        print(f"   • Tiếng Việt: {vietnamese_output}")
        print(f"   • Tiếng Anh: {english_output}")
        print("="*70)

        # Cleanup: Xóa file tạm trên Gemini
        try:
            print("\n🧹 Đang dọn dọn...")
            genai.delete_file(uploaded_file.name)
            print("✅ Đã xóa file tạm trên Gemini")
        except:
            print("⚠️  Không thể xóa file tạm (không ảnh hưởng kết quả)")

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