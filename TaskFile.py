import os
import sys
import re
import zipfile
import platform
import subprocess
import pandas as pd
from datetime import datetime
from lxml import etree


def mo_file_word(file_path):
    """Mở file Word bằng ứng dụng mặc định của hệ điều hành"""
    try:
        print(f"\n📂 Đang mở file Word: {os.path.basename(file_path)}")

        # Kiểm tra file tồn tại
        if not os.path.exists(file_path):
            print(f"❌ File không tồn tại: {file_path}")
            return False

        # Xác định hệ điều hành và mở file
        system = platform.system()

        if system == 'Windows':
            # Windows: sử dụng os.startfile
            os.startfile(file_path)
            print(f"✅ Đã mở file trên Windows")
        elif system == 'Darwin':
            # macOS: sử dụng open
            subprocess.run(['open', file_path], check=True)
            print(f"✅ Đã mở file trên macOS")
        else:
            # Linux: sử dụng xdg-open
            subprocess.run(['xdg-open', file_path], check=True)
            print(f"✅ Đã mở file trên Linux")

        return True

    except Exception as e:
        print(f"⚠️  Không thể mở file tự động: {e}")
        print(f"   Vui lòng mở thủ công: {file_path}")
        return False


def _locate_english_docx(pdf_path: str) -> str | None:
    """Xác định đường dẫn file *_English.docx sau khi xử lý"""
    try:
        base_no_ext, _ = os.path.splitext(pdf_path)
        candidate = base_no_ext + "_English.docx"
        if os.path.exists(candidate):
            return candidate
        # Thử quét trong thư mục chứa pdf
        folder = os.path.dirname(pdf_path) or "."
        pdf_name_no_ext = os.path.basename(base_no_ext)
        for fname in os.listdir(folder):
            if fname.endswith("_English.docx") and fname.startswith(pdf_name_no_ext):
                return os.path.join(folder, fname)
        print("⚠️  Không tìm thấy file bản dịch tiếng Anh (*.docx)")
        return None
    except Exception as e:
        print(f"⚠️  Lỗi tìm file English docx: {e}")
        return None


def _locate_vietnamese_docx(pdf_path: str) -> str:
    """Tìm file *_Vietnamese.docx"""
    try:
        base_no_ext, _ = os.path.splitext(pdf_path)
        candidate = base_no_ext + "_Vietnamese.docx"
        if os.path.exists(candidate):
            return candidate

        folder = os.path.dirname(pdf_path) or "."
        pdf_name_no_ext = os.path.basename(base_no_ext)
        for fname in os.listdir(folder):
            if fname.endswith("_Vietnamese.docx") and fname.startswith(pdf_name_no_ext):
                return os.path.join(folder, fname)

        return None
    except Exception as e:
        print(f"⚠️  Lỗi tìm file Vietnamese docx: {e}")
        return None


def _clean_ocr_text(text: str) -> str:
    """Loại bỏ tất cả các ký tự điều khiển hoặc ký tự unicode không hợp lệ (non-printable/control characters).
    Chỉ giữ lại: ký tự xuống dòng (\n), tab (\t), khoảng trắng thông thường và các ký tự định dạng nhìn thấy khi in.

    Args:
        text: Chuỗi text cần làm sạch

    Returns:
        Chuỗi text đã được làm sạch
    """
    if not text:
        return ""

    try:
        import unicodedata

        cleaned_chars = []
        for char in text:
            # Giữ lại các ký tự được phép
            if char == '\n' or char == '\t' or char == ' ':
                # Ký tự xuống dòng, tab, khoảng trắng thông thường
                cleaned_chars.append(char)
            elif unicodedata.category(char)[0] not in ['C', 'Z'] or char == '\u00A0':
                # Giữ các ký tự không phải Control (C) và không phải Separator ngoại trừ space
                # Category C: Control characters
                # Category Z: Separator characters (Zs=space, Zl=line, Zp=paragraph)
                # Ngoại trừ: \u00A0 (non-breaking space) - được coi là printable
                if unicodedata.category(char)[0] == 'Z' and char != '\u00A0':
                    # Chuyển các loại separator khác (Zl, Zp) thành space thông thường
                    cleaned_chars.append(' ')
                else:
                    # Giữ nguyên các ký tự printable khác
                    cleaned_chars.append(char)
            # Bỏ qua tất cả ký tự control và non-printable khác

        result = ''.join(cleaned_chars)

        # Log số lượng ký tự bị loại bỏ (nếu có)
        removed_count = len(text) - len(result)
        if removed_count > 0:
            print(f"🧹 Đã loại bỏ {removed_count} ký tự điều khiển/không hợp lệ từ text")

        return result

    except Exception as e:
        print(f"⚠️  Lỗi khi clean OCR text: {e}")
        import traceback
        traceback.print_exc()
        return text  # Trả về text gốc nếu có lỗi


def _extract_text_from_docx(docx_path: str) -> str:
    """Trích toàn bộ text từ file .docx bằng cách đọc word/document.xml"""
    try:
        with zipfile.ZipFile(docx_path, "r") as z:
            with z.open("word/document.xml") as doc_xml:
                xml_bytes = doc_xml.read()
        root = etree.fromstring(xml_bytes)
        # namespace mặc định của WordprocessingML
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        texts = []
        for node in root.xpath("//w:p", namespaces=ns):
            runs = node.xpath(".//w:t", namespaces=ns)
            line = "".join([r.text for r in runs if r.text])
            if line is not None:
                texts.append(line)
        full_text = "\n".join(texts)

        # Làm sạch text: loại bỏ ký tự điều khiển và unicode không hợp lệ
        full_text = _clean_ocr_text(full_text)

        # Đếm số trang thực tế
        total_pages = _count_pages_in_docx(docx_path)
        print(f"🧾 Độ dài text English docx: {len(full_text)} ký tự, {total_pages} trang (theo page break)")
        return full_text
    except Exception as e:
        print(f"⚠️  Lỗi trích text từ docx: {e}")
        return ""


def _count_pages_in_docx(docx_path: str) -> int:
    """Đếm số trang trong file Word dựa vào page break"""
    try:
        with zipfile.ZipFile(docx_path, "r") as z:
            with z.open("word/document.xml") as doc_xml:
                xml_bytes = doc_xml.read()
        root = etree.fromstring(xml_bytes)
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

        # Đếm số page break (w:br với type="page")
        page_breaks = root.xpath("//w:br[@w:type='page']", namespaces=ns)

        # Số trang = số page break + 1 (trang đầu tiên không có break)
        total_pages = len(page_breaks) + 1

        print(f"📄 Đếm được {total_pages} trang (dựa vào {len(page_breaks)} page breaks)")
        return total_pages
    except Exception as e:
        print(f"⚠️  Lỗi đếm trang: {e}")
        return 0


def _extract_text_with_page_info(docx_path: str) -> list:
    """Trích text từ file .docx, trả về list [page_number, text] cho mỗi trang"""
    try:
        with zipfile.ZipFile(docx_path, "r") as z:
            with z.open("word/document.xml") as doc_xml:
                xml_bytes = doc_xml.read()
        root = etree.fromstring(xml_bytes)
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

        pages = []
        current_page = 1
        current_page_text = []

        # Duyệt qua tất cả các paragraph
        for para in root.xpath("//w:p", namespaces=ns):
            # Kiểm tra xem paragraph có chứa page break không
            page_breaks = para.xpath(".//w:br[@w:type='page']", namespaces=ns)

            # Lấy text của paragraph
            runs = para.xpath(".//w:t", namespaces=ns)
            para_text = "".join([r.text for r in runs if r.text])

            if page_breaks:
                # Có page break -> lưu trang hiện tại và chuyển sang trang mới
                if para_text:
                    current_page_text.append(para_text)

                # Lưu trang hiện tại
                page_content = "\n".join(current_page_text)
                pages.append({
                    'page_number': current_page,
                    'text': page_content
                })

                # Reset cho trang mới
                current_page += 1
                current_page_text = []
            else:
                # Không có page break -> thêm vào trang hiện tại
                if para_text:
                    current_page_text.append(para_text)

        # Lưu trang cuối cùng
        if current_page_text:
            page_content = "\n".join(current_page_text)
            pages.append({
                'page_number': current_page,
                'text': page_content
            })

        # Làm sạch text cho từng trang: loại bỏ ký tự điều khiển và unicode không hợp lệ
        for page_info in pages:
            page_info['text'] = _clean_ocr_text(page_info['text'])

        print(f"📄 Đã trích xuất {len(pages)} trang từ file Word")
        for page_info in pages[:3]:  # Hiển thị 3 trang đầu
            page_num = page_info['page_number']
            text_len = len(page_info['text'])
            preview = page_info['text'][:50].replace('\n', ' ')
            print(f"   Trang {page_num}: {text_len} ký tự - '{preview}...'")

        return pages

    except Exception as e:
        print(f"⚠️  Lỗi trích text với thông tin trang: {e}")
        import traceback
        traceback.print_exc()
        return []


def _split_english_docx_by_pages(source_docx: str, page_from: int, page_to: int, output_path: str) -> bool:
    """Tách một phần của file Word theo page breaks bằng cách copy toàn bộ file và xóa các trang không cần

    Args:
        source_docx: Đường dẫn file Word gốc
        page_from: Trang bắt đầu (1-based)
        page_to: Trang kết thúc (1-based)
        output_path: Đường dẫn file đích

    Returns:
        True nếu thành công, False nếu thất bại
    """
    try:
        from docx import Document
        from docx.oxml.ns import qn
        import shutil

        print(f"   📄 Đang tách trang {page_from}-{page_to} từ {os.path.basename(source_docx)}...")

        # Bước 1: Copy toàn bộ file gốc
        shutil.copy2(source_docx, output_path)
        print(f"   ✓ Đã copy file gốc")

        # Bước 2: Mở file đã copy
        doc = Document(output_path)

        # Bước 3: Đánh dấu page number cho từng element
        current_page = 1
        elements_to_remove = []

        # Duyệt qua body._element để có thể access cả paragraphs và tables theo đúng thứ tự
        for element in doc.element.body:
            element_page = current_page

            # Kiểm tra xem element này có page break không
            # Page break có thể xuất hiện trong paragraph hoặc trong table cell
            has_page_break = False

            # Kiểm tra nếu là paragraph
            if element.tag.endswith('p'):
                for run in element.findall('.//w:r', namespaces={'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}):
                    br_elements = run.findall('.//w:br', namespaces={'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'})
                    for br in br_elements:
                        if br.get(qn('w:type')) == 'page':
                            has_page_break = True
                            break
                    if has_page_break:
                        break

            # Kiểm tra nếu là table
            elif element.tag.endswith('tbl'):
                # Tìm page break trong các cell của table
                for cell in element.findall('.//w:tc', namespaces={'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}):
                    for para in cell.findall('.//w:p', namespaces={'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}):
                        for run in para.findall('.//w:r', namespaces={'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}):
                            br_elements = run.findall('.//w:br', namespaces={'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'})
                            for br in br_elements:
                                if br.get(qn('w:type')) == 'page':
                                    has_page_break = True
                                    break
                            if has_page_break:
                                break
                        if has_page_break:
                            break
                    if has_page_break:
                        break

            # Nếu element không thuộc khoảng trang cần giữ -> đánh dấu xóa
            if element_page < page_from or element_page > page_to:
                elements_to_remove.append(element)

            # Nếu có page break, tăng số trang
            if has_page_break:
                current_page += 1

        # Bước 4: Xóa các elements không cần thiết
        print(f"   🗑️  Đang xóa {len(elements_to_remove)} elements không thuộc trang {page_from}-{page_to}...")
        for element in elements_to_remove:
            element.getparent().remove(element)

        # Bước 5: Lưu file
        doc.save(output_path)
        print(f"   ✅ Đã tạo file: {os.path.basename(output_path)}")
        return True

    except Exception as e:
        print(f"   ❌ Lỗi khi tách file: {e}")
        import traceback
        traceback.print_exc()
        return False


def _format_word_document(docx_path: str) -> bool:
    """Format file Word theo yêu cầu:
    - Margin: Left 2.5cm, Right 1.5cm, Top 1.5cm, Bottom 1.5cm
    - Font: Times New Roman, size 12
    - Xóa dòng trống
    - Paragraph spacing = 0
    - Line spacing = 1.1 (Multiple)
    - Giữ nguyên page break

    Args:
        docx_path: Đường dẫn file Word cần format

    Returns:
        True nếu thành công, False nếu thất bại
    """
    try:
        from docx import Document
        from docx.shared import Pt, Cm
        from docx.enum.text import WD_LINE_SPACING

        print(f"\n📝 Đang format file: {os.path.basename(docx_path)}")

        # Mở file Word
        doc = Document(docx_path)

        # 1. Thiết lập Margin cho tất cả sections
        print("   • Đang thiết lập Margin...")
        for section in doc.sections:
            section.left_margin = Cm(2.5)    # Left: 2.5cm
            section.right_margin = Cm(1.5)   # Right: 1.5cm
            section.top_margin = Cm(1.5)     # Top: 1.5cm
            section.bottom_margin = Cm(1.5)  # Bottom: 1.5cm

        print("   • Đang xử lý paragraphs...")
        paragraphs_to_remove = []
        total_paragraphs = len(doc.paragraphs)

        # 2. Xử lý từng paragraph
        for idx, para in enumerate(doc.paragraphs):
            # Kiểm tra xem paragraph có rỗng không (không có text và không có page break)
            has_text = bool(para.text.strip())
            has_page_break = False

            # Kiểm tra page break trong runs
            for run in para.runs:
                if 'w:br' in run._element.xml:
                    from docx.oxml.ns import qn
                    br_element = run._element.find(qn('w:br'))
                    if br_element is not None and br_element.get(qn('w:type')) == 'page':
                        has_page_break = True
                        break

            # Nếu paragraph rỗng và không có page break -> đánh dấu xóa
            if not has_text and not has_page_break:
                paragraphs_to_remove.append(para)
                continue

            # 3. Thiết lập Font: Times New Roman, size 12
            for run in para.runs:
                run.font.name = 'Times New Roman'
                run.font.size = Pt(12)

            # 4. Thiết lập Paragraph format
            para_format = para.paragraph_format

            # Khoảng cách trước và sau paragraph = 0
            para_format.space_before = Pt(0)
            para_format.space_after = Pt(0)

            # Line spacing = 1.1 (Multiple)
            para_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
            para_format.line_spacing = 1.1

        # 5. Xóa các paragraph trống (từ cuối lên đầu để tránh lỗi index)
        print(f"   • Đang xóa {len(paragraphs_to_remove)} dòng trống...")
        for para in reversed(paragraphs_to_remove):
            p_element = para._element
            p_element.getparent().remove(p_element)

        # 6. Lưu file
        print("   • Đang lưu file...")
        doc.save(docx_path)

        print(f"✅ Đã format file thành công:")
        print(f"   • Margin: L:2.5cm, R:1.5cm, T:1.5cm, B:1.5cm")
        print(f"   • Font: Times New Roman, 12pt")
        print(f"   • Đã xóa {len(paragraphs_to_remove)}/{total_paragraphs} dòng trống")
        print(f"   • Paragraph spacing: 0")
        print(f"   • Line spacing: 1.1 (Multiple)")

        return True

    except Exception as e:
        print(f"⚠️  Lỗi khi format file Word: {e}")
        import traceback
        traceback.print_exc()
        return False


def save_to_excel(main_window, pdf_path: str = None) -> str:
    """Lưu toàn bộ dữ liệu form vào file Excel (.xlsx)

    Args:
        main_window: Instance của MainWindow
        pdf_path: Đường dẫn file PDF gốc (để tạo tên file Excel tương ứng)

    Returns:
        Đường dẫn file Excel đã lưu, hoặc None nếu thất bại
    """
    try:
        from PyQt6.QtWidgets import QLineEdit, QTextEdit, QPlainTextEdit, QFileDialog, QMessageBox

        print("\n" + "="*70)
        print("💾 BẮT ĐẦU LƯU DỮ LIỆU VÀO FILE EXCEL")
        print("="*70)

        # Xác định tên file Excel
        if pdf_path and os.path.exists(pdf_path):
            base_name = os.path.splitext(pdf_path)[0]
            excel_path = base_name + "_data.xlsx"
            print(f"📁 Tên file Excel: {os.path.basename(excel_path)}")
        else:
            # Nếu không có pdf_path, cho phép chọn nơi lưu
            excel_path, _ = QFileDialog.getSaveFileName(
                main_window,
                "Lưu dữ liệu vào Excel",
                "",
                "Excel Files (*.xlsx);;All Files (*)"
            )
            if not excel_path:
                print("📝 Người dùng hủy lưu file")
                return None

        # Thu thập dữ liệu từ QLineEdit
        print("\n📊 Thu thập dữ liệu từ QLineEdit...")
        lineedit_data = []
        for widget in main_window.findChildren(QLineEdit):
            name = widget.objectName()
            value = widget.text()
            lineedit_data.append({"Widget": name, "Value": value})
        print(f"   ✓ Đã thu thập {len(lineedit_data)} QLineEdit")

        # Thu thập dữ liệu từ QTextEdit
        print("📊 Thu thập dữ liệu từ QTextEdit...")
        textedit_data = []
        for widget in main_window.findChildren(QTextEdit):
            name = widget.objectName()
            value = widget.toPlainText()
            textedit_data.append({"Widget": name, "Value": value})
        print(f"   ✓ Đã thu thập {len(textedit_data)} QTextEdit")

        # Thu thập dữ liệu từ QPlainTextEdit
        print("📊 Thu thập dữ liệu từ QPlainTextEdit...")
        plaintextedit_data = []
        for widget in main_window.findChildren(QPlainTextEdit):
            name = widget.objectName()
            value = widget.toPlainText()
            plaintextedit_data.append({"Widget": name, "Value": value})
        print(f"   ✓ Đã thu thập {len(plaintextedit_data)} QPlainTextEdit")

        # Thu thập dữ liệu từ bảng HB_namloptruong (3 dòng x 4 cột)
        print("📊 Thu thập dữ liệu từ bảng HB_namloptruong...")
        table_namloptruong_data = []
        for row_idx in range(main_window.HB_namloptruong.rowCount()):
            row_data = {}
            for col_idx in range(4):
                item = main_window.HB_namloptruong.item(row_idx, col_idx)
                col_name = f"Col{col_idx+1}"
                row_data[col_name] = item.text() if item else ""
            table_namloptruong_data.append(row_data)
        print(f"   ✓ Đã thu thập bảng HB_namloptruong: {len(table_namloptruong_data)} dòng")

        # Thu thập dữ liệu từ bảng HB_diem10 (n dòng x 4 cột)
        print("📊 Thu thập dữ liệu từ bảng HB_diem10...")
        table_diem10_data = []
        for row_idx in range(main_window.HB_diem10.rowCount()):
            row_data = {}
            for col_idx in range(4):
                item = main_window.HB_diem10.item(row_idx, col_idx)
                col_name = ["Subject", "Semester1", "Semester2", "Average"][col_idx]
                row_data[col_name] = item.text() if item else ""
            # Chỉ thêm dòng nếu có dữ liệu (cột Subject không rỗng)
            if row_data["Subject"]:
                table_diem10_data.append(row_data)
        print(f"   ✓ Đã thu thập bảng HB_diem10: {len(table_diem10_data)} dòng")

        # Thu thập dữ liệu từ bảng HB_diem11 (n dòng x 4 cột)
        print("📊 Thu thập dữ liệu từ bảng HB_diem11...")
        table_diem11_data = []
        for row_idx in range(main_window.HB_diem11.rowCount()):
            row_data = {}
            for col_idx in range(4):
                item = main_window.HB_diem11.item(row_idx, col_idx)
                col_name = ["Subject", "Semester1", "Semester2", "Average"][col_idx]
                row_data[col_name] = item.text() if item else ""
            if row_data["Subject"]:
                table_diem11_data.append(row_data)
        print(f"   ✓ Đã thu thập bảng HB_diem11: {len(table_diem11_data)} dòng")

        # Thu thập dữ liệu từ bảng HB_diem12 (n dòng x 4 cột)
        print("📊 Thu thập dữ liệu từ bảng HB_diem12...")
        table_diem12_data = []
        for row_idx in range(main_window.HB_diem12.rowCount()):
            row_data = {}
            for col_idx in range(4):
                item = main_window.HB_diem12.item(row_idx, col_idx)
                col_name = ["Subject", "Semester1", "Semester2", "Average"][col_idx]
                row_data[col_name] = item.text() if item else ""
            if row_data["Subject"]:
                table_diem12_data.append(row_data)
        print(f"   ✓ Đã thu thập bảng HB_diem12: {len(table_diem12_data)} dòng")

        # Tạo Excel writer
        print("\n💾 Đang ghi dữ liệu vào Excel...")
        with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
            # Sheet 1: QLineEdit
            if lineedit_data:
                df_lineedit = pd.DataFrame(lineedit_data)
                df_lineedit.to_excel(writer, sheet_name='QLineEdit', index=False)
                print(f"   ✓ Đã ghi sheet 'QLineEdit': {len(lineedit_data)} dòng")

            # Sheet 2: QTextEdit
            if textedit_data:
                df_textedit = pd.DataFrame(textedit_data)
                df_textedit.to_excel(writer, sheet_name='QTextEdit', index=False)
                print(f"   ✓ Đã ghi sheet 'QTextEdit': {len(textedit_data)} dòng")

            # Sheet 3: QPlainTextEdit
            if plaintextedit_data:
                df_plaintextedit = pd.DataFrame(plaintextedit_data)
                df_plaintextedit.to_excel(writer, sheet_name='QPlainTextEdit', index=False)
                print(f"   ✓ Đã ghi sheet 'QPlainTextEdit': {len(plaintextedit_data)} dòng")

            # Sheet 4: HB_namloptruong
            if table_namloptruong_data:
                df_namloptruong = pd.DataFrame(table_namloptruong_data)
                df_namloptruong.to_excel(writer, sheet_name='HB_namloptruong', index=False)
                print(f"   ✓ Đã ghi sheet 'HB_namloptruong': {len(table_namloptruong_data)} dòng")

            # Sheet 5: HB_diem10
            if table_diem10_data:
                df_diem10 = pd.DataFrame(table_diem10_data)
                df_diem10.to_excel(writer, sheet_name='HB_diem10', index=False)
                print(f"   ✓ Đã ghi sheet 'HB_diem10': {len(table_diem10_data)} dòng")

            # Sheet 6: HB_diem11
            if table_diem11_data:
                df_diem11 = pd.DataFrame(table_diem11_data)
                df_diem11.to_excel(writer, sheet_name='HB_diem11', index=False)
                print(f"   ✓ Đã ghi sheet 'HB_diem11': {len(table_diem11_data)} dòng")

            # Sheet 7: HB_diem12
            if table_diem12_data:
                df_diem12 = pd.DataFrame(table_diem12_data)
                df_diem12.to_excel(writer, sheet_name='HB_diem12', index=False)
                print(f"   ✓ Đã ghi sheet 'HB_diem12': {len(table_diem12_data)} dòng")

            # Sheet 8: DocList (nếu có)
            if hasattr(main_window, 'doclist_results') and main_window.doclist_results:
                df_doclist = pd.DataFrame(main_window.doclist_results)
                df_doclist.to_excel(writer, sheet_name='DocList', index=False)
                print(f"   ✓ Đã ghi sheet 'DocList': {len(main_window.doclist_results)} dòng")

        print(f"\n✅ Đã lưu dữ liệu vào file: {excel_path}")
        print("="*70)
        return excel_path

    except Exception as e:
        print(f"⚠️  Lỗi khi lưu dữ liệu vào Excel: {e}")
        import traceback
        traceback.print_exc()
        from PyQt6.QtWidgets import QMessageBox
        QMessageBox.critical(
            main_window,
            "Lỗi",
            f"Không thể lưu dữ liệu vào Excel:\n{str(e)}"
        )
        return None


def load_from_excel(main_window):
    """Load dữ liệu từ file Excel và điền vào form"""
    try:
        from PyQt6.QtWidgets import QFileDialog, QMessageBox, QLineEdit, QTextEdit, QPlainTextEdit, QTableWidgetItem

        print("\n" + "="*70)
        print("📂 BẮT ĐẦU LOAD DỮ LIỆU TỪ FILE EXCEL")
        print("="*70)

        # Mở hộp thoại chọn file Excel
        excel_path, _ = QFileDialog.getOpenFileName(
            main_window,
            "Chọn file Excel chứa dữ liệu",
            "",
            "Excel Files (*.xlsx);;All Files (*)"
        )

        if not excel_path:
            print("📝 Người dùng hủy chọn file")
            return

        print(f"📁 File được chọn: {os.path.basename(excel_path)}")

        # Đọc các sheet từ Excel
        print("\n📖 Đang đọc dữ liệu từ Excel...")
        excel_file = pd.ExcelFile(excel_path)
        available_sheets = excel_file.sheet_names
        print(f"   📋 Tìm thấy {len(available_sheets)} sheets: {', '.join(available_sheets)}")

        filled_widgets = 0
        filled_table_rows = 0

        # Load QLineEdit
        if 'QLineEdit' in available_sheets:
            print("\n📊 Đang load QLineEdit...")
            df_lineedit = pd.read_excel(excel_path, sheet_name='QLineEdit')
            for _, row in df_lineedit.iterrows():
                widget_name = row.get('Widget', '')
                value = row.get('Value', '')
                if pd.isna(value):
                    value = ""
                else:
                    value = str(value)

                widget = main_window.findChild(QLineEdit, widget_name)
                if widget:
                    widget.setText(value)
                    filled_widgets += 1
                    if value:
                        print(f"   ✓ {widget_name} = '{value[:50]}{'...' if len(value) > 50 else ''}'")
            print(f"   ✅ Đã load {filled_widgets} QLineEdit")

        # Load QTextEdit
        if 'QTextEdit' in available_sheets:
            print("\n📊 Đang load QTextEdit...")
            count = 0
            df_textedit = pd.read_excel(excel_path, sheet_name='QTextEdit')
            for _, row in df_textedit.iterrows():
                widget_name = row.get('Widget', '')
                value = row.get('Value', '')
                if pd.isna(value):
                    value = ""
                else:
                    value = str(value)

                widget = main_window.findChild(QTextEdit, widget_name)
                if widget:
                    widget.setPlainText(value)
                    count += 1
                    filled_widgets += 1
                    if value:
                        print(f"   ✓ {widget_name} = '{value[:50]}{'...' if len(value) > 50 else ''}'")
            print(f"   ✅ Đã load {count} QTextEdit")

        # Load QPlainTextEdit
        if 'QPlainTextEdit' in available_sheets:
            print("\n📊 Đang load QPlainTextEdit...")
            count = 0
            df_plaintextedit = pd.read_excel(excel_path, sheet_name='QPlainTextEdit')
            for _, row in df_plaintextedit.iterrows():
                widget_name = row.get('Widget', '')
                value = row.get('Value', '')
                if pd.isna(value):
                    value = ""
                else:
                    value = str(value)

                widget = main_window.findChild(QPlainTextEdit, widget_name)
                if widget:
                    widget.setPlainText(value)
                    count += 1
                    filled_widgets += 1
                    if value:
                        print(f"   ✓ {widget_name} = '{value[:50]}{'...' if len(value) > 50 else ''}'")
            print(f"   ✅ Đã load {count} QPlainTextEdit")

        # Load bảng HB_namloptruong
        if 'HB_namloptruong' in available_sheets:
            print("\n📊 Đang load bảng HB_namloptruong...")
            df_namloptruong = pd.read_excel(excel_path, sheet_name='HB_namloptruong')

            for row_idx, row in df_namloptruong.iterrows():
                if row_idx >= main_window.HB_namloptruong.rowCount():
                    break
                for col_idx in range(4):
                    col_name = f"Col{col_idx+1}"
                    value = row.get(col_name, '')
                    if pd.isna(value):
                        value = ""
                    else:
                        value = str(value)

                    item = QTableWidgetItem(value)
                    main_window.HB_namloptruong.setItem(row_idx, col_idx, item)
                    if value:
                        filled_table_rows += 1
                        print(f"   ✓ [{row_idx+1},{col_idx+1}] = '{value}'")

            print(f"   ✅ Đã load bảng HB_namloptruong: {len(df_namloptruong)} dòng")

        # Load bảng HB_diem10
        if 'HB_diem10' in available_sheets:
            print("\n📊 Đang load bảng HB_diem10...")
            df_diem10 = pd.read_excel(excel_path, sheet_name='HB_diem10')
            main_window.HB_diem10.setRowCount(len(df_diem10))

            for row_idx, row in df_diem10.iterrows():
                col_names = ["Subject", "Semester1", "Semester2", "Average"]
                for col_idx, col_name in enumerate(col_names):
                    value = row.get(col_name, '')
                    if pd.isna(value):
                        value = ""
                    else:
                        value = str(value)

                    item = QTableWidgetItem(value)
                    main_window.HB_diem10.setItem(row_idx, col_idx, item)
                    if value:
                        filled_table_rows += 1
                        print(f"   ✓ [{row_idx+1},{col_idx+1}] = '{value}'")

            print(f"   ✅ Đã load bảng HB_diem10: {len(df_diem10)} dòng")

        # Load bảng HB_diem11
        if 'HB_diem11' in available_sheets:
            print("\n📊 Đang load bảng HB_diem11...")
            df_diem11 = pd.read_excel(excel_path, sheet_name='HB_diem11')
            main_window.HB_diem11.setRowCount(len(df_diem11))

            for row_idx, row in df_diem11.iterrows():
                col_names = ["Subject", "Semester1", "Semester2", "Average"]
                for col_idx, col_name in enumerate(col_names):
                    value = row.get(col_name, '')
                    if pd.isna(value):
                        value = ""
                    else:
                        value = str(value)

                    item = QTableWidgetItem(value)
                    main_window.HB_diem11.setItem(row_idx, col_idx, item)
                    if value:
                        filled_table_rows += 1
                        print(f"   ✓ [{row_idx+1},{col_idx+1}] = '{value}'")

            print(f"   ✅ Đã load bảng HB_diem11: {len(df_diem11)} dòng")

        # Load bảng HB_diem12
        if 'HB_diem12' in available_sheets:
            print("\n📊 Đang load bảng HB_diem12...")
            df_diem12 = pd.read_excel(excel_path, sheet_name='HB_diem12')
            main_window.HB_diem12.setRowCount(len(df_diem12))

            for row_idx, row in df_diem12.iterrows():
                col_names = ["Subject", "Semester1", "Semester2", "Average"]
                for col_idx, col_name in enumerate(col_names):
                    value = row.get(col_name, '')
                    if pd.isna(value):
                        value = ""
                    else:
                        value = str(value)

                    item = QTableWidgetItem(value)
                    main_window.HB_diem12.setItem(row_idx, col_idx, item)
                    if value:
                        filled_table_rows += 1
                        print(f"   ✓ [{row_idx+1},{col_idx+1}] = '{value}'")

            print(f"   ✅ Đã load bảng HB_diem12: {len(df_diem12)} dòng")

        # Hiển thị thông báo hoàn thành
        print(f"\n✅ HOÀN THÀNH LOAD DỮ LIỆU")
        print(f"   • Widgets: {filled_widgets}")
        print(f"   • Table cells: {filled_table_rows}")
        print("="*70)

        QMessageBox.information(
            main_window,
            "Hoàn thành",
            f"Đã load dữ liệu từ Excel thành công!\n\n"
            f"File: {os.path.basename(excel_path)}\n\n"
            f"Widgets được điền: {filled_widgets}\n"
            f"Table cells được điền: {filled_table_rows}"
        )

    except Exception as e:
        print(f"⚠️  Lỗi khi load dữ liệu từ Excel: {e}")
        import traceback
        traceback.print_exc()
        from PyQt6.QtWidgets import QMessageBox
        QMessageBox.critical(
            main_window,
            "Lỗi",
            f"Không thể load dữ liệu từ Excel:\n{str(e)}\n\n"
            f"Vui lòng kiểm tra:\n"
            f"1. File Excel có đúng định dạng không\n"
            f"2. Các sheet cần thiết có tồn tại không\n"
            f"3. File không bị hỏng hay đang được mở bởi chương trình khác"
        )


def load_bc3_from_excel(main_window):
    """Load dữ liệu từ file Excel vào các QLineEdit theo tên trường (BC3)"""
    try:
        from PyQt6.QtWidgets import QFileDialog, QMessageBox, QLineEdit

        print("\n" + "="*70)
        print("📂 BẮT ĐẦU LOAD DỮ LIỆU BC3 TỪ FILE EXCEL")
        print("="*70)

        # Mở hộp thoại chọn file Excel
        excel_path, _ = QFileDialog.getOpenFileName(
            main_window,
            "Chọn file Excel BC3",
            "",
            "Excel Files (*.xlsx);;All Files (*)"
        )

        if not excel_path:
            print("📝 Người dùng hủy chọn file")
            return

        print(f"📁 File được chọn: {os.path.basename(excel_path)}")

        # Đọc tất cả các sheet từ Excel
        print("\n📖 Đang đọc tất cả các sheet...")
        excel_file = pd.ExcelFile(excel_path)
        available_sheets = excel_file.sheet_names
        print(f"   📋 Tìm thấy {len(available_sheets)} sheets: {', '.join(available_sheets)}")

        # Lấy tất cả QLineEdit trong form
        all_lineEdits = main_window.findChildren(QLineEdit)
        lineedit_dict = {widget.objectName(): widget for widget in all_lineEdits}
        print(f"\n🔍 Tìm thấy {len(lineedit_dict)} QLineEdit trong form")

        # Dictionary để lưu dữ liệu đã tìm được
        matched_data = {}
        total_matches = 0

        # Xử lý từng sheet
        for sheet_name in available_sheets:
            print(f"\n📊 Đang xử lý sheet: '{sheet_name}'")

            try:
                # Đọc sheet (không có header)
                df = pd.read_excel(excel_path, sheet_name=sheet_name, header=None)

                if df.empty or len(df.columns) < 2:
                    print(f"   ⚠️  Sheet trống hoặc không đủ 2 cột, bỏ qua")
                    continue

                print(f"   ✓ Đã đọc {len(df)} dòng")

                # Duyệt qua từng dòng
                for idx, row in df.iterrows():
                    # Lấy giá trị cột 1 (index 0) và cột 2 (index 1)
                    col1_value = str(row[0]).strip() if pd.notna(row[0]) else ""
                    col2_value = str(row[1]).strip() if pd.notna(row[1]) and len(row) > 1 else ""

                    if not col1_value:
                        continue

                    # Kiểm tra xem có QLineEdit nào trùng tên không
                    if col1_value in lineedit_dict:
                        # Lưu dữ liệu (chỉ lưu nếu chưa có hoặc cột 2 không rỗng)
                        if col1_value not in matched_data or col2_value:
                            matched_data[col1_value] = col2_value
                            print(f"   ✓ Tìm thấy: {col1_value} = '{col2_value[:50]}{'...' if len(col2_value) > 50 else ''}'")

            except Exception as e:
                print(f"   ❌ Lỗi khi xử lý sheet '{sheet_name}': {e}")
                continue

        # Điền dữ liệu vào các QLineEdit
        print(f"\n📝 Đang điền dữ liệu vào form...")
        filled_count = 0

        for field_name, value in matched_data.items():
            widget = lineedit_dict.get(field_name)
            if widget:
                widget.setText(value)
                filled_count += 1
                if value:
                    print(f"   ✓ {field_name} = '{value[:50]}{'...' if len(value) > 50 else ''}'")

        print(f"\n✅ HOÀN THÀNH LOAD DỮ LIỆU BC3")
        print(f"   • Tổng số trường tìm thấy: {len(matched_data)}")
        print(f"   • Đã điền: {filled_count}")
        print("="*70)

        # Hiển thị thông báo
        QMessageBox.information(
            main_window,
            "Hoàn thành",
            f"Đã load dữ liệu BC3 thành công!\n\n"
            f"File: {os.path.basename(excel_path)}\n"
            f"Sheets đã xử lý: {len(available_sheets)}\n"
            f"Trường được điền: {filled_count}/{len(matched_data)}"
        )

    except Exception as e:
        print(f"⚠️  Lỗi khi load dữ liệu BC3: {e}")
        import traceback
        traceback.print_exc()
        from PyQt6.QtWidgets import QMessageBox
        QMessageBox.critical(
            main_window,
            "Lỗi",
            f"Không thể load dữ liệu BC3:\n{str(e)}\n\n"
            f"Chi tiết xem trong console."
        )


def _split_documents_from_doclist(doclist_excel_path: str, english_docx: str) -> dict:
    """Tách file Word tiếng Anh theo thông tin từ DocList_ChiTiet

    Args:
        doclist_excel_path: Đường dẫn file Excel chứa DocList
        english_docx: Đường dẫn file Word tiếng Anh gốc

    Returns:
        Dictionary mapping (page_from, page_to) -> tên file đã tách
    """
    try:
        print("\n" + "="*70)
        print("✂️  BẮT ĐẦU TÁCH FILE WORD TIẾNG ANH THEO DOCLIST")
        print("="*70)

        # Kiểm tra doclist_excel_path có None không
        if doclist_excel_path is None:
            print("❌ Lỗi: Đường dẫn file DocList là None")
            print("   Có thể do không tạo được file DocList trong bước trước")
            return {}

        if not os.path.exists(doclist_excel_path):
            print(f"❌ Không tìm thấy file DocList: {doclist_excel_path}")
            return {}

        if not os.path.exists(english_docx):
            print(f"❌ Không tìm thấy file English: {english_docx}")
            return {}

        # Đọc sheet DocList_ChiTiet
        print(f"📖 Đang đọc sheet DocList_ChiTiet từ {os.path.basename(doclist_excel_path)}...")
        df = pd.read_excel(doclist_excel_path, sheet_name='DocList_ChiTiet')

        print(f"   ✓ Đã đọc {len(df)} dòng")

        # Tạo thư mục con để lưu các file tách ra
        output_folder = os.path.join(os.path.dirname(english_docx), "Split_Documents")
        os.makedirs(output_folder, exist_ok=True)
        print(f"📁 Thư mục lưu file: {output_folder}")

        split_files_map = {}

        # Duyệt qua từng dòng trong DocList_ChiTiet
        for idx, row in df.iterrows():
            try:
                # Lấy thông tin từ các cột
                thu_tu = row.get('Thứ tự', idx + 1)
                ky_hieu = str(row.get('Ký hiệu', '')).strip()
                ten_chu_hoso = str(row.get('Tên chủ hồ sơ', '')).strip()
                tong_so_trang = int(row.get('Tổng số trang', 0))
                page_from = int(row.get('Từ trang', 0))
                page_to = int(row.get('Đến trang', 0))

                # Validate dữ liệu
                if page_from <= 0 or page_to <= 0 or page_from > page_to:
                    print(f"   ⚠️  Bỏ qua dòng {idx+1}: Thông tin trang không hợp lệ ({page_from}-{page_to})")
                    continue

                if not ky_hieu or not ten_chu_hoso:
                    print(f"   ⚠️  Bỏ qua dòng {idx+1}: Thiếu ký hiệu hoặc tên chủ hồ sơ")
                    continue

                # Tạo tên file: Thứ tự_Ký hiệu-Tên chủ hồ sơ (Tổng số trang)
                safe_filename = f"{thu_tu}_{ky_hieu}-{ten_chu_hoso} ({tong_so_trang}).docx"

                # Loại bỏ ký tự không hợp lệ trong tên file
                safe_filename = re.sub(r'[<>:"/\\|?*]', '_', safe_filename)

                output_path = os.path.join(output_folder, safe_filename)

                print(f"\n📄 [{idx+1}/{len(df)}] Đang xử lý: {safe_filename}")
                print(f"   • Trang: {page_from}-{page_to} ({tong_so_trang} trang)")

                # Tách file
                success = _split_english_docx_by_pages(
                    english_docx, page_from, page_to, output_path
                )

                if success:
                    # Lưu mapping từ (page_from, page_to) sang tên file
                    split_files_map[(page_from, page_to)] = safe_filename

            except Exception as e:
                print(f"   ❌ Lỗi khi xử lý dòng {idx+1}: {e}")
                continue

        print(f"\n✅ HOÀN TẤT TÁCH FILE")
        print(f"   • Tổng số file tạo ra: {len(split_files_map)}/{len(df)}")
        print(f"   • Thư mục: {output_folder}")
        print("="*70)

        return split_files_map

    except Exception as e:
        print(f"❌ Lỗi khi tách file theo DocList: {e}")
        import traceback
        traceback.print_exc()
        return {}


def _save_doclist_to_excel(pdf_path: str, doclist_results: list, split_files_map: dict = None) -> str:
    """Lưu kết quả DocList vào file Excel riêng theo định dạng yêu cầu
    CHỈ TẠO 1 SHEET: DocList_ChiTiet với cột Loại VB và FileE

    Args:
        pdf_path: Đường dẫn file PDF gốc
        doclist_results: Kết quả kiểm tra DocList (đã lọc bỏ exists và prompt)
        split_files_map: Dictionary mapping (page_from, page_to) -> tên file đã tách

    Returns:
        Đường dẫn file Excel đã lưu
    """
    try:
        if not doclist_results:
            print("⚠️  DocList trống, không tạo file Excel")
            return None

        print("\n💾 Đang lưu DocList vào file Excel riêng...")

        # Lấy tên file PDF (không có extension)
        pdf_filename = os.path.splitext(os.path.basename(pdf_path))[0]

        # Tạo tên file Excel: "Doclist_" + tên file PDF
        folder = os.path.dirname(pdf_path)
        excel_filename = f"Doclist_{pdf_filename}.xlsx"
        excel_path = os.path.join(folder, excel_filename)

        # Lấy danh sách sheet names từ cache để kiểm tra Loại VB
        print("\n📋 Đang lấy danh sách sheet names từ cache...")
        from LayDulieubandau import get_all_sheet_names

        sheet_names_raw = get_all_sheet_names()

        # Normalize sheet names: strip và upper để so sánh
        sheet_names_normalized = {}
        if sheet_names_raw:
            for name in sheet_names_raw:
                if name:  # Bỏ qua giá trị None hoặc rỗng
                    normalized = str(name).strip().upper()
                    if normalized:  # Chỉ thêm nếu sau khi strip vẫn còn nội dung
                        sheet_names_normalized[normalized] = str(name).strip()
            print(f"   ✓ Đã lấy và normalize {len(sheet_names_normalized)} sheet names từ cache")
        else:
            print("   ⚠️  Cache sheet names rỗng!")

        if sheet_names_normalized:
            # In ra tất cả sheet names để debug
            print(f"   📝 Danh sách: {', '.join(sheet_names_normalized.values())}")
        else:
            print("   ⚠️  Không có sheet names, mặc định tất cả là VB")

        # ===== SHEET CHI TIẾT - HIỂN THỊ CHÍNH XÁC KẾT QUẢ TỪ GEMINI + CỘT LOẠI VB + CỘT FILEE =====
        print("\n📊 Tạo sheet DocList_ChiTiet với cột Loại VB và FileE...")
        print("="*70)
        detailed_results = []

        for idx, doc in enumerate(doclist_results, start=1):
            # Lấy thông tin cơ bản - GIỮ NGUYÊN CHÍNH XÁC NHỮNG GÌ GEMINI TRẢ VỀ
            ky_hieu = ''
            if 'doc_name' in doc:
                doc_name_parts = str(doc['doc_name']).split(':', 1)
                ky_hieu = doc_name_parts[0].strip()

            ten_chu_hoso = doc.get('verified_person', '')
            tieu_de_chinh = doc.get('main_title', '')
            total_pages = doc.get('total_pages', 0)
            page_from = doc.get('page_from', 0)
            page_to = doc.get('page_to', 0)

            # Xác định Loại VB với debug chi tiết
            loai_vb = "VB"  # Mặc định
            if sheet_names_normalized and ky_hieu:
                # Normalize ký hiệu để so sánh
                ky_hieu_normalized = ky_hieu.strip().upper()

                # Kiểm tra ký hiệu có trùng với tên sheet nào không
                if ky_hieu_normalized in sheet_names_normalized:
                    loai_vb = "Form"
                    matched_sheet = sheet_names_normalized[ky_hieu_normalized]
                    print(f"   ✅ Dòng {idx}: '{ky_hieu}' (normalize: '{ky_hieu_normalized}') → Form")
                    print(f"      Trùng với sheet: '{matched_sheet}'")
                else:
                    print(f"   ❌ Dòng {idx}: '{ky_hieu}' (normalize: '{ky_hieu_normalized}') → VB")
                    print(f"      Không tìm thấy trong {len(sheet_names_normalized)} sheets")
                    # Tìm các sheet gần giống để gợi ý
                    similar = [s for s in sheet_names_normalized.keys() if ky_hieu_normalized in s or s in ky_hieu_normalized]
                    if similar:
                        print(f"      💡 Gợi ý các sheet tương tự: {', '.join(similar[:3])}")
            else:
                print(f"   ○ Dòng {idx}: '{ky_hieu}' → VB (không có sheet names để so sánh)")

            # Lấy tên file từ split_files_map
            file_e = ''
            if split_files_map and page_from > 0 and page_to > 0:
                file_e = split_files_map.get((page_from, page_to), '')

            # Thêm vào sheet chi tiết
            detailed_results.append({
                'Thứ tự': idx,
                'Ký hiệu': ky_hieu,
                'Tên chủ hồ sơ': ten_chu_hoso,
                'Tổng số trang': total_pages,
                'Từ trang': page_from,
                'Đến trang': page_to,
                'Tiêu đề chính': tieu_de_chinh,
                'Loại VB': loai_vb,
                'FileE': file_e
            })

        print("="*70)

        # Tạo DataFrame sheet chi tiết
        df_doclist_chitiet = pd.DataFrame(detailed_results, columns=[
            'Thứ tự',
            'Ký hiệu',
            'Tên chủ hồ sơ',
            'Tổng số trang',
            'Từ trang',
            'Đến trang',
            'Tiêu đề chính',
            'Loại VB',
            'FileE'
        ])

        # Thống kê Loại VB
        form_count = sum(1 for r in detailed_results if r['Loại VB'] == 'Form')
        vb_count = sum(1 for r in detailed_results if r['Loại VB'] == 'VB')
        file_count = sum(1 for r in detailed_results if r['FileE'])

        print(f"\n📊 Kết quả:")
        print(f"   • Tổng số tài liệu: {len(detailed_results)}")
        print(f"   • Loại Form: {form_count}")
        print(f"   • Loại VB: {vb_count}")
        print(f"   • Có tên file: {file_count}")

        # Ghi vào Excel - CHỈ 1 SHEET
        with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
            # Sheet duy nhất: DocList_ChiTiet
            df_doclist_chitiet.to_excel(writer, sheet_name='DocList_ChiTiet', index=False)
            print(f"   ✓ Đã ghi sheet 'DocList_ChiTiet': {len(detailed_results)} tài liệu")
            print(f"   ✓ Cấu trúc: Thứ tự | Ký hiệu | Tên chủ hồ sơ | Tổng số trang | Từ trang | Đến trang | Tiêu đề chính | Loại VB | FileE")

        print(f"✅ Đã lưu file DocList: {excel_filename} (1 sheet)")
        return excel_path

    except Exception as e:
        print(f"⚠️  Lỗi khi lưu DocList Excel: {e}")
        import traceback
        traceback.print_exc()
        return None