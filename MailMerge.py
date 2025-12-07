"""
MailMerge.py - Xử lý Mail Merge cho VTLotusAIO
Chứa các hàm liên quan đến merge dữ liệu vào file Word
"""

import os
import json
from datetime import datetime
from mailmerge import MailMerge
from PyQt6.QtWidgets import QMessageBox
import subprocess
import platform


def flatten_json_for_mailmerge(json_data: dict) -> dict:
    """
    Flatten cấu trúc JSON phức tạp từ Gemini thành dictionary đơn giản cho MailMerge
    """
    try:
        print("\n🔄 Đang flatten JSON cho MailMerge...")
        flattened = {}

        def extract_text_from_content(content_list):
            """Trích xuất text từ mảng content"""
            texts = []
            for item in content_list:
                if isinstance(item, dict) and 'text' in item:
                    texts.append(str(item['text']))
            return '\n'.join(texts)

        def flatten_recursive(data, prefix=''):
            """Đệ quy flatten cấu trúc lồng nhau"""
            if isinstance(data, dict):
                for key, value in data.items():
                    new_key = f"{prefix}_{key}" if prefix else key
                    if isinstance(value, dict):
                        flatten_recursive(value, new_key)
                    elif isinstance(value, list):
                        if len(value) > 0 and isinstance(value[0], dict):
                            if 'text' in value[0]:
                                flattened[new_key] = extract_text_from_content(value['content'])
                            elif 'content' in value[0]:
                                for idx, page in enumerate(value):
                                    page_key = f"{new_key}_page{idx+1}"
                                    if 'content' in page:
                                        flattened[page_key] = extract_text_from_content(page['content'])
                            else:
                                for idx, item in enumerate(value):
                                    flatten_recursive(item, f"{new_key}_{idx}")
                        else:
                            flattened[new_key] = ', '.join(str(v) for v in value)
                    else:
                        flattened[new_key] = str(value) if value is not None else ''
            elif isinstance(data, list):
                for idx, item in enumerate(data):
                    flatten_recursive(item, f"{prefix}_{idx}" if prefix else f"item_{idx}")
            else:
                if prefix:
                    flattened[prefix] = str(data) if data is not None else ''

        flatten_recursive(json_data)

        print(f"✅ Đã flatten: {len(json_data)} -> {len(flattened)} fields")
        return flattened

    except Exception as e:
        print(f"⚠️  Lỗi khi flatten JSON: {e}")
        return {}


def thu_thap_qlineedit(main_window, flatten_json=False):
    """Thu thập tất cả QLineEdit trong form và trả về mảng 2 cột [tên, nội dung]

    Args:
        main_window: Instance của MainWindow
        flatten_json: Nếu True, sẽ flatten các giá trị JSON phức tạp

    Returns:
        List of lists: [[tên_widget, nội_dung], ...]
    """
    try:
        from PyQt6.QtWidgets import QLineEdit
        danh_sach = []

        # Tìm tất cả các QLineEdit trong form
        all_lineEdits = main_window.findChildren(QLineEdit)

        print(f"\n📋 Tìm thấy {len(all_lineEdits)} QLineEdit trong form:")
        print(f"{'='*70}")

        # Đếm số field có dữ liệu
        co_du_lieu = 0

        for lineEdit in all_lineEdits:
            ten_widget = lineEdit.objectName()
            noi_dung = lineEdit.text()

            # Nếu flatten_json=True và nội dung trông giống JSON, thử parse và flatten
            if flatten_json and noi_dung and (noi_dung.startswith('{') or noi_dung.startswith('[')):
                try:
                    json_data = json.loads(noi_dung)
                    flattened = flatten_json_for_mailmerge(json_data)
                    # Nối các giá trị thành một string dài
                    noi_dung = '\n'.join(f"{k}: {v}" for k, v in flattened.items())
                except json.JSONDecodeError:
                    # Không phải JSON hợp lệ, giữ nguyên
                    pass

            # Thêm vào danh sách
            danh_sach.append([ten_widget, noi_dung])

            # In ra để kiểm tra
            if noi_dung:
                co_du_lieu += 1
                print(f"  ✓ {ten_widget:30s} = '{noi_dung[:50]}{'...' if len(noi_dung) > 50 else ''}'")
            else:
                print(f"  ○ {ten_widget:30s} = (trống)")

        print(f"{'='*70}")
        print(f"📊 Tổng kết: {co_du_lieu}/{len(all_lineEdits)} fields có dữ liệu")

        return danh_sach

    except Exception as e:
        print(f"⚠️  Lỗi khi thu thập QLineEdit: {e}")
        import traceback
        traceback.print_exc()
        return []


def tao_file_word(main_window):
    """Tạo file Word mới từ file mẫu với Mail Merge"""
    try:
        print("\n" + "="*70)
        print("📝 BẮT ĐẦU TẠO FILE WORD (MAIL MERGE)")
        print("="*70)

        # Kiểm tra đã chọn file mẫu chưa
        if not main_window.file_mau_word or not os.path.exists(main_window.file_mau_word):
            from PyQt6.QtWidgets import QMessageBox
            QMessageBox.warning(
                main_window,
                "Chưa chọn file mẫu",
                "Vui lòng double-click vào ô 'File mẫu' để chọn file Word mẫu!"
            )
            print("⚠️  Chưa chọn file Word mẫu hoặc file không tồn tại")
            return

        # Kiểm tra BC3_tenhs có nội dung không
        ten_hs = main_window.BC3_tenhs.text().strip()
        if not ten_hs:
            from PyQt6.QtWidgets import QMessageBox
            QMessageBox.warning(
                main_window,
                "Thiếu tên học sinh",
                "Vui lòng nhập tên học sinh (BC3_tenhs) trước khi tạo file!"
            )
            print("⚠️  BC3_tenhs trống - không thể tạo tên file")
            return

        # Thu thập tất cả QLineEdit với flatten JSON
        print("\n📊 Thu thập dữ liệu từ các QLineEdit...")
        du_lieu = thu_thap_qlineedit(main_window, flatten_json=True)

        if not du_lieu:
            from PyQt6.QtWidgets import QMessageBox
            QMessageBox.warning(
                main_window,
                "Không có dữ liệu",
                "Không tìm thấy dữ liệu từ các trường nhập liệu!"
            )
            print("⚠️  Không có dữ liệu để xử lý")
            return

        # Tạo dictionary từ danh sách dữ liệu
        du_lieu_dict = {item[0]: item[1] for item in du_lieu}

        # Nếu có field nào chứa JSON phức tạp, flatten nó
        print("\n🔍 Kiểm tra và flatten các JSON phức tạp...")
        for key, value in list(du_lieu_dict.items()):
            if value and isinstance(value, str) and (value.startswith('{') or value.startswith('[')):
                try:
                    json_data = json.loads(value)
                    print(f"   🔄 Tìm thấy JSON trong field '{key}', đang flatten...")
                    flattened = flatten_json_for_mailmerge(json_data)
                    # Thêm các field đã flatten vào dictionary với prefix
                    for flat_key, flat_value in flattened.items():
                        new_key = f"{key}_{flat_key}"
                        du_lieu_dict[new_key] = flat_value
                        print(f"      ✓ Thêm field: {new_key}")
                    # Giữ lại field gốc với giá trị đầu tiên hoặc summary
                    if flattened:
                        first_value = next(iter(flattened.values()))
                        du_lieu_dict[key] = first_value[:200] if len(first_value) > 200 else first_value
                except json.JSONDecodeError:
                    # Không phải JSON, giữ nguyên
                    continue

        print(f"\n🔍 Dữ liệu Mail Merge:")
        print(f"   Số lượng biến: {len(du_lieu_dict)}")

        # Hiển thị các field có giá trị
        co_du_lieu = sum(1 for v in du_lieu_dict.values() if v)
        print(f"   Số field có dữ liệu: {co_du_lieu}/{len(du_lieu_dict)}")

        # Tạo tên file mới
        thu_muc_goc = os.path.dirname(main_window.file_mau_word)
        ten_file_moi = f"{ten_hs}.docx"
        duong_dan_file_moi = os.path.join(thu_muc_goc, ten_file_moi)

        print(f"\n📁 Tạo file mới: {duong_dan_file_moi}")

        # Sử dụng MailMerge để xử lý
        print(f"📋 Mở file mẫu với MailMerge...")

        with MailMerge(main_window.file_mau_word) as document:
            # Lấy danh sách merge fields trong document
            merge_fields = document.get_merge_fields()
            print(f"\n🔍 Tìm thấy {len(merge_fields)} merge fields trong file mẫu:")
            for field in merge_fields:
                print(f"   - {field}")

            # Kiểm tra xem có merge field nào không
            if not merge_fields:
                from PyQt6.QtWidgets import QMessageBox
                QMessageBox.warning(
                    main_window,
                    "Không tìm thấy merge fields",
                    "File Word mẫu không chứa merge fields!\n\n"
                    "Hướng dẫn tạo merge fields trong Word:\n"
                    "1. Mở file Word mẫu\n"
                    "2. Chọn Insert > Quick Parts > Field\n"
                    "3. Chọn 'MergeField' và nhập tên field (ví dụ: BC3_tenhs)\n"
                    "4. Lưu file và thử lại\n\n"
                    "Lưu ý: Tên merge field phải giống tên QLineEdit trong form!"
                )
                print("⚠️  Không có merge fields trong file mẫu")
                return

            # Tạo dictionary chỉ với các field có trong template
            du_lieu_merge = {}
            fields_matched = 0
            fields_empty = 0

            print(f"\n📊 Khớp dữ liệu với merge fields:")
            for field in merge_fields:
                if field in du_lieu_dict:
                    value = du_lieu_dict[field]
                    du_lieu_merge[field] = value if value else ""
                    if value:
                        fields_matched += 1
                        print(f"   ✓ {field} = '{value}'")
                    else:
                        fields_empty += 1
                        print(f"   ○ {field} = (trống)")
                else:
                    # Nếu không có trong dict, đặt giá trị rỗng
                    du_lieu_merge[field] = ""
                    print(f"   ⚠ {field} = (không có dữ liệu)")

            print(f"\n📈 Thống kê:")
            print(f"   - Merge fields có dữ liệu: {fields_matched}")
            print(f"   - Merge fields trống: {fields_empty}")
            print(f"   - Tổng merge fields: {len(merge_fields)}")

            # Thực hiện merge
            print(f"\n🔄 Thực hiện Mail Merge...")
            document.merge(**du_lieu_merge)

            # Lưu file kết quả
            print(f"💾 Lưu file kết quả...")
            document.write(duong_dan_file_moi)

        print(f"✅ Đã lưu file thành công")
        print(f"\n✅ HOÀN THÀNH - Đã merge {len(merge_fields)} fields")
        print(f"   • Tên file: {ten_file_moi}")
        print(f"   • Vị trí: {thu_muc_goc}")
        print(f"   • Merge fields: {len(merge_fields)} (Có dữ liệu: {fields_matched}, Trống: {fields_empty})")
        print("="*70)

        # Tự động mở file Word vừa tạo
        import TaskFile
        TaskFile.mo_file_word(duong_dan_file_moi)

    except Exception as e:
        print(f"⚠️  Lỗi khi tạo file Word: {e}")
        import traceback
        traceback.print_exc()

        from PyQt6.QtWidgets import QMessageBox
        QMessageBox.critical(
            main_window,
            "Lỗi",
            f"Có lỗi xảy ra khi tạo file Word:\n{str(e)}\n\n"
            f"Hãy kiểm tra:\n"
            f"1. File mẫu có chứa merge fields hợp lệ\n"
            f"2. Tên merge fields phải giống tên QLineEdit\n"
            f"3. Package docx-mailmerge đã được cài đặt\n\n"
            f"Xem chi tiết trong console."
        )


def xu_ly_start_merge(main_window):
    """Xử lý khi nhấn button StartMerge - Thực hiện mail merge với form đã chọn"""
    try:
        print("\n" + "="*70)
        print("🚀 BẮT ĐẦU XỬ LÝ STARTMERGE")
        print("="*70)

        from PyQt6.QtWidgets import QMessageBox, QTabWidget, QLabel

        # Lấy tên form đã chọn từ label FormList
        form_name = main_window.FormList.text().strip()

        if not form_name:
            QMessageBox.warning(
                main_window,
                "Chưa chọn Form",
                "Vui lòng click chuột phải vào FormList và chọn form trước khi merge!"
            )
            print("⚠️  Chưa chọn form trong FormList")
            return

        print(f"📋 Form đã chọn: {form_name}")

        # Lấy đường dẫn file template từ cache
        from LoadForm import get_form_file_path
        form_template_path = get_form_file_path(form_name)

        if not form_template_path or not os.path.exists(form_template_path):
            QMessageBox.critical(
                main_window,
                "Lỗi",
                f"Không tìm thấy file form template:\n{form_name}\n\n"
                f"Vui lòng kiểm tra:\n"
                f"1. File đã được tải về cache chưa?\n"
                f"2. Tên file trong FormList có chính xác không?"
            )
            print(f"❌ Không tìm thấy file template: {form_template_path}")
            return

        print(f"✓ Tìm thấy template: {form_template_path}")

        # Tìm đường dẫn file Excel từ Label bắt đầu bằng "Data_" trong QWidget active
        excel_path = None
        tab_all = main_window.findChild(QTabWidget, 'TabAll')

        if tab_all:
            current_tab_widget = tab_all.currentWidget()
            if current_tab_widget:
                # Tìm Label bắt đầu bằng "Data_" trong QWidget active
                all_labels = current_tab_widget.findChildren(QLabel)
                data_labels = [label for label in all_labels 
                              if label.objectName() and label.objectName().startswith('Data_')]

                if data_labels:
                    # Lấy label đầu tiên có đường dẫn hợp lệ
                    for label in data_labels:
                        path = label.text().strip()
                        if path and os.path.exists(path):
                            excel_path = path
                            print(f"✓ Tìm thấy đường dẫn Excel từ label '{label.objectName()}': {excel_path}")
                            break

        if not excel_path:
            print("⚠️  Không tìm thấy đường dẫn Excel hợp lệ từ Label 'Data_'")
            print("   Sẽ sử dụng tên form và lưu tại ổ E:\\")

            # Tạo tên file output với format: TênForm hh-mm - ddmmyy.docx (fallback)
            now = datetime.now()
            time_str = now.strftime("%H-%M")
            date_str = now.strftime("%d%m%y")
            form_name_base = os.path.splitext(form_name)[0]
            output_filename = f"{form_name_base} {time_str} - {date_str}.docx"

            # Đường dẫn output tại ổ E:\
            output_path = os.path.join("E:\\", output_filename)

            # Kiểm tra ổ E:\ có tồn tại không
            if not os.path.exists("E:\\"):
                QMessageBox.warning(
                    main_window,
                    "Cảnh báo",
                    "Ổ đĩa E:\\ không tồn tại!\n\n"
                    "Vui lòng chọn vị trí lưu file khác."
                )
                # Cho phép chọn thư mục khác
                from PyQt6.QtWidgets import QFileDialog
                output_path, _ = QFileDialog.getSaveFileName(
                    main_window,
                    "Chọn nơi lưu file",
                    output_filename,
                    "Word Files (*.docx);;All Files (*)"
                )

                if not output_path:
                    print("📝 Người dùng hủy chọn vị trí lưu")
                    return
        else:
            # Lấy tên file Excel (không có extension)
            excel_filename = os.path.splitext(os.path.basename(excel_path))[0]

            # Lấy thư mục cha của thư mục chứa file Excel
            excel_dir = os.path.dirname(excel_path)
            parent_dir = os.path.dirname(excel_dir)

            print(f"📂 Thư mục Excel: {excel_dir}")
            print(f"📂 Thư mục cha: {parent_dir}")

            # Tạo tên file output: TênFileExcel.docx
            output_filename = f"{excel_filename}.docx"
            output_path = os.path.join(parent_dir, output_filename)

            print(f"📁 File output: {output_path}")

        print(f"📁 File output: {output_path}")

        # Thực hiện mail merge
        success = execute_mail_merge(main_window, form_template_path, output_path, form_name)

        if success:
            # Log thông tin thay vì hiển thị popup
            print(f"\n✅ Mail Merge hoàn thành:")
            print(f"   • File: {os.path.basename(output_path)}")
            print(f"   • Vị trí: {os.path.dirname(output_path)}")

            # Tự động mở file Word vừa tạo
            import TaskFile
            TaskFile.mo_file_word(output_path)
        else:
            QMessageBox.critical(
                main_window,
                "Lỗi",
                "Không thể thực hiện Mail Merge!\n\n"
                "Vui lòng kiểm tra:\n"
                "1. File template có chứa merge fields hợp lệ\n"
                "2. Tên merge fields phải giống tên QLineEdit\n"
                "3. Package docx-mailmerge đã được cài đặt\n\n"
                "Xem chi tiết trong console."
            )

    except Exception as e:
        print(f"⚠️  Lỗi khi xử lý StartMerge: {e}")
        import traceback
        traceback.print_exc()

        from PyQt6.QtWidgets import QMessageBox
        QMessageBox.critical(
            main_window,
            "Lỗi",
            f"Có lỗi xảy ra:\n{str(e)}\n\nXem chi tiết trong console."
        )


def thu_thap_qtextedit(main_window, flatten_json=False):
    """Thu thập tất cả QTextEdit trong form và trả về mảng 2 cột [tên, nội dung]"""
    try:
        from PyQt6.QtWidgets import QTextEdit
        danh_sach = []
        all_textEdits = main_window.findChildren(QTextEdit)
        print(f"\n📋 Tìm thấy {len(all_textEdits)} QTextEdit trong form:")
        co_du_lieu = 0
        for textEdit in all_textEdits:
            ten_widget = textEdit.objectName()
            noi_dung = textEdit.toPlainText()
            if flatten_json and noi_dung and (noi_dung.startswith('{') or noi_dung.startswith('[')):
                try:
                    json_data = json.loads(noi_dung)
                    flattened = flatten_json_for_mailmerge(json_data)
                    noi_dung = '\n'.join(f"{k}: {v}" for k, v in flattened.items())
                except json.JSONDecodeError:
                    pass
            danh_sach.append([ten_widget, noi_dung])
            if noi_dung:
                co_du_lieu += 1
        print(f"📊 Tổng kết: {co_du_lieu}/{len(all_textEdits)} fields có dữ liệu")
        return danh_sach
    except Exception as e:
        print(f"⚠️  Lỗi khi thu thập QTextEdit: {e}")
        return []


def thu_thap_qtablewidget(main_window):
    """Thu thập tất cả QTableWidget trong form và trả về dict {tên: dữ liệu bảng}"""
    try:
        from PyQt6.QtWidgets import QTableWidget
        danh_sach = {}
        all_tableWidgets = main_window.findChildren(QTableWidget)
        print(f"\n📋 Tìm thấy {len(all_tableWidgets)} QTableWidget trong form:")
        for tableWidget in all_tableWidgets:
            ten_widget = tableWidget.objectName()
            rows = tableWidget.rowCount()
            cols = tableWidget.columnCount()

            # Tìm dòng cuối cùng có dữ liệu
            last_row_with_data = -1
            for r in range(rows - 1, -1, -1):
                is_row_empty = True
                for c in range(cols):
                    item = tableWidget.item(r, c)
                    if item and item.text().strip():
                        is_row_empty = False
                        break
                if not is_row_empty:
                    last_row_with_data = r
                    break
            
            table_data = []
            # Chỉ lặp đến dòng cuối cùng có dữ liệu
            if last_row_with_data > -1:
                for row in range(last_row_with_data + 1):
                    row_data = [tableWidget.item(row, col).text() if tableWidget.item(row, col) else "" for col in range(cols)]
                    table_data.append(row_data)
            
            danh_sach[ten_widget] = table_data
            if table_data:
                data_rows_count = len(table_data)
                cell_count = sum(1 for row in table_data for cell in row if cell)
                print(f"  ✓ {ten_widget:30s} = {data_rows_count}x{cols} bảng, {cell_count} ô có dữ liệu (đã lọc hàng trống)")
            else:
                print(f"  ✓ {ten_widget:30s} = 0x{cols} bảng (không có dữ liệu)")

        print(f"📊 Tổng kết: {len(danh_sach)} QTableWidget được thu thập")
        return danh_sach
    except Exception as e:
        print(f"⚠️  Lỗi khi thu thập QTableWidget: {e}")
        return {}


def set_cell_text(cell, text):
    """
    Điền text vào ô và sao chép định dạng từ run đầu tiên để giữ lại font.
    Đây là phương pháp mạnh nhất để bảo toàn định dạng.
    """
    p = cell.paragraphs[0]
    
    # Lưu lại định dạng từ run đầu tiên (nếu có)
    original_run_font = None
    if p.runs:
        original_run_font = p.runs[0].font

    # Xóa nội dung cũ của đoạn văn
    p._p.clear_content()
    
    # Thêm run mới với text mới
    new_run = p.add_run(str(text))
    
    # Áp dụng lại định dạng font đã lưu
    if original_run_font:
        new_run.font.name = original_run_font.name
        new_run.font.size = original_run_font.size
        new_run.font.bold = original_run_font.bold
        new_run.font.italic = original_run_font.italic
        new_run.font.underline = original_run_font.underline
        new_run.font.color.rgb = original_run_font.color.rgb
        # Bạn có thể thêm các thuộc tính font khác ở đây nếu cần
        # ví dụ: new_run.font.all_caps = original_run_font.all_caps


def merge_table_data(document, table_data_dict):
    """
    Merge dữ liệu từ QTableWidget vào các bảng trong Word, bao gồm cả bảng con (nested).
    """
    try:
        from docx import Document
        print(f"\n📊 Bắt đầu merge dữ liệu QTableWidget vào Word tables (bao gồm cả bảng con)...")
        print(f"{'='*70}")

        if not table_data_dict:
            print("⚠️  Không có dữ liệu QTableWidget để merge")
            return

        def get_all_tables(doc_part, parent_path=""):
            """
            Đệ quy tìm tất cả các bảng và vị trí của chúng.
            """
            tables_with_paths = []
            if hasattr(doc_part, 'tables'):
                for i, table in enumerate(doc_part.tables):
                    current_path = f"{parent_path} > Bảng con {i+1}" if parent_path else f"Bảng chính {i+1}"
                    tables_with_paths.append((table, current_path))
                    for r, row in enumerate(table.rows):
                        for c, cell in enumerate(row.cells):
                            cell_path = f"{current_path} > Ô({r+1},{c+1})"
                            tables_with_paths.extend(get_all_tables(cell, cell_path))
            return tables_with_paths

        processed_widgets = {}
        total_merges = 0
        all_word_tables = get_all_tables(document)

        print(f"\n🔍 Tổng quan:")
        print(f"   - Số QTableWidget cần merge: {len(table_data_dict)}")
        print(f"   - Tổng số bảng (gồm cả bảng con) trong Word: {len(all_word_tables)}")
        print(f"   - Danh sách QTableWidget: {', '.join(k for k, v in table_data_dict.items() if v)}")

        for table_idx, (word_table, table_path) in enumerate(all_word_tables):
            print(f"\n{'─'*70}")
            print(f"🔍 Đang kiểm tra: {table_path} (bảng #{table_idx + 1} / {len(all_word_tables)})")
            print(f"   Kích thước: {len(word_table.rows)} hàng x {len(word_table.columns)} cột")

            checked_cells = set()
            for row_idx, row in enumerate(word_table.rows):
                for col_idx, cell in enumerate(row.cells):
                    cell_id = id(cell._element)
                    if cell_id in checked_cells:
                        continue
                    checked_cells.add(cell_id)

                    cell_text = ' '.join(cell.text.split()).strip()
                    if not cell_text:
                        continue

                    widget_name = None
                    if cell_text in table_data_dict:
                        widget_name = cell_text
                    else:
                        for name in table_data_dict:
                            if cell_text.lower() == name.lower():
                                widget_name = name
                                break
                    
                    if not widget_name:
                        continue

                    widget_data = table_data_dict[widget_name]
                    if not widget_data or (len(widget_data) > 0 and not widget_data[0]):
                        print(f"   ⚠️  Tìm thấy text '{widget_name}' tại ô ({row_idx+1}, {col_idx+1}) nhưng không có dữ liệu")
                        continue

                    print(f"\n   ✅ TÌM THẤY TEXT KHỚP '{widget_name}' tại ô ({row_idx+1}, {col_idx+1})")
                    data_rows, data_cols = len(widget_data), len(widget_data[0])
                    print(f"      Dữ liệu QTableWidget: {data_rows} hàng x {data_cols} cột")

                    available_cols = len(word_table.columns) - col_idx
                    cols_to_use = min(data_cols, available_cols)
                    
                    rows_needed = data_rows
                    available_rows = len(word_table.rows) - row_idx
                    if rows_needed > available_rows:
                        for _ in range(rows_needed - available_rows):
                            word_table.add_row()

                    for r, data_row in enumerate(widget_data):
                        for c in range(cols_to_use):
                            target_cell = word_table.cell(row_idx + r, col_idx + c)
                            # SỬ DỤNG HÀM MỚI NHẤT ĐỂ GIỮ LẠI ĐỊNH DẠNG
                            set_cell_text(target_cell, data_row[c])
                    
                    # Chỉnh font cho tất cả các ô vừa được điền dữ liệu
                    print(f"      🎨 Định dạng font 'Times New Roman' cho các ô vừa merge...")
                    for r_offset in range(data_rows):
                        for c_offset in range(cols_to_use):
                            cell_to_format = word_table.cell(row_idx + r_offset, col_idx + c_offset)
                            for paragraph in cell_to_format.paragraphs:
                                for run in paragraph.runs:
                                    run.font.name = 'Times New Roman'

                    if widget_name not in processed_widgets:
                        processed_widgets[widget_name] = []
                    processed_widgets[widget_name].append((table_path, row_idx + 1, col_idx + 1))
                    total_merges += 1

        print(f"\n{'='*70}\n📊 KẾT QUẢ MERGE QTABLEWIDGET:")
        if processed_widgets:
            for widget, locations in processed_widgets.items():
                for path, r, c in locations:
                    print(f"      • {widget} đã merge tại {path}, ô ({r}, {c})")
        
        unprocessed = [name for name, data in table_data_dict.items() if data and name not in processed_widgets]
        if unprocessed:
            print(f"\n   ⚠️  Các QTableWidget có dữ liệu nhưng KHÔNG tìm thấy TEXT KHỚP: {', '.join(unprocessed)}")

    except Exception as e:
        print(f"⚠️  Lỗi khi merge table data: {e}")
        import traceback
        traceback.print_exc()


def execute_mail_merge(main_window, form_template_path, output_path, form_name):
    """Thực hiện mail merge dữ liệu từ form vào file Word template"""
    try:
        print(f"\n{'='*70}\n📝 BẮT ĐẦU MAIL MERGE: {form_name}\n{'='*70}")

        # PHẦN 1: QLineEdit và QTextEdit
        du_lieu_lineedit = thu_thap_qlineedit(main_window, flatten_json=True)
        du_lieu_textedit = thu_thap_qtextedit(main_window, flatten_json=True)
        du_lieu_dict = {item[0]: item[1] for item in du_lieu_lineedit + du_lieu_textedit}

        for key, value in list(du_lieu_dict.items()):
            if value and isinstance(value, str) and (value.startswith('{') or value.startswith('[')):
                try:
                    json_data = json.loads(value)
                    flattened = flatten_json_for_mailmerge(json_data)
                    for flat_key, flat_value in flattened.items():
                        du_lieu_dict[f"{key}_{flat_key}"] = flat_value
                except json.JSONDecodeError:
                    continue
        
        with MailMerge(form_template_path) as document:
            merge_fields = document.get_merge_fields()
            du_lieu_merge = {field: du_lieu_dict.get(field, "") for field in merge_fields}
            document.merge(**du_lieu_merge)
            temp_output = output_path.replace('.docx', '_temp.docx')
            document.write(temp_output)

        # PHẦN 2: QTableWidget
        table_data = thu_thap_qtablewidget(main_window)
        if table_data:
            from docx import Document
            doc = Document(temp_output)
            merge_table_data(doc, table_data)
            doc.save(temp_output)
        
        # PHẦN 3: Hoàn tất
        if os.path.exists(output_path):
            os.remove(output_path)
        os.rename(temp_output, output_path)
        
        print(f"\n✅ HOÀN THÀNH MAIL MERGE - {form_name}\n{'='*70}")
        return True

    except Exception as e:
        print(f"⚠️  Lỗi khi thực hiện mail merge: {e}")
        import traceback
        traceback.print_exc()
        return False