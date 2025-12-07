"""
Module để tải và quản lý các file Form (.docx) từ Google Drive
"""

import os
import io
from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload

# Đường dẫn file credentials (dùng chung với LayDulieubandau.py)
JSON_CREDENTIALS = os.path.join(os.path.dirname(__file__), 'nhaplieuapihienportal.json')

# Cache toàn cục cho forms
_FORM_CACHE = {
    "loaded": False,
    "folder_id": None,
    "files": [],  # List of dicts: [{"name": "...", "id": "...", "path": "..."}, ...]
    "cache_dir": os.path.join(os.path.dirname(__file__), "FormCache")
}

def get_drive_service():
    """Tạo Google Drive service

    Returns:
        Google Drive API service object
    """
    try:
        # Kiểm tra credentials
        if not os.path.exists(JSON_CREDENTIALS):
            print(f"❌ Lỗi: Không tìm thấy file {JSON_CREDENTIALS}")
            raise FileNotFoundError(JSON_CREDENTIALS)

        # Thiết lập phạm vi
        scope = [
            'https://www.googleapis.com/auth/drive.readonly'
        ]

        # Xác thực
        credentials = Credentials.from_service_account_file(JSON_CREDENTIALS, scopes=scope)
        service = build('drive', 'v3', credentials=credentials)

        return service

    except Exception as e:
        print(f"❌ Lỗi khi tạo Drive service: {e}")
        return None

def get_formlist_folder_id():
    """Đọc ID thư mục Google Drive từ ô A1 của sheet FormList

    Returns:
        str: Folder ID hoặc None nếu không tìm thấy
    """
    try:
        from LayDulieubandau import get_sheet_data

        # Lấy dữ liệu từ sheet FormList
        formlist_data = get_sheet_data('FormList')

        if not formlist_data or len(formlist_data) < 1:
            print("⚠️  Sheet FormList trống hoặc không tồn tại")
            return None

        # Lấy ô A1 (row 0, col 0)
        folder_id = str(formlist_data[0][0]).strip() if len(formlist_data[0]) > 0 else None

        if folder_id:
            print(f"✅ Đã lấy Folder ID từ FormList!A1: {folder_id}")
        else:
            print("⚠️  Ô A1 của FormList trống")

        return folder_id

    except Exception as e:
        print(f"❌ Lỗi khi đọc FormList!A1: {e}")
        return None

def download_docx_files_from_folder(folder_id: str, cache_dir: str) -> list:
    """Tải tất cả file .docx từ thư mục Google Drive về cache

    Args:
        folder_id: ID thư mục Google Drive
        cache_dir: Thư mục lưu cache

    Returns:
        list of dicts: [{"name": "...", "id": "...", "path": "..."}, ...]
    """
    try:
        print(f"\n📥 Đang tải file .docx từ thư mục Drive: {folder_id}")

        # Tạo Drive service
        service = get_drive_service()
        if not service:
            return []

        # Tạo thư mục cache nếu chưa tồn tại
        os.makedirs(cache_dir, exist_ok=True)

        # Tìm tất cả file .docx trong thư mục
        query = f"'{folder_id}' in parents and mimeType='application/vnd.openxmlformats-officedocument.wordprocessingml.document' and trashed=false"

        results = service.files().list(
            q=query,
            fields="files(id, name)"
        ).execute()

        files = results.get('files', [])

        if not files:
            print("⚠️  Không tìm thấy file .docx nào trong thư mục")
            return []

        print(f"✅ Tìm thấy {len(files)} file .docx")

        # Download từng file
        downloaded_files = []

        for idx, file in enumerate(files, start=1):
            try:
                file_name = file['name']
                file_id = file['id']
                file_path = os.path.join(cache_dir, file_name)

                print(f"   [{idx}/{len(files)}] Đang tải: {file_name}")

                # Download file
                request = service.files().get_media(fileId=file_id)
                fh = io.BytesIO()
                downloader = MediaIoBaseDownload(fh, request)

                done = False
                while not done:
                    status, done = downloader.next_chunk()

                # Lưu file
                with open(file_path, 'wb') as f:
                    f.write(fh.getvalue())

                downloaded_files.append({
                    "name": file_name,
                    "id": file_id,
                    "path": file_path
                })

                print(f"      ✓ Đã lưu: {file_path}")

            except Exception as e:
                print(f"      ⚠️  Lỗi khi tải file '{file_name}': {e}")
                continue

        print(f"✅ Đã tải thành công {len(downloaded_files)}/{len(files)} file")
        return downloaded_files

    except Exception as e:
        print(f"❌ Lỗi khi tải file từ Drive: {e}")
        import traceback
        traceback.print_exc()
        return []

def load_forms_to_cache(force: bool = False):
    """Tải tất cả file Form (.docx) từ Google Drive về cache

    Args:
        force: Nếu True, tải lại ngay cả khi đã có cache

    Returns:
        list of dicts: Danh sách các file đã tải
    """
    global _FORM_CACHE

    if _FORM_CACHE.get("loaded") and not force:
        print("ℹ️  Form cache đã được tải trước đó")
        return _FORM_CACHE.get("files", [])

    print("\n" + "="*70)
    print("📋 BẮT ĐẦU TẢI FILE FORM TỪ GOOGLE DRIVE")
    print("="*70)

    # Bước 1: Lấy Folder ID từ FormList!A1
    folder_id = get_formlist_folder_id()

    if not folder_id:
        print("❌ Không thể lấy Folder ID từ FormList!A1")
        print("   Vui lòng kiểm tra:")
        print("   1. Sheet 'FormList' có tồn tại không")
        print("   2. Ô A1 có chứa Folder ID của Google Drive không")
        _FORM_CACHE["loaded"] = True
        _FORM_CACHE["files"] = []
        return []

    # Bước 2: Tải file từ Drive về cache
    cache_dir = _FORM_CACHE["cache_dir"]
    files = download_docx_files_from_folder(folder_id, cache_dir)

    # Lưu vào cache
    _FORM_CACHE["folder_id"] = folder_id
    _FORM_CACHE["files"] = files
    _FORM_CACHE["loaded"] = True

    print(f"\n✅ Hoàn tất tải Form cache: {len(files)} file")
    print("="*70)

    return files

def get_form_files():
    """Lấy danh sách các file Form đã tải

    Returns:
        list of dicts: [{"name": "...", "id": "...", "path": "..."}, ...]
    """
    load_forms_to_cache()
    return _FORM_CACHE.get("files", [])

def get_form_file_names():
    """Lấy danh sách tên các file Form

    Returns:
        list of str: Danh sách tên file
    """
    files = get_form_files()
    return [f["name"] for f in files]

def get_form_file_path(file_name: str) -> str:
    """Lấy đường dẫn đầy đủ của file Form theo tên

    Args:
        file_name: Tên file

    Returns:
        str: Đường dẫn file hoặc None nếu không tìm thấy
    """
    files = get_form_files()
    for f in files:
        if f["name"] == file_name:
            return f["path"]
    return None

if __name__ == "__main__":
    # Test module
    print("🧪 TEST MODULE LOADFORM")
    print("="*70)

    # Test 1: Lấy Folder ID
    folder_id = get_formlist_folder_id()
    print(f"\nFolder ID: {folder_id}")

    # Test 2: Tải file
    files = load_forms_to_cache()
    print(f"\nĐã tải {len(files)} file:")
    for f in files:
        print(f"   • {f['name']}")

    # Test 3: Lấy danh sách tên file
    file_names = get_form_file_names()
    print(f"\nDanh sách tên file ({len(file_names)}):")
    for name in file_names:
        print(f"   • {name}")


def load_data_to_active_frame(main_window):
    """Load dữ liệu từ file Excel vào QFrame đang active của QTabWidget TabAll

    Args:
        main_window: Instance của MainWindow
    """
    try:
        from PyQt6.QtWidgets import QFileDialog, QMessageBox, QTabWidget, QFrame, QLineEdit, QTextEdit, QTableWidget, QLabel
        import pandas as pd
        import os

        print("\n" + "="*70)
        print("📂 BẮT ĐẦU LOAD DỮ LIỆU VÀO QFRAME ĐANG ACTIVE")
        print("="*70)

        # Tìm QTabWidget TabAll
        tab_all = main_window.findChild(QTabWidget, 'TabAll')
        if not tab_all:
            QMessageBox.warning(
                main_window,
                "Lỗi",
                "Không tìm thấy QTabWidget 'TabAll' trong UI!"
            )
            print("❌ Không tìm thấy QTabWidget 'TabAll'")
            return

        # Lấy tab đang được chọn
        current_index = tab_all.currentIndex()
        current_tab_widget = tab_all.currentWidget()

        if not current_tab_widget:
            QMessageBox.warning(
                main_window,
                "Lỗi",
                "Không có tab nào đang được chọn!"
            )
            print("❌ Không có tab nào đang active")
            return

        current_tab_name = tab_all.tabText(current_index)
        print(f"📑 Tab đang active: [{current_index}] '{current_tab_name}'")

        # Tìm QFrame trong tab đang active
        active_frame = None
        frames_in_tab = current_tab_widget.findChildren(QFrame)

        print(f"🔍 Tìm thấy {len(frames_in_tab)} QFrame trong tab '{current_tab_name}'")

        # Lấy QFrame đầu tiên có tên (thường chỉ có 1 QFrame chính trong mỗi tab)
        for frame in frames_in_tab:
            if frame.objectName():
                active_frame = frame
                print(f"✓ QFrame đang active: {frame.objectName()}")
                break

        if not active_frame:
            QMessageBox.warning(
                main_window,
                "Lỗi",
                f"Không tìm thấy QFrame nào trong tab '{current_tab_name}'!"
            )
            print(f"❌ Không có QFrame nào trong tab '{current_tab_name}'")
            return

        frame_name = active_frame.objectName()

        # BƯỚC 1: CLEAR toàn bộ dữ liệu trong QFrame đang active
        print(f"\n🗑️  BƯỚC 1: Clear dữ liệu trong QFrame '{frame_name}'")
        print("-" * 70)

        # Clear QLineEdit và đảm bảo chúng có thể chỉnh sửa
        lineEdits = active_frame.findChildren(QLineEdit)
        for widget in lineEdits:
            widget.clear()
            widget.setEnabled(True)
            widget.setReadOnly(False)
        print(f"   ✓ Đã clear {len(lineEdits)} QLineEdit")

        # Clear QTextEdit và đảm bảo chúng có thể chỉnh sửa
        from PyQt6.QtCore import Qt
        from PyQt6.QtWidgets import QAbstractItemView, QTableWidgetItem

        textEdits = active_frame.findChildren(QTextEdit)
        for widget in textEdits:
            widget.clear()
            widget.setEnabled(True)
            widget.setReadOnly(False)
            widget.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
            widget.setStyleSheet("")  # Clear any stylesheet that might make it look disabled
        print(f"   ✓ Đã clear {len(textEdits)} QTextEdit và active toàn bộ")

        # Clear QTableWidget và đảm bảo chúng có thể chỉnh sửa
        tableWidgets = active_frame.findChildren(QTableWidget)

        # Khởi tạo biến mặc định để tránh UnboundLocalError
        original_row_count = 0
        original_col_count = 0

        for widget in tableWidgets:
            # Lưu số dòng và số cột hiện tại (mặc định của form)
            original_row_count = widget.rowCount()
            original_col_count = widget.columnCount()

            # Clear toàn bộ dữ liệu
            widget.clearContents()

            # Khôi phục lại số dòng như ban đầu (nếu bị thay đổi)
            widget.setRowCount(original_row_count)
            widget.setColumnCount(original_col_count)

            # Enable và set properties
            widget.setEnabled(True)
            widget.setEditTriggers(QAbstractItemView.EditTrigger.AllEditTriggers)
            widget.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
            widget.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
            widget.setStyleSheet("")  # Clear any stylesheet that might make it look disabled

            # Đảm bảo tất cả các cells đều có thể chỉnh sửa
            for row in range(original_row_count):
                for col in range(original_col_count):
                    item = widget.item(row, col)
                    if item is None:
                        item = QTableWidgetItem("")
                        widget.setItem(row, col, item)
                    item.setFlags(Qt.ItemFlag.ItemIsSelectable | 
                                 Qt.ItemFlag.ItemIsEnabled | 
                                 Qt.ItemFlag.ItemIsEditable)

        if len(tableWidgets) > 0:
            print(f"   ✓ Đã clear {len(tableWidgets)} QTableWidget và active toàn bộ (giữ nguyên {original_row_count} dòng x {original_col_count} cột)")
        else:
            print(f"   ○ Không có QTableWidget nào trong QFrame này")

        # BƯỚC 2: Chọn file Excel
        print(f"\n📁 BƯỚC 2: Chọn file Excel")
        print("-" * 70)

        excel_path, _ = QFileDialog.getOpenFileName(
            main_window,
            "Chọn file Excel",
            "",
            "Excel Files (*.xlsx *.xls);;All Files (*)"
        )

        if not excel_path:
            print("📝 Người dùng hủy chọn file")
            return

        print(f"✓ File được chọn: {os.path.basename(excel_path)}")

        # BƯỚC 3: Cập nhật Label có tên bắt đầu là "Data_"
        print(f"\n🏷️  BƯỚC 3: Cập nhật Label 'Data_...'")
        print("-" * 70)

        # Tìm trong QWidget active (current_tab_widget), KHÔNG phải trong QFrame
        all_labels_in_tab = current_tab_widget.findChildren(QLabel)
        data_labels = [label for label in all_labels_in_tab 
                      if label.objectName() and label.objectName().startswith('Data_')]

        print(f"   🔍 Tổng số QLabel trong QWidget active: {len(all_labels_in_tab)}")
        print(f"   🔍 Số Label có tên bắt đầu 'Data_': {len(data_labels)}")

        if data_labels:
            for label in data_labels:
                label_name = label.objectName()
                label.setText(excel_path)
                print(f"   ✓ Đã cập nhật {label_name}")
                print(f"      Path: {excel_path}")
                # Verify
                actual_text = label.text()
                if actual_text == excel_path:
                    print(f"      ✅ Verified: Label đã được cập nhật thành công")
                else:
                    print(f"      ⚠️  Warning: Label text = '{actual_text[:50]}...'")
        else:
            print(f"   ⚠️  Không tìm thấy Label nào có tên bắt đầu là 'Data_'")
            print(f"   💡 Gợi ý: Kiểm tra tên Label trong UI file")
            # List 5 label đầu tiên để debug
            if all_labels_in_tab:
                print(f"   📋 5 Label đầu tiên trong tab:")
                for i, lbl in enumerate(all_labels_in_tab[:5]):
                    lbl_name = lbl.objectName() or "(no name)"
                    print(f"      {i+1}. {lbl_name}")

        # BƯỚC 4: Đọc và điền dữ liệu từ Excel
        print(f"\n📊 BƯỚC 4: Đọc và điền dữ liệu từ Excel")
        print("-" * 70)

        # Đọc tất cả các sheet
        excel_file = pd.ExcelFile(excel_path)
        available_sheets = excel_file.sheet_names
        print(f"   📋 Tìm thấy {len(available_sheets)} sheets: {', '.join(available_sheets)}")

        # Tạo dictionary để map tên widget -> widget object
        lineedit_dict = {widget.objectName(): widget for widget in lineEdits}
        textedit_dict = {widget.objectName(): widget for widget in textEdits}
        table_dict = {widget.objectName(): widget for widget in tableWidgets}

        print(f"\n   📝 Widget inventory trong QFrame:")
        print(f"      • QLineEdit: {len(lineedit_dict)}")
        print(f"      • QTextEdit: {len(textedit_dict)}")
        print(f"      • QTableWidget: {len(table_dict)}")

        filled_lineedit_count = 0
        filled_textedit_count = 0
        filled_table_count = 0
        total_table_cells = 0

        # ===== PHẦN A: XỬ LÝ QLINEEDIT VÀ QTEXTEDIT =====
        print(f"\n   📄 PHẦN A: Xử lý QLineEdit và QTextEdit")
        print(f"   {'-'*66}")

        # Dictionary để lưu tất cả field data từ các sheet
        field_data = {}

        # Duyệt qua từng sheet để thu thập dữ liệu cho QLineEdit và QTextEdit
        for sheet_name in available_sheets:
            # Bỏ qua các sheet có tên trùng với QTableWidget (sẽ xử lý riêng)
            if sheet_name in table_dict:
                continue

            print(f"\n      📄 Sheet: '{sheet_name}'")

            try:
                # Đọc sheet (không có header)
                df = pd.read_excel(excel_path, sheet_name=sheet_name, header=None)

                if df.empty or len(df.columns) < 2:
                    print(f"         ⚠️  Sheet trống hoặc không đủ 2 cột, bỏ qua")
                    continue

                print(f"         ✓ Đọc được {len(df)} dòng x {len(df.columns)} cột")

                # Duyệt qua từng dòng
                for idx, row in df.iterrows():
                    # Lấy giá trị cột 1 (tên field) và cột 2 (giá trị)
                    field_name = str(row[0]).strip() if pd.notna(row[0]) else ""
                    field_value = str(row[1]).strip() if pd.notna(row[1]) and len(row) > 1 else ""

                    if not field_name:
                        continue

                    # Lưu vào dictionary (ưu tiên giá trị không rỗng)
                    if field_name not in field_data or field_value:
                        field_data[field_name] = field_value

            except Exception as e:
                print(f"         ❌ Lỗi: {e}")
                continue

        print(f"\n      📊 Tổng số field tìm thấy: {len(field_data)}")

        # Điền dữ liệu vào QLineEdit
        print(f"\n      📝 Điền QLineEdit:")
        for field_name, field_value in field_data.items():
            if field_name in lineedit_dict:
                widget = lineedit_dict[field_name]
                widget.setText(field_value)
                filled_lineedit_count += 1

                if field_value:
                    preview = field_value[:40] + "..." if len(field_value) > 40 else field_value
                    print(f"         ✓ {field_name} = '{preview}'")

        # Điền dữ liệu vào QTextEdit
        print(f"\n      📝 Điền QTextEdit:")
        for field_name, field_value in field_data.items():
            if field_name in textedit_dict:
                widget = textedit_dict[field_name]
                widget.setPlainText(field_value)
                filled_textedit_count += 1

                if field_value:
                    preview = field_value[:40] + "..." if len(field_value) > 40 else field_value
                    print(f"         ✓ {field_name} = '{preview}'")

        print(f"\n      ✅ Kết quả Phần A:")
        print(f"         • QLineEdit: {filled_lineedit_count}/{len(lineedit_dict)}")
        print(f"         • QTextEdit: {filled_textedit_count}/{len(textedit_dict)}")

        # ===== PHẦN B: XỬ LÝ QTABLEWIDGET =====
        print(f"\n   📊 PHẦN B: Xử lý QTableWidget")
        print(f"   {'-'*66}")

        if not table_dict:
            print(f"      ○ Không có QTableWidget nào trong QFrame này")
        else:
            for table_name, table_widget in table_dict.items():
                print(f"\n      📋 Bảng: '{table_name}'")
                print(f"         Kích thước: {table_widget.rowCount()} dòng x {table_widget.columnCount()} cột")

                # Tìm sheet có tên trùng với tên bảng (không phân biệt hoa thường)
                matching_sheet = None
                for sheet_name in available_sheets:
                    if sheet_name.strip().upper() == table_name.strip().upper():
                        matching_sheet = sheet_name
                        break

                if not matching_sheet:
                    print(f"         ⚠️  Không tìm thấy sheet trùng tên")
                    continue

                print(f"         ✓ Tìm thấy sheet: '{matching_sheet}'")

                try:
                    # Đọc dữ liệu từ A2 (skiprows=1 để bỏ dòng đầu)
                    df = pd.read_excel(excel_path, sheet_name=matching_sheet, header=None, skiprows=1)

                    if df.empty:
                        print(f"         ⚠️  Sheet không có dữ liệu sau dòng 1")
                        continue

                    data_rows = len(df)
                    data_cols = len(df.columns)
                    table_rows = table_widget.rowCount()
                    table_cols = table_widget.columnCount()

                    print(f"         📊 Dữ liệu Excel: {data_rows} dòng x {data_cols} cột")

                    # Xác định số dòng và cột cần điền
                    rows_to_fill = min(data_rows, table_rows)
                    cols_to_fill = min(data_cols, table_cols)

                    print(f"         🔄 Sẽ điền: {rows_to_fill} dòng x {cols_to_fill} cột")

                    # Điền dữ liệu từng ô
                    cells_filled = 0
                    for row_idx in range(rows_to_fill):
                        for col_idx in range(cols_to_fill):
                            try:
                                value = df.iloc[row_idx, col_idx]

                                # Chuyển đổi giá trị
                                if pd.isna(value):
                                    value_str = ""
                                else:
                                    value_str = str(value).strip()

                                # Tạo hoặc lấy item
                                item = table_widget.item(row_idx, col_idx)
                                if item is None:
                                    item = QTableWidgetItem(value_str)
                                    table_widget.setItem(row_idx, col_idx, item)
                                else:
                                    item.setText(value_str)

                                # Đảm bảo item có thể edit
                                item.setFlags(Qt.ItemFlag.ItemIsSelectable | 
                                             Qt.ItemFlag.ItemIsEnabled | 
                                             Qt.ItemFlag.ItemIsEditable)

                                if value_str:
                                    cells_filled += 1

                            except Exception as cell_error:
                                print(f"            ⚠️  Lỗi ô [{row_idx},{col_idx}]: {cell_error}")
                                continue

                    filled_table_count += 1
                    total_table_cells += cells_filled

                    print(f"         ✅ Đã điền {cells_filled} ô có dữ liệu")

                    # Thông báo nếu dữ liệu nhiều hơn
                    if data_rows > table_rows or data_cols > table_cols:
                        print(f"         ℹ️  Dữ liệu lớn hơn bảng:")
                        if data_rows > table_rows:
                            print(f"            • Bỏ qua {data_rows - table_rows} dòng thừa")
                        if data_cols > table_cols:
                            print(f"            • Bỏ qua {data_cols - table_cols} cột thừa")

                    # Thông báo nếu dữ liệu ít hơn
                    if data_rows < table_rows or data_cols < table_cols:
                        print(f"         ℹ️  Dữ liệu nhỏ hơn bảng:")
                        if data_rows < table_rows:
                            print(f"            • {table_rows - data_rows} dòng cuối để trống")
                        if data_cols < table_cols:
                            print(f"            • {table_cols - data_cols} cột cuối để trống")

                except Exception as e:
                    print(f"         ❌ Lỗi: {e}")
                    import traceback
                    traceback.print_exc()
                    continue

            print(f"\n      ✅ Kết quả Phần B:")
            print(f"         • QTableWidget: {filled_table_count}/{len(table_dict)}")
            print(f"         • Tổng ô điền: {total_table_cells}")

        print(f"\n✅ HOÀN THÀNH LOAD DỮ LIỆU")
        print(f"   • QFrame: {frame_name}")
        print(f"   • File: {os.path.basename(excel_path)}")
        print(f"   • QLineEdit: {filled_lineedit_count}/{len(lineedit_dict)}")
        print(f"   • QTextEdit: {filled_textedit_count}/{len(textedit_dict)}")
        print(f"   • QTableWidget: {filled_table_count}/{len(table_dict)} ({total_table_cells} ô)")
        print("="*70)

    except Exception as e:
        print(f"⚠️  Lỗi khi load dữ liệu: {e}")
        import traceback
        traceback.print_exc()
        QMessageBox.critical(
            main_window,
            "Lỗi",
            f"Không thể load dữ liệu:\n{str(e)}\n\n"
            f"Chi tiết xem trong console."
        )