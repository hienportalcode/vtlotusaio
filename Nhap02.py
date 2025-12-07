import sys
import os

import re
import pandas as pd
import json

import uuid
from datetime import datetime
from PyQt6.QtWidgets import QApplication, QMainWindow, QFileDialog, QMessageBox, QLineEdit, QTextEdit, QPlainTextEdit, \
    QStyledItemDelegate
from PyQt6 import uic
from PyQt6.QtGui import QRegularExpressionValidator, QDrag
from PyQt6.QtCore import QRegularExpression, Qt, QEvent, QObject, QMimeData, QByteArray, QThread, pyqtSignal
from LayDulieubandau import (
    load_initial_data, get_doclist
)

from XulybangGemini import process_with_geminitool
import MailMerge as MailMergeModule
import MenuPhai
import TaskFile
import TaskTienich
import TaskXulyPdf

# Import PyMuPDF với error handling
try:
    import fitz  # PyMuPDF
    HAS_PYMUPDF = True
except ImportError:
    HAS_PYMUPDF = False
    print("⚠️  PyMuPDF chưa được cài đặt. Một số tính năng đếm trang PDF sẽ không khả dụng.")
    print("   Cài đặt bằng: pip install PyMuPDF")


class GeminiWorkerThread(QThread):
    """Worker thread để xử lý Gemini bất đồng bộ"""

    # Signals để giao tiếp với main thread
    progress_update = pyqtSignal(str)  # Cập nhật trạng thái/tiến trình
    processing_complete = pyqtSignal(dict)  # Kết quả xử lý thành công
    processing_error = pyqtSignal(str)  # Thông báo lỗi

    def __init__(self, parent_window, file_path):
        super().__init__()
        self.parent_window = parent_window
        self.file_path = file_path

    def run(self):
        """Method chạy trong thread riêng - chứa logic xử lý Gemini"""
        try:
            self.progress_update.emit("Bắt đầu xử lý PDF...")

            print("\n" + "="*70)
            print("🚀 BẮT ĐẦU XỬ LÝ PDF - CHỈ GEMINI LẦN 1 (Lần 2 tạm ngưng)")
            print("="*70)
            print(f"📄 File: {self.file_path}")

            # ===== GEMINI LẦN 1: OCR + DỊCH + DOCLIST =====
            self.progress_update.emit("Đang OCR và dịch với Gemini...")
            result_call_1 = self.parent_window._gemini_call_1_ocr_translate_doclist(self.file_path)

            if not result_call_1.get('success'):
                error_msg = result_call_1.get('error', 'Không rõ lỗi')
                self.processing_error.emit(
                    "Không thể hoàn thành OCR + Dịch + DocList!\n\n"
                    "Vui lòng kiểm tra:\n"
                    "1. API key Gemini\n"
                    "2. File PDF có đọc được\n"
                    "3. Kết nối internet\n\n"
                    f"Chi tiết lỗi: {error_msg}"
                )
                return

            # Lưu doclist_results vào parent_window để dùng sau
            self.parent_window.doclist_results = result_call_1.get('doclist_results', [])

            excel_path = result_call_1.get('doclist_excel_path', 'N/A')
            print(f"\n✅ Đã lưu Excel OCR/Translation: {excel_path}")

            self.progress_update.emit("Hoàn thành xử lý!")

            # Emit kết quả thành công
            self.processing_complete.emit({
                'success': True,
                'excel_path': excel_path,
                'doclist_count': len(result_call_1.get('doclist_results', [])),
                'vietnamese_pages': result_call_1.get('vietnamese_pages'),
                'english_pages': result_call_1.get('english_pages')
            })

        except Exception as e:
            error_msg = f"Có lỗi xảy ra:\n{str(e)}\n\nXem chi tiết trong console."
            print(f"⚠️  Lỗi khi xử lý Gemini: {e}")
            import traceback
            traceback.print_exc()
            self.processing_error.emit(error_msg)


class TextWidgetDragDropFilter(QObject):
    """Event filter để xử lý drag & drop cho text widgets bằng chuột trái"""

    def __init__(self, parent_window):
        super().__init__(parent_window)
        self.parent_window = parent_window
        self.drag_source_widget = None
        self.drag_start_pos = None

    def eventFilter(self, obj, event):
        """Xử lý các sự kiện drag & drop"""
        # Chỉ xử lý QLineEdit, QTextEdit, QPlainTextEdit
        if not isinstance(obj, (QLineEdit, QTextEdit, QPlainTextEdit)):
            return False

        # Bắt đầu drag với chuột trái + Ctrl
        if event.type() == QEvent.Type.MouseButtonPress:
            if event.button() == Qt.MouseButton.LeftButton:
                # Kiểm tra Ctrl được giữ
                if event.modifiers() & Qt.KeyboardModifier.ControlModifier:
                    self.drag_start_pos = event.pos()
                    self.drag_source_widget = obj
                    print(f"🖱️  Chuẩn bị kéo từ: {obj.objectName()}")
                    return False  # Cho phép event tiếp tục

        elif event.type() == QEvent.Type.MouseMove:
            if self.drag_start_pos and self.drag_source_widget == obj:
                if event.buttons() & Qt.MouseButton.LeftButton:
                    # Kiểm tra xem đã di chuyển đủ xa chưa
                    if (event.pos() - self.drag_start_pos).manhattanLength() >= 15:
                        self.start_drag(obj)
                        self.drag_start_pos = None
                        return True

        elif event.type() == QEvent.Type.DragEnter:
            if event.mimeData().hasFormat('application/x-widget-swap'):
                event.acceptProposedAction()
                # Highlight widget khi drag over
                obj.setProperty('original_style', obj.styleSheet())
                obj.setStyleSheet(obj.styleSheet() + "; border: 3px solid blue; background-color: lightyellow;")
                print(f"📥 Hover vào: {obj.objectName()}")
                return True

        elif event.type() == QEvent.Type.DragLeave:
            # Khôi phục style khi drag leave
            original = obj.property('original_style')
            if original is not None:
                obj.setStyleSheet(original)
            return True

        elif event.type() == QEvent.Type.Drop:
            if event.mimeData().hasFormat('application/x-widget-swap'):
                self.handle_drop(obj, event)
                # Khôi phục style
                original = obj.property('original_style')
                if original is not None:
                    obj.setStyleSheet(original)
                return True

        return False

    def start_drag(self, widget):
        """Bắt đầu thao tác drag"""
        # Lấy text từ widget
        if isinstance(widget, QLineEdit):
            text = widget.text()
        else:
            text = widget.toPlainText()

        if not text:
            print("⚠️  Ô trống, không thể kéo")
            return

        # Tạo mime data
        mime_data = QMimeData()
        mime_data.setText(text)
        mime_data.setData('application/x-widget-swap', QByteArray(widget.objectName().encode()))

        # Tạo drag object
        drag = QDrag(widget)
        drag.setMimeData(mime_data)

        # Lưu style gốc và thay đổi style khi drag
        widget.setProperty('original_style', widget.styleSheet())
        widget.setStyleSheet(widget.styleSheet() + "; background-color: lightblue; border: 2px dashed red;")

        text_preview = text[:50] + "..." if len(text) > 50 else text
        print(f"🔄 Đang kéo từ [{widget.objectName()}]: '{text_preview}'")

        # Thực hiện drag
        result = drag.exec(Qt.DropAction.MoveAction)

        # Khôi phục style
        original = widget.property('original_style')
        if original is not None:
            widget.setStyleSheet(original)

        self.drag_source_widget = None
        self.drag_start_pos = None

    def handle_drop(self, target_widget, event):
        """Xử lý khi drop vào widget đích"""
        try:
            source_name_bytes = event.mimeData().data('application/x-widget-swap')
            if not source_name_bytes:
                return

            source_name = source_name_bytes.data().decode()

            # Tìm widget nguồn - tìm trong tất cả các loại widget
            source_widget = None
            for widget_type in [QLineEdit, QTextEdit, QPlainTextEdit]:
                source_widget = self.parent_window.findChild(widget_type, source_name)
                if source_widget:
                    break

            if not source_widget or source_widget == target_widget:
                print(f"⚠️  Không tìm thấy widget nguồn: {source_name}")
                return

            # Lấy text từ cả 2 widget
            if isinstance(source_widget, QLineEdit):
                source_text = source_widget.text()
            else:
                source_text = source_widget.toPlainText()

            if isinstance(target_widget, QLineEdit):
                target_text = target_widget.text()
            else:
                target_text = target_widget.toPlainText()

            # Đổi chỗ
            if isinstance(source_widget, QLineEdit):
                source_widget.setText(target_text)
            else:
                source_widget.setPlainText(target_text)

            if isinstance(target_widget, QLineEdit):
                target_widget.setText(source_text)
            else:
                target_widget.setPlainText(source_text)

            source_preview = source_text[:30] + "..." if len(source_text) > 30 else source_text
            target_preview = target_text[:30] + "..." if len(target_text) > 30 else target_text

            print(f"✅ Đã đổi chỗ thành công:")
            print(f"   [{source_name}]: '{source_preview}'")
            print(f"   ↕")
            print(f"   [{target_widget.objectName()}]: '{target_preview}'")

            event.acceptProposedAction()

        except Exception as e:
            print(f"⚠️  Lỗi khi xử lý drop: {e}")
            import traceback
            traceback.print_exc()



class CustomTableDelegate(QStyledItemDelegate):
    """Custom delegate để xử lý context menu trong edit mode"""

    def __init__(self, parent_window, column_filter=None):
        super().__init__(parent_window)
        self.parent_window = parent_window
        self.column_filter = column_filter if column_filter else []

    def createEditor(self, parent, option, index):
        """Tạo editor và cài đặt event filter"""
        editor = super().createEditor(parent, option, index)
        if editor and isinstance(editor, QLineEdit):
            # Vô hiệu hóa context menu mặc định
            editor.setContextMenuPolicy(Qt.ContextMenuPolicy.NoContextMenu)
            # Cài đặt event filter để bắt chuột phải
            editor.installEventFilter(self)
            # Lưu thông tin index để dùng sau
            editor.setProperty('cell_index', index)
        return editor

    def eventFilter(self, obj, event):
        """Bắt sự kiện chuột phải trên editor"""
        if isinstance(obj, QLineEdit) and event.type() == QEvent.Type.ContextMenu:
            # Lấy thông tin cell
            index = obj.property('cell_index')
            if index and index.isValid():
                col = index.column()
                # Chỉ xử lý nếu thuộc cột được phép
                if not self.column_filter or col in self.column_filter:
                    row = index.row()
                    # Lấy table widget từ parent
                    table_widget = None
                    parent = obj.parent()
                    while parent:
                        if hasattr(parent, 'objectName'):
                            name = parent.objectName()
                            if 'HB_xeploai' in name:
                                table_widget = parent
                                break
                        parent = parent.parent()

                    if table_widget:
                        # Hiển thị menu tùy chỉnh
                        position = obj.mapTo(table_widget.viewport(), event.pos())
                        self.parent_window.show_xeploai_menu(position, table_widget)
                        return True

        return super().eventFilter(obj, event)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        # Load file UI từ cùng thư mục
        # Xử lý đường dẫn cho cả development và PyInstaller
        if getattr(sys, 'frozen', False):
            # Chạy từ file .exe
            application_path = sys._MEIPASS
        else:
            # Chạy từ script Python
            application_path = os.path.dirname(os.path.abspath(__file__))

        ui_path = os.path.join(application_path, 'VTLotusAIO.ui')
        uic.loadUi(ui_path, self)

        # Tích hợp DsPdfTable để hỗ trợ drag & drop PDF
        print("\n🔧 Đang tích hợp DsPdfTable...")
        try:
            # Lưu tham chiếu đến widget cũ
            old_dspdf = self.DsPdf
            parent_widget = old_dspdf.parent()

            # Tạo DsPdfTable mới với cùng geometry
            new_dspdf = TaskXulyPdf.DsPdfTable(parent_widget)
            new_dspdf.setGeometry(old_dspdf.geometry())
            new_dspdf.setObjectName('DsPdf')

            # Copy số dòng nếu có
            if old_dspdf.rowCount() > 0:
                new_dspdf.setRowCount(old_dspdf.rowCount())

            # Thay thế widget
            self.DsPdf = new_dspdf
            old_dspdf.hide()
            new_dspdf.show()

            print("✅ Đã tích hợp DsPdfTable - hỗ trợ drag & drop file PDF")
        except Exception as e:
            print(f"⚠️  Lỗi khi tích hợp DsPdfTable: {e}")
            import traceback
            traceback.print_exc()

        self.HB_b_namloptruong.setColumnWidth(0, 90)
        self.HB_b_namloptruong.setColumnWidth(1, 60)
        self.HB_b_namloptruong.setColumnWidth(2, 250)
        self.HB_b_namloptruong.setColumnWidth(3, 100)

        self.HB_b_bangdiem10.setColumnWidth(0, 200)
        self.HB_b_bangdiem10.setColumnWidth(1, 60)
        self.HB_b_bangdiem10.setColumnWidth(2, 60)
        self.HB_b_bangdiem10.setColumnWidth(3, 60)
        self.HB_b_bangdiem10.setColumnWidth(4, 100)
        self.HB_b_bangdiem10.setColumnWidth(5, 100)

        self.DocList_ChiTiet.setColumnWidth(0, 30)
        self.DocList_ChiTiet.setColumnWidth(1, 70)
        self.DocList_ChiTiet.setColumnWidth(2, 150)
        self.DocList_ChiTiet.setColumnWidth(3, 60)
        self.DocList_ChiTiet.setColumnWidth(4, 30)
        self.DocList_ChiTiet.setColumnWidth(5, 30)
        self.DocList_ChiTiet.setColumnWidth(6, 250)
        self.DocList_ChiTiet.setColumnWidth(7, 70)

        # Thiết lập độ rộng cột cho DsPdf (đã tích hợp DsPdfTable)
        self.DsPdf.setColumnWidth(0, 60)   # Trạng thái
        self.DsPdf.setColumnWidth(1, 200)  # Tên file
        self.DsPdf.setColumnWidth(2, 80)   # Số trang
        self.DsPdf.setColumnWidth(3, 400)  # Đường dẫn

        print(f"✓ Đã load UI file: {ui_path}")

        # Kích hoạt drag & drop cho tất cả text widgets bằng event filter
        self.setup_drag_drop()

        # Hiển thị trạng thái "Loading..." với background màu đỏ
        self.trangthai.setText("Loading...")
        self.trangthai.setStyleSheet("background-color: red; color: white;")
        print("🔄 Trạng thái: Loading...")

        # Force update UI để hiển thị form ngay lập tức
        QApplication.processEvents()

        # Khởi tạo các biến sẽ dùng sau
        self.danhsach_tinh = []
        self.danhsach_xeploai = []

        # Thiết lập validator cho NhapNgaydoc - chỉ cho phép nhập số và dấu -, tối đa 10 ký tự
        regex = QRegularExpression("^[0-9-]{0,10}$")
        validator = QRegularExpressionValidator(regex)
        self.NhapNgaydoc.setValidator(validator)
        self.NhapNgaydoc.setMaxLength(10)  # Giới hạn cứng 10 ký tự
        print("✓ Đã thiết lập giới hạn nhập cho NhapNgaydoc: tối đa 8 chữ số (10 ký tự bao gồm dấu -)")

        # Biến lưu thế kỷ mặc định (20 cho 2000s, 19 cho 1900s)
        self.century_prefix = "20"


        # Cài đặt event filter để bắt phím `
        self.NhapNgaydoc.installEventFilter(self)
        print("✓ Đã kích hoạt phím ` để chuyển đổi thế kỷ 19xx/20xx")

        # Kết nối signal để xử lý tên học sinh
        labels_dict = {
            'chuan': self.h_tenchuanhs,
            'tach_ten': self.h_tentachhs,
            'tach_ho': self.h_hotachhs,
            'tach_lot': self.h_lottachhs,
            'ghep': self.h_tenghephs
        }
        self.nhaptenhs.textChanged.connect(lambda: TaskTienich.process_hoten(self.nhaptenhs, self.nhaptenhs.text(), labels_dict))
        print("✓ Đã kích hoạt xử lý tên học sinh tự động")

        # Thiết lập validator cho nhapnshs - chỉ cho phép nhập số và dấu -, tối đa 10 ký tự
        regex_nshs = QRegularExpression("^[0-9-]{0,10}$")
        validator_nshs = QRegularExpressionValidator(regex_nshs)
        self.nhapnshs.setValidator(validator_nshs)
        self.nhapnshs.setMaxLength(10)  # Giới hạn cứng 10 ký tự
        print("✓ Đã thiết lập giới hạn nhập cho nhapnshs: tối đa 8 chữ số (10 ký tự bao gồm dấu -)")

        # Biến lưu thế kỷ mặc định cho ngày sinh học sinh
        self.century_prefix_nshs = "20"

        # Cài đặt event filter để bắt phím ` cho nhapnshs
        self.nhapnshs.installEventFilter(self)
        print("✓ Đã kích hoạt phím ` để chuyển đổi thế kỷ 19xx/20xx cho ngày sinh học sinh")

        # Kết nối button ChonFileBHB với method chon_file_bhb
        self.ChonFileBHB.clicked.connect(self.chon_file_bhb)
        print("✓ Đã kết nối button ChonFileBHB với chức năng chọn file PDF")

        # Kết nối button GeminiTool với method xu_ly_gemini
        self.GeminiTool.clicked.connect(self.xu_ly_gemini)
        print("✓ Đã kết nối button GeminiTool với chức năng xử lý Gemini")

        # Biến để quản lý worker thread
        self.gemini_worker = None

        # Biến lưu đường dẫn file mẫu Word
        self.file_mau_word = ""

        # Cài đặt event filter cho label BC3_mau để bắt double-click
        self.BC3_mau.installEventFilter(self)
        self.BC3_mau.setToolTip("Double-click để chọn file Word mẫu")
        print("✓ Đã kích hoạt double-click cho BC3_mau để chọn file Word mẫu")

        # Kết nối button BHB_Taofile với method tao_file_word từ MailMerge
        self.BHB_Taofile.clicked.connect(lambda: MailMergeModule.tao_file_word(self))
        print("✓ Đã kết nối button BHB_Taofile với chức năng tạo file Word")

        # Kết nối button BHB_laydulieu với method load_from_excel
        self.BHB_laydulieu.clicked.connect(lambda: TaskFile.load_from_excel(self))
        print("✓ Đã kết nối button BHB_laydulieu với chức năng load dữ liệu từ Excel")

        # Kết nối button LoadBC3 với method load_bc3_from_excel
        self.LoadBC3.clicked.connect(lambda: TaskFile.load_bc3_from_excel(self))
        print("✓ Đã kết nối button LoadBC3 với chức năng load dữ liệu BC3 từ Excel")

        # Kết nối button LoadData với method load_data_to_active_frame_wrapper
        self.LoadData.clicked.connect(self.load_data_to_active_frame_wrapper)
        print("✓ Đã kết nối button LoadData với chức năng load dữ liệu vào QFrame đang active")

        # Kết nối button StartMerge với method xu_ly_start_merge từ MailMerge
        self.StartMerge.clicked.connect(lambda: MailMergeModule.xu_ly_start_merge(self))
        print("✓ Đã kết nối button StartMerge với chức năng Mail Merge")

        # Kết nối button để chiết xuất dữ liệu Form (sử dụng button hiện có hoặc tạo mới)
        # Tạm thời sử dụng shortcut Ctrl+E để kích hoạt
        from PyQt6.QtGui import QShortcut, QKeySequence
        self.shortcut_extract_form = QShortcut(QKeySequence("Ctrl+E"), self)
        self.shortcut_extract_form.activated.connect(self.chiet_xuat_du_lieu_form_wrapper)
        print("✓ Đã kích hoạt Ctrl+E để chiết xuất dữ liệu Form")

        print("✓ Các chức năng khác tạm thời chưa được kích hoạt")

    def show_startup_message(self):
        """Load dữ liệu tự động khi khởi động"""
        try:
            print("✓ Bắt đầu tải dữ liệu tự động...")

            # Bắt đầu load dữ liệu tự động
            self.load_data_from_sheets()

        except Exception as e:
            print(f"⚠️  Lỗi trong show_startup_message: {e}")
            import traceback
            traceback.print_exc()

    def load_data_from_sheets(self):
        """Tải dữ liệu từ Google Sheets sau khi form đã hiển thị"""
        try:
            print("\n📥 Bắt đầu tải dữ liệu từ Google Sheets...")

            # Tải dữ liệu ban đầu từ Google Sheets (cache 1 lần)
            load_initial_data()

            # Gọi hàm lấy dữ liệu từ Google Sheets
            print("\n📥 Đang tải danh sách khách hàng...")


            # Đưa dữ liệu vào combobox DsKhachhang


            # ===== THIẾT LẬP MENU CHUỘT PHẢI ĐỘNG TỪ SHEET MENUPHAI =====
            print("\n📋 THIẾT LẬP MENU CHUỘT PHẢI ĐỘNG TỪ SHEET MENUPHAI...")
            MenuPhai.setup_dynamic_context_menus(self)

            # ===== THIẾT LẬP MENU CHUỘT PHẢI CHO BẢNG TỪ SHEET MENUPHAIBANG =====
            print("\n📋 THIẾT LẬP MENU CHUỘT PHẢI CHO BẢNG TỪ SHEET MENUPHAIBANG...")
            MenuPhai.setup_table_context_menus(self)

            # ===== TẢI FILE FORM TỪ GOOGLE DRIVE =====
            print("\n📥 TẢI FILE FORM TỪ GOOGLE DRIVE...")
            MenuPhai.load_and_setup_formlist(self)

            # Đổi trạng thái sang "Ready" với màu gốc (xóa style)
            self.trangthai.setText("Ready")
            self.trangthai.setStyleSheet("")  # Xóa style để về màu gốc
            print("✅ Trạng thái: Ready - Đã tải xong dữ liệu từ Google Sheets")

        except Exception as e:
            print(f"⚠️  Lỗi khi tải dữ liệu từ Google Sheets: {e}")
            import traceback
            traceback.print_exc()

            # Cập nhật trạng thái lỗi
            self.trangthai.setText("Error")
            self.trangthai.setStyleSheet("background-color: orange; color: white;")



    def eventFilter(self, obj, event):
        """Bắt sự kiện phím để xử lý phím ` (chuyển đổi thế kỷ), double-click cho BC3_mau, và chuột phải cho bảng xếp loại"""
        if obj == self.NhapNgaydoc and event.type() == QEvent.Type.KeyPress:
            # Kiểm tra xem có phải phím ` (code 96) không
            if event.key() == Qt.Key.Key_QuoteLeft:  # Phím `
                print("⌨️  Nhấn phím ` - Chuyển đổi thế kỷ (Ngày đọc)")
                TaskTienich.toggle_century(self.NhapNgaydoc, 'century_prefix')
                return True  # Chặn sự kiện để không nhập ký tự ` vào textbox
        elif obj == self.nhapnshs and event.type() == QEvent.Type.KeyPress:
            # Kiểm tra xem có phải phím ` (code 96) không
            if event.key() == Qt.Key.Key_QuoteLeft:  # Phím `
                print("⌨️  Nhấn phím ` - Chuyển đổi thế kỷ (Ngày sinh học sinh)")
                TaskTienich.toggle_century_ngaysinh(self.nhapnshs, 'century_prefix_nshs')
                return True  # Chặn sự kiện để không nhập ký tự ` vào textbox
        elif obj == self.BC3_mau and event.type() == QEvent.Type.MouseButtonDblClick:
            # Xử lý double-click trên label BC3_mau
            print("🖱️  Double-click trên BC3_mau - Chọn file Word mẫu")
            self.chon_file_mau_word()
            return True
        # Xử lý chuột phải cho các bảng xếp loại
        elif event.type() == QEvent.Type.ContextMenu:
            # Kiểm tra xem viewport có thuộc các bảng xếp loại không
            table_widget = None
            if obj == self.HB_xeploai10.viewport():
                table_widget = self.HB_xeploai10
            elif obj == self.HB_xeploai11.viewport():
                table_widget = self.HB_xeploai11
            elif obj == self.HB_xeploai12.viewport():
                table_widget = self.HB_xeploai12

            if table_widget:
                # ÉP TABLE THOÁT EDIT MODE trước khi hiển thị menu
                # Lấy current item để đóng editor
                current_index = table_widget.currentIndex()
                if current_index.isValid():
                    current_item = table_widget.item(current_index.row(), current_index.column())
                    if current_item:
                        table_widget.closePersistentEditor(current_item)

                # Commit bất kỳ edit nào đang pending
                table_widget.clearFocus()

                # Lấy vị trí chuột
                position = event.pos()
                # Hiển thị menu tùy chỉnh
                self.show_xeploai_menu(position, table_widget)
                return True  # Chặn menu mặc định

        return super().eventFilter(obj, event)



    def chon_file_bhb(self):
        """Hiển thị hộp thoại chọn file PDF và cập nhật label FileBHB"""
        try:
            # Mở hộp thoại chọn file, chỉ cho phép chọn file PDF
            file_path, _ = QFileDialog.getOpenFileName(
                self,
                "Chọn file BHB (PDF)",  # Tiêu đề hộp thoại
                "",  # Thư mục mặc định (trống = thư mục hiện tại)
                "PDF Files (*.pdf);;All Files (*)"  # Bộ lọc file
            )

            # Nếu người dùng chọn file (không nhấn Cancel)
            if file_path:
                # Cập nhật label FileBHB với đường dẫn đầy đủ
                self.FileBHB.setText(file_path)
                print(f"✅ Đã chọn file BHB: {file_path}")
            else:
                print("📝 Người dùng hủy chọn file BHB")

        except Exception as e:
            print(f"⚠️  Lỗi khi chọn file BHB: {e}")
            import traceback
            traceback.print_exc()

    def chon_file_mau_word(self):
        """Hiển thị hộp thoại chọn file Word mẫu và cập nhật label BC3_mau"""
        try:
            # Mở hộp thoại chọn file, chỉ cho phép chọn file Word
            file_path, _ = QFileDialog.getOpenFileName(
                self,
                "Chọn file Word mẫu",  # Tiêu đề hộp thoại
                "",  # Thư mục mặc định (trống = thư mục hiện tại)
                "Word Files (*.docx);;All Files (*)"  # Bộ lọc file
            )

            # Nếu người dùng chọn file (không nhấn Cancel)
            if file_path:
                # Lưu đường dẫn file mẫu
                self.file_mau_word = file_path
                # Cập nhật label BC3_mau với tên file (không phải đường dẫn đầy đủ)
                ten_file = os.path.basename(file_path)
                self.BC3_mau.setText(ten_file)
                print(f"✅ Đã chọn file Word mẫu: {file_path}")
            else:
                print("📝 Người dùng hủy chọn file Word mẫu")

        except Exception as e:
            print(f"⚠️  Lỗi khi chọn file Word mẫu: {e}")
            import traceback
            traceback.print_exc()


    # ====== BẮT ĐẦU: Các hàm trợ giúp trích xuất và điền dữ liệu sau khi dịch ======


    def _normalize_label_text(self, s: str) -> str:
        """Chuẩn hóa nhãn để so khớp: hạ chữ, bỏ khoảng trắng dư, bỏ dấu ':' ở cuối."""
        if not s:
            return ""
        txt = s.strip()
        txt = re.sub(r"[:\u00A0]+$", "", txt)  # bỏ dấu ':'/non‑breaking space ở cuối
        txt = re.sub(r"\s+", " ", txt)
        return txt.lower()

    def _to_str_clean(self, v) -> str:
        """Chuyển mọi kiểu về chuỗi sạch: None/NaN -> '', số -> str, chuỗi -> strip."""
        try:
            if v is None:
                return ""
            # Tránh NaN từ các nguồn có thể parse số
            if isinstance(v, float):
                if v != v:  # NaN
                    return ""
            s = str(v)
            return s.strip()
        except Exception:
            return ""

    def _cell_text(self, node, ns) -> str:
        """Lấy text trong 1 ô/tổ hợp node WordprocessingML."""
        runs = node.xpath(".//w:t", namespaces=ns)
        return "".join([r.text for r in runs if r.text]) if runs else ""


    def _convert_docx_to_images(self, docx_path: str) -> list:
        """Chuyển file .docx thành list ảnh để gửi cho Gemini"""
        # Lưu ý: Chức năng chuyển docx sang ảnh yêu cầu cài đặt docx2pdf
        # Nếu không có package này, hàm sẽ trả về list rỗng và dùng phương pháp text
        print(f"⚠️  Chức năng chuyển docx sang ảnh chưa khả dụng")
        print(f"   Sẽ sử dụng phương pháp đọc text thay thế...")
        return []

    def _is_valid_json(self, text: str) -> bool:
        """Kiểm tra xem chuỗi có phải JSON hợp lệ không"""
        try:
            json.loads(text)
            return True
        except json.JSONDecodeError:
            return False

    def _extract_complete_json_from_buffer(self, buffer: str) -> tuple[dict, str]:
        """
        Trích xuất JSON hoàn chỉnh đầu tiên từ buffer
        Returns: (parsed_json, remaining_buffer)
        """
        # Loại bỏ markdown nếu có
        buffer = re.sub(r'^```json\s*', '', buffer)
        buffer = re.sub(r'\s*```$', '', buffer)

        # Thử tìm JSON object hoàn chỉnh
        brace_count = 0
        in_string = False
        escape_next = False
        json_start = -1

        for i, char in enumerate(buffer):
            if escape_next:
                escape_next = False
                continue

            if char == '\\':
                escape_next = True
                continue

            if char == '"' and not escape_next:
                in_string = not in_string
                continue

            if in_string:
                continue

            if char == '{':
                if brace_count == 0:
                    json_start = i
                brace_count += 1
            elif char == '}':
                brace_count -= 1
                if brace_count == 0 and json_start >= 0:
                    # Tìm thấy JSON hoàn chỉnh
                    json_str = buffer[json_start:i+1]
                    try:
                        parsed = json.loads(json_str)
                        remaining = buffer[i+1:]
                        return parsed, remaining
                    except json.JSONDecodeError:
                        continue

        # Không tìm thấy JSON hoàn chỉnh
        return None, buffer

    def _flatten_json_for_mailmerge(self, json_data: dict) -> dict:
        """
        Flatten cấu trúc JSON phức tạp từ Gemini thành dictionary đơn giản cho MailMerge

        Xử lý cấu trúc như:
        {
            "vietnamese": {
                "pages": [
                    {
                        "page_number": 1,
                        "content": [
                            {"type": "paragraph", "text": "...", "alignment": "left"},
                            ...
                        ]
                    }
                ]
            }
        }

        Thành: {"field1": "value1", "field2": "value2", ...}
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
                            # Nếu là dict, tiếp tục đệ quy
                            flatten_recursive(value, new_key)
                        elif isinstance(value, list):
                            # Nếu là list, xử lý từng phần tử
                            if len(value) > 0 and isinstance(value[0], dict):
                                # List of dicts - kiểm tra có phải content array không
                                if 'text' in value[0]:
                                    # Đây là content array, trích text
                                    flattened[new_key] = extract_text_from_content(value)
                                elif 'content' in value[0]:
                                    # Đây là pages array
                                    for idx, page in enumerate(value):
                                        page_key = f"{new_key}_page{idx+1}"
                                        if 'content' in page:
                                            flattened[page_key] = extract_text_from_content(page['content'])
                                else:
                                    # List of dicts khác - flatten từng item
                                    for idx, item in enumerate(value):
                                        flatten_recursive(item, f"{new_key}_{idx}")
                            else:
                                # List of primitives - join thành string
                                flattened[new_key] = ', '.join(str(v) for v in value)
                        else:
                            # Giá trị đơn giản
                            flattened[new_key] = str(value) if value is not None else ''
                elif isinstance(data, list):
                    # Top-level là list
                    for idx, item in enumerate(data):
                        flatten_recursive(item, f"{prefix}_{idx}" if prefix else f"item_{idx}")
                else:
                    # Primitive value
                    if prefix:
                        flattened[prefix] = str(data) if data is not None else ''

            # Bắt đầu flatten
            flatten_recursive(json_data)

            print(f"✅ Đã flatten: {len(json_data)} -> {len(flattened)} fields")
            print(f"📋 Các fields sau khi flatten:")
            for key in sorted(flattened.keys())[:10]:  # Hiển thị 10 fields đầu
                value_preview = flattened[key][:50] if len(flattened[key]) > 50 else flattened[key]
                print(f"   • {key}: {value_preview}...")
            if len(flattened) > 10:
                print(f"   ... và {len(flattened) - 10} fields khác")

            return flattened

        except Exception as e:
            print(f"⚠️  Lỗi khi flatten JSON: {e}")
            import traceback
            traceback.print_exc()
            # Trả về dict rỗng nếu lỗi
            return {}

    def _parse_streaming_json(self, response_stream) -> dict:
        """
        Parse JSON từ streaming response của Gemini
        Xử lý trường hợp JSON bị split giữa các chunks
        """
        buffer = ""
        chunk_count = 0

        print("📥 Đang nhận JSON response theo chunks...")

        for chunk in response_stream:
            if not chunk.text:
                continue

            chunk_count += 1
            buffer += chunk.text

            # Hiển thị progress
            print(f"   ✓ Chunk {chunk_count}: +{len(chunk.text)} ký tự (buffer: {len(buffer)} ký tự)")

            # Thử parse JSON từ buffer hiện tại
            parsed_json, remaining = self._extract_complete_json_from_buffer(buffer)

            if parsed_json is not None:
                print(f"✅ Đã parse JSON hoàn chỉnh từ {chunk_count} chunks")
                print(f"   📊 Số trường: {len(parsed_json)}")

                # DEBUG: Hiển thị nội dung buffer nếu JSON quá ngắn
                if len(parsed_json) <= 2 or len(buffer) < 1000:
                    print(f"\n⚠️  JSON CÓ VẺ BẤT THƯỜNG - DEBUG INFO:")
                    print(f"   • Số trường: {len(parsed_json)}")
                    print(f"   • Độ dài buffer: {len(buffer)} ký tự")
                    print(f"   • Buffer content (first 500 chars):")
                    print(f"   {buffer[:500]}")
                    print(f"   • Buffer content (last 500 chars):")
                    print(f"   {buffer[-500:]}")
                    print(f"   • Parsed JSON keys: {list(parsed_json.keys())}")
                    print(f"   • Có thể response bị truncate hoặc Gemini trả về không đầy đủ\n")

                # Kiểm tra còn data trong remaining không
                if remaining.strip():
                    print(f"   ⚠️ Còn {len(remaining)} ký tự chưa xử lý")

                return parsed_json

        # Kết thúc stream nhưng chưa có JSON hoàn chỉnh
        print(f"⚠️ Kết thúc stream với buffer {len(buffer)} ký tự")

        # Thử parse lần cuối với toàn bộ buffer
        try:
            # Loại bỏ markdown
            clean_buffer = re.sub(r'^```json\s*', '', buffer)
            clean_buffer = re.sub(r'\s*```$', '', clean_buffer)

            result = json.loads(clean_buffer)
            print(f"✅ Parse thành công toàn bộ buffer")
            return result
        except json.JSONDecodeError as e:
            print(f"❌ Lỗi parse JSON: {e}")
            print(f"   Buffer content (first 500 chars):")
            print(f"   {buffer[:500]}")
            return None

    def _call_gemini_with_retry(self, model, prompt, max_attempts=3, use_image=False, image_data=None, expected_fields=None, min_response_length=500) -> dict:
        """
        Gọi Gemini API với cơ chế retry khi JSON không hợp lệ

        Args:
            model: Gemini model instance
            prompt: Prompt text
            max_attempts: Số lần thử tối đa (mặc định 3)
            use_image: Có sử dụng ảnh không
            image_data: Dữ liệu ảnh (nếu use_image=True)
            expected_fields: List các field mong đợi (để validate)
            min_response_length: Độ dài tối thiểu của response (ký tự)

        Returns:
            dict: JSON đã parse hoặc None nếu thất bại sau max_attempts lần
        """
        for attempt in range(1, max_attempts + 1):
            try:
                print(f"\n🔄 Lần thử {attempt}/{max_attempts}...")

                # Gọi Gemini API
                if use_image and image_data:
                    response_stream = model.generate_content(
                        [prompt, image_data],
                        stream=True
                    )
                else:
                    response_stream = model.generate_content(
                        prompt,
                        stream=True
                    )

                # Parse JSON từ streaming response
                result_dict = self._parse_streaming_json(response_stream)

                if result_dict is not None:
                    # Validation chi tiết
                    if not isinstance(result_dict, dict):
                        print(f"⚠️  Response không phải dict ở lần {attempt}")
                        continue

                    num_fields = len(result_dict)
                    print(f"📊 Nhận được {num_fields} trường")

                    # Khởi tạo biến trước để tránh lỗi undefined
                    missing_count = 0
                    missing_ratio = 0.0

                    # Kiểm tra số trường tối thiểu
                    if expected_fields:
                        expected_count = len(expected_fields)
                        missing_fields = [f for f in expected_fields if f not in result_dict]
                        missing_count = len(missing_fields)
                        missing_ratio = missing_count / expected_count if expected_count > 0 else 0.0

                        if missing_fields:
                            print(f"⚠️  Thiếu {missing_count}/{expected_count} trường ({missing_ratio*100:.1f}%)")
                            print(f"   Các trường thiếu: {', '.join(missing_fields[:5])}{'...' if len(missing_fields) > 5 else ''}")

                            # Nếu thiếu quá 10% trường -> retry
                            if missing_ratio > 0.1:
                                print(f"   ❌ Thiếu quá nhiều trường (>10%), thử lại...")
                                continue
                        else:
                            print(f"✅ Đầy đủ {expected_count} trường")

                    # Kiểm tra độ dài response (nới lỏng hơn)
                    total_length = sum(len(str(v)) for v in result_dict.values())
                    print(f"📏 Tổng độ dài dữ liệu: {total_length} ký tự")

                    # Chỉ kiểm tra độ dài nếu thiếu nhiều trường hoặc response quá ngắn bất thường
                    if total_length < 100:  # Quá ngắn bất thường
                        print(f"⚠️  Response quá ngắn bất thường ({total_length} < 100 ký tự)")
                        print(f"   ❌ Thử lại để lấy đầy đủ dữ liệu...")
                        continue

                    # Nếu thiếu ít trường (<10%) thì bỏ qua kiểm tra độ dài min
                    if missing_ratio > 0.1 and total_length < min_response_length:
                        print(f"⚠️  Response ngắn ({total_length} < {min_response_length}) và thiếu nhiều trường")
                        print(f"   ❌ Thử lại để lấy đầy đủ dữ liệu...")
                        continue

                    # Kiểm tra số trường có giá trị thực tế (không phải N/A hoặc rỗng)
                    valid_fields = sum(1 for v in result_dict.values() if v and str(v).strip() and str(v).strip().upper() != "N/A")
                    valid_ratio = valid_fields / num_fields if num_fields > 0 else 0
                    print(f"✓ Số trường có dữ liệu: {valid_fields}/{num_fields} ({valid_ratio*100:.1f}%)")

                    # Điều kiện chấp nhận (nới lỏng):
                    # 1. Có ít nhất 40% trường có dữ liệu thực
                    # 2. Hoặc thiếu ít hơn 10% trường mong đợi và có ít nhất 30% trường có dữ liệu
                    condition_1 = valid_fields > 0 and valid_ratio >= 0.4
                    condition_2 = missing_ratio <= 0.1 and valid_ratio >= 0.3

                    if condition_1 or condition_2:
                        print(f"✅ Thành công ở lần thử {attempt}/{max_attempts}")
                        print(f"   📊 Kết quả: {num_fields} trường, {valid_fields} có dữ liệu ({valid_ratio*100:.1f}%), {total_length} ký tự")
                        if missing_count > 0:
                            print(f"   ℹ️  Thiếu {missing_count} trường (chấp nhận được)")
                        return result_dict
                    else:
                        print(f"⚠️  Quá ít trường có dữ liệu ({valid_fields}/{num_fields} = {valid_ratio*100:.1f}%), thử lại...")
                else:
                    print(f"⚠️  Không parse được JSON ở lần {attempt}")

                # Nếu chưa phải lần cuối, thử lại
                if attempt < max_attempts:
                    wait_time = min(2 + attempt, 5)  # Tăng thời gian đợi dần
                    print(f"   ⏳ Đợi {wait_time} giây trước khi thử lại...")
                    import time
                    time.sleep(wait_time)

            except Exception as e:
                print(f"❌ Lỗi ở lần thử {attempt}: {str(e)[:100]}")
                if attempt < max_attempts:
                    wait_time = min(2 + attempt, 5)
                    print(f"   ⏳ Đợi {wait_time} giây trước khi thử lại...")
                    import time
                    time.sleep(wait_time)
                else:
                    print(f"❌ Đã thử {max_attempts} lần nhưng vẫn thất bại")
                    import traceback
                    traceback.print_exc()

        print(f"\n❌ KHÔNG THỂ LẤY JSON HỢP LỆ SAU {max_attempts} LẦN THỬ")
        return None




    def _process_doclist_with_gemini(self, eng_docx: str, doc_list: list) -> list:
        """Xử lý DocList với Gemini theo 2 giai đoạn:
        Giai đoạn 1: Nhận dạng các tài liệu THEO MẪU (từ DocList reference)
        Giai đoạn 2: Quét các trang CHƯA được nhận dạng và tự động đặt tên

        Input:
            - eng_docx: đường dẫn file *_English.docx
            - doc_list: list of dict [{"doc_code": "...", "doc_name": "...", "prompt": "..."}, ...]
        Output:
            - list of dict với thông tin tài liệu đã được nhận dạng (từ cả 2 giai đoạn)
        """
        try:
            print("\n📋 XỬ LÝ DOCLIST VỚI GEMINI - 2 GIAI ĐOẠN")
            print("="* 70)

            if not doc_list:
                print("⚠️  DocList trống")
                return []

            # Đọc API key
            from XulybangGemini import get_gemini_api_key_from_sheet
            api_key = get_gemini_api_key_from_sheet()
            if not api_key:
                print("❌ Không thể lấy API key")
                return []

            # Trích xuất nội dung từ file English docx
            document_text = TaskFile._extract_text_from_docx(eng_docx)
            if not document_text:
                print("⚠️  Không thể đọc nội dung từ file English docx")
                return []

            import google.generativeai as genai
            genai.configure(api_key=api_key)
            from XulybangGemini import GEMINI_MODELS

            # ========== GIAI ĐOẠN 1: NHẬN DẠNG THEO MẪU ==========
            print("\n🔍 GIAI ĐOẠN 1: NHẬN DẠNG THEO MẪU")
            print("-" * 70)

            # Tạo danh sách tài liệu tham chiếu
            doc_check_list = []
            for idx, doc in enumerate(doc_list, start=1):
                doc_code = doc.get('doc_code', f"DOC{idx:03d}")
                doc_name = doc.get('doc_name', '')
                doc_prompt = doc.get('prompt', '')
                doc_check_list.append(f"{idx}. [{doc_code}] {doc_name}: {doc_prompt}")

            doc_check_text = "\n".join(doc_check_list)

            # Trích xuất text theo trang (dựa vào page break)
            pages_info = TaskFile._extract_text_with_page_info(eng_docx)
            total_pages_in_doc = len(pages_info)

            # Tạo danh sách trang cho prompt
            page_list_text = []
            for page_info in pages_info:
                page_num = page_info['page_number']
                text_preview = page_info['text'][:200].replace('\n', ' ')
                page_list_text.append(f"Page {page_num}: {text_preview}...")

            pages_overview = "\n".join(page_list_text)

            prompt_phase1 = f"""=== GENERAL INSTRUCTIONS ===

=== TASK: PHASE 1 - IDENTIFY DOCUMENTS FROM REFERENCE LIST ===
You are analyzing an English-translated document collection with {total_pages_in_doc} pages (based on page breaks).

IMPORTANT: The document has been converted from PDF with EXPLICIT PAGE BREAKS.
- Total pages: {total_pages_in_doc}
- Each page in the original PDF = 1 page in this Word document
- Page numbers are ACCURATE and based on page breaks, NOT line count

PAGE OVERVIEW:
{pages_overview}

REFERENCE DOCUMENT TYPES:
{doc_check_text}

FULL DOCUMENT CONTENT:
{document_text}

CRITICAL RULES FOR PHASE 1:
1. Identify ONLY documents that match the reference list
2. Do NOT identify any documents outside the reference list
3. Each physical document = ONE entry
4. Use EXACT page numbers based on the page breaks shown above
5. If multiple instances of same document type exist, list each separately
6. page_from and page_to MUST be valid page numbers (1 to {total_pages_in_doc})

For EACH IDENTIFIED DOCUMENT, return:
1. doc_name: Use format "CODE: Description" from reference list
2. exists: true
3. main_title: Vietnamese title in UPPERCASE
4. total_pages: Number of pages for this document (must equal page_to - page_from + 1)
5. page_from: Starting page number (based on page breaks)
6. page_to: Ending page number (based on page breaks)
7. verified_person: Person the document belongs to (UPPERCASE, "N/A" if not applicable)

VALIDATION:
- page_from >= 1 and page_from <= {total_pages_in_doc}
- page_to >= page_from and page_to <= {total_pages_in_doc}
- total_pages = page_to - page_from + 1

OUTPUT FORMAT (JSON only, no markdown):
{{
    "documents": [
        {{
            "doc_name": "CCCD: Identity Card",
            "exists": true,
            "main_title": "CĂN CƯỚC CÔNG DÂN",
            "total_pages": 1,
            "page_from": 2,
            "page_to": 2,
            "verified_person": "NGUYEN VAN A"
        }}
    ]
}}
"""

            print(f"📤 Giai đoạn 1: Đang kiểm tra {len(doc_list)} tài liệu mẫu...")
            phase1_documents = []

            for model_name in GEMINI_MODELS:
                try:
                    print(f"   🔧 Thử model: {model_name}")
                    model = genai.GenerativeModel(model_name)

                    # Sử dụng retry mechanism
                    result_dict = self._call_gemini_with_retry(
                        model,
                        prompt_phase1,
                        max_attempts=3,
                        use_image=False
                    )

                    if result_dict:
                        phase1_documents = result_dict.get("documents", [])

                        # Bổ sung prompt từ doc_list gốc
                        for doc_result in phase1_documents:
                            doc_name = doc_result.get("doc_name", "")
                            doc_code = doc_name.split(':')[0].strip() if ':' in doc_name else ""
                            matching_doc = next((d for d in doc_list if d.get('doc_code') == doc_code), None)
                            if matching_doc:
                                doc_result["prompt"] = matching_doc.get("prompt", "")
                            else:
                                doc_result["prompt"] = ""
                            doc_result["phase"] = "TEMPLATE"  # Đánh dấu là từ mẫu

                        print(f"✅ Giai đoạn 1 hoàn tất: {len(phase1_documents)} tài liệu theo mẫu")
                        break

                except Exception as e:
                    print(f"⚠️  Model {model_name} thất bại: {str(e)[:100]}")
                    continue

            # Thu thập danh sách trang đã được nhận dạng
            identified_pages = set()
            for doc in phase1_documents:
                page_from = doc.get("page_from", 0)
                page_to = doc.get("page_to", 0)
                for p in range(page_from, page_to + 1):
                    identified_pages.add(p)

            print(f"📊 Các trang đã nhận dạng (Giai đoạn 1): {sorted(identified_pages)}")

            # ========== GIAI ĐOẠN 2: TỰ ĐỘNG NHẬN DẠNG CÁC TRANG CÒN LẠI ==========
            print("\n🔍 GIAI ĐOẠN 2: TỰ ĐỘNG NHẬN DẠNG CÁC TRANG CHƯA XỬ LÝ")
            print("-" * 70)

            # Lọc các trang chưa nhận dạng
            unidentified_pages = [p for p in range(1, total_pages_in_doc + 1) if p not in identified_pages]

            if not unidentified_pages:
                print("✅ Tất cả các trang đã được nhận dạng, bỏ qua giai đoạn 2")
                phase2_documents = []
            else:
                # Tạo overview cho các trang chưa nhận dạng
                unidentified_pages_overview = []
                for page_num in unidentified_pages:
                    page_info = next((p for p in pages_info if p['page_number'] == page_num), None)
                    if page_info:
                        text_preview = page_info['text'][:200].replace('\n', ' ')
                        unidentified_pages_overview.append(f"Page {page_num}: {text_preview}...")

                unidentified_overview = "\n".join(unidentified_pages_overview)

                prompt_phase2 = f"""=== GENERAL INSTRUCTIONS ===

=== TASK: PHASE 2 - AUTOMATIC DISCOVERY OF REMAINING DOCUMENTS ===
You are analyzing an English-translated document collection with {total_pages_in_doc} pages (based on page breaks).

PAGES ALREADY IDENTIFIED IN PHASE 1 (IGNORE THESE):
{sorted(identified_pages)}

UNIDENTIFIED PAGES (FOCUS ON THESE):
{sorted(unidentified_pages)}

UNIDENTIFIED PAGES OVERVIEW:
{unidentified_overview}

FULL DOCUMENT CONTENT:
{document_text}

Your task in PHASE 2 is to:
1. Scan ONLY the unidentified pages: {sorted(unidentified_pages)}
2. Identify ANY documents on these pages
3. Automatically create appropriate names based on document titles
4. Use EXACT page numbers based on page breaks

CRITICAL RULES FOR PHASE 2:
1. ONLY identify documents on pages in the unidentified list: {sorted(unidentified_pages)}
2. Use format "AUTO: [Document Type]" for doc_name
3. Extract Vietnamese title as main_title (UPPERCASE)
4. Each physical document = ONE entry
5. page_from and page_to MUST be from unidentified pages only
6. total_pages = page_to - page_from + 1

VALIDATION:
- page_from and page_to MUST be in: {sorted(unidentified_pages)}
- Do NOT use pages from: {sorted(identified_pages)}

For EACH NEW DOCUMENT FOUND, return:
1. doc_name: "AUTO: [Document Type]" (e.g., "AUTO: PASSPORT", "AUTO: BIRTH CERTIFICATE")
2. exists: true
3. main_title: Vietnamese title in UPPERCASE
4. total_pages: Number of pages
5. page_from: Starting page number (from unidentified pages)
6. page_to: Ending page number (from unidentified pages)
7. verified_person: Person the document belongs to (UPPERCASE, "N/A" if not applicable)

OUTPUT FORMAT (JSON only, no markdown):
{{
    "documents": [
        {{
            "doc_name": "AUTO: PASSPORT",
            "exists": true,
            "main_title": "HỘ CHIẾU",
            "total_pages": 1,
            "page_from": 5,
            "page_to": 5,
            "verified_person": "NGUYEN VAN A"
        }}
    ]
}}

If NO new documents found, return: {{"documents": []}}
"""

            print(f"📤 Giai đoạn 2: Quét các trang chưa nhận dạng...")
            phase2_documents = []

            for model_name in GEMINI_MODELS:
                try:
                    print(f"   🔧 Thử model: {model_name}")
                    model = genai.GenerativeModel(model_name)

                    # Sử dụng retry mechanism
                    result_dict = self._call_gemini_with_retry(
                        model,
                        prompt_phase2,
                        max_attempts=3,
                        use_image=False
                    )

                    if result_dict:
                        phase2_documents = result_dict.get("documents", [])

                        # Đánh dấu là tự động nhận dạng
                        for doc_result in phase2_documents:
                            doc_result["prompt"] = "Tự động nhận dạng"
                            doc_result["phase"] = "AUTO"

                        print(f"✅ Giai đoạn 2 hoàn tất: {len(phase2_documents)} tài liệu tự động")
                        break

                except Exception as e:
                    print(f"⚠️  Model {model_name} thất bại: {str(e)[:100]}")
                    continue

            # ========== GỘP KẾT QUẢ TỪ 2 GIAI ĐOẠN ==========
            print("\n📊 GỘP KẾT QUẢ")
            print("-" * 70)

            all_documents = phase1_documents + phase2_documents

            print(f"📋 Tổng kết:")
            print(f"   • Giai đoạn 1 (Theo mẫu): {len(phase1_documents)} tài liệu")
            print(f"   • Giai đoạn 2 (Tự động): {len(phase2_documents)} tài liệu")
            print(f"   • Tổng cộng: {len(all_documents)} tài liệu")

            # Hiển thị chi tiết
            for idx, doc in enumerate(all_documents, start=1):
                phase = doc.get("phase", "UNKNOWN")
                doc_name = doc.get("doc_name", "")
                main_title = doc.get("main_title", "")
                total_pages = doc.get("total_pages", 0)
                page_from = doc.get("page_from", 0)
                page_to = doc.get("page_to", 0)
                verified_person = doc.get("verified_person", "N/A")

                phase_label = "🎯 Theo mẫu" if phase == "TEMPLATE" else "🤖 Tự động"
                print(f"\n{phase_label} [{idx}] {doc_name}")
                print(f"   • Tiêu đề: {main_title}")
                print(f"   • Trang: {page_from}-{page_to} ({total_pages} trang)")
                print(f"   • Người: {verified_person}")

            print(f"\n✅ HOÀN TẤT XỬ LÝ DOCLIST (2 GIAI ĐOẠN)")
            print("=" * 70)

            return all_documents

        except Exception as e:
            print(f"⚠️  Lỗi trong _process_doclist_with_gemini: {e}")
            import traceback
            traceback.print_exc()
            return []

    def load_data_to_active_frame_wrapper(self):
        """Wrapper method để gọi hàm load_data_to_active_frame từ LoadForm.py
        Load dữ liệu từ Excel vào:
        - QLineEdit: theo tên field
        - QTextEdit: theo tên field (mới thêm)
        - QTableWidget: theo tên sheet trùng với tên bảng (từ A2)
        """
        try:
            from LoadForm import load_data_to_active_frame
            load_data_to_active_frame(self)
        except Exception as e:
            print(f"⚠️  Lỗi khi gọi load_data_to_active_frame: {e}")
            import traceback
            traceback.print_exc()

    # ====== KẾT THÚC: Các hàm trợ giúp trích xuất và điền dữ liệu sau khi dịch ======

    def _save_ocr_translation_to_excel(self, pdf_path: str, vietnamese_text: str, english_text: str, doclist_results: list) -> str:
        """Lưu kết quả OCR, dịch và DocList vào file Excel riêng

        Args:
            pdf_path: Đường dẫn file PDF gốc
            vietnamese_text: Văn bản tiếng Việt (OCR)
            english_text: Văn bản tiếng Anh (đã dịch)
            doclist_results: Kết quả kiểm tra DocList

        Returns:
            Đường dẫn file Excel đã lưu
        """
        try:
            print("\n💾 Đang lưu kết quả OCR + Dịch + DocList vào Excel...")

            # Tạo tên file Excel
            base_name = os.path.splitext(pdf_path)[0]
            excel_path = base_name + "_OCR_Translation.xlsx"

            # Chuẩn bị dữ liệu
            df_vietnamese = pd.DataFrame([{"Text": vietnamese_text}])
            df_english = pd.DataFrame([{"Text": english_text}])

            # Ghi vào Excel
            with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
                # Sheet 1: Vietnamese OCR
                df_vietnamese.to_excel(writer, sheet_name='Vietnamese_OCR', index=False)
                print(f"   ✓ Đã ghi sheet 'Vietnamese_OCR'")

                # Sheet 2: English Translation
                df_english.to_excel(writer, sheet_name='English_Translation', index=False)
                print(f"   ✓ Đã ghi sheet 'English_Translation'")

                # Sheet 3: DocList (nếu có)
                if doclist_results:
                    df_doclist = pd.DataFrame(doclist_results)
                    df_doclist.to_excel(writer, sheet_name='DocList', index=False)
                    print(f"   ✓ Đã ghi sheet 'DocList': {len(doclist_results)} tài liệu")

            print(f"✅ Đã lưu file: {os.path.basename(excel_path)}")
            return excel_path

        except Exception as e:
            print(f"⚠️  Lỗi khi lưu OCR/Translation Excel: {e}")
            import traceback
            traceback.print_exc()
            return None

    def _gemini_call_1_ocr_translate_doclist(self, pdf_path: str) -> dict:
        """GEMINI LẦN 1: OCR + Dịch + Kiểm tra DocList

        PDF chỉ gửi lên 1 lần, nhưng kết quả nhận về theo chunk để tránh lỗi với file dài

        Returns:
            dict với keys: 'vietnamese_text', 'english_text', 'doclist_results', 'success'
        """
        try:
            print("\n" + "="*70)
            print("🤖 GEMINI LẦN 1: OCR + DỊCH + KIỂM TRA DOCLIST (STREAMING)")
            print("="*70)

            # Khởi tạo biến đếm trang
            vietnamese_pages = 0
            english_pages = 0

            # Gọi hàm xử lý từ XulybangGemini (OCR + Dịch)
            # TODO: Thêm streaming mode sau khi cập nhật XulybangGemini.py
            print("📄 Đang xử lý PDF: OCR + Dịch tiếng Anh...")
            print("   ⚠️ Đang sử dụng chế độ thông thường (chưa có streaming)")
            result = process_with_geminitool(pdf_path)

            if not result:
                print("❌ Xử lý PDF thất bại")
                return {'success': False}

            # Lấy file Vietnamese và English
            vietnamese_docx = TaskFile._locate_vietnamese_docx(pdf_path)
            english_docx = TaskFile._locate_english_docx(pdf_path)

            vietnamese_text = ""
            english_text = ""

            if vietnamese_docx:
                vietnamese_text = TaskFile._extract_text_from_docx(vietnamese_docx)
                # Làm sạch Vietnamese text (đã được clean trong _extract_text_from_docx, nhưng đảm bảo lần nữa)
                vietnamese_text = TaskFile._clean_ocr_text(vietnamese_text)
                vietnamese_pages = TaskFile._count_pages_in_docx(vietnamese_docx)
                print(f"✅ Đã đọc Vietnamese (đã làm sạch): {len(vietnamese_text)} ký tự, {vietnamese_pages} trang")

                # Format file Vietnamese
                print("\n🎨 Đang format file Vietnamese...")
                TaskFile._format_word_document(vietnamese_docx)

            if english_docx:
                english_text = TaskFile._extract_text_from_docx(english_docx)
                # Làm sạch English text (đã được clean trong _extract_text_from_docx, nhưng đảm bảo lần nữa)
                english_text = TaskFile._clean_ocr_text(english_text)
                english_pages = TaskFile._count_pages_in_docx(english_docx)
                print(f"✅ Đã đọc English (đã làm sạch): {len(english_text)} ký tự, {english_pages} trang")

                # Format file English
                print("\n🎨 Đang format file English...")
                TaskFile._format_word_document(english_docx)

            # Validation cuối cùng trước khi tiếp tục
            if not vietnamese_text or len(vietnamese_text) < 100:
                print(f"❌ Vietnamese text quá ngắn hoặc rỗng ({len(vietnamese_text)} ký tự)")
                print(f"   Có thể OCR thất bại hoặc chỉ xử lý được 1 trang")
                return {'success': False, 'error': 'Vietnamese text too short'}

            if not english_text or len(english_text) < 100:
                print(f"❌ English text quá ngắn hoặc rỗng ({len(english_text)} ký tự)")
                print(f"   Có thể dịch thất bại hoặc chỉ xử lý được 1 trang")
                return {'success': False, 'error': 'English text too short'}

            # So sánh độ dài Vietnamese vs English (thường English dài hơn ~10-30%)
            vn_len = len(vietnamese_text)
            en_len = len(english_text)
            ratio = en_len / vn_len if vn_len > 0 else 0

            print(f"\n📊 So sánh độ dài:")
            print(f"   • Vietnamese: {vn_len} ký tự")
            print(f"   • English: {en_len} ký tự")
            print(f"   • Tỷ lệ EN/VN: {ratio:.2f}")

            if ratio < 0.5 or ratio > 3.0:
                print(f"⚠️  Tỷ lệ bất thường! Có thể OCR/dịch bị lỗi")
                print(f"   Kiểm tra lại file Vietnamese.docx và English.docx")

            # Kiểm tra DocList
            doclist_results = []
            doc_list = get_doclist()

            if doc_list and english_docx:
                print(f"\n📋 Kiểm tra DocList: {len(doc_list)} tài liệu...")
                doclist_results = self._process_doclist_with_gemini(english_docx, doc_list)

                if doclist_results:
                    print(f"✅ Hoàn tất DocList: {len(doclist_results)} tài liệu (đã lọc bỏ tài liệu không tồn tại)")

            # Lưu DocList vào file Excel riêng NGAY SAU KHI NHẬN DẠNG
            doclist_excel_path = None
            split_files_map = {}
            if doclist_results:
                # Bước 1: Tạo file DocList Excel TRƯỚC (không có cột FileE)
                print("\n💾 Bước 1: Tạo file DocList tạm thời...")
                temp_excel_path = TaskFile._save_doclist_to_excel(pdf_path, doclist_results)

                if temp_excel_path and english_docx:
                    # Bước 2: Tách file Word dựa trên Excel vừa tạo
                    print("\n✂️  Bước 2: Tách file Word tiếng Anh...")
                    split_files_map = TaskFile._split_documents_from_doclist(temp_excel_path, english_docx)
                    if split_files_map:
                        print(f"✅ Đã tách thành công {len(split_files_map)} file")

                    # Bước 3: Tạo lại file DocList với cột FileE
                    print("\n💾 Bước 3: Lưu lại DocList với cột FileE...")
                    doclist_excel_path = TaskFile._save_doclist_to_excel(pdf_path, doclist_results, split_files_map)
                    if doclist_excel_path:
                        print(f"✅ Đã lưu file DocList cuối cùng: {os.path.basename(doclist_excel_path)}")

                        # Bước 4: TỰ ĐỘNG CHIẾT XUẤT DỮ LIỆU FORM
                        print("\n🤖 Bước 4: Tự động chiết xuất dữ liệu Form...")
                        self.chiet_xuat_du_lieu_form(doclist_excel_path)
                else:
                    # Nếu không có english_docx, chỉ lưu DocList không có FileE
                    doclist_excel_path = TaskFile._save_doclist_to_excel(pdf_path, doclist_results)
                    if doclist_excel_path:
                        print(f"✅ Đã lưu file DocList (không tách file): {os.path.basename(doclist_excel_path)}")

            # KHÔNG lưu file OCR_Translation (đã bỏ theo yêu cầu)
            # excel_path = self._save_ocr_translation_to_excel(
            #     pdf_path, vietnamese_text, english_text, doclist_results
            # )

            print("\n✅ HOÀN TẤT GEMINI LẦN 1")
            if vietnamese_pages > 0 and english_pages > 0:
                print(f"   📄 Vietnamese: {vietnamese_pages} trang, {vn_len} ký tự")
                print(f"   📄 English: {english_pages} trang, {en_len} ký tự")
            else:
                print(f"   📄 Vietnamese: {vn_len} ký tự")
                print(f"   📄 English: {en_len} ký tự")
            print(f"   📋 DocList: {len(doclist_results)} tài liệu")
            if doclist_excel_path:
                print(f"   💾 Đã lưu: {os.path.basename(doclist_excel_path)}")
            if split_files_map:
                print(f"   ✂️  Đã tách: {len(split_files_map)} file Word")
            print("="*70)

            return {
                'success': True,
                'vietnamese_text': vietnamese_text,
                'english_text': english_text,
                'doclist_results': doclist_results,
                'doclist_excel_path': doclist_excel_path,
                'split_files': list(split_files_map.values()) if split_files_map else [],
                'vietnamese_pages': vietnamese_pages if vietnamese_pages > 0 else None,
                'english_pages': english_pages if english_pages > 0 else None
            }

        except Exception as e:
            print(f"⚠️  Lỗi trong Gemini lần 1: {e}")
            import traceback
            traceback.print_exc()
            return {'success': False}

    def _split_english_docx_by_pages(self, source_docx: str, page_from: int, page_to: int, output_path: str) -> bool:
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

            print(f"   📄 Đang tách trang {page_from}-{page_to} từ {os.path.basename(source_docx)}...")

            # Bước 1: Copy toàn bộ file gốc
            import shutil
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

    def _split_documents_from_doclist(self, doclist_excel_path: str, english_docx: str) -> dict:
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
                    success = self._split_english_docx_by_pages(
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

    def _format_word_document(self, docx_path: str) -> bool:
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

    def xu_ly_gemini(self):
        """Xử lý file PDF bằng Gemini API - CHẠY TRONG THREAD RIÊNG"""
        try:
            # Lấy đường dẫn file từ label FileBHB
            file_path = self.FileBHB.text()

            # Kiểm tra xem đã chọn file chưa
            if not file_path or file_path.strip() == "":
                QMessageBox.warning(
                    self,
                    "Chưa chọn file",
                    "Vui lòng chọn file PDF trước khi xử lý!"
                )
                print("⚠️  Chưa chọn file PDF")
                return

            # Kiểm tra nếu worker đang chạy
            if self.gemini_worker and self.gemini_worker.isRunning():
                QMessageBox.warning(
                    self,
                    "Đang xử lý",
                    "Gemini đang xử lý file khác. Vui lòng đợi hoàn tất!"
                )
                return

            # Vô hiệu hóa button GeminiTool
            self.GeminiTool.setEnabled(False)
            self.GeminiTool.setText("Đang xử lý...")

            # Cập nhật trạng thái
            self.trangthai.setText("Processing...")
            self.trangthai.setStyleSheet("background-color: orange; color: white;")

            print("\n🚀 Khởi động worker thread để xử lý Gemini...")

            # Tạo và khởi động worker thread
            self.gemini_worker = GeminiWorkerThread(self, file_path)

            # Kết nối signals
            self.gemini_worker.progress_update.connect(self._on_gemini_progress)
            self.gemini_worker.processing_complete.connect(self._on_gemini_complete)
            self.gemini_worker.processing_error.connect(self._on_gemini_error)
            self.gemini_worker.finished.connect(self._on_gemini_finished)

            # Bắt đầu xử lý
            self.gemini_worker.start()

        except Exception as e:
            # Kích hoạt lại button nếu có lỗi
            self.GeminiTool.setEnabled(True)
            self.GeminiTool.setText("Xử lý")
            self.trangthai.setText("Error")
            self.trangthai.setStyleSheet("background-color: red; color: white;")

            print(f"⚠️  Lỗi khi khởi động Gemini worker: {e}")
            import traceback
            traceback.print_exc()

            QMessageBox.critical(
                self,
                "Lỗi",
                f"Có lỗi xảy ra:\n{str(e)}\n\nXem chi tiết trong console."
            )

    def _on_gemini_progress(self, message):
        """Slot nhận cập nhật tiến trình từ worker thread"""
        print(f"📊 Progress: {message}")
        self.trangthai.setText(message)

    def _on_gemini_complete(self, result):
        """Slot nhận kết quả thành công từ worker thread"""
        try:
            print("\n✅ Gemini hoàn thành thành công!")

            excel_path = result.get('excel_path', 'N/A')
            doclist_count = result.get('doclist_count', 0)
            vietnamese_pages = result.get('vietnamese_pages')
            english_pages = result.get('english_pages')

            # Cập nhật trạng thái
            self.trangthai.setText("Completed")
            self.trangthai.setStyleSheet("background-color: green; color: white;")

            # Hiển thị thông báo
            message = f"Xử lý PDF hoàn tất!\n\n"
            if vietnamese_pages and english_pages:
                message += f"Vietnamese: {vietnamese_pages} trang\n"
                message += f"English: {english_pages} trang\n"
            message += f"DocList: {doclist_count} tài liệu\n\n"
            message += f"File Excel: {os.path.basename(excel_path)}"

            QMessageBox.information(
                self,
                "Hoàn thành",
                message
            )

        except Exception as e:
            print(f"⚠️  Lỗi trong _on_gemini_complete: {e}")
            import traceback
            traceback.print_exc()

    def _on_gemini_error(self, error_message):
        """Slot nhận thông báo lỗi từ worker thread"""
        print(f"\n❌ Gemini báo lỗi: {error_message}")

        # Cập nhật trạng thái
        self.trangthai.setText("Error")
        self.trangthai.setStyleSheet("background-color: red; color: white;")

        # Hiển thị thông báo lỗi
        QMessageBox.critical(
            self,
            "Lỗi Gemini",
            error_message
        )

    def _on_gemini_finished(self):
        """Slot được gọi khi worker thread kết thúc (dù thành công hay thất bại)"""
        print("🏁 Worker thread đã kết thúc")

        # Kích hoạt lại button GeminiTool
        self.GeminiTool.setEnabled(True)
        self.GeminiTool.setText("Xử lý")

        # Nếu trạng thái vẫn là "Processing...", đổi về "Ready"
        if self.trangthai.text() == "Processing...":
            self.trangthai.setText("Ready")
            self.trangthai.setStyleSheet("")

    def show_xeploai_menu(self, position, table_widget):
        """Hiển thị menu danh sách xếp loại khi click chuột phải vào bảng xếp loại (chỉ cho cột 1 và 2)"""
        try:
            from PyQt6.QtWidgets import QMenu
            from PyQt6.QtGui import QAction

            if not self.danhsach_xeploai:
                print("⚠️  Danh sách xếp loại trống")
                return

            # Lấy vị trí ô được click - sử dụng indexAt thay vì itemAt để xử lý cả ô đang edit
            index = table_widget.indexAt(position)
            if not index.isValid():
                print("⚠️  Không click vào ô hợp lệ nào")
                return

            row = index.row()
            col = index.column()

            # Chỉ hiển thị menu nếu click vào cột 1 hoặc cột 2 (index 0 hoặc 1)
            if col not in [0, 1]:
                print(f"ℹ️  Click vào cột {col+1} - Menu chỉ hiển thị cho cột 1 và 2")
                return

            table_name = table_widget.objectName()
            print(f"🖱️  Click chuột phải tại [{row+1},{col+1}] trong {table_name}")

            # Đóng editor nếu đang mở (chỉ khi có item)
            current_item = table_widget.item(row, col)
            if current_item:
                table_widget.closePersistentEditor(current_item)

            # Tạo context menu tùy chỉnh (không có menu mặc định như Undo, Redo, Cut, Copy, Paste)
            menu = QMenu(self)
            menu.setStyleSheet("QMenu { font-size: 11pt; }")  # Tùy chỉnh style nếu cần

            # Thêm các mục xếp loại vào menu với lambda đóng menu sau khi chọn
            for xeploai in self.danhsach_xeploai:
                action = QAction(xeploai, self)
                action.triggered.connect(
                    lambda checked, x=xeploai, t=table_widget, r=row, c=col, m=menu: 
                    self._apply_and_close_menu(x, t, r, c, m)
                )
                menu.addAction(action)

            # Hiển thị menu tại vị trí con trỏ chuột (chuyển đổi tọa độ viewport sang global)
            global_pos = table_widget.viewport().mapToGlobal(position)
            menu.exec(global_pos)

        except Exception as e:
            print(f"⚠️  Lỗi khi hiển thị menu xếp loại: {e}")
            import traceback
            traceback.print_exc()

    def _apply_and_close_menu(self, xeploai, table_widget, row, col, menu):
        """Áp dụng giá trị và đóng menu ngay lập tức"""
        try:
            # Đóng menu TRƯỚC khi set giá trị
            menu.close()
            # Gọi hàm apply
            self.apply_xeploai_to_cell(xeploai, table_widget, row, col)
        except Exception as e:
            print(f"⚠️  Lỗi trong _apply_and_close_menu: {e}")

    def apply_xeploai_to_cell(self, xeploai, table_widget, row, col):
        """Áp dụng giá trị xếp loại cho ô được click"""
        try:
            from PyQt6.QtWidgets import QTableWidgetItem

            table_name = table_widget.objectName()

            print(f"\n📝 Đang áp dụng '{xeploai}' cho ô [{row+1},{col+1}] trong bảng {table_name}...")

            # Đóng edit mode TRƯỚC KHI set giá trị
            current_item = table_widget.item(row, col)
            if current_item:
                table_widget.closePersistentEditor(current_item)

            # Cập nhật chỉ ô được click
            item = QTableWidgetItem(xeploai)
            table_widget.setItem(row, col, item)

            # Clear selection và focus để đảm bảo menu biến mất
            table_widget.setCurrentItem(None)
            table_widget.clearSelection()
            table_widget.clearFocus()

            print(f"✅ Đã cập nhật ô [{row+1},{col+1}] = '{xeploai}' trong {table_name}")

        except Exception as e:
            print(f"⚠️  Lỗi khi áp dụng xếp loại cho ô: {e}")
            import traceback
            traceback.print_exc()

    def setup_drag_drop(self):
        """Thiết lập drag & drop cho tất cả text widgets bằng chuột trái"""
        try:
            print("\n🔧 Đang thiết lập drag & drop...")

            # Tạo event filter
            self.drag_drop_filter = TextWidgetDragDropFilter(self)

            # Đếm số widget được setup
            count = 0

            # Cài đặt cho tất cả QLineEdit
            for widget in self.findChildren(QLineEdit):
                widget.setAcceptDrops(True)
                widget.setDragEnabled(True)
                widget.installEventFilter(self.drag_drop_filter)
                count += 1

            # Cài đặt cho tất cả QTextEdit
            for widget in self.findChildren(QTextEdit):
                widget.setAcceptDrops(True)
                widget.installEventFilter(self.drag_drop_filter)
                count += 1

            # Cài đặt cho tất cả QPlainTextEdit
            for widget in self.findChildren(QPlainTextEdit):
                widget.setAcceptDrops(True)
                widget.installEventFilter(self.drag_drop_filter)
                count += 1

            print(f"✅ Đã thiết lập drag & drop cho {count} widgets")
            print("   📝 Cách sử dụng:")
            print("      1. Nhấn giữ chuột TRÁI vào ô cần kéo")
            print("      2. Kéo đến ô đích (ô đích sẽ có viền xanh)")
            print("      3. Thả chuột để đổi chỗ dữ liệu")

        except Exception as e:
            print(f"⚠️  Lỗi khi thiết lập drag & drop: {e}")
            import traceback
            traceback.print_exc()

    def _read_prompt_from_sheet(self, sheet_name: str) -> list:
        """Đọc prompt từ sheet có tên trùng với Ký hiệu văn bản

        Cấu trúc sheet:
        - Cột A: Từ khóa cần chiết xuất (key)
        - Cột B:F: Prompt mô tả (các ô có dữ liệu sẽ được nối lại)

        Args:
            sheet_name: Tên sheet (trùng với Ký hiệu văn bản)

        Returns:
            list of tuples: [(key, prompt_description), ...]
        """
        try:
            print(f"\n📖 Đọc prompt từ sheet: '{sheet_name}'")
            print("="*70)

            # Sử dụng hàm từ cache đã implement
            from LayDulieubandau import get_sheet_data

            # Lấy dữ liệu từ cache
            sheet_data = get_sheet_data(sheet_name)

            if not sheet_data:
                print(f"⚠️  Không có dữ liệu cho sheet '{sheet_name}'")
                print(f"   Sheet này có thể chưa được tải vào cache")
                return []

            # Kiểm tra kiểu dữ liệu
            if not isinstance(sheet_data, list):
                print(f"❌ Lỗi: sheet_data không phải list, mà là {type(sheet_data)}")
                return []

            if len(sheet_data) == 0:
                print(f"⚠️  Sheet '{sheet_name}' trống")
                return []

            # Debug: Hiển thị kiểu dữ liệu của dòng đầu
            print(f"🔍 Debug: Kiểu dữ liệu dòng đầu: {type(sheet_data[0])}")
            if isinstance(sheet_data[0], (list, tuple)) and len(sheet_data[0]) > 0:
                print(f"   Số cột: {len(sheet_data[0])}")
                print(f"   Dòng đầu (preview): {sheet_data[0][:3]}...")

            prompts = []

            # Xử lý dữ liệu từ cache (list of lists)
            # Bỏ qua dòng đầu tiên nếu là header
            data_rows = sheet_data[1:] if len(sheet_data) > 1 else sheet_data

            print(f"📊 Tìm thấy {len(data_rows)} dòng dữ liệu (đã bỏ header)")
            print()

            for idx, row in enumerate(data_rows, start=2):  # Start từ 2 vì bỏ header
                try:
                    # Kiểm tra kiểu dữ liệu của row
                    if not isinstance(row, (list, tuple)):
                        print(f"⚠️  Dòng {idx}: Không phải list/tuple, mà là {type(row)} - bỏ qua")
                        continue

                    if len(row) < 2:  # Cần ít nhất cột A và B
                        print(f"⚠️  Dòng {idx}: Chỉ có {len(row)} cột - cần ít nhất 2 cột")
                        continue

                    # Cột A (index 0): Từ khóa (key)
                    key = str(row[0]).strip() if len(row) > 0 and row[0] else ""

                    # Bỏ qua dòng nếu không có key
                    if not key:
                        continue

                    # Cột B:F (index 1-5): Prompt (nối các ô có dữ liệu)
                    prompt_parts = []
                    for col_idx in range(1, min(6, len(row))):  # Cột B=1, C=2, D=3, E=4, F=5
                        try:
                            cell_value = str(row[col_idx]).strip() if row[col_idx] else ""
                            if cell_value:  # Chỉ thêm nếu ô có dữ liệu
                                prompt_parts.append(cell_value)
                        except (IndexError, TypeError) as e:
                            print(f"⚠️  Dòng {idx}, cột {col_idx}: Lỗi đọc cell - {e}")
                            continue

                    # Nối các phần của prompt
                    prompt_description = " ".join(prompt_parts)

                    # Bỏ qua nếu không có prompt
                    if not prompt_description:
                        print(f"⚠️  Dòng {idx}: Key '{key}' - không có prompt (cột B:F trống)")
                        continue

                    # Thêm vào danh sách
                    prompts.append((key, prompt_description))

                    # Hiển thị chi tiết
                    print(f"✓ Dòng {idx}: {key}")
                    print(f"   📝 Prompt: {prompt_description}")
                    print()

                except Exception as e:
                    print(f"❌ Lỗi xử lý dòng {idx}: {e}")
                    import traceback
                    traceback.print_exc()
                    continue

            print("="*70)
            print(f"✅ Đã đọc thành công {len(prompts)} prompts từ sheet '{sheet_name}'")
            print("="*70)

            return prompts

        except Exception as e:
            print(f"⚠️  Lỗi khi đọc prompt từ sheet '{sheet_name}': {e}")
            import traceback
            traceback.print_exc()
            return []

    def _extract_data_from_form_with_gemini(self, word_file: str, prompts: dict) -> dict:
        """Gọi Gemini để chiết xuất dữ liệu từ file Word theo prompt

        Args:
            word_file: Đường dẫn file Word cần chiết xuất
            prompts: Dict chứa text_prompts và table_prompts

        Returns:
            dict chứa:
            - 'text_data': dict {tên_trường: giá_trị}
            - 'table_data': dict {tên_bảng: [[row1], [row2], ...]}
        """
        try:
            print(f"\n🤖 Chiết xuất dữ liệu từ: {os.path.basename(word_file)}")

            # Đọc API key
            from XulybangGemini import get_gemini_api_key_from_sheet
            api_key = get_gemini_api_key_from_sheet()
            if not api_key:
                print("❌ Không thể lấy API key")
                return {'text_data': {}, 'table_data': {}}

            # Trích xuất text từ file Word
            document_text = TaskFile._extract_text_from_docx(word_file)
            if not document_text:
                print("⚠️  Không thể đọc nội dung từ file Word")
                return {'text_data': {}, 'table_data': {}}

            # Tạo session ID unique
            session_id = str(uuid.uuid4())
            timestamp = datetime.now().isoformat()

            # Tạo prompt cho các fields
            fields_prompts_str = ""
            if prompts:
                fields_prompts_str = "\n".join([
                    f"{key}: {desc}" for key, desc in prompts
                ])

            # Tạo prompt chính
            main_prompt = f"""=== SESSION INFORMATION ===
SESSION_ID: {session_id}
TIMESTAMP: {timestamp}
DOCUMENT_FILE: {os.path.basename(word_file)}

=== EXTRACTION TASK ===
Extract information from this document according to the following field definitions:

FIELDS TO EXTRACT:
{fields_prompts_str if fields_prompts_str else "None"}

=== DOCUMENT CONTENT ===
{document_text}

=== OUTPUT FORMAT ===
Return a JSON object with keys matching the field names above:
{{
    "field1": "extracted_value1",
    "field2": "extracted_value2",
    ...
}}

Rules:
1. Use the exact field names (keys) from the FIELDS TO EXTRACT section
2. Return empty string "" if data not found for a field
3. For multi-line or structured data, use newline separator "\\n"
4. Extract ONLY from the document content above
5. Return ONLY valid JSON, no markdown, no additional text
6. All extracted results should use the English version, and any proper names of people or places must be converted to a non-accented form.
"""

            print("📤 Đang gửi yêu cầu chiết xuất đến Gemini...")

            import google.generativeai as genai
            genai.configure(api_key=api_key)

            # Thử các model
            from XulybangGemini import GEMINI_MODELS

            for model_name in GEMINI_MODELS:
                try:
                    print(f"   🔧 Thử model: {model_name}")
                    model = genai.GenerativeModel(model_name)

                    # Sử dụng retry mechanism
                    result_dict = self._call_gemini_with_retry(
                        model,
                        main_prompt,
                        max_attempts=3,
                        use_image=False
                    )

                    if result_dict:
                        # Lọc bỏ các field rỗng
                        extracted_data = {k: v for k, v in result_dict.items() if v}

                        print(f"✅ Chiết xuất thành công:")
                        print(f"   • Tổng số fields: {len(result_dict)}")
                        print(f"   • Fields có dữ liệu: {len(extracted_data)}")

                        # Hiển thị preview
                        for key, value in list(extracted_data.items())[:5]:
                            preview = str(value)[:50]
                            print(f"      - {key}: {preview}{'...' if len(str(value)) > 50 else ''}")

                        return result_dict

                except Exception as e:
                    print(f"⚠️  Model {model_name} thất bại: {str(e)[:100]}")
                    continue

            print("❌ Tất cả model đều thất bại")
            return {'text_data': {}, 'table_data': {}}

        except Exception as e:
            print(f"⚠️  Lỗi trong _extract_data_from_form_with_gemini: {e}")
            import traceback
            traceback.print_exc()
            return {'text_data': {}, 'table_data': {}}

    def _save_extracted_data_to_excel(self, word_file: str, extracted_data: dict) -> str:
        """Lưu dữ liệu đã chiết xuất vào file Excel theo format mới:
        - Sheet đầu tiên: Dữ liệu không phải bảng (2 cột: Từ khóa, Dữ liệu)
        - Các sheet tiếp theo: Mỗi bảng một sheet, bắt đầu từ ô A1

        Args:
            word_file: Đường dẫn file Word gốc
            extracted_data: Dict chứa dữ liệu đã chiết xuất

        Returns:
            Đường dẫn file Excel đã lưu
        """
        try:
            # Tạo tên file Excel (cùng tên với file Word)
            excel_path = os.path.splitext(word_file)[0] + ".xlsx"

            print(f"\n💾 Đang lưu kết quả vào: {os.path.basename(excel_path)}")

            with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
                # Phân loại dữ liệu: bảng và không phải bảng
                non_table_data = {}
                table_data = {}

                for key, value in extracted_data.items():

                    # 🔥 Quy tắc mới: nếu key chứa "_b_" thì coi là bảng
                    if "_b_" in key:
                        table_data[key] = value
                    else:
                        # Dữ liệu không phải bảng
                        non_table_data[key] = "" if value is None else str(value)

                # Sheet đầu tiên: Dữ liệu không phải bảng (2 cột)
                if non_table_data:
                    # Tạo DataFrame với 2 cột: Từ khóa, Dữ liệu chiết xuất
                    df_non_table = pd.DataFrame([
                        {"Từ khóa": key, "Dữ liệu chiết xuất": value}
                        for key, value in non_table_data.items()
                    ])
                    df_non_table.to_excel(writer, sheet_name='KeyList', index=False)
                    print(f"   ✓ Đã ghi sheet 'Dữ liệu chính': {len(non_table_data)} trường (2 cột)")

                    # Hiển thị preview
                    print(f"\n   📋 Preview dữ liệu không phải bảng:")
                    for key, value in list(non_table_data.items())[:5]:
                        preview = str(value)[:40]
                        print(f"      • {key}: {preview}{'...' if len(str(value)) > 40 else ''}")
                    if len(non_table_data) > 5:
                        print(f"      ... và {len(non_table_data) - 5} trường khác")

                # Các sheet tiếp theo: Mỗi bảng một sheet
                if table_data:
                    print(f"\n   📊 Đang ghi {len(table_data)} bảng vào các sheet riêng:")
                    for table_name, table_content in table_data.items():
                        try:
                            # Chuẩn hóa tên sheet (Excel giới hạn 31 ký tự)
                            safe_sheet_name = str(table_name)[:31]
                            safe_sheet_name = re.sub(r'[\\/*?:\[\]]', '_', safe_sheet_name)

                            # Chuyển table_content thành DataFrame
                            if isinstance(table_content[0], dict):
                                # List of dicts
                                df_table = pd.DataFrame(table_content)
                            else:
                                # List of lists
                                df_table = pd.DataFrame(table_content)

                            # Ghi vào sheet, bắt đầu từ A1
                            df_table.to_excel(writer, sheet_name=safe_sheet_name, index=False, startrow=0, startcol=0)
                            print(f"      ✓ Sheet '{safe_sheet_name}': {len(table_content)} dòng x {len(df_table.columns)} cột")

                        except Exception as e:
                            print(f"      ⚠️  Lỗi khi ghi bảng '{table_name}': {e}")
                            continue

            print(f"✅ Đã lưu file: {os.path.basename(excel_path)}")
            return excel_path

        except Exception as e:
            print(f"⚠️  Lỗi khi lưu Excel: {e}")
            import traceback
            traceback.print_exc()
            return None

    def chiet_xuat_du_lieu_form_wrapper(self):
        """Wrapper để gọi từ UI - tự động tìm file DocList và xử lý TẤT CẢ file Form"""
        try:
            print("\n" + "="*70)
            print("🚀 BẮT ĐẦU CHIẾT XUẤT TỰ ĐỘNG TOÀN BỘ FILE FORM")
            print("="*70)

            # Thử tìm file DocList gần nhất trong thư mục hiện tại
            pdf_path = self.FileBHB.text()

            if not pdf_path or not os.path.exists(pdf_path):
                QMessageBox.warning(
                    self,
                    "Chưa chọn file PDF",
                    "Vui lòng chọn file PDF trước khi chiết xuất dữ liệu Form!"
                )
                print("⚠️  Chưa chọn file PDF")
                return

            # Tìm file Doclist_*.xlsx trong cùng thư mục
            pdf_dir = os.path.dirname(pdf_path)
            pdf_name = os.path.splitext(os.path.basename(pdf_path))[0]
            doclist_file = os.path.join(pdf_dir, f"Doclist_{pdf_name}.xlsx")

            if not os.path.exists(doclist_file):
                QMessageBox.warning(
                    self,
                    "Không tìm thấy DocList",
                    f"Không tìm thấy file DocList:\n{os.path.basename(doclist_file)}\n\n"
                    f"Vui lòng chạy Gemini Tool trước để tạo DocList!"
                )
                print(f"❌ Không tìm thấy file DocList: {doclist_file}")
                return

            print(f"✓ Tìm thấy file DocList: {os.path.basename(doclist_file)}")

            # Gọi hàm chiết xuất tự động
            self.chiet_xuat_du_lieu_form(doclist_file)

        except Exception as e:
            print(f"⚠️  Lỗi trong wrapper: {e}")
            import traceback
            traceback.print_exc()
            QMessageBox.critical(
                self,
                "Lỗi",
                f"Có lỗi xảy ra:\n{str(e)}"
            )

    def chiet_xuat_du_lieu_form(self, doclist_excel_path: str = None):
        """Chiết xuất TỰ ĐỘNG dữ liệu từ TẤT CẢ file Word đã tách (loại Form) theo prompt tương ứng

        Args:
            doclist_excel_path: Đường dẫn file DocList Excel. Nếu None, sẽ yêu cầu chọn file.
        """
        try:
            print("\n" + "="*70)
            print("📋 CHIẾT XUẤT TỰ ĐỘNG TOÀN BỘ FILE FORM")
            print("="*70)

            # Nếu không có đường dẫn, cho phép chọn file
            if not doclist_excel_path:
                doclist_excel_path, _ = QFileDialog.getOpenFileName(
                    self,
                    "Chọn file DocList Excel",
                    "",
                    "Excel Files (*.xlsx);;All Files (*)"
                )

                if not doclist_excel_path:
                    print("📝 Người dùng hủy chọn file")
                    return

            if not os.path.exists(doclist_excel_path):
                print(f"❌ Không tìm thấy file: {doclist_excel_path}")
                QMessageBox.warning(
                    self,
                    "Lỗi",
                    f"Không tìm thấy file DocList:\n{doclist_excel_path}"
                )
                return

            # Đọc DocList_ChiTiet
            print(f"\n📖 Đọc file DocList: {os.path.basename(doclist_excel_path)}")
            df = pd.read_excel(doclist_excel_path, sheet_name='DocList_ChiTiet')

            # Lọc các dòng có Loại VB = "Form"
            df_forms = df[df['Loại VB'] == 'Form']

            if df_forms.empty:
                print("⚠️  Không có văn bản loại Form trong DocList")
                QMessageBox.information(
                    self,
                    "Thông báo",
                    "Không có văn bản loại Form để chiết xuất!"
                )
                return

            print(f"✅ Tìm thấy {len(df_forms)} văn bản loại Form")
            print(f"📋 Danh sách các file Form:")
            for idx, row in df_forms.iterrows():
                ky_hieu = str(row.get('Ký hiệu', '')).strip()
                file_e = str(row.get('FileE', '')).strip()
                print(f"   {idx+1}. {ky_hieu} → {file_e}")
            print()

            # Lấy thư mục chứa các file đã tách
            split_folder = os.path.join(os.path.dirname(doclist_excel_path), "Split_Documents")

            if not os.path.exists(split_folder):
                print(f"❌ Không tìm thấy thư mục Split_Documents: {split_folder}")
                QMessageBox.warning(
                    self,
                    "Lỗi",
                    f"Không tìm thấy thư mục chứa file đã tách:\n{split_folder}"
                )
                return

            # Xử lý từng file Form
            success_count = 0
            fail_count = 0

            for idx, row in df_forms.iterrows():
                try:
                    ky_hieu = str(row.get('Ký hiệu', '')).strip()
                    file_e = str(row.get('FileE', '')).strip()

                    if not file_e:
                        print(f"\n⚠️  Bỏ qua: Ký hiệu '{ky_hieu}' - không có tên file")
                        fail_count += 1
                        continue

                    word_file_path = os.path.join(split_folder, file_e)

                    if not os.path.exists(word_file_path):
                        print(f"\n⚠️  Bỏ qua: Không tìm thấy file '{file_e}'")
                        fail_count += 1
                        continue

                    print(f"\n{'='*70}")
                    print(f"📄 [{idx+1}/{len(df_forms)}] Đang xử lý: {file_e}")
                    print(f"   Ký hiệu: {ky_hieu}")

                    # Đọc prompt từ sheet có tên trùng với Ký hiệu
                    prompts = self._read_prompt_from_sheet(ky_hieu)

                    if not prompts or len(prompts) == 0:
                        print(f"⚠️  Không có prompt cho '{ky_hieu}', bỏ qua")
                        print(f"   ℹ️  Có thể sheet '{ky_hieu}' không tồn tại hoặc không có dữ liệu")
                        print(f"   ℹ️  File vẫn được lưu trong Split_Documents")
                        continue

                    print(f"✅ Đã đọc {len(prompts)} prompts từ sheet '{ky_hieu}'")

                    # Chiết xuất dữ liệu bằng Gemini
                    extracted_data = self._extract_data_from_form_with_gemini(word_file_path, prompts)

                    # Lưu kết quả vào Excel
                    excel_path = self._save_extracted_data_to_excel(word_file_path, extracted_data)

                    if excel_path:
                        success_count += 1
                        print(f"✅ Hoàn thành: {os.path.basename(excel_path)}")
                    else:
                        fail_count += 1

                except Exception as e:
                    print(f"\n❌ Lỗi khi xử lý file '{file_e}': {e}")
                    fail_count += 1
                    continue

            # Hiển thị thông báo hoàn thành
            print(f"\n{'='*70}")
            print(f"✅ HOÀN TẤT CHIẾT XUẤT DỮ LIỆU FORM")
            print(f"   • Thành công: {success_count}/{len(df_forms)}")
            print(f"   • Thất bại: {fail_count}/{len(df_forms)}")
            print("="*70)

            """QMessageBox.information(
                self,
                "Hoàn thành",
                f"Đã chiết xuất dữ liệu từ các file Form!\n\n"
                f"Thành công: {success_count}/{len(df_forms)}\n"
                f"Thất bại: {fail_count}/{len(df_forms)}\n\n"
                f"Các file Excel đã được lưu cùng thư mục với file Word."
            )"""

        except Exception as e:
            print(f"⚠️  Lỗi trong chiet_xuat_du_lieu_form: {e}")
            import traceback
            traceback.print_exc()
            QMessageBox.critical(
                self,
                "Lỗi",
                f"Có lỗi xảy ra khi chiết xuất dữ liệu Form:\n{str(e)}\n\n"
                f"Chi tiết xem trong console."
            )


def main():
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()

    # Force UI update để hiển thị form
    app.processEvents()

    # Hiển thị thông báo sau khi form đã hiển thị (1000ms delay để đảm bảo form render hoàn toàn)
    from PyQt6.QtCore import QTimer
    QTimer.singleShot(1000, window.show_startup_message)

    sys.exit(app.exec())


if __name__ == '__main__':
    main()