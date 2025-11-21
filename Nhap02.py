import sys
import os
import shutil
import re
import zipfile
import pandas as pd
import difflib
import json
import subprocess
import platform
from PyQt6.QtWidgets import QApplication, QMainWindow, QFileDialog, QMessageBox, QLineEdit, QTextEdit, QPlainTextEdit, QStyledItemDelegate
from PyQt6 import uic
from PyQt6.QtGui import QRegularExpressionValidator, QDrag
from PyQt6.QtCore import QRegularExpression, Qt, QEvent, QObject, QMimeData, QByteArray
from LayDulieubandau import (
    layagencylist, get_prompt_bhb, get_api_list, load_initial_data,
    get_prompt_general, get_prompt_bhb_full, get_prompt_hb_namtruonglop, get_prompt_hb_lop10,
    get_custom_dict, get_prompt_hb_bangdiem, get_prompt_hb_xeploai
)
from Kiemtrangay import kiem_tra_ngay
from XulybangGemini import process_with_geminitool
import unicodedata
from mailmerge import MailMerge
from lxml import etree
from docx import Document
from docx.shared import Pt, Inches
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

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

    def __init__(self, parent_window, column_filter=None, menu_type='xeploai'):
        super().__init__(parent_window)
        self.parent_window = parent_window
        self.column_filter = column_filter if column_filter else []
        self.menu_type = menu_type  # 'xeploai' hoặc 'monhoc'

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
                        # Hiển thị menu tùy chỉnh theo loại
                        position = obj.mapTo(table_widget.viewport(), event.pos())
                        if self.menu_type == 'monhoc':
                            self.parent_window.show_monhoc_menu(position, table_widget)
                        else:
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

        self.HB_namloptruong.setColumnWidth(0, 100)
        self.HB_namloptruong.setColumnWidth(1, 75)
        self.HB_namloptruong.setColumnWidth(2, 300)
        self.HB_namloptruong.setColumnWidth(3, 100)

        self.HB_diem10.setColumnWidth(0, 250)
        self.HB_diem10.setColumnWidth(1, 100)
        self.HB_diem10.setColumnWidth(2, 100)
        self.HB_diem10.setColumnWidth(3, 100)

        self.HB_diem11.setColumnWidth(0, 250)
        self.HB_diem11.setColumnWidth(1, 100)
        self.HB_diem11.setColumnWidth(2, 100)
        self.HB_diem11.setColumnWidth(3, 100)

        self.HB_diem12.setColumnWidth(0, 250)
        self.HB_diem12.setColumnWidth(1, 100)
        self.HB_diem12.setColumnWidth(2, 100)
        self.HB_diem12.setColumnWidth(3, 100)





        print(f"✓ Đã load UI file: {ui_path}")

        # Kích hoạt drag & drop cho tất cả text widgets bằng event filter
        self.setup_drag_drop()

        # Tải dữ liệu ban đầu từ Google Sheets (cache 1 lần)
        load_initial_data()

        # Gọi hàm lấy dữ liệu từ Google Sheets
        print("\n📥 Đang tải danh sách khách hàng...")
        danhsach_khachhang = layagencylist()

        # Đưa dữ liệu vào combobox DsKhachhang
        if danhsach_khachhang:
            self.DsKhachhang.clear()  # Xóa dữ liệu cũ (nếu có)
            self.DsKhachhang.addItem("")  # Thêm mục trống làm mặc định
            self.DsKhachhang.addItems(danhsach_khachhang)
            self.DsKhachhang.setCurrentIndex(0)  # Đặt mục trống làm lựa chọn mặc định
            print(f"✅ Đã thêm {len(danhsach_khachhang)} mục vào danh sách khách hàng")
        else:
            print("⚠️  Không có dữ liệu để thêm vào danh sách khách hàng")

        # Load danh sách tỉnh từ cột C (từ dòng 2) của sheet AgencyList
        print("\n Đang tải danh sách tỉnh...")
        self.danhsach_tinh = self.load_provinces_from_agencylist()
        if self.danhsach_tinh:
            print(f"✅ Đã tải {len(self.danhsach_tinh)} tỉnh từ AgencyList")
        else:
            print("⚠️  Không có dữ liệu tỉnh từ AgencyList")
            self.danhsach_tinh = []

        # Thiết lập right-click menu cho BC3_tinhchucdanh
        self.BC3_tinhchucdanh.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.BC3_tinhchucdanh.customContextMenuRequested.connect(self.show_province_menu)
        print("✓ Đã thiết lập menu chuột phải cho BC3_tinhchucdanh")

        # Load danh sách tỉnh từ cột C (từ dòng 2) của sheet AgencyList
        print("\n📥 Đang tải danh sách tỉnh...")
        self.danhsach_tinh = self.load_provinces_from_agencylist()
        if self.danhsach_tinh:
            print(f"✅ Đã tải {len(self.danhsach_tinh)} tỉnh từ AgencyList")
        else:
            print("⚠️  Không có dữ liệu tỉnh từ AgencyList")
            self.danhsach_tinh = []

        # Thiết lập right-click menu cho BC3_tinhchucdanh
        self.BC3_tinhchucdanh.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.BC3_tinhchucdanh.customContextMenuRequested.connect(self.show_province_menu)
        print("✓ Đã thiết lập menu chuột phải cho BC3_tinhchucdanh")

        # Load danh sách từ cột D (xếp loại) của sheet AgencyList
        print("\n📥 Đang tải danh sách xếp loại...")
        self.danhsach_xeploai = self.load_xeploai_from_agencylist()
        if self.danhsach_xeploai:
            print(f"✅ Đã tải {len(self.danhsach_xeploai)} mục xếp loại từ AgencyList")
        else:
            print("⚠️  Không có dữ liệu xếp loại từ AgencyList")
            self.danhsach_xeploai = []

        # Load danh sách từ cột E (môn học) của sheet AgencyList
        print("\n📥 Đang tải danh sách môn học...")
        self.danhsach_monhoc = self.load_monhoc_from_agencylist()
        if self.danhsach_monhoc:
            print(f"✅ Đã tải {len(self.danhsach_monhoc)} môn học từ AgencyList")
        else:
            print("⚠️  Không có dữ liệu môn học từ AgencyList")
            self.danhsach_monhoc = []

        # Thiết lập right-click menu cho các bảng xếp loại - Chặn menu mặc định
        # Tạo custom delegate cho cột 0 và 1 (cột 1 và 2) - menu xếp loại
        xeploai_delegate = CustomTableDelegate(self, column_filter=[0, 1], menu_type='xeploai')

        self.HB_xeploai10.setContextMenuPolicy(Qt.ContextMenuPolicy.NoContextMenu)
        self.HB_xeploai10.viewport().installEventFilter(self)
        self.HB_xeploai10.setItemDelegate(xeploai_delegate)
        print("✓ Đã thiết lập menu chuột phải tùy chỉnh cho HB_xeploai10 (bao gồm edit mode)")

        self.HB_xeploai11.setContextMenuPolicy(Qt.ContextMenuPolicy.NoContextMenu)
        self.HB_xeploai11.viewport().installEventFilter(self)
        self.HB_xeploai11.setItemDelegate(xeploai_delegate)
        print("✓ Đã thiết lập menu chuột phải tùy chỉnh cho HB_xeploai11 (bao gồm edit mode)")

        self.HB_xeploai12.setContextMenuPolicy(Qt.ContextMenuPolicy.NoContextMenu)
        self.HB_xeploai12.viewport().installEventFilter(self)
        self.HB_xeploai12.setItemDelegate(xeploai_delegate)
        print("✓ Đã thiết lập menu chuột phải tùy chỉnh cho HB_xeploai12 (bao gồm edit mode)")

        # Thiết lập right-click menu cho các bảng điểm - Chặn menu mặc định
        # Tạo custom delegate cho cột 0 (cột 1) - menu môn học
        monhoc_delegate = CustomTableDelegate(self, column_filter=[0], menu_type='monhoc')

        self.HB_diem10.setContextMenuPolicy(Qt.ContextMenuPolicy.NoContextMenu)
        self.HB_diem10.viewport().installEventFilter(self)
        self.HB_diem10.setItemDelegate(monhoc_delegate)
        print("✓ Đã thiết lập menu chuột phải tùy chỉnh cho HB_diem10 cột 1 (bao gồm edit mode)")

        self.HB_diem11.setContextMenuPolicy(Qt.ContextMenuPolicy.NoContextMenu)
        self.HB_diem11.viewport().installEventFilter(self)
        self.HB_diem11.setItemDelegate(monhoc_delegate)
        print("✓ Đã thiết lập menu chuột phải tùy chỉnh cho HB_diem11 cột 1 (bao gồm edit mode)")

        self.HB_diem12.setContextMenuPolicy(Qt.ContextMenuPolicy.NoContextMenu)
        self.HB_diem12.viewport().installEventFilter(self)
        self.HB_diem12.setItemDelegate(monhoc_delegate)
        print("✓ Đã thiết lập menu chuột phải tùy chỉnh cho HB_diem12 cột 1 (bao gồm edit mode)")

        # Thiết lập validator cho NhapNgaydoc - chỉ cho phép nhập số và dấu -, tối đa 10 ký tự
        regex = QRegularExpression("^[0-9-]{0,10}$")
        validator = QRegularExpressionValidator(regex)
        self.NhapNgaydoc.setValidator(validator)
        self.NhapNgaydoc.setMaxLength(10)  # Giới hạn cứng 10 ký tự
        print("✓ Đã thiết lập giới hạn nhập cho NhapNgaydoc: tối đa 8 chữ số (10 ký tự bao gồm dấu -)")

        # Biến lưu thế kỷ mặc định (20 cho 2000s, 19 cho 1900s)
        self.century_prefix = "20"

        # Kết nối signal để tự động định dạng khi nhập
        self.NhapNgaydoc.textChanged.connect(self.format_ngaydoc)
        print("✓ Đã kích hoạt tự động định dạng: XX-XX-YYYY")

        # Cài đặt event filter để bắt phím `
        self.NhapNgaydoc.installEventFilter(self)
        print("✓ Đã kích hoạt phím ` để chuyển đổi thế kỷ 19xx/20xx")

        # Kết nối signal để xử lý tên học sinh
        self.nhaptenhs.textChanged.connect(self.process_hoten)
        print("✓ Đã kích hoạt xử lý tên học sinh tự động")

        # Thiết lập validator cho nhapnshs - chỉ cho phép nhập số và dấu -, tối đa 10 ký tự
        regex_nshs = QRegularExpression("^[0-9-]{0,10}$")
        validator_nshs = QRegularExpressionValidator(regex_nshs)
        self.nhapnshs.setValidator(validator_nshs)
        self.nhapnshs.setMaxLength(10)  # Giới hạn cứng 10 ký tự
        print("✓ Đã thiết lập giới hạn nhập cho nhapnshs: tối đa 8 chữ số (10 ký tự bao gồm dấu -)")

        # Biến lưu thế kỷ mặc định cho ngày sinh học sinh
        self.century_prefix_nshs = "20"

        # Kết nối signal để tự động định dạng khi nhập ngày sinh học sinh
        self.nhapnshs.textChanged.connect(self.format_ngaysinh)
        print("✓ Đã kích hoạt tự động định dạng ngày sinh học sinh: XX-XX-YYYY")

        # Cài đặt event filter để bắt phím ` cho nhapnshs
        self.nhapnshs.installEventFilter(self)
        print("✓ Đã kích hoạt phím ` để chuyển đổi thế kỷ 19xx/20xx cho ngày sinh học sinh")

        # Kết nối button ChonFileBHB với method chon_file_bhb
        self.ChonFileBHB.clicked.connect(self.chon_file_bhb)
        print("✓ Đã kết nối button ChonFileBHB với chức năng chọn file PDF")

        # Kết nối button GeminiTool với method xu_ly_gemini
        self.GeminiTool.clicked.connect(self.xu_ly_gemini)
        print("✓ Đã kết nối button GeminiTool với chức năng xử lý Gemini")

        # Biến lưu đường dẫn file mẫu Word
        self.file_mau_word = ""

        # Cài đặt event filter cho label BC3_mau để bắt double-click
        self.BC3_mau.installEventFilter(self)
        self.BC3_mau.setToolTip("Double-click để chọn file Word mẫu")
        print("✓ Đã kích hoạt double-click cho BC3_mau để chọn file Word mẫu")

        # Kết nối button BHB_Taofile với method tao_file_word
        self.BHB_Taofile.clicked.connect(self.tao_file_word)
        print("✓ Đã kết nối button BHB_Taofile với chức năng tạo file Word")

        # Kết nối button BHB_laydulieu với method load_from_excel
        self.BHB_laydulieu.clicked.connect(self.load_from_excel)
        print("✓ Đã kết nối button BHB_laydulieu với chức năng load dữ liệu từ Excel")

        print("✓ Các chức năng khác tạm thời chưa được kích hoạt")

    def format_ngaydoc(self, text):
        """Tự động định dạng text thành XX-XX-YYYY"""
        # Tạm thời ngắt kết nối để tránh vòng lặp vô hạn
        self.NhapNgaydoc.textChanged.disconnect(self.format_ngaydoc)

        # Lấy vị trí con trỏ hiện tại
        cursor_pos = self.NhapNgaydoc.cursorPosition()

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
            self.NhapNgaydoc.setText(formatted)

            # Điều chỉnh vị trí con trỏ
            # Đếm số dấu gạch ngang trước vị trí con trỏ cũ
            dashes_before = text[:cursor_pos].count("-")
            dashes_after = formatted[:cursor_pos].count("-")

            # Điều chỉnh vị trí con trỏ dựa trên sự thay đổi số dấu gạch ngang
            new_pos = cursor_pos + (dashes_after - dashes_before)
            self.NhapNgaydoc.setCursorPosition(min(new_pos, len(formatted)))

        # Kết nối lại signal
        self.NhapNgaydoc.textChanged.connect(self.format_ngaydoc)

        # === TÍNH NĂNG MỚI: Kiểm tra ngày và cập nhật màu nền + labels ===
        # Thực hiện SAU khi đã hoàn tất định dạng và reconnect signal
        try:
            # Xử lý các trường hợp
            if not clean_text:
                # Nếu không có gì -> màu trắng, xóa dữ liệu label
                print("📝 NhapNgaydoc: Trống -> màu trắng")
                self.NhapNgaydoc.setStyleSheet("background-color: white;")
                self.NhapdocD.clear()
                self.NhapdocM.clear()
                self.NhapdocY.clear()
            elif len(clean_text) == 6:
                # Đủ 6 số -> LUÔN hiểu là ddmm20yy
                full_date = clean_text[:4] + "20" + clean_text[4:6]
                print(f"📝 NhapNgaydoc: {clean_text} (6 số) -> {full_date} (mặc định 20xx)")
                ket_qua = kiem_tra_ngay(full_date)

                if ket_qua:
                    # Ngày hợp lệ -> màu xanh, cập nhật label
                    dd, mm, yy, mmm, format1, format2 = ket_qua
                    yyyy = full_date[4:8]  # Lấy 4 chữ số năm
                    print(f"✅ Ngày hợp lệ! dd={dd}, mm={mm}, yyyy={yyyy}")
                    self.NhapNgaydoc.setStyleSheet("background-color: lightgreen;")
                    self.NhapdocD.setText(dd)
                    self.NhapdocM.setText(mm)
                    self.NhapdocY.setText(yyyy)
                    print(f"✅ Đã cập nhật labels: D={self.NhapdocD.text()}, M={self.NhapdocM.text()}, Y={self.NhapdocY.text()}")
                else:
                    # Ngày không hợp lệ -> màu vàng, xóa dữ liệu label
                    print(f"❌ Ngày không hợp lệ! -> màu vàng")
                    self.NhapNgaydoc.setStyleSheet("background-color: yellow;")
                    self.NhapdocD.clear()
                    self.NhapdocM.clear()
                    self.NhapdocY.clear()
            elif len(clean_text) < 6:
                # Chưa đủ 6 số -> chưa kiểm tra, giữ màu trắng
                print(f"📝 NhapNgaydoc: {clean_text} (chưa đủ 6 số) -> màu trắng")
                self.NhapNgaydoc.setStyleSheet("background-color: white;")
                self.NhapdocD.clear()
                self.NhapdocM.clear()
                self.NhapdocY.clear()
            elif len(clean_text) == 8:
                # Đủ 8 số -> Kiểm tra ngày có hợp lệ không
                print(f"📝 NhapNgaydoc: {clean_text} (đủ 8 số) -> Kiểm tra...")
                ket_qua = kiem_tra_ngay(clean_text)

                if ket_qua:
                    # Ngày hợp lệ -> màu xanh, cập nhật label
                    dd, mm, yy, mmm, format1, format2 = ket_qua
                    yyyy = clean_text[4:8]  # Lấy 4 chữ số năm
                    print(f"✅ Ngày hợp lệ! dd={dd}, mm={mm}, yyyy={yyyy}")
                    self.NhapNgaydoc.setStyleSheet("background-color: lightgreen;")
                    self.NhapdocD.setText(dd)
                    self.NhapdocM.setText(mm)
                    self.NhapdocY.setText(yyyy)
                    print(f"✅ Đã cập nhật labels: D={self.NhapdocD.text()}, M={self.NhapdocM.text()}, Y={self.NhapdocY.text()}")
                else:
                    # Ngày không hợp lệ -> màu vàng, xóa dữ liệu label
                    print(f"❌ Ngày không hợp lệ! -> màu vàng")
                    self.NhapNgaydoc.setStyleSheet("background-color: yellow;")
                    self.NhapdocD.clear()
                    self.NhapdocM.clear()
                    self.NhapdocY.clear()
            else:
                # Trường hợp 7 số hoặc > 8 số (không xử lý)
                print(f"📝 NhapNgaydoc: {clean_text} (số lượng không hợp lệ) -> màu trắng")
                self.NhapNgaydoc.setStyleSheet("background-color: white;")
                self.NhapdocD.clear()
                self.NhapdocM.clear()
                self.NhapdocY.clear()
        except Exception as e:
            # Nếu có lỗi, in ra console để debug và không làm crash ứng dụng
            print(f"⚠️  Lỗi khi kiểm tra ngày: {e}")
            import traceback
            traceback.print_exc()
            # Đặt lại màu trắng nếu có lỗi
            self.NhapNgaydoc.setStyleSheet("background-color: white;")

    def eventFilter(self, obj, event):
        """Bắt sự kiện phím để xử lý phím ` (chuyển đổi thế kỷ), double-click cho BC3_mau, và chuột phải cho bảng xếp loại"""
        if obj == self.NhapNgaydoc and event.type() == QEvent.Type.KeyPress:
            # Kiểm tra xem có phải phím ` (code 96) không
            if event.key() == Qt.Key.Key_QuoteLeft:  # Phím `
                print("⌨️  Nhấn phím ` - Chuyển đổi thế kỷ (Ngày đọc)")
                self.toggle_century()
                return True  # Chặn sự kiện để không nhập ký tự ` vào textbox
        elif obj == self.nhapnshs and event.type() == QEvent.Type.KeyPress:
            # Kiểm tra xem có phải phím ` (code 96) không
            if event.key() == Qt.Key.Key_QuoteLeft:  # Phím `
                print("⌨️  Nhấn phím ` - Chuyển đổi thế kỷ (Ngày sinh học sinh)")
                self.toggle_century_ngaysinh()
                return True  # Chặn sự kiện để không nhập ký tự ` vào textbox
        elif obj == self.BC3_mau and event.type() == QEvent.Type.MouseButtonDblClick:
            # Xử lý double-click trên label BC3_mau
            print("🖱️  Double-click trên BC3_mau - Chọn file Word mẫu")
            self.chon_file_mau_word()
            return True
        # Xử lý chuột phải cho các bảng xếp loại và bảng điểm
        elif event.type() == QEvent.Type.ContextMenu:
            table_widget = None
            menu_type = None

            # Kiểm tra bảng xếp loại
            if obj == self.HB_xeploai10.viewport():
                table_widget = self.HB_xeploai10
                menu_type = 'xeploai'
            elif obj == self.HB_xeploai11.viewport():
                table_widget = self.HB_xeploai11
                menu_type = 'xeploai'
            elif obj == self.HB_xeploai12.viewport():
                table_widget = self.HB_xeploai12
                menu_type = 'xeploai'
            # Kiểm tra bảng điểm
            elif obj == self.HB_diem10.viewport():
                table_widget = self.HB_diem10
                menu_type = 'monhoc'
            elif obj == self.HB_diem11.viewport():
                table_widget = self.HB_diem11
                menu_type = 'monhoc'
            elif obj == self.HB_diem12.viewport():
                table_widget = self.HB_diem12
                menu_type = 'monhoc'

            if table_widget:
                position = event.pos()
                if menu_type == 'monhoc':
                    self.show_monhoc_menu(position, table_widget)
                else:
                    self.show_xeploai_menu(position, table_widget)
                return True  # Chặn menu mặc định

        return super().eventFilter(obj, event)

    def toggle_century(self):
        """Chuyển đổi giữa thế kỷ 19xx và 20xx"""
        text = self.NhapNgaydoc.text()
        clean_text = text.replace("-", "")

        if len(clean_text) == 6:
            # Nếu đang là 6 số -> LUÔN mở rộng thành 19xx khi nhấn ` lần đầu
            # (vì 6 số mặc định luôn hiểu là 20xx)
            new_century = "19"
            self.century_prefix = "19"
            print("🔄 Chuyển sang thế kỷ 19xx")

            # Mở rộng 6 số thành 8 số: ddmmyy -> ddmm19yy
            new_text = clean_text[:4] + new_century + clean_text[4:6]
            formatted_new = new_text[:2] + "-" + new_text[2:4] + "-" + new_text[4:]
            self.NhapNgaydoc.setText(formatted_new)
            print(f"🔄 Mở rộng từ {clean_text} (mặc định 20xx) thành {new_text} -> {formatted_new}")
        elif len(clean_text) == 8:
            # Nếu đang là 8 số -> kiểm tra và chuyển đổi
            century = clean_text[4:6]
            if century == "20":
                # Chuyển từ 20xx sang 19xx
                new_text = clean_text[:4] + "19" + clean_text[6:8]
                formatted_new = new_text[:2] + "-" + new_text[2:4] + "-" + new_text[4:]
                self.NhapNgaydoc.setText(formatted_new)
                self.century_prefix = "19"
                print(f"🔄 Chuyển từ 20xx sang 19xx: {formatted_new}")
            elif century == "19":
                # Chuyển từ 19xx sang 20xx
                new_text = clean_text[:4] + "20" + clean_text[6:8]
                formatted_new = new_text[:2] + "-" + new_text[2:4] + "-" + new_text[4:]
                self.NhapNgaydoc.setText(formatted_new)
                self.century_prefix = "20"
                print(f"🔄 Chuyển từ 19xx sang 20xx: {formatted_new}")
            else:
                print(f"⚠️  Không thể chuyển đổi thế kỷ cho: {clean_text}")
        else:
            print(f"⚠️  Không thể chuyển đổi thế kỷ - cần 6 hoặc 8 số (hiện có {len(clean_text)} số)")

    def format_ngaysinh(self, text):
        """Tự động định dạng ngày sinh học sinh thành XX-XX-YYYY"""
        # Tạm thời ngắt kết nối để tránh vòng lặp vô hạn
        self.nhapnshs.textChanged.disconnect(self.format_ngaysinh)

        # Lấy vị trí con trỏ hiện tại
        cursor_pos = self.nhapnshs.cursorPosition()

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
            self.nhapnshs.setText(formatted)

            # Điều chỉnh vị trí con trỏ
            dashes_before = text[:cursor_pos].count("-")
            dashes_after = formatted[:cursor_pos].count("-")

            new_pos = cursor_pos + (dashes_after - dashes_before)
            self.nhapnshs.setCursorPosition(min(new_pos, len(formatted)))

        # Kết nối lại signal
        self.nhapnshs.textChanged.connect(self.format_ngaysinh)

        # === Kiểm tra ngày và cập nhật màu nền + labels ===
        try:
            if not clean_text:
                # Trống -> màu trắng, xóa dữ liệu label
                print("📝 nhapnshs: Trống -> màu trắng")
                self.nhapnshs.setStyleSheet("background-color: white;")
                self.NgaysinhhsD.clear()
                self.NgaysinhhsM.clear()
                self.NgaysinhhsY.clear()
                self.NgaysinhhsMMM.clear()
                self.NgaysinhhsEsh.clear()
                self.NgaysinhhsElg.clear()
            elif len(clean_text) == 6:
                # Đủ 6 số -> LUÔN hiểu là ddmm20yy
                full_date = clean_text[:4] + "20" + clean_text[4:6]
                print(f"📝 nhapnshs: {clean_text} (6 số) -> {full_date} (mặc định 20xx)")
                ket_qua = kiem_tra_ngay(full_date)

                if ket_qua:
                    # Ngày hợp lệ -> màu xanh, cập nhật label
                    dd, mm, yy, mmm, format1, format2 = ket_qua
                    yyyy = full_date[4:8]
                    # Lấy tên ngày trong tuần
                    from datetime import datetime
                    date_obj = datetime(int(yyyy), int(mm), int(dd))
                    ddd = date_obj.strftime('%a')  # Tên ngày viết tắt: Mon, Tue, etc.

                    print(f"✅ Ngày sinh hợp lệ! dd={dd}, mm={mm}, yyyy={yyyy}, mmm={mmm}, ddd={ddd}")
                    print(f"   format1 (Esh): {format1}")
                    print(f"   format2 (Elg): {format2}")

                    self.nhapnshs.setStyleSheet("background-color: lightgreen;")
                    self.NgaysinhhsD.setText(dd)
                    self.NgaysinhhsM.setText(mm)
                    self.NgaysinhhsY.setText(yyyy)
                    self.NgaysinhhsMMM.setText(mmm)

                    # Cập nhật với log riêng
                    try:
                        self.NgaysinhhsEsh.setText(format1)
                        print(f"   ✓ Đã set NgaysinhhsEsh = '{format1}'")
                    except Exception as e:
                        print(f"   ✗ Lỗi khi set NgaysinhhsEsh: {e}")

                    try:
                        self.NgaysinhhsElg.setText(format2)
                        print(f"   ✓ Đã set NgaysinhhsElg = '{format2}'")
                    except Exception as e:
                        print(f"   ✗ Lỗi khi set NgaysinhhsElg: {e}")

                    print(f"✅ Đã cập nhật labels ngày sinh học sinh")
                else:
                    # Ngày không hợp lệ -> màu vàng, xóa dữ liệu label
                    print(f"❌ Ngày sinh không hợp lệ! -> màu vàng")
                    self.nhapnshs.setStyleSheet("background-color: yellow;")
                    self.NgaysinhhsD.clear()
                    self.NgaysinhhsM.clear()
                    self.NgaysinhhsY.clear()
                    self.NgaysinhhsMMM.clear()
                    self.NgaysinhhsEsh.clear()
                    self.NgaysinhhsElg.clear()
            elif len(clean_text) < 6:
                # Chưa đủ 6 số -> màu trắng
                print(f"📝 nhapnshs: {clean_text} (chưa đủ 6 số) -> màu trắng")
                self.nhapnshs.setStyleSheet("background-color: white;")
                self.NgaysinhhsD.clear()
                self.NgaysinhhsM.clear()
                self.NgaysinhhsY.clear()
                self.NgaysinhhsMMM.clear()
                self.NgaysinhhsEsh.clear()
                self.NgaysinhhsElg.clear()
            elif len(clean_text) == 8:
                # Đủ 8 số -> Kiểm tra ngày
                print(f"📝 nhapnshs: {clean_text} (đủ 8 số) -> Kiểm tra...")
                ket_qua = kiem_tra_ngay(clean_text)

                if ket_qua:
                    # Ngày hợp lệ -> màu xanh, cập nhật label
                    dd, mm, yy, mmm, format1, format2 = ket_qua
                    yyyy = clean_text[4:8]
                    # Lấy tên ngày trong tuần
                    from datetime import datetime
                    date_obj = datetime(int(yyyy), int(mm), int(dd))
                    ddd = date_obj.strftime('%a')  # Tên ngày viết tắt: Mon, Tue, etc.

                    print(f"✅ Ngày sinh hợp lệ! dd={dd}, mm={mm}, yyyy={yyyy}, mmm={mmm}, ddd={ddd}")
                    print(f"   format1 (Esh): {format1}")
                    print(f"   format2 (Elg): {format2}")

                    self.nhapnshs.setStyleSheet("background-color: lightgreen;")
                    self.NgaysinhhsD.setText(dd)
                    self.NgaysinhhsM.setText(mm)
                    self.NgaysinhhsY.setText(yyyy)
                    self.NgaysinhhsMMM.setText(mmm)

                    # Cập nhật với log riêng
                    try:
                        self.NgaysinhhsEsh.setText(format1)
                        print(f"   ✓ Đã set NgaysinhhsEsh = '{format1}'")
                    except Exception as e:
                        print(f"   ✗ Lỗi khi set NgaysinhhsEsh: {e}")

                    try:
                        self.NgaysinhhsElg.setText(format2)
                        print(f"   ✓ Đã set NgaysinhhsElg = '{format2}'")
                    except Exception as e:
                        print(f"   ✗ Lỗi khi set NgaysinhhsElg: {e}")

                    print(f"✅ Đã cập nhật labels ngày sinh học sinh")
                else:
                    # Ngày không hợp lệ -> màu vàng, xóa dữ liệu label
                    print(f"❌ Ngày sinh không hợp lệ! -> màu vàng")
                    self.nhapnshs.setStyleSheet("background-color: yellow;")
                    self.NgaysinhhsD.clear()
                    self.NgaysinhhsM.clear()
                    self.NgaysinhhsY.clear()
                    self.NgaysinhhsMMM.clear()
                    self.NgaysinhhsEsh.clear()
                    self.NgaysinhhsElg.clear()
            else:
                # Trường hợp khác -> màu trắng
                print(f"📝 nhapnshs: {clean_text} (số lượng không hợp lệ) -> màu trắng")
                self.nhapnshs.setStyleSheet("background-color: white;")
                self.NgaysinhhsD.clear()
                self.NgaysinhhsM.clear()
                self.NgaysinhhsY.clear()
                self.NgaysinhhsMMM.clear()
                self.NgaysinhhsEsh.clear()
                self.NgaysinhhsElg.clear()
        except Exception as e:
            print(f"⚠️  Lỗi khi kiểm tra ngày sinh: {e}")
            import traceback
            traceback.print_exc()
            self.nhapnshs.setStyleSheet("background-color: white;")

    def toggle_century_ngaysinh(self):
        """Chuyển đổi giữa thế kỷ 19xx và 20xx cho ngày sinh học sinh"""
        text = self.nhapnshs.text()
        clean_text = text.replace("-", "")

        if len(clean_text) == 6:
            # Nếu đang là 6 số -> LUÔN mở rộng thành 19xx khi nhấn ` lần đầu
            new_century = "19"
            self.century_prefix_nshs = "19"
            print("🔄 Ngày sinh HS: Chuyển sang thế kỷ 19xx")

            # Mở rộng 6 số thành 8 số: ddmmyy -> ddmm19yy
            new_text = clean_text[:4] + new_century + clean_text[4:6]
            formatted_new = new_text[:2] + "-" + new_text[2:4] + "-" + new_text[4:]
            self.nhapnshs.setText(formatted_new)
            print(f"🔄 Mở rộng từ {clean_text} (mặc định 20xx) thành {new_text} -> {formatted_new}")
        elif len(clean_text) == 8:
            # Nếu đang là 8 số -> kiểm tra và chuyển đổi
            century = clean_text[4:6]
            if century == "20":
                # Chuyển từ 20xx sang 19xx
                new_text = clean_text[:4] + "19" + clean_text[6:8]
                formatted_new = new_text[:2] + "-" + new_text[2:4] + "-" + new_text[4:]
                self.nhapnshs.setText(formatted_new)
                self.century_prefix_nshs = "19"
                print(f"🔄 Ngày sinh HS: Chuyển từ 20xx sang 19xx: {formatted_new}")
            elif century == "19":
                # Chuyển từ 19xx sang 20xx
                new_text = clean_text[:4] + "20" + clean_text[6:8]
                formatted_new = new_text[:2] + "-" + new_text[2:4] + "-" + new_text[4:]
                self.nhapnshs.setText(formatted_new)
                self.century_prefix_nshs = "20"
                print(f"🔄 Ngày sinh HS: Chuyển từ 19xx sang 20xx: {formatted_new}")
            else:
                print(f"⚠️  Không thể chuyển đổi thế kỷ cho ngày sinh: {clean_text}")
        else:
            print(f"⚠️  Không thể chuyển đổi thế kỷ - cần 6 hoặc 8 số (hiện có {len(clean_text)} số)")

    def remove_accents(self, text):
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

    def process_hoten(self, text):
        """Xử lý tên học sinh: chuyển không dấu, viết hoa, tách họ tên"""
        try:
            # Ngắt kết nối tạm thời để tránh vòng lặp
            self.nhaptenhs.textChanged.disconnect(self.process_hoten)

            # Lấy vị trí con trỏ hiện tại
            cursor_pos = self.nhaptenhs.cursorPosition()

            # Chuyển không dấu và viết hoa
            text_no_accent = self.remove_accents(text)
            text_upper = text_no_accent.upper()

            # Cập nhật text nếu có thay đổi
            if text_upper != text:
                self.nhaptenhs.setText(text_upper)
                # Giữ vị trí con trỏ
                self.nhaptenhs.setCursorPosition(cursor_pos)

            # Tách các từ (loại bỏ khoảng trắng thừa)
            words = text_upper.split()
            words = [w for w in words if w]  # Loại bỏ chuỗi rỗng

            # Tạo chuỗi trim (tên chuẩn hóa)
            ten_chuan = " ".join(words)
            self.h_tenchuanhs.setText(ten_chuan)

            # Xử lý dựa trên số từ
            if len(words) == 0:
                # Không có gì -> màu trắng, xóa labels
                self.nhaptenhs.setStyleSheet("background-color: white;")
                self.h_tentachhs.setText("")
                self.h_hotachhs.setText("")
                self.h_lottachhs.setText("")
                self.h_tenghephs.setText("")
                print("📝 nhaptenhs: Trống -> màu trắng")
            elif len(words) == 1:
                # 1 từ -> màu vàng, chỉ có tên
                # Format: TEN
                self.nhaptenhs.setStyleSheet("background-color: yellow;")
                self.h_tentachhs.setText(words[0])
                self.h_hotachhs.setText("")
                self.h_lottachhs.setText("")
                self.h_tenghephs.setText(words[0])
                print(f"📝 nhaptenhs: 1 từ '{words[0]}' -> màu vàng")
                print(f"   h_tenghephs: {words[0]}")
            elif len(words) == 2:
                # 2 từ -> màu vàng, họ + tên
                # Format: HO<<TEN
                self.nhaptenhs.setStyleSheet("background-color: yellow;")
                self.h_hotachhs.setText(words[0])  # Họ
                self.h_tentachhs.setText(words[1])  # Tên
                self.h_lottachhs.setText("")  # Không có họ lót
                ten_ghep = f"{words[0]}<<{words[1]}"
                self.h_tenghephs.setText(ten_ghep)
                print(f"📝 nhaptenhs: 2 từ '{words[0]} {words[1]}' -> màu vàng")
                print(f"   h_tenghephs: {ten_ghep}")
            else:  # >= 3 từ
                # 3+ từ -> màu xanh, họ + họ lót + tên
                # Format: HO<<LOT1<LOT2<...<TEN
                self.nhaptenhs.setStyleSheet("background-color: lightgreen;")
                self.h_hotachhs.setText(words[0])  # Họ (từ đầu)
                self.h_tentachhs.setText(words[-1])  # Tên (từ cuối)
                self.h_lottachhs.setText(" ".join(words[1:-1]))  # Họ lót (phần giữa)

                # Tạo chuỗi ghép: HO<<LOT1<LOT2<...<TEN
                ten_ghep = words[0] + "<<"
                ten_ghep += "<".join(words[1:])  # Nối các từ còn lại với dấu <
                self.h_tenghephs.setText(ten_ghep)

                print(f"📝 nhaptenhs: {len(words)} từ -> màu xanh")
                print(f"   Họ: {words[0]}, Lót: {' '.join(words[1:-1])}, Tên: {words[-1]}")
                print(f"   h_tenghephs: {ten_ghep}")

            # Kết nối lại signal
            self.nhaptenhs.textChanged.connect(self.process_hoten)

        except Exception as e:
            # Xử lý lỗi
            print(f"⚠️  Lỗi khi xử lý tên học sinh: {e}")
            import traceback
            traceback.print_exc()
            self.nhaptenhs.setStyleSheet("background-color: white;")
            # Kết nối lại signal
            self.nhaptenhs.textChanged.connect(self.process_hoten)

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

    def mo_file_word(self, file_path):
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

    def thu_thap_qlineedit(self):
        """Thu thập tất cả QLineEdit trong form và trả về mảng 2 cột [tên, nội dung]"""
        try:
            danh_sach = []

            # Tìm tất cả các QLineEdit trong form
            all_lineEdits = self.findChildren(QLineEdit)

            print(f"\n📋 Tìm thấy {len(all_lineEdits)} QLineEdit trong form:")
            print(f"{'='*70}")

            # Đếm số field có dữ liệu
            co_du_lieu = 0

            for lineEdit in all_lineEdits:
                ten_widget = lineEdit.objectName()
                noi_dung = lineEdit.text()

                # Thêm vào danh sách
                danh_sach.append([ten_widget, noi_dung])

                # In ra để kiểm tra
                if noi_dung:
                    co_du_lieu += 1
                    print(f"  ✓ {ten_widget:30s} = '{noi_dung}'")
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

    def _apply_word_formatting(self, source_path: str, target_path: str):
        """Áp dụng định dạng cho file Word: font, spacing, margins"""
        try:
            from docx import Document
            from docx.shared import Pt, Inches
            from docx.oxml.ns import qn
            from docx.oxml import OxmlElement
            from docx.enum.text import WD_LINE_SPACING

            print("📐 Mở file Word để format...")
            doc = Document(source_path)

            # BƯỚC 1: Set default style cho document (Normal style)
            print("🎨 Đang thiết lập Normal style...")
            try:
                style = doc.styles['Normal']
                style_font = style.font
                style_font.name = 'Times New Roman'
                style_font.size = Pt(12)

                # Set font cho tất cả script types trong style
                style_element = style.element
                rPr = style_element.get_or_add_rPr()
                rFonts = OxmlElement('w:rFonts')
                rFonts.set(qn('w:ascii'), 'Times New Roman')
                rFonts.set(qn('w:hAnsi'), 'Times New Roman')
                rFonts.set(qn('w:eastAsia'), 'Times New Roman')
                rFonts.set(qn('w:cs'), 'Times New Roman')
                rPr.insert(0, rFonts)

                # Set paragraph properties trong Normal style
                style_para = style.paragraph_format
                style_para.space_before = Pt(0)
                style_para.space_after = Pt(0)
                style_para.line_spacing = 1.0
                print("   ✓ Đã set Normal style")
            except Exception as e:
                print(f"   ⚠ Không thể set Normal style: {e}")

            # BƯỚC 2: Set margins cho toàn document
            print("📏 Đang thiết lập margins...")
            for section in doc.sections:
                section.top_margin = Inches(1.0)
                section.bottom_margin = Inches(1.0)
                section.left_margin = Inches(1.0)
                section.right_margin = Inches(1.0)
            print("   ✓ Margins = 1 inch (2.54cm)")

            # BƯỚC 3: Format tất cả paragraphs
            print("🔤 Đang format paragraphs...")
            para_count = 0
            for para in doc.paragraphs:
                # Set paragraph spacing
                para.paragraph_format.space_before = Pt(0)
                para.paragraph_format.space_after = Pt(0)
                para.paragraph_format.line_spacing = 1.0

                # Format từng run
                for run in para.runs:
                    run.font.name = 'Times New Roman'
                    run.font.size = Pt(12)

                    # Sử dụng XML API để force set font
                    try:
                        r = run._element
                        rPr = r.get_or_add_rPr()

                        # Xóa rFonts cũ nếu có
                        for old_rFonts in rPr.findall(qn('w:rFonts')):
                            rPr.remove(old_rFonts)

                        # Tạo rFonts mới
                        rFonts = OxmlElement('w:rFonts')
                        rFonts.set(qn('w:ascii'), 'Times New Roman')
                        rFonts.set(qn('w:hAnsi'), 'Times New Roman')
                        rFonts.set(qn('w:eastAsia'), 'Times New Roman')
                        rFonts.set(qn('w:cs'), 'Times New Roman')
                        rPr.insert(0, rFonts)

                        # Force set size
                        for old_sz in rPr.findall(qn('w:sz')):
                            rPr.remove(old_sz)
                        for old_szCs in rPr.findall(qn('w:szCs')):
                            rPr.remove(old_szCs)

                        sz = OxmlElement('w:sz')
                        sz.set(qn('w:val'), '24')  # 24 half-points = 12 points
                        rPr.append(sz)

                        szCs = OxmlElement('w:szCs')
                        szCs.set(qn('w:val'), '24')
                        rPr.append(szCs)
                    except Exception as e:
                        print(f"   ⚠ Lỗi set font cho run: {e}")

                para_count += 1
            print(f"   ✓ Đã format {para_count} paragraphs")

            # BƯỚC 4: Format tables
            print("📋 Đang format tables...")
            table_count = 0
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        # Set cell margins
                        tc = cell._element
                        tcPr = tc.get_or_add_tcPr()

                        # Xóa tcMar cũ
                        for old_tcMar in tcPr.findall(qn('w:tcMar')):
                            tcPr.remove(old_tcMar)

                        tcMar = OxmlElement('w:tcMar')
                        margin_value = str(int(0.05 * 1440))

                        for margin_name in ['top', 'bottom', 'left', 'right']:
                            node = OxmlElement(f'w:{margin_name}')
                            node.set(qn('w:w'), margin_value)
                            node.set(qn('w:type'), 'dxa')
                            tcMar.append(node)

                        tcPr.append(tcMar)

                        # Format text trong cell
                        for para in cell.paragraphs:
                            para.paragraph_format.space_before = Pt(0)
                            para.paragraph_format.space_after = Pt(0)
                            para.paragraph_format.line_spacing = 1.0

                            for run in para.runs:
                                run.font.name = 'Times New Roman'
                                run.font.size = Pt(12)

                                try:
                                    r = run._element
                                    rPr = r.get_or_add_rPr()

                                    for old_rFonts in rPr.findall(qn('w:rFonts')):
                                        rPr.remove(old_rFonts)

                                    rFonts = OxmlElement('w:rFonts')
                                    rFonts.set(qn('w:ascii'), 'Times New Roman')
                                    rFonts.set(qn('w:hAnsi'), 'Times New Roman')
                                    rFonts.set(qn('w:eastAsia'), 'Times New Roman')
                                    rFonts.set(qn('w:cs'), 'Times New Roman')
                                    rPr.insert(0, rFonts)

                                    for old_sz in rPr.findall(qn('w:sz')):
                                        rPr.remove(old_sz)
                                    for old_szCs in rPr.findall(qn('w:szCs')):
                                        rPr.remove(old_szCs)

                                    sz = OxmlElement('w:sz')
                                    sz.set(qn('w:val'), '24')
                                    rPr.append(sz)

                                    szCs = OxmlElement('w:szCs')
                                    szCs.set(qn('w:val'), '24')
                                    rPr.append(szCs)
                                except Exception as e:
                                    print(f"   ⚠ Lỗi set font trong cell: {e}")

                table_count += 1
            print(f"   ✓ Đã format {table_count} tables")

            # BƯỚC 5: Xóa dòng trắng thừa
            print("🧹 Đang xóa dòng trắng thừa...")
            paragraphs_to_remove = []
            prev_empty = False

            for para in doc.paragraphs:
                has_page_break = False
                for run in para.runs:
                    if 'w:br' in run._element.xml and 'w:type="page"' in run._element.xml:
                        has_page_break = True
                        break

                if has_page_break:
                    prev_empty = False
                    continue

                is_empty = not para.text.strip()

                if is_empty:
                    if prev_empty:
                        paragraphs_to_remove.append(para)
                    else:
                        prev_empty = True
                else:
                    prev_empty = False

            for para in paragraphs_to_remove:
                p_element = para._element
                p_element.getparent().remove(p_element)

            print(f"   ✓ Đã xóa {len(paragraphs_to_remove)} dòng trắng thừa")

            # BƯỚC 6: Lưu file
            print("💾 Lưu file đã format...")
            doc.save(target_path)

            print("\n✅ ĐÃ ÁP DỤNG ĐỊNH DẠNG THÀNH CÔNG:")
            print("   • Font: Times New Roman, 12pt (áp dụng cho cả tiếng Việt)")
            print("   • Line spacing: Single (1.0)")
            print("   • Paragraph spacing: 0pt (before & after)")
            print("   • Margins: 1 inch / 2.54cm (all sides)")
            print("   • Cell margins: 0.05 inch")
            print(f"   • Đã format: {para_count} paragraphs, {table_count} tables")

        except Exception as e:
            print(f"⚠️  Lỗi khi áp dụng định dạng Word: {e}")
            import traceback
            traceback.print_exc()
            if os.path.exists(source_path):
                shutil.copy2(source_path, target_path)

    def tao_file_word(self):
        """Tạo file Word mới từ file mẫu với Mail Merge"""
        try:
            print("\n" + "="*70)
            print("📝 BẮT ĐẦU TẠO FILE WORD (MAIL MERGE)")
            print("="*70)

            # Kiểm tra đã chọn file mẫu chưa
            if not self.file_mau_word or not os.path.exists(self.file_mau_word):
                QMessageBox.warning(
                    self,
                    "Chưa chọn file mẫu",
                    "Vui lòng double-click vào ô 'File mẫu' để chọn file Word mẫu!"
                )
                print("⚠️  Chưa chọn file Word mẫu hoặc file không tồn tại")
                return

            # Kiểm tra BC3_tenhs có nội dung không
            ten_hs = self.BC3_tenhs.text().strip()
            if not ten_hs:
                QMessageBox.warning(
                    self,
                    "Thiếu tên học sinh",
                    "Vui lòng nhập tên học sinh (BC3_tenhs) trước khi tạo file!"
                )
                print("⚠️  BC3_tenhs trống - không thể tạo tên file")
                return

            # Thu thập tất cả QLineEdit
            print("\n📊 Thu thập dữ liệu từ các QLineEdit...")
            du_lieu = self.thu_thap_qlineedit()

            if not du_lieu:
                QMessageBox.warning(
                    self,
                    "Không có dữ liệu",
                    "Không tìm thấy dữ liệu từ các trường nhập liệu!"
                )
                print("⚠️  Không có dữ liệu để xử lý")
                return

            # Tạo dictionary từ danh sách dữ liệu
            du_lieu_dict = {item[0]: item[1] for item in du_lieu}

            print(f"\n🔍 Dữ liệu Mail Merge:")
            print(f"   Số lượng biến: {len(du_lieu_dict)}")

            # Hiển thị các field có giá trị
            co_du_lieu = sum(1 for v in du_lieu_dict.values() if v)
            print(f"   Số field có dữ liệu: {co_du_lieu}/{len(du_lieu_dict)}")

            # Tạo tên file mới
            thu_muc_goc = os.path.dirname(self.file_mau_word)
            ten_file_moi = f"{ten_hs}.docx"
            duong_dan_file_moi = os.path.join(thu_muc_goc, ten_file_moi)

            print(f"\n📁 Tạo file mới: {duong_dan_file_moi}")

            # Sử dụng MailMerge để xử lý
            print(f"📋 Mở file mẫu với MailMerge...")

            with MailMerge(self.file_mau_word) as document:
                # Lấy danh sách merge fields trong document
                merge_fields = document.get_merge_fields()
                print(f"\n🔍 Tìm thấy {len(merge_fields)} merge fields trong file mẫu:")
                for field in merge_fields:
                    print(f"   - {field}")

                # Kiểm tra xem có merge field nào không
                if not merge_fields:
                    QMessageBox.warning(
                        self,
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

                # Lưu file tạm để có thể mở và format
                print(f"💾 Lưu file tạm...")
                temp_file = duong_dan_file_moi + ".temp.docx"
                document.write(temp_file)

            # Mở file tạm để format
            print(f"\n🎨 Đang áp dụng định dạng...")
            self._apply_word_formatting(temp_file, duong_dan_file_moi)

            # Xóa file tạm
            if os.path.exists(temp_file):
                os.remove(temp_file)

            print(f"✅ Đã lưu file thành công với định dạng")

            # Hiển thị thông báo hoàn thành
            QMessageBox.information(
                self,
                "Hoàn thành",
                f"Đã tạo file Word thành công!\n\n"
                f"Tên file: {ten_file_moi}\n"
                f"Vị trí: {thu_muc_goc}\n\n"
                f"Merge fields được xử lý: {len(merge_fields)}\n"
                f"- Có dữ liệu: {fields_matched}\n"
                f"- Trống: {fields_empty}"
            )

            print(f"\n✅ HOÀN THÀNH - Đã merge {len(merge_fields)} fields")
            print("="*70)

            # Tự động mở file Word vừa tạo
            self.mo_file_word(duong_dan_file_moi)

        except Exception as e:
            print(f"⚠️  Lỗi khi tạo file Word: {e}")
            import traceback
            traceback.print_exc()

            QMessageBox.critical(
                self,
                "Lỗi",
                f"Có lỗi xảy ra khi tạo file Word:\n{str(e)}\n\n"
                f"Hãy kiểm tra:\n"
                f"1. File mẫu có chứa merge fields hợp lệ\n"
                f"2. Tên merge fields phải giống tên QLineEdit\n"
                f"3. Package docx-mailmerge đã được cài đặt\n\n"
                f"Xem chi tiết trong console."
            )

    # ====== BẮT ĐẦU: Các hàm trợ giúp trích xuất và điền dữ liệu sau khi dịch ======
    def _read_key_names(self) -> list[str]:
        """Đọc danh sách khóa từ Google Sheet 'PromptBHB' (cột A - cột đầu tiên)."""
        try:
            records = get_prompt_bhb() or []
            if not records:
                print("⚠️  Không có dữ liệu trong sheet PromptBHB")
                return []
            header_keys = list(records[0].keys()) if isinstance(records[0], dict) else []
            if not header_keys:
                print("⚠️  Sheet PromptBHB không có cột nào")
                return []

            # Luôn lấy cột đầu tiên (A) làm key
            key_col = header_keys[0]

            keys: list[str] = []
            for row in records:
                if not isinstance(row, dict):
                    continue
                key = self._to_str_clean(row.get(key_col))
                if key:
                    keys.append(key)
            print(f"🔑 Đã đọc {len(keys)} khóa từ Google Sheet: PromptBHB (cột A)")
            return keys
        except Exception as e:
            print(f"⚠️  Lỗi đọc khóa từ Google Sheet: {e}")
            return []

    def _locate_english_docx(self, pdf_path: str) -> str | None:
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

    def _extract_text_from_docx(self, docx_path: str) -> str:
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
            print(f"🧾 Độ dài text English docx: {len(full_text)} ký tự, {full_text.count(os.linesep)+1} dòng (ước lượng)")
            return full_text
        except Exception as e:
            print(f"⚠️  Lỗi trích text từ docx: {e}")
            return ""

    def _extract_values_from_text(self, text: str, keys: list[str]) -> dict:
        """Với mỗi khóa, chỉ tìm kiếm theo tên khóa đã định nghĩa.
        - Ưu tiên mẫu: 'KEY: value' hoặc 'KEY - value' hoặc 'KEY = value'
        - Nếu không có, tìm KEY ở một dòng, lấy dòng kế tiếp không rỗng
        - Nếu vẫn không thấy => 'N/A'
        """
        result: dict[str, str] = {}
        if not text:
            for k in keys:
                result[k] = "N/A"
            return result

        lines = text.splitlines()
        # Tạo bản đồ từ dòng -> index để dò next-line nhanh
        line_map = {i: lines[i] for i in range(len(lines))}

        for key in keys:
            value = None
            # 1) Thử pattern cùng dòng
            #   - không phân biệt hoa thường
            #   - dừng tại cuối dòng
            pattern = re.compile(rf"(?i)\b{re.escape(key)}\b\s*[:=\-–]\s*(.+)$", re.MULTILINE)
            m = pattern.search(text)
            if m:
                value = m.group(1).strip()

            # 2) Nếu không có, thử mẫu 'KEY' ở dòng i, giá trị ở dòng i+1 (bỏ qua dòng trống)
            if value is None:
                key_line_idx = None
                key_line_pattern = re.compile(rf"(?i)^\s*\b{re.escape(key)}\b\s*$")
                for idx, line in enumerate(lines):
                    if key_line_pattern.match(line):
                        key_line_idx = idx
                        break
                if key_line_idx is not None:
                    # tìm dòng kế tiếp không rỗng
                    j = key_line_idx + 1
                    while j < len(lines) and not lines[j].strip():
                        j += 1
                    if j < len(lines):
                        value = lines[j].strip()

            # 3) Nếu vẫn không có, đặt N/A
            if not value:
                value = "N/A"

            result[key] = value
            print(f"   • {key} => {value}")

        return result

    def _read_keys_and_prompts_from_excel(self) -> list[tuple[str, str]]:
        """Đọc prompt từ Google Sheet 'PromptBHB' (sử dụng cấu trúc mới: A1:J10 là prompt, từ dòng 11 là data)"""
        try:
            prompt_data = get_prompt_bhb_full()
            if not prompt_data or not prompt_data.get("data_fields"):
                print("⚠️  Không có dữ liệu trong sheet PromptBHB")
                return []

            pairs: list[tuple[str, str]] = []
            for field in prompt_data["data_fields"]:
                key = field.get("key", "")
                description = field.get("description", "")
                if key:
                    pairs.append((key, description))

            print(f"🔑 Đã đọc {len(pairs)} cặp (key, prompt) từ Google Sheet: PromptBHB")
            print(f"   (Prompt từ A1:J10, Data fields từ dòng 11 trở đi)")
            return pairs
        except Exception as e:
            print(f"⚠️  Lỗi đọc (key,prompt) từ Google Sheet: {e}")
            return []

    def _prepare_prompts_for_gemini(self) -> list[str]:
        """Đọc PromptGeneral và PromptBHB từ Google Sheets, ghi vào KeyandPrompt.txt"""
        try:
            # Lấy PromptGeneral (prompt chung)
            prompt_general = get_prompt_general()

            # Lấy PromptBHB (prompt riêng)
            prompt_bhb_data = get_prompt_bhb_full()

            # Lấy CustomDict
            custom_dict = get_custom_dict()

            pairs = self._read_keys_and_prompts_from_excel()
            keys_only: list[str] = [k for k, _ in pairs]

            out_path = r"E:\Nhaplieu2026\KeyandPrompt.txt"
            os.makedirs(os.path.dirname(out_path), exist_ok=True)

            with open(out_path, "w", encoding="utf-8") as f:
                # Ghi PromptGeneral trước
                if prompt_general:
                    f.write("=== PROMPT GENERAL ===\n")
                    f.write(prompt_general + "\n\n")

                # Ghi Prompt BHB
                if prompt_bhb_data.get("prompt"):
                    f.write("=== PROMPT BHB ===\n")
                    f.write(prompt_bhb_data["prompt"] + "\n\n")

                # Ghi CustomDict
                if custom_dict:
                    f.write("=== CUSTOM DICTIONARY ===\n")
                    f.write("Các từ/cụm từ sau PHẢI được dịch chính xác theo từ điển:\n")
                    for vi_term, en_term in custom_dict.items():
                        f.write(f"  {vi_term} → {en_term}\n")
                    f.write("\n")

                # Ghi các data fields
                f.write("=== DATA FIELDS ===\n")
                for k, p in pairs:
                    line = f"{k}: {p}" if p else f"{k}:"
                    f.write(line + "\n")

            print(f"📝 Đã ghi prompts vào: {out_path}")
            print(f"   - PromptGeneral: {len(prompt_general)} ký tự")
            print(f"   - PromptBHB: {len(prompt_bhb_data.get('prompt', ''))} ký tự")
            print(f"   - CustomDict: {len(custom_dict)} cặp từ")
            print(f"   - Data fields: {len(pairs)} trường")

            return keys_only
        except Exception as e:
            print(f"⚠️  Không thể ghi KeyandPrompt.txt: {e}")
            return []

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

    def _extract_label_value_pairs(self, docx_path: str) -> dict:
        """Đọc các bảng trong .docx và trả về dict {nhãn(thường): giá trị thô}"""
        pairs = {}
        try:
            with zipfile.ZipFile(docx_path, "r") as z:
                with z.open("word/document.xml") as doc_xml:
                    xml_bytes = doc_xml.read()
            root = etree.fromstring(xml_bytes)
            ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
            rows = root.xpath("//w:tbl//w:tr", namespaces=ns)
            for tr in rows:
                cells = tr.xpath("./w:tc", namespaces=ns)
                texts = [self._cell_text(tc, ns).strip() for tc in cells]
                # Bỏ các ô trống đầu/cuối
                # Duyệt cặp 0-1, 2-3, ...
                for i in range(0, len(texts) - 1, 2):
                    label_raw = texts[i]
                    value_raw = texts[i + 1]
                    if not label_raw:
                        continue
                    label = self._normalize_label_text(label_raw)
                    value = value_raw.strip()
                    if label and value:
                        pairs[label] = value
        except Exception as e:
            print(f"⚠️  Lỗi trích cặp nhãn–giá trị từ docx: {e}")
        # In nhanh các nhãn phát hiện được
        if pairs:
            print("🗂 Nhãn phát hiện từ bảng: " + ", ".join(list(pairs.keys())[:12]) + (" ..." if len(pairs) > 12 else ""))
        else:
            print("⚠️  Không phát hiện nhãn nào từ bảng .docx")
        return pairs

    def _build_label_candidates(self, key: str, prompt: str) -> list[str]:
        """Sinh danh sách nhãn tiếng Anh có khả năng khớp với key dựa vào key và prompt (tiếng Việt)."""
        cand: list[str] = []
        key_l = (key or "").lower()
        pr_l = (prompt or "").lower()

        # Quy tắc dựa theo key
        if "ten" in key_l or "name" in key_l:
            cand += ["full name", "name"]
        if "ngaysinh" in key_l or "dob" in key_l or "dateofbirth" in key_l:
            cand += ["date of birth", "dob"]
        if "noisinh" in key_l or "placeofbirth" in key_l:
            cand += ["place of birth", "birthplace"]
        if "dantoc" in key_l or "ethnicity" in key_l or "ethnic" in key_l:
            cand += ["ethnicity"]
        if "gioitinh" in key_l or "gender" in key_l or "sex" in key_l:
            cand += ["gender", "sex"]
        if "truong" in key_l or "school" in key_l or "studentfrom" in key_l:
            cand += ["student from", "school"]
        if "kythi" in key_l or "dotthi" in key_l or "session" in key_l:
            cand += ["examination session", "exam session"]
        if "hoidong" in key_l or "board" in key_l:
            cand += ["examination board", "exam board"]
        if "sohieu" in key_l or "serial" in key_l:
            cand += ["serial number", "serial"]
        if "sovaoso" in key_l or "entry" in key_l or "register" in key_l:
            cand += ["entry number in diploma register", "register number", "entry number"]

        # Quy tắc dựa theo prompt tiếng Việt
        vi_rules = [
            ("họ và tên", ["full name", "name"]),
            ("tên học sinh", ["full name", "name"]),
            ("ngày sinh", ["date of birth", "dob"]),
            ("nơi sinh", ["place of birth", "birthplace"]),
            ("dân tộc", ["ethnicity"]),
            ("giới tính", ["gender", "sex"]),
            ("trường", ["student from", "school"]),
            ("kỳ thi", ["examination session", "exam session"]),
            ("đợt thi", ["examination session", "exam session"]),
            ("hội đồng thi", ["examination board", "exam board"]),
            ("số hiệu", ["serial number", "serial"]),
            ("số vào sổ", ["entry number in diploma register", "entry number", "register number"]),
        ]
        for vi, en_list in vi_rules:
            if vi in pr_l:
                cand += en_list

        # Loại trùng, chuẩn hóa
        uniq = []
        seen = set()
        for c in cand:
            n = self._normalize_label_text(c)
            if n and n not in seen:
                seen.add(n)
                uniq.append(n)
        return uniq

    def _extract_values_with_labels(self, docx_path: str, keys_and_prompts: list[tuple[str, str]]) -> dict:
        """Trích theo cặp nhãn–giá trị từ bảng, kết hợp fuzzy và fallback regex từ toàn văn."""
        result = {}
        # 1) Lấy cặp nhãn từ bảng
        pairs = self._extract_label_value_pairs(docx_path)
        # 2) Toàn văn để fallback
        full_text = self._extract_text_from_docx(docx_path)

        # Chuẩn hóa danh sách nhãn phát hiện
        pair_keys = list(pairs.keys())

        for key, prompt in keys_and_prompts:
            candidates = self._build_label_candidates(key, prompt)
            value = None

            # a) Tra exact trong pairs
            for c in candidates:
                if c in pairs:
                    value = pairs[c]
                    break

            # b) Fuzzy trong pairs
            if value is None and candidates and pair_keys:
                for c in candidates:
                    matches = difflib.get_close_matches(c, pair_keys, n=1, cutoff=0.82)
                    if matches:
                        value = pairs[matches[0]]
                        break

            # c) Fallback regex từ toàn văn (bắt các nhãn ngoài bảng như Serial number, Entry number)
            if value is None and full_text:
                for c in candidates:
                    patt = re.compile(rf"(?i)\b{re.escape(c)}\b\s*[:=\-–]\s*(.+)$", re.MULTILINE)
                    m = patt.search(full_text)
                    if m:
                        value = m.group(1).strip()
                        break

            result[key] = value if value else "N/A"
            print(f"   • {key} <= {value if value else 'N/A'}")

        return result

    def _fill_form_from_mapping(self, mapping: dict) -> tuple[int, int]:
        """Điền mapping vào các đối tượng nhập liệu (QLineEdit/QTextEdit/QPlainTextEdit) theo objectName"""
        # QLineEdit
        filled = 0
        # LineEdit
        for widget in self.findChildren(QLineEdit):
            name = widget.objectName()
            if name in mapping:
                widget.setText(mapping.get(name, "") or "")
                filled += 1

        # TextEdit
        for widget in self.findChildren(QTextEdit):
            name = widget.objectName()
            if name in mapping:
                widget.setPlainText(mapping.get(name, "") or "")
                filled += 1

        # PlainTextEdit
        for widget in self.findChildren(QPlainTextEdit):
            name = widget.objectName()
            if name in mapping:
                widget.setPlainText(mapping.get(name, "") or "")
                filled += 1

        total_targets = len(mapping)
        print(f"🧩 Điền vào form: {filled}/{total_targets} trường trùng tên object")
        return filled, total_targets

    def _convert_docx_to_images(self, docx_path: str) -> list:
        """Chuyển file .docx thành list ảnh để gửi cho Gemini"""
        # Lưu ý: Chức năng chuyển docx sang ảnh yêu cầu cài đặt docx2pdf
        # Nếu không có package này, hàm sẽ trả về list rỗng và dùng phương pháp text
        print(f"⚠️  Chức năng chuyển docx sang ảnh chưa khả dụng")
        print(f"   Sẽ sử dụng phương pháp đọc text thay thế...")
        return []

    def _extract_all_data_with_gemini_once(self, eng_docx: str) -> dict:
        """Gọi Gemini 1 LẦN DUY NHẤT để chiết xuất TẤT CẢ dữ liệu (fields + tables)

        Returns:
            dict: {
                'fields': {key: value},
                'HB_namtruonglop': [[row1], [row2], [row3]],
                'HB_diem10': [[row1], [row2], ...],
                'HB_diem11': [[row1], [row2], ...],
                'HB_diem12': [[row1], [row2], ...],
                'HB_xeploai10': [[row1], [row2], [row3], [row4]],
                'HB_xeploai11': [[row1], [row2], [row3], [row4]],
                'HB_xeploai12': [[row1], [row2], [row3], [row4]]
            }
        """
        try:
            print("\n🤖 CHIẾT XUẤT TẤT CẢ DỮ LIỆU QUA GEMINI (1 LẦN DUY NHẤT)")
            print("=" * 70)

            # Đọc API key
            from XulybangGemini import get_gemini_api_key_from_sheet
            api_key = get_gemini_api_key_from_sheet()
            if not api_key:
                print("❌ Không thể lấy API key")
                return {}

            # Đọc nội dung từ docx
            document_text = self._extract_text_from_docx(eng_docx)
            if not document_text or len(document_text) < 50:
                print("⚠️  Nội dung text quá ngắn")
                return {}

            # Lấy tất cả prompts
            prompt_general = get_prompt_general()
            prompt_bhb_data = get_prompt_bhb_full()
            prompt_hb_namtruonglop = get_prompt_hb_namtruonglop()
            prompt_hb_bangdiem = get_prompt_hb_bangdiem()
            prompt_hb_xeploai = get_prompt_hb_xeploai()
            custom_dict = get_custom_dict()

            # Tạo CustomDict text
            custom_dict_text = ""
            if custom_dict:
                dict_lines = [f"  • {vi} → {en}" for vi, en in custom_dict.items()]
                custom_dict_text = "\n".join(dict_lines)

            # Lấy dữ liệu Keythamchieu để thêm vào prompt
            from LayDulieubandau import get_keythamchieu
            keythamchieu_data = get_keythamchieu()

            # Tạo prompt cho reference fields
            reference_prompt = ""
            if keythamchieu_data:
                ref_lines = []
                ref_lines.append("=== REFERENCE FIELDS (AFTER EXTRACTION) ===")
                ref_lines.append("After extracting all data above, you must also populate these additional reference fields:")
                ref_lines.append("")

                for key, desc_col2, desc_col3 in keythamchieu_data:
                    full_desc = f"{desc_col2} {desc_col3}".strip()
                    ref_lines.append(f"- {key}: {full_desc}")

                ref_lines.append("")
                ref_lines.append("REFERENCE RULES:")
                ref_lines.append("1. If description mentions another key (e.g., 'BC3_dantochs'), copy its value")
                ref_lines.append("2. If description says 'row X, column Y of table TableName', extract from that specific cell")
                ref_lines.append("3. Examples:")
                ref_lines.append("   - 'HBA_dantochs' references 'BC3_dantochs' → copy BC3_dantochs value")
                ref_lines.append("   - 'HB_tenhs10' = 'value of BC3_tenhs' → copy BC3_tenhs value")
                ref_lines.append("   - 'HB_namhoc10' = 'row 1, column 1 of table HB_namloptruong' → get HB_namtruonglop[0][0]")
                ref_lines.append("   - 'HB_lop10' = 'row 1, column 2 of table HB_namloptruong' → get HB_namtruonglop[0][1]")

                reference_prompt = "\n".join(ref_lines)
                print(f"✅ Đã chuẩn bị prompt cho {len(keythamchieu_data)} reference fields")

            # Tạo prompt tổng hợp
            main_prompt = f"""=== GENERAL INSTRUCTIONS ===
{prompt_general}

=== CUSTOM DICTIONARY (MANDATORY TRANSLATIONS) ===
The following Vietnamese terms MUST be translated EXACTLY as specified:
{custom_dict_text if custom_dict_text else "No custom dictionary provided."}

=== YOUR TASK ===
You are analyzing an English-translated Vietnamese high school diploma/certificate.
Extract ALL the following information in ONE response.

=== SECTION 1: BASIC INFORMATION FIELDS ===
{prompt_bhb_data.get('prompt', '')}

Extract these fields:
{chr(10).join([f"- {key}: {desc}" for key, desc in [(f['key'], f['description']) for f in prompt_bhb_data.get('data_fields', [])]])}

=== SECTION 2: HB_namtruonglop TABLE (Academic Years & Schools) ===
{prompt_hb_namtruonglop.get('prompt', '')}
Structure: EXACTLY 3 rows x 4 columns
Extract all information about academic years, classes, and school names for grades 10, 11, 12.

=== SECTION 3: GRADE RECORDS TABLES (HB_diem) ===
{prompt_hb_bangdiem.get('prompt', '')}
Extract THREE separate grade tables:
- HB_diem10: Grade 10 academic records (n rows x 4 columns: Subject, Semester1, Semester2, Average)
- HB_diem11: Grade 11 academic records (n rows x 4 columns: Subject, Semester1, Semester2, Average)
- HB_diem12: Grade 12 academic records (n rows x 4 columns: Subject, Semester1, Semester2, Average)

Each row MUST have Subject name in column 1 (cannot be empty).

=== SECTION 4: CLASSIFICATION TABLES (HB_xeploai) ===
{prompt_hb_xeploai.get('prompt', '')}
Extract THREE separate classification tables:
- HB_xeploai10: Grade 10 classification (EXACTLY 4 rows x 2 columns)
- HB_xeploai11: Grade 11 classification (EXACTLY 4 rows x 2 columns)
- HB_xeploai12: Grade 12 classification (EXACTLY 4 rows x 2 columns)

Each table has: Category (column 1) and Result (column 2)

{reference_prompt}

=== DOCUMENT CONTENT ===
{document_text}

=== OUTPUT FORMAT ===
Return ONLY a JSON object with this EXACT structure (no markdown, no additional text):

{{
    "fields": {{
        "BC3_tenhs": "value",
        "BC3_ngaysinh": "value",
        ...
    }},
    "reference_fields": {{
        "HBA_dantochs": "value_from_BC3_dantochs",
        "HB_tenhs10": "value_from_BC3_tenhs",
        "HB_namhoc10": "value_from_HB_namtruonglop[0][0]",
        "HB_lop10": "value_from_HB_namtruonglop[0][1]",
        ...
    }},
    "HB_namtruonglop": [
        ["col1", "col2", "col3", "col4"],
        ["col1", "col2", "col3", "col4"],
        ["col1", "col2", "col3", "col4"]
    ],
    "HB_diem10": [
        ["Subject", "Sem1", "Sem2", "Avg"],
        ...
    ],
    "HB_diem11": [
        ["Subject", "Sem1", "Sem2", "Avg"],
        ...
    ],
    "HB_diem12": [
        ["Subject", "Sem1", "Sem2", "Avg"],
        ...
    ],
    "HB_xeploai10": [
        ["Category1", "Result1"],
        ["Category2", "Result2"],
        ["Category3", "Result3"],
        ["Category4", "Result4"]
    ],
    "HB_xeploai11": [
        ["Category1", "Result1"],
        ["Category2", "Result2"],
        ["Category3", "Result3"],
        ["Category4", "Result4"]
    ],
    "HB_xeploai12": [
        ["Category1", "Result1"],
        ["Category2", "Result2"],
        ["Category3", "Result3"],
        ["Category4", "Result4"]
    ]
}}

CRITICAL RULES:
1. Return ONLY the JSON object, no markdown blocks, no explanations
2. Use EXACT key names as shown above
3. If data not found, use empty string "" or empty array []
4. Always follow CustomDict translations
5. HB_xeploai tables MUST have exactly 4 rows each
6. HB_namtruonglop MUST have exactly 3 rows
7. MUST process all reference_fields by copying values from extracted fields or table cells
8. Reference fields are processed AFTER all main data is extracted"""

            print(f"📤 Đang gửi yêu cầu tổng hợp đến Gemini...")
            print(f"   📏 Độ dài document: {len(document_text)} ký tự")
            print(f"   📋 Tổng độ dài prompt: {len(main_prompt)} ký tự")

            import google.generativeai as genai
            genai.configure(api_key=api_key)

            from XulybangGemini import GEMINI_MODELS

            for model_name in GEMINI_MODELS:
                try:
                    print(f"   🔧 Thử model: {model_name}")
                    model = genai.GenerativeModel(model_name)
                    response = model.generate_content(main_prompt)

                    if response.text:
                        print(f"✅ Nhận được phản hồi từ model: {model_name}")

                        # Parse JSON
                        result_text = response.text.strip()
                        # Loại bỏ markdown
                        result_text = re.sub(r'^```json\s*', '', result_text)
                        result_text = re.sub(r'\s*```$', '', result_text)
                        result_text = re.sub(r'^```\s*', '', result_text)

                        result_dict = json.loads(result_text)

                        # Validate structure
                        if 'fields' not in result_dict:
                            result_dict['fields'] = {}

                        # Merge reference_fields vào fields chính
                        if 'reference_fields' in result_dict:
                            reference_fields = result_dict.pop('reference_fields')
                            result_dict['fields'].update(reference_fields)
                            print(f"   ✓ Đã merge {len(reference_fields)} reference fields vào fields chính")

                        if 'HB_namtruonglop' not in result_dict:
                            result_dict['HB_namtruonglop'] = [["", "", "", ""], ["", "", "", ""], ["", "", "", ""]]
                        if 'HB_diem10' not in result_dict:
                            result_dict['HB_diem10'] = []
                        if 'HB_diem11' not in result_dict:
                            result_dict['HB_diem11'] = []
                        if 'HB_diem12' not in result_dict:
                            result_dict['HB_diem12'] = []
                        if 'HB_xeploai10' not in result_dict:
                            result_dict['HB_xeploai10'] = [["", ""], ["", ""], ["", ""], ["", ""]]
                        if 'HB_xeploai11' not in result_dict:
                            result_dict['HB_xeploai11'] = [["", ""], ["", ""], ["", ""], ["", ""]]
                        if 'HB_xeploai12' not in result_dict:
                            result_dict['HB_xeploai12'] = [["", ""], ["", ""], ["", ""], ["", ""]]

                        print(f"✅ Đã parse JSON thành công!")
                        print(f"   • Fields: {len(result_dict.get('fields', {}))} trường")
                        print(f"   • HB_namtruonglop: {len(result_dict.get('HB_namtruonglop', []))} dòng")
                        print(f"   • HB_diem10: {len(result_dict.get('HB_diem10', []))} dòng")
                        print(f"   • HB_diem11: {len(result_dict.get('HB_diem11', []))} dòng")
                        print(f"   • HB_diem12: {len(result_dict.get('HB_diem12', []))} dòng")
                        print(f"   • HB_xeploai10: {len(result_dict.get('HB_xeploai10', []))} dòng")
                        print(f"   • HB_xeploai11: {len(result_dict.get('HB_xeploai11', []))} dòng")
                        print(f"   • HB_xeploai12: {len(result_dict.get('HB_xeploai12', []))} dòng")

                        return result_dict

                except Exception as e:
                    print(f"⚠️  Model {model_name} thất bại: {str(e)[:100]}")
                    continue

            print("❌ Tất cả model đều thất bại")
            return {}

        except Exception as e:
            print(f"⚠️  Lỗi trong _extract_all_data_with_gemini_once: {e}")
            import traceback
            traceback.print_exc()
            return {}

    def _extract_via_gemini(self, eng_docx: str, keys_and_prompts: list[tuple[str, str]]) -> dict:
        """Gửi file Word tiếng Anh cho Gemini để chiết xuất theo key-prompt (sử dụng PromptGeneral + prompt riêng)"""
        try:
            print("\n🤖 CHIẾT XUẤT DỮ LIỆU QUA GEMINI API")
            print("-" * 70)

            # Đọc API key từ Google Sheet
            from XulybangGemini import get_gemini_api_key_from_sheet
            api_key = get_gemini_api_key_from_sheet()
            if not api_key:
                print("❌ Không thể lấy API key")
                return {k: "N/A" for k, _ in keys_and_prompts}

            # Lấy PromptGeneral và PromptBHB từ cache
            prompt_general = get_prompt_general()
            prompt_bhb_data = get_prompt_bhb_full()

            # Lấy CustomDict
            custom_dict = get_custom_dict()
            custom_dict_text = ""
            if custom_dict:
                print(f"📚 Sử dụng CustomDict với {len(custom_dict)} cặp từ")
                dict_lines = []
                for vi_term, en_term in custom_dict.items():
                    dict_lines.append(f"  • {vi_term} → {en_term}")
                custom_dict_text = "\n".join(dict_lines)
            else:
                print("⚠️  CustomDict trống hoặc không khả dụng")

            # Đọc nội dung text từ docx
            full_text = self._extract_text_from_docx(eng_docx)
            if not full_text or len(full_text) < 50:
                print("⚠️  Nội dung text quá ngắn, thử chuyển sang ảnh...")
                images = self._convert_docx_to_images(eng_docx)
                if not images:
                    print("❌ Không thể đọc file Word")
                    return {k: "N/A" for k, _ in keys_and_prompts}
                use_image = True
            else:
                use_image = False

            # Tạo prompt cho Gemini
            prompt_lines = []
            for key, prompt_desc in keys_and_prompts:
                prompt_lines.append(f"{key}: {prompt_desc}")

            key_prompt_text = "\n".join(prompt_lines)

            # Ghép PromptGeneral + PromptBHB + CustomDict + Data fields
            custom_dict_section = ""
            if custom_dict_text:
                custom_dict_section = f"""
=== CUSTOM DICTIONARY (MANDATORY TRANSLATIONS) ===
The following Vietnamese terms MUST be translated EXACTLY as specified in this dictionary.
Do NOT change these translations under any circumstances:

{custom_dict_text}

CRITICAL: Any Vietnamese word or phrase that appears in the CustomDict above MUST use the exact English translation provided. This is non-negotiable.
"""

            main_prompt = f"""=== GENERAL INSTRUCTIONS ===
{prompt_general}

=== SPECIFIC INSTRUCTIONS FOR BHB ===
{prompt_bhb_data.get('prompt', '')}
{custom_dict_section}
=== DATA FIELDS TO EXTRACT ===
Extract the following information according to these field descriptions:

{key_prompt_text}

=== OUTPUT FORMAT ===
Please return a JSON object with keys matching the field names above, and values extracted from the document.
If a field cannot be found, use "N/A" as the value.

Example output format:
{{
    "BC3_tenhs": "JOHN DOE",
    "BC3_ngaysinh": "01/15/2005",
    ...
}}

Important: 
1. Return ONLY the JSON object, no additional text or markdown.
2. ALWAYS use the CustomDict translations when applicable - this is the highest priority rule.
"""

            print("📤 Đang gửi yêu cầu chiết xuất đến Gemini...")
            print(f"   📋 PromptGeneral: {len(prompt_general)} ký tự")
            print(f"   📋 PromptBHB: {len(prompt_bhb_data.get('prompt', ''))} ký tự")
            print(f"   📋 Data fields: {len(keys_and_prompts)} trường")

            import google.generativeai as genai
            genai.configure(api_key=api_key)

            # Thử các model
            from XulybangGemini import GEMINI_MODELS

            for model_name in GEMINI_MODELS:
                try:
                    print(f"   🔧 Thử model: {model_name}")
                    model = genai.GenerativeModel(model_name)

                    if use_image:
                        # Ghép ảnh thành 1 ảnh duy nhất
                        from XulybangGemini import merge_images_vertically, resize_for_gemini_api
                        merged = merge_images_vertically(images, max_height=50000)
                        if isinstance(merged, list):
                            # Ghép tất cả
                            total_h = sum(img.height for img in merged)
                            max_w = max(img.width for img in merged)
                            from PIL import Image
                            final = Image.new('RGB', (max_w, total_h), 'white')
                            y = 0
                            for img in merged:
                                final.paste(img, ((max_w - img.width) // 2, y))
                                y += img.height
                            merged = final

                        merged = resize_for_gemini_api(merged, max_dimension=16000)
                        response = model.generate_content([main_prompt, merged])
                    else:
                        # Gửi text
                        combined_prompt = main_prompt + "\n\nDOCUMENT CONTENT:\n" + full_text
                        response = model.generate_content(combined_prompt)

                    if response.text:
                        print(f"✅ Nhận được phản hồi từ model: {model_name}")
                        # Parse JSON
                        result_text = response.text.strip()
                        # Loại bỏ markdown nếu có
                        result_text = re.sub(r'^```json\s*', '', result_text)
                        result_text = re.sub(r'\s*```$', '', result_text)

                        result_dict = json.loads(result_text)
                        print(f"✅ Đã parse JSON thành công, có {len(result_dict)} trường")
                        return result_dict

                except Exception as e:
                    print(f"⚠️  Model {model_name} thất bại: {str(e)[:100]}")
                    continue

            print("❌ Tất cả model đều thất bại")
            return {k: "N/A" for k, _ in keys_and_prompts}

        except Exception as e:
            print(f"⚠️  Lỗi trong _extract_via_gemini: {e}")
            import traceback
            traceback.print_exc()
            return {k: "N/A" for k, _ in keys_and_prompts}

    def trich_xuat_va_dien_tu_english_docx(self, pdf_path: str) -> dict:
        """Chuỗi thao tác: đọc (key,prompt) từ Excel -> tìm file English .docx ->
        GỬI FILE WORD CHO GEMINI ĐỂ CHIẾT XUẤT THEO PROMPT -> điền form -> trả về dict key->value (N/A nếu không thấy)."""
        try:
            print("\n" + "-" * 70)
            print("🔎 BẮT ĐẦU TRÍCH XUẤT DỮ LIỆU TỪ BẢN DỊCH TIẾNG ANH")
            print("-" * 70)

            keys_and_prompts = self._read_keys_and_prompts_from_excel()
            if not keys_and_prompts:
                print("⚠️  Không có (key,prompt) nào để trích xuất. Bỏ qua bước điền tự động.")
                return {}

            eng_docx = self._locate_english_docx(pdf_path)
            if not eng_docx:
                print("⚠️  Không tìm thấy file tiếng Anh để trích xuất. Bỏ qua bước điền tự động.")
                na_map = {k: "N/A" for k, _ in keys_and_prompts}
                self._fill_form_from_mapping(na_map)
                return na_map

            print("🤖 Đang gửi file Word tiếng Anh cho Gemini để chiết xuất theo prompt...")
            mapping = self._extract_via_gemini(eng_docx, keys_and_prompts)

            print("📝 Đang điền dữ liệu vào form...")
            self._fill_form_from_mapping(mapping)

            print("✅ Hoàn tất trích xuất và điền dữ liệu.")
            return mapping
        except Exception as e:
            print(f"⚠️  Lỗi trong trich_xuat_va_dien_tu_english_docx: {e}")
            import traceback
            traceback.print_exc()
            return {}

    def _process_table_with_gemini(self, eng_docx: str) -> list:
        """Gửi file English.docx cho Gemini để trích xuất bảng HB_namtruonglop theo prompt
        Input: đường dẫn file *_English.docx
        Output: list of lists (3 rows x 4 cols) - dữ liệu đã được Gemini trích xuất
        """
        try:
            print("\n📊 XỬ LÝ BẢNG HB_namtruonglop VỚI GEMINI")
            print("-" * 70)

            # Đọc API key
            from XulybangGemini import get_gemini_api_key_from_sheet
            api_key = get_gemini_api_key_from_sheet()
            if not api_key:
                print("❌ Không thể lấy API key")
                return []

            # Trích xuất nội dung từ file English docx
            document_text = self._extract_text_from_docx(eng_docx)
            if not document_text:
                print("⚠️  Không thể đọc nội dung từ file English docx")
                return []

            # Lấy prompt từ Google Sheet HB_namtruonglop
            prompt_data = get_prompt_hb_namtruonglop()
            prompt_general = get_prompt_general()

            prompt = f"""=== GENERAL INSTRUCTIONS ===
{prompt_general}

=== SPECIFIC INSTRUCTIONS FOR HB_namtruonglop ===
{prompt_data.get('prompt', '')}

=== TASK ===
You are analyzing an English-translated diploma/certificate document. 
Your task is to extract information for the HB_namtruonglop table (Academic Years, Classes, Schools).

IMPORTANT STRUCTURE REQUIREMENTS:
- The table has EXACTLY 3 rows x 4 columns
- Extract information about academic years, class names, and school names
- Each row represents one academic year with associated information

DOCUMENT CONTENT:
{document_text}

Return ONLY a JSON object in this exact format:
{{
    "rows": [
        ["col1_row1", "col2_row1", "col3_row1", "col4_row1"],
        ["col1_row2", "col2_row2", "col3_row2", "col4_row2"],
        ["col1_row3", "col2_row3", "col3_row3", "col4_row3"]
    ]
}}

Rules:
1. Must return exactly 3 rows with 4 columns each
2. Extract data based on the prompt instructions
3. Return ONLY the JSON, no markdown, no additional text
4. If data is not available for a cell, use empty string ""
"""

            print("📤 Đang gửi yêu cầu trích xuất bảng HB_namtruonglop đến Gemini...")
            print(f"   📏 Độ dài document: {len(document_text)} ký tự")
            print(f"   📋 PromptGeneral: {len(prompt_general)} ký tự")
            print(f"   📋 Prompt HB_namtruonglop: {len(prompt_data.get('prompt', ''))} ký tự")

            import google.generativeai as genai
            genai.configure(api_key=api_key)

            # Thử các model
            from XulybangGemini import GEMINI_MODELS

            for model_name in GEMINI_MODELS:
                try:
                    print(f"   🔧 Thử model: {model_name}")
                    model = genai.GenerativeModel(model_name)
                    response = model.generate_content(prompt)

                    if response.text:
                        print(f"✅ Nhận được phản hồi từ model: {model_name}")

                        # Parse JSON
                        result_text = response.text.strip()
                        result_text = re.sub(r'^```json\s*', '', result_text)
                        result_text = re.sub(r'\s*```$', '', result_text)

                        result_dict = json.loads(result_text)
                        processed_rows = result_dict.get("rows", [])

                        # Đảm bảo đủ 3 dòng x 4 cột
                        while len(processed_rows) < 3:
                            processed_rows.append(["", "", "", ""])
                        processed_rows = processed_rows[:3]

                        for i in range(len(processed_rows)):
                            while len(processed_rows[i]) < 4:
                                processed_rows[i].append("")
                            processed_rows[i] = processed_rows[i][:4]
                            # Clean up values
                            processed_rows[i] = [str(v).strip() for v in processed_rows[i]]
                            print(f"   ✓ Row {i+1}: {' | '.join(processed_rows[i])}")

                        print(f"✅ Đã trích xuất thành công bảng HB_namtruonglop: 3 dòng x 4 cột")
                        return processed_rows

                except Exception as e:
                    print(f"⚠️  Model {model_name} thất bại: {str(e)[:100]}")
                    continue

            print("⚠️  Tất cả model đều thất bại")
            return []

        except Exception as e:
            print(f"⚠️  Lỗi trong _process_table_with_gemini: {e}")
            import traceback
            traceback.print_exc()
            return []

    def _extract_grade10_table_from_docx(self, eng_docx: str) -> str:
        """Trích xuất toàn bộ nội dung bảng từ file English docx để tìm thông tin điểm lớp 10"""
        try:
            full_text = self._extract_text_from_docx(eng_docx)
            print(f"📄 Đã trích xuất {len(full_text)} ký tự từ file English docx")
            return full_text
        except Exception as e:
            print(f"⚠️  Lỗi khi trích xuất bảng điểm từ docx: {e}")
            return ""

    def _process_bangdiem_table_with_gemini(self, eng_docx: str, grade_level: int) -> list:
        """Gửi file English docx cho Gemini để trích xuất bảng điểm theo lớp
        Input: 
            - eng_docx: đường dẫn file *_English.docx
            - grade_level: 10, 11, hoặc 12
        Output: list of lists (n rows x 4 cols) - dữ liệu điểm đã được Gemini xử lý
        """
        try:
            print(f"\n📊 XỬ LÝ BẢNG ĐIỂM LỚP {grade_level} VỚI GEMINI")
            print("-" * 70)

            # Đọc API key
            from XulybangGemini import get_gemini_api_key_from_sheet
            api_key = get_gemini_api_key_from_sheet()
            if not api_key:
                print("❌ Không thể lấy API key")
                return []

            # Trích xuất nội dung từ file English docx
            document_text = self._extract_text_from_docx(eng_docx)
            if not document_text:
                print("⚠️  Không thể đọc nội dung từ file English docx")
                return []

            # Lấy prompt từ Google Sheet HB_bangdiem (thay vì HB_lop10)
            from LayDulieubandau import get_prompt_hb_bangdiem
            prompt_data = get_prompt_hb_bangdiem()
            prompt_general = get_prompt_general()

            prompt = f"""=== GENERAL INSTRUCTIONS ===
{prompt_general}

=== SPECIFIC INSTRUCTIONS FOR HB_bangdiem ===
{prompt_data.get('prompt', '')}

=== TASK ===
You are analyzing an English-translated diploma/certificate document. 
Your task is to extract the Grade {grade_level} academic records table.

IMPORTANT: There are THREE separate grade tables in this document (Grade 10, 11, and 12).
You MUST extract ONLY the Grade {grade_level} table.

STRUCTURE REQUIREMENTS:
- The table has EXACTLY 4 columns:
  Column 1: Subject Name (in English, e.g., "Mathematics", "Literature", "Physics")
  Column 2: Semester 1 Score (numeric or empty)
  Column 3: Semester 2 Score (numeric or empty)
  Column 4: Annual Average Score (numeric or empty)

- Each row MUST start with a Subject Name (cannot be empty)
- Score columns can be empty if data is not available
- Extract ALL subjects found ONLY in the Grade {grade_level} section
- Keep scores as numeric values (e.g., "8.5", "9.0", "7.0")
- If a score cell contains text like "N/A", "Not available", or is blank, use empty string ""

DOCUMENT CONTENT:
{document_text}

Return ONLY a JSON object in this exact format:
{{
    "rows": [
        ["Mathematics", "8.5", "9.0", "8.75"],
        ["Literature", "7.0", "8.0", "7.5"],
        ["Physics", "9.0", "", "9.0"],
        ...
    ]
}}

Rules:
1. Extract ONLY Grade {grade_level} data (ignore Grade 10, 11, 12 if not target)
2. First column (Subject Name) is NEVER empty
3. Other columns can be empty string "" if no data
4. Return ONLY the JSON, no markdown, no additional text
5. Include ALL subjects found in the Grade {grade_level} records"""

            print(f"📤 Đang gửi yêu cầu trích xuất bảng điểm lớp {grade_level} đến Gemini...")
            print(f"   📏 Độ dài document: {len(document_text)} ký tự")
            print(f"   📋 PromptGeneral: {len(prompt_general)} ký tự")
            print(f"   📋 Prompt HB_bangdiem: {len(prompt_data.get('prompt', ''))} ký tự")

            import google.generativeai as genai
            genai.configure(api_key=api_key)

            # Thử các model
            from XulybangGemini import GEMINI_MODELS

            for model_name in GEMINI_MODELS:
                try:
                    print(f"   🔧 Thử model: {model_name}")
                    model = genai.GenerativeModel(model_name)
                    response = model.generate_content(prompt)

                    if response.text:
                        print(f"✅ Nhận được phản hồi từ model: {model_name}")

                        # Parse JSON
                        result_text = response.text.strip()
                        result_text = re.sub(r'^```json\s*', '', result_text)
                        result_text = re.sub(r'\s*```$', '', result_text)

                        result_dict = json.loads(result_text)
                        processed_rows = result_dict.get("rows", [])

                        # Validate và làm sạch dữ liệu
                        valid_rows = []
                        for row in processed_rows:
                            # Đảm bảo có đủ 4 cột
                            while len(row) < 4:
                                row.append("")
                            row = row[:4]

                            # Kiểm tra cột đầu tiên (Subject Name) không được rỗng
                            if row[0] and str(row[0]).strip():
                                # Clean up các giá trị
                                cleaned_row = [str(v).strip() for v in row]
                                valid_rows.append(cleaned_row)
                                print(f"   ✓ {cleaned_row[0]:30s} | {cleaned_row[1]:6s} | {cleaned_row[2]:6s} | {cleaned_row[3]:6s}")
                            else:
                                print(f"   ⚠ Bỏ qua dòng không có tên môn học: {row}")

                        if valid_rows:
                            print(f"✅ Đã xử lý thành công bảng điểm lớp {grade_level}: {len(valid_rows)} dòng x 4 cột")
                            return valid_rows
                        else:
                            print("⚠️  Không tìm thấy dữ liệu hợp lệ")
                            continue

                except Exception as e:
                    print(f"⚠️  Model {model_name} thất bại: {str(e)[:100]}")
                    continue

            print("⚠️  Tất cả model đều thất bại")
            return []

        except Exception as e:
            print(f"⚠️  Lỗi trong _process_bangdiem_table_with_gemini: {e}")
            import traceback
            traceback.print_exc()
            return []

    def _convert_dict_to_rows(self, dict_data: list, num_cols: int) -> list:
        """Chuyển list of dicts thành list of lists với số cột cố định"""
        rows = []
        for row_dict in dict_data:
            if isinstance(row_dict, dict):
                values = list(row_dict.values())[:num_cols]
                while len(values) < num_cols:
                    values.append("")
                rows.append([str(v) for v in values])
        return rows

    def _fill_bangdiem_table_widget(self, table_data: list, grade_level: int):
        """Điền dữ liệu vào TableWidget HB_diem (n dòng x 4 cột)
        Args:
            table_data: dữ liệu bảng điểm
            grade_level: 10, 11, hoặc 12
        """
        try:
            print(f"\n📋 ĐIỀN DỮ LIỆU VÀO BẢNG HB_diem{grade_level}")
            print("-" * 70)

            # Xác định widget table dựa vào grade_level
            if grade_level == 10:
                table_widget = self.HB_diem10
            elif grade_level == 11:
                table_widget = self.HB_diem11
            elif grade_level == 12:
                table_widget = self.HB_diem12
            else:
                print(f"⚠️  Grade level không hợp lệ: {grade_level}")
                return

            num_rows = len(table_data)
            table_widget.setRowCount(num_rows)
            print(f"   📐 Đã thiết lập bảng: {num_rows} dòng x 4 cột")

            # Điền dữ liệu
            filled_cells = 0
            for row_idx in range(num_rows):
                for col_idx in range(min(4, len(table_data[row_idx]))):
                    value = str(table_data[row_idx][col_idx]).strip()

                    from PyQt6.QtWidgets import QTableWidgetItem
                    item = QTableWidgetItem(value)
                    table_widget.setItem(row_idx, col_idx, item)

                    if value:
                        filled_cells += 1
                        print(f"   ✓ [{row_idx+1},{col_idx+1}] = '{value}'")
                    else:
                        print(f"   ○ [{row_idx+1},{col_idx+1}] = (trống)")

            total_cells = num_rows * 4
            print(f"✅ Đã điền {filled_cells}/{total_cells} ô vào bảng điểm lớp {grade_level}")

        except Exception as e:
            print(f"⚠️  Lỗi khi điền bảng điểm lớp {grade_level}: {e}")
            import traceback
            traceback.print_exc()

    def _process_xeploai_table_with_gemini(self, eng_docx: str, grade_level: int) -> list:
        """Gửi file English docx cho Gemini để trích xuất bảng xếp loại theo lớp
        Input: 
            - eng_docx: đường dẫn file *_English.docx
            - grade_level: 10, 11, hoặc 12
        Output: list of lists (4 rows x 2 cols) - dữ liệu xếp loại đã được Gemini xử lý
        """
        try:
            print(f"\n📊 XỬ LÝ BẢNG XẾP LOẠI LỚP {grade_level} VỚI GEMINI")
            print("-" * 70)

            # Đọc API key
            from XulybangGemini import get_gemini_api_key_from_sheet
            api_key = get_gemini_api_key_from_sheet()
            if not api_key:
                print("❌ Không thể lấy API key")
                return []

            # Trích xuất nội dung từ file English docx
            document_text = self._extract_text_from_docx(eng_docx)
            if not document_text:
                print("⚠️  Không thể đọc nội dung từ file English docx")
                return []

            # Lấy prompt từ Google Sheet HB_xeploai
            from LayDulieubandau import get_prompt_hb_xeploai
            prompt_data = get_prompt_hb_xeploai()
            prompt_general = get_prompt_general()

            prompt = f"""=== GENERAL INSTRUCTIONS ===
{prompt_general}

=== SPECIFIC INSTRUCTIONS FOR HB_xeploai ===
{prompt_data.get('prompt', '')}

=== TASK ===
You are analyzing an English-translated diploma/certificate document. 
Your task is to extract the Grade {grade_level} classification results table (Kết quả xếp loại).

IMPORTANT: There are THREE separate classification tables in this document (Grade 10, 11, and 12).
You MUST extract ONLY the Grade {grade_level} classification table.

STRUCTURE REQUIREMENTS:
- The table has EXACTLY 4 rows x 2 columns
- Column 1: Classification Category (e.g., "Academic Performance", "Conduct", "Overall Classification")
- Column 2: Classification Result (e.g., "Excellent", "Good", "Qualified")

- Extract ALL 4 rows from ONLY the Grade {grade_level} classification section
- Keep classification results as text values
- If a cell is empty or not available, use empty string ""

DOCUMENT CONTENT:
{document_text}

Return ONLY a JSON object in this exact format:
{{
    "rows": [
        ["Academic Performance", "Excellent"],
        ["Conduct", "Good"],
        ["Overall Classification", "Qualified"],
        ["Title", "Graduate"]
    ]
}}

Rules:
1. Extract ONLY Grade {grade_level} data (ignore Grade 10, 11, 12 if not target)
2. Must return exactly 4 rows with 2 columns each
3. Return ONLY the JSON, no markdown, no additional text
4. Include ALL classification categories from the Grade {grade_level} section"""

            print(f"📤 Đang gửi yêu cầu trích xuất bảng xếp loại lớp {grade_level} đến Gemini...")
            print(f"   📏 Độ dài document: {len(document_text)} ký tự")
            print(f"   📋 PromptGeneral: {len(prompt_general)} ký tự")
            print(f"   📋 Prompt HB_xeploai: {len(prompt_data.get('prompt', ''))} ký tự")

            import google.generativeai as genai
            genai.configure(api_key=api_key)

            # Thử các model
            from XulybangGemini import GEMINI_MODELS

            for model_name in GEMINI_MODELS:
                try:
                    print(f"   🔧 Thử model: {model_name}")
                    model = genai.GenerativeModel(model_name)
                    response = model.generate_content(prompt)

                    if response.text:
                        print(f"✅ Nhận được phản hồi từ model: {model_name}")

                        # Parse JSON
                        result_text = response.text.strip()
                        result_text = re.sub(r'^```json\s*', '', result_text)
                        result_text = re.sub(r'\s*```$', '', result_text)

                        result_dict = json.loads(result_text)
                        processed_rows = result_dict.get("rows", [])

                        # Đảm bảo đủ 4 dòng x 2 cột
                        while len(processed_rows) < 4:
                            processed_rows.append(["", ""])
                        processed_rows = processed_rows[:4]

                        for i in range(len(processed_rows)):
                            while len(processed_rows[i]) < 2:
                                processed_rows[i].append("")
                            processed_rows[i] = processed_rows[i][:2]
                            # Clean up values
                            processed_rows[i] = [str(v).strip() for v in processed_rows[i]]
                            print(f"   ✓ Row {i+1}: {' | '.join(processed_rows[i])}")

                        print(f"✅ Đã xử lý thành công bảng xếp loại lớp {grade_level}: 4 dòng x 2 cột")
                        return processed_rows

                except Exception as e:
                    print(f"⚠️  Model {model_name} thất bại: {str(e)[:100]}")
                    continue

            print("⚠️  Tất cả model đều thất bại")
            return []

        except Exception as e:
            print(f"⚠️  Lỗi trong _process_xeploai_table_with_gemini: {e}")
            import traceback
            traceback.print_exc()
            return []

    def _fill_xeploai_table_widget(self, table_data: list, grade_level: int):
        """Điền dữ liệu vào TableWidget HB_xeploai (4 dòng x 2 cột)
        Args:
            table_data: dữ liệu bảng xếp loại
            grade_level: 10, 11, hoặc 12
        """
        try:
            print(f"\n📋 ĐIỀN DỮ LIỆU VÀO BẢNG HB_xeploai{grade_level}")
            print("-" * 70)

            # Xác định widget table dựa vào grade_level
            if grade_level == 10:
                table_widget = self.HB_xeploai10
            elif grade_level == 11:
                table_widget = self.HB_xeploai11
            elif grade_level == 12:
                table_widget = self.HB_xeploai12
            else:
                print(f"⚠️  Grade level không hợp lệ: {grade_level}")
                return

            # Đảm bảo bảng có đủ 4 dòng
            if table_widget.rowCount() < 4:
                table_widget.setRowCount(4)

            print(f"   📐 Đã thiết lập bảng: 4 dòng x 2 cột")

            # Điền dữ liệu
            filled_cells = 0
            for row_idx in range(min(4, len(table_data))):
                for col_idx in range(min(2, len(table_data[row_idx]))):
                    value = str(table_data[row_idx][col_idx]).strip()

                    from PyQt6.QtWidgets import QTableWidgetItem
                    item = QTableWidgetItem(value)
                    table_widget.setItem(row_idx, col_idx, item)

                    if value:
                        filled_cells += 1
                        print(f"   ✓ [{row_idx+1},{col_idx+1}] = '{value}'")
                    else:
                        print(f"   ○ [{row_idx+1},{col_idx+1}] = (trống)")

            total_cells = 4 * 2
            print(f"✅ Đã điền {filled_cells}/{total_cells} ô vào bảng xếp loại lớp {grade_level}")

        except Exception as e:
            print(f"⚠️  Lỗi khi điền bảng xếp loại lớp {grade_level}: {e}")
            import traceback
            traceback.print_exc()

    def _fill_table_widget(self, table_data: list):
        """Điền dữ liệu vào TableWidget HB_namloptruong (3 dòng x 4 cột)"""
        try:
            print("\n📋 ĐIỀN DỮ LIỆU VÀO BẢNG HB_namloptruong")
            print("-" * 70)

            # Đảm bảo table có đủ số dòng
            current_rows = self.HB_namloptruong.rowCount()
            if current_rows < 3:
                self.HB_namloptruong.setRowCount(3)
                print(f"   📐 Đã thiết lập bảng: {3} dòng x {self.HB_namloptruong.columnCount()} cột")

            # Điền dữ liệu
            filled_cells = 0
            for row_idx in range(min(3, len(table_data))):
                for col_idx in range(min(4, len(table_data[row_idx]))):
                    value = str(table_data[row_idx][col_idx]).strip()

                    from PyQt6.QtWidgets import QTableWidgetItem
                    item = QTableWidgetItem(value)
                    self.HB_namloptruong.setItem(row_idx, col_idx, item)

                    if value:
                        filled_cells += 1
                        print(f"   ✓ [{row_idx+1},{col_idx+1}] = '{value}'")
                    else:
                        print(f"   ○ [{row_idx+1},{col_idx+1}] = (trống)")

            print(f"✅ Đã điền {filled_cells}/12 ô vào bảng")

        except Exception as e:
            print(f"⚠️  Lỗi khi điền bảng: {e}")
            import traceback
            traceback.print_exc()

    def save_to_excel(self, pdf_path: str = None) -> str:
        """Lưu toàn bộ dữ liệu form vào file Excel (.xlsx)

        Args:
            pdf_path: Đường dẫn file PDF gốc (để tạo tên file Excel tương ứng)

        Returns:
            Đường dẫn file Excel đã lưu, hoặc None nếu thất bại
        """
        try:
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
                    self,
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
            for widget in self.findChildren(QLineEdit):
                name = widget.objectName()
                value = widget.text()
                lineedit_data.append({"Widget": name, "Value": value})
            print(f"   ✓ Đã thu thập {len(lineedit_data)} QLineEdit")

            # Thu thập dữ liệu từ QTextEdit
            print("📊 Thu thập dữ liệu từ QTextEdit...")
            textedit_data = []
            for widget in self.findChildren(QTextEdit):
                name = widget.objectName()
                value = widget.toPlainText()
                textedit_data.append({"Widget": name, "Value": value})
            print(f"   ✓ Đã thu thập {len(textedit_data)} QTextEdit")

            # Thu thập dữ liệu từ QPlainTextEdit
            print("📊 Thu thập dữ liệu từ QPlainTextEdit...")
            plaintextedit_data = []
            for widget in self.findChildren(QPlainTextEdit):
                name = widget.objectName()
                value = widget.toPlainText()
                plaintextedit_data.append({"Widget": name, "Value": value})
            print(f"   ✓ Đã thu thập {len(plaintextedit_data)} QPlainTextEdit")

            # Thu thập dữ liệu từ bảng HB_namloptruong (3 dòng x 4 cột)
            print("📊 Thu thập dữ liệu từ bảng HB_namloptruong...")
            table_namloptruong_data = []
            for row_idx in range(self.HB_namloptruong.rowCount()):
                row_data = {}
                for col_idx in range(4):
                    item = self.HB_namloptruong.item(row_idx, col_idx)
                    col_name = f"Col{col_idx+1}"
                    row_data[col_name] = item.text() if item else ""
                table_namloptruong_data.append(row_data)
            print(f"   ✓ Đã thu thập bảng HB_namloptruong: {len(table_namloptruong_data)} dòng")

            # Thu thập dữ liệu từ bảng HB_diem10 (n dòng x 4 cột)
            print("📊 Thu thập dữ liệu từ bảng HB_diem10...")
            table_diem10_data = []
            for row_idx in range(self.HB_diem10.rowCount()):
                row_data = {}
                for col_idx in range(4):
                    item = self.HB_diem10.item(row_idx, col_idx)
                    col_name = ["Subject", "Semester1", "Semester2", "Average"][col_idx]
                    row_data[col_name] = item.text() if item else ""
                # Chỉ thêm dòng nếu có dữ liệu (cột Subject không rỗng)
                if row_data["Subject"]:
                    table_diem10_data.append(row_data)
            print(f"   ✓ Đã thu thập bảng HB_diem10: {len(table_diem10_data)} dòng")

            # Thu thập dữ liệu từ bảng HB_diem11 (n dòng x 4 cột)
            print("📊 Thu thập dữ liệu từ bảng HB_diem11...")
            table_diem11_data = []
            for row_idx in range(self.HB_diem11.rowCount()):
                row_data = {}
                for col_idx in range(4):
                    item = self.HB_diem11.item(row_idx, col_idx)
                    col_name = ["Subject", "Semester1", "Semester2", "Average"][col_idx]
                    row_data[col_name] = item.text() if item else ""
                if row_data["Subject"]:
                    table_diem11_data.append(row_data)
            print(f"   ✓ Đã thu thập bảng HB_diem11: {len(table_diem11_data)} dòng")

            # Thu thập dữ liệu từ bảng HB_diem12 (n dòng x 4 cột)
            print("📊 Thu thập dữ liệu từ bảng HB_diem12...")
            table_diem12_data = []
            for row_idx in range(self.HB_diem12.rowCount()):
                row_data = {}
                for col_idx in range(4):
                    item = self.HB_diem12.item(row_idx, col_idx)
                    col_name = ["Subject", "Semester1", "Semester2", "Average"][col_idx]
                    row_data[col_name] = item.text() if item else ""
                if row_data["Subject"]:
                    table_diem12_data.append(row_data)
            print(f"   ✓ Đã thu thập bảng HB_diem12: {len(table_diem12_data)} dòng")

            # Thu thập dữ liệu từ bảng HB_xeploai10 (4 dòng x 2 cột)
            print("📊 Thu thập dữ liệu từ bảng HB_xeploai10...")
            table_xeploai10_data = []
            for row_idx in range(self.HB_xeploai10.rowCount()):
                row_data = {}
                for col_idx in range(2):
                    item = self.HB_xeploai10.item(row_idx, col_idx)
                    col_name = ["Category", "Result"][col_idx]
                    row_data[col_name] = item.text() if item else ""
                table_xeploai10_data.append(row_data)
            print(f"   ✓ Đã thu thập bảng HB_xeploai10: {len(table_xeploai10_data)} dòng")

            # Thu thập dữ liệu từ bảng HB_xeploai11 (4 dòng x 2 cột)
            print("📊 Thu thập dữ liệu từ bảng HB_xeploai11...")
            table_xeploai11_data = []
            for row_idx in range(self.HB_xeploai11.rowCount()):
                row_data = {}
                for col_idx in range(2):
                    item = self.HB_xeploai11.item(row_idx, col_idx)
                    col_name = ["Category", "Result"][col_idx]
                    row_data[col_name] = item.text() if item else ""
                table_xeploai11_data.append(row_data)
            print(f"   ✓ Đã thu thập bảng HB_xeploai11: {len(table_xeploai11_data)} dòng")

            # Thu thập dữ liệu từ bảng HB_xeploai12 (4 dòng x 2 cột)
            print("📊 Thu thập dữ liệu từ bảng HB_xeploai12...")
            table_xeploai12_data = []
            for row_idx in range(self.HB_xeploai12.rowCount()):
                row_data = {}
                for col_idx in range(2):
                    item = self.HB_xeploai12.item(row_idx, col_idx)
                    col_name = ["Category", "Result"][col_idx]
                    row_data[col_name] = item.text() if item else ""
                table_xeploai12_data.append(row_data)
            print(f"   ✓ Đã thu thập bảng HB_xeploai12: {len(table_xeploai12_data)} dòng")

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

                # Sheet 8: HB_xeploai10
                if table_xeploai10_data:
                    df_xeploai10 = pd.DataFrame(table_xeploai10_data)
                    df_xeploai10.to_excel(writer, sheet_name='HB_xeploai10', index=False)
                    print(f"   ✓ Đã ghi sheet 'HB_xeploai10': {len(table_xeploai10_data)} dòng")

                # Sheet 9: HB_xeploai11
                if table_xeploai11_data:
                    df_xeploai11 = pd.DataFrame(table_xeploai11_data)
                    df_xeploai11.to_excel(writer, sheet_name='HB_xeploai11', index=False)
                    print(f"   ✓ Đã ghi sheet 'HB_xeploai11': {len(table_xeploai11_data)} dòng")

                # Sheet 10: HB_xeploai12
                if table_xeploai12_data:
                    df_xeploai12 = pd.DataFrame(table_xeploai12_data)
                    df_xeploai12.to_excel(writer, sheet_name='HB_xeploai12', index=False)
                    print(f"   ✓ Đã ghi sheet 'HB_xeploai12': {len(table_xeploai12_data)} dòng")

            print(f"\n✅ Đã lưu dữ liệu vào file: {excel_path}")
            print("="*70)
            return excel_path

        except Exception as e:
            print(f"⚠️  Lỗi khi lưu dữ liệu vào Excel: {e}")
            import traceback
            traceback.print_exc()
            QMessageBox.critical(
                self,
                "Lỗi",
                f"Không thể lưu dữ liệu vào Excel:\n{str(e)}"
            )
            return None

    def _process_keythamchieu(self):
        """Xử lý sheet Keythamchieu: tham chiếu giá trị từ key khác hoặc ô cụ thể trong bảng"""
        try:
            print("\n" + "="*70)
            print("🔗 BẮT ĐẦU XỬ LÝ KEYTHAMCHIEU")
            print("="*70)

            from LayDulieubandau import get_keythamchieu
            keythamchieu_data = get_keythamchieu()

            if not keythamchieu_data:
                print("⚠️  Không có dữ liệu Keythamchieu để xử lý")
                return

            processed_count = 0
            skipped_count = 0

            for key, desc_col2, desc_col3 in keythamchieu_data:
                # Kiểm tra xem key đã có giá trị chưa
                current_value = self._get_widget_value(key)

                if current_value:
                    print(f"⏭️  {key} đã có giá trị: '{current_value[:50]}...' - Bỏ qua")
                    skipped_count += 1
                    continue

                # Key chưa có giá trị, xử lý tham chiếu
                print(f"\n🔍 Xử lý tham chiếu cho: {key}")
                print(f"   Mô tả cột 2: {desc_col2}")
                print(f"   Mô tả cột 3: {desc_col3}")

                # Ghép cột 2 và 3 để xử lý
                full_desc = f"{desc_col2} {desc_col3}".strip()

                # Kiểm tra loại tham chiếu
                new_value = None

                # Pattern 1: Tham chiếu đến key khác (ví dụ: "BC3_dantochs")
                # Tìm các từ có dạng KEY_name
                import re
                key_pattern = r'\b([A-Z][A-Z0-9]*_[a-z0-9]+)\b'
                matches = re.findall(key_pattern, full_desc)

                if matches:
                    # Thử lấy giá trị từ key được tham chiếu
                    ref_key = matches[0]
                    ref_value = self._get_widget_value(ref_key)
                    if ref_value:
                        new_value = ref_value
                        print(f"   ✓ Tham chiếu từ key: {ref_key} = '{ref_value}'")

                # Pattern 2: Tham chiếu đến ô trong bảng (ví dụ: "dòng 1, cột 1 bảng HB_namloptruong")
                if not new_value:
                    table_pattern = r'dòng\s+(\d+).*?cột\s+(\d+).*?bảng\s+(\w+)'
                    table_match = re.search(table_pattern, full_desc, re.IGNORECASE)

                    if table_match:
                        row_num = int(table_match.group(1))
                        col_num = int(table_match.group(2))
                        table_name = table_match.group(3)

                        table_value = self._get_table_cell_value(table_name, row_num - 1, col_num - 1)
                        if table_value:
                            new_value = table_value
                            print(f"   ✓ Tham chiếu từ bảng: {table_name}[{row_num},{col_num}] = '{table_value}'")

                # Điền giá trị nếu tìm được
                if new_value:
                    self._set_widget_value(key, new_value)
                    processed_count += 1
                    print(f"   ✅ Đã điền {key} = '{new_value}'")
                else:
                    print(f"   ⚠️  Không tìm thấy giá trị tham chiếu cho {key}")

            print(f"\n📊 KẾT QUẢ XỬ LÝ KEYTHAMCHIEU:")
            print(f"   • Đã xử lý: {processed_count} key")
            print(f"   • Đã bỏ qua (có sẵn giá trị): {skipped_count} key")
            print("="*70)

        except Exception as e:
            print(f"⚠️  Lỗi khi xử lý Keythamchieu: {e}")
            import traceback
            traceback.print_exc()

    def _get_widget_value(self, widget_name: str) -> str:
        """Lấy giá trị từ widget theo tên"""
        try:
            widget = self.findChild(QLineEdit, widget_name)
            if widget:
                return widget.text().strip()

            widget = self.findChild(QTextEdit, widget_name)
            if widget:
                return widget.toPlainText().strip()

            widget = self.findChild(QPlainTextEdit, widget_name)
            if widget:
                return widget.toPlainText().strip()

            return ""
        except:
            return ""

    def _set_widget_value(self, widget_name: str, value: str):
        """Set giá trị cho widget theo tên"""
        try:
            widget = self.findChild(QLineEdit, widget_name)
            if widget:
                widget.setText(value)
                return

            widget = self.findChild(QTextEdit, widget_name)
            if widget:
                widget.setPlainText(value)
                return

            widget = self.findChild(QPlainTextEdit, widget_name)
            if widget:
                widget.setPlainText(value)
                return
        except Exception as e:
            print(f"⚠️  Lỗi khi set giá trị cho {widget_name}: {e}")

    def _get_table_cell_value(self, table_name: str, row: int, col: int) -> str:
        """Lấy giá trị từ ô cụ thể trong bảng"""
        try:
            # Tìm table widget
            from PyQt6.QtWidgets import QTableWidget
            table = self.findChild(QTableWidget, table_name)

            if not table:
                print(f"⚠️  Không tìm thấy bảng: {table_name}")
                return ""

            # Kiểm tra row/col hợp lệ
            if row < 0 or row >= table.rowCount():
                print(f"⚠️  Dòng {row+1} không hợp lệ cho bảng {table_name}")
                return ""

            if col < 0 or col >= table.columnCount():
                print(f"⚠️  Cột {col+1} không hợp lệ cho bảng {table_name}")
                return ""

            # Lấy giá trị
            item = table.item(row, col)
            if item:
                return item.text().strip()

            return ""
        except Exception as e:
            print(f"⚠️  Lỗi khi lấy giá trị từ bảng {table_name}[{row+1},{col+1}]: {e}")
            return ""

    def load_from_excel(self):
        """Load dữ liệu từ file Excel và điền vào form"""
        try:
            print("\n" + "="*70)
            print("📂 BẮT ĐẦU LOAD DỮ LIỆU TỪ FILE EXCEL")
            print("="*70)

            # Mở hộp thoại chọn file Excel
            excel_path, _ = QFileDialog.getOpenFileName(
                self,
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

                    widget = self.findChild(QLineEdit, widget_name)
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

                    widget = self.findChild(QTextEdit, widget_name)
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

                    widget = self.findChild(QPlainTextEdit, widget_name)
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

                from PyQt6.QtWidgets import QTableWidgetItem
                for row_idx, row in df_namloptruong.iterrows():
                    if row_idx >= self.HB_namloptruong.rowCount():
                        break
                    for col_idx in range(4):
                        col_name = f"Col{col_idx+1}"
                        value = row.get(col_name, '')
                        if pd.isna(value):
                            value = ""
                        else:
                            value = str(value)

                        item = QTableWidgetItem(value)
                        self.HB_namloptruong.setItem(row_idx, col_idx, item)
                        if value:
                            filled_table_rows += 1
                            print(f"   ✓ [{row_idx+1},{col_idx+1}] = '{value}'")

                print(f"   ✅ Đã load bảng HB_namloptruong: {len(df_namloptruong)} dòng")

            # Load bảng HB_diem10
            if 'HB_diem10' in available_sheets:
                print("\n📊 Đang load bảng HB_diem10...")
                df_diem10 = pd.read_excel(excel_path, sheet_name='HB_diem10')
                self.HB_diem10.setRowCount(len(df_diem10))

                from PyQt6.QtWidgets import QTableWidgetItem
                for row_idx, row in df_diem10.iterrows():
                    col_names = ["Subject", "Semester1", "Semester2", "Average"]
                    for col_idx, col_name in enumerate(col_names):
                        value = row.get(col_name, '')
                        if pd.isna(value):
                            value = ""
                        else:
                            value = str(value)

                        item = QTableWidgetItem(value)
                        self.HB_diem10.setItem(row_idx, col_idx, item)
                        if value:
                            filled_table_rows += 1
                            print(f"   ✓ [{row_idx+1},{col_idx+1}] = '{value}'")

                print(f"   ✅ Đã load bảng HB_diem10: {len(df_diem10)} dòng")

            # Load bảng HB_diem11
            if 'HB_diem11' in available_sheets:
                print("\n📊 Đang load bảng HB_diem11...")
                df_diem11 = pd.read_excel(excel_path, sheet_name='HB_diem11')
                self.HB_diem11.setRowCount(len(df_diem11))

                from PyQt6.QtWidgets import QTableWidgetItem
                for row_idx, row in df_diem11.iterrows():
                    col_names = ["Subject", "Semester1", "Semester2", "Average"]
                    for col_idx, col_name in enumerate(col_names):
                        value = row.get(col_name, '')
                        if pd.isna(value):
                            value = ""
                        else:
                            value = str(value)

                        item = QTableWidgetItem(value)
                        self.HB_diem11.setItem(row_idx, col_idx, item)
                        if value:
                            filled_table_rows += 1
                            print(f"   ✓ [{row_idx+1},{col_idx+1}] = '{value}'")

                print(f"   ✅ Đã load bảng HB_diem11: {len(df_diem11)} dòng")

            # Load bảng HB_diem12
            if 'HB_diem12' in available_sheets:
                print("\n📊 Đang load bảng HB_diem12...")
                df_diem12 = pd.read_excel(excel_path, sheet_name='HB_diem12')
                self.HB_diem12.setRowCount(len(df_diem12))

                from PyQt6.QtWidgets import QTableWidgetItem
                for row_idx, row in df_diem12.iterrows():
                    col_names = ["Subject", "Semester1", "Semester2", "Average"]
                    for col_idx, col_name in enumerate(col_names):
                        value = row.get(col_name, '')
                        if pd.isna(value):
                            value = ""
                        else:
                            value = str(value)

                        item = QTableWidgetItem(value)
                        self.HB_diem12.setItem(row_idx, col_idx, item)
                        if value:
                            filled_table_rows += 1
                            print(f"   ✓ [{row_idx+1},{col_idx+1}] = '{value}'")

                print(f"   ✅ Đã load bảng HB_diem12: {len(df_diem12)} dòng")

            # Load bảng HB_xeploai10
            if 'HB_xeploai10' in available_sheets:
                print("\n📊 Đang load bảng HB_xeploai10...")
                df_xeploai10 = pd.read_excel(excel_path, sheet_name='HB_xeploai10')
                self.HB_xeploai10.setRowCount(max(4, len(df_xeploai10)))

                from PyQt6.QtWidgets import QTableWidgetItem
                for row_idx, row in df_xeploai10.iterrows():
                    col_names = ["Category", "Result"]
                    for col_idx, col_name in enumerate(col_names):
                        value = row.get(col_name, '')
                        if pd.isna(value):
                            value = ""
                        else:
                            value = str(value)

                        item = QTableWidgetItem(value)
                        self.HB_xeploai10.setItem(row_idx, col_idx, item)
                        if value:
                            filled_table_rows += 1
                            print(f"   ✓ [{row_idx+1},{col_idx+1}] = '{value}'")

                print(f"   ✅ Đã load bảng HB_xeploai10: {len(df_xeploai10)} dòng")

            # Load bảng HB_xeploai11
            if 'HB_xeploai11' in available_sheets:
                print("\n📊 Đang load bảng HB_xeploai11...")
                df_xeploai11 = pd.read_excel(excel_path, sheet_name='HB_xeploai11')
                self.HB_xeploai11.setRowCount(max(4, len(df_xeploai11)))

                from PyQt6.QtWidgets import QTableWidgetItem
                for row_idx, row in df_xeploai11.iterrows():
                    col_names = ["Category", "Result"]
                    for col_idx, col_name in enumerate(col_names):
                        value = row.get(col_name, '')
                        if pd.isna(value):
                            value = ""
                        else:
                            value = str(value)

                        item = QTableWidgetItem(value)
                        self.HB_xeploai11.setItem(row_idx, col_idx, item)
                        if value:
                            filled_table_rows += 1
                            print(f"   ✓ [{row_idx+1},{col_idx+1}] = '{value}'")

                print(f"   ✅ Đã load bảng HB_xeploai11: {len(df_xeploai11)} dòng")

            # Load bảng HB_xeploai12
            if 'HB_xeploai12' in available_sheets:
                print("\n📊 Đang load bảng HB_xeploai12...")
                df_xeploai12 = pd.read_excel(excel_path, sheet_name='HB_xeploai12')
                self.HB_xeploai12.setRowCount(max(4, len(df_xeploai12)))

                from PyQt6.QtWidgets import QTableWidgetItem
                for row_idx, row in df_xeploai12.iterrows():
                    col_names = ["Category", "Result"]
                    for col_idx, col_name in enumerate(col_names):
                        value = row.get(col_name, '')
                        if pd.isna(value):
                            value = ""
                        else:
                            value = str(value)

                        item = QTableWidgetItem(value)
                        self.HB_xeploai12.setItem(row_idx, col_idx, item)
                        if value:
                            filled_table_rows += 1
                            print(f"   ✓ [{row_idx+1},{col_idx+1}] = '{value}'")

                print(f"   ✅ Đã load bảng HB_xeploai12: {len(df_xeploai12)} dòng")

            # Hiển thị thông báo hoàn thành
            print(f"\n✅ HOÀN THÀNH LOAD DỮ LIỆU")
            print(f"   • Widgets: {filled_widgets}")
            print(f"   • Table cells: {filled_table_rows}")
            print("="*70)

            QMessageBox.information(
                self,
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
            QMessageBox.critical(
                self,
                "Lỗi",
                f"Không thể load dữ liệu từ Excel:\n{str(e)}\n\n"
                f"Vui lòng kiểm tra:\n"
                f"1. File Excel có đúng định dạng không\n"
                f"2. Các sheet cần thiết có tồn tại không\n"
                f"3. File không bị hỏng hay đang được mở bởi chương trình khác"
            )

    # ====== KẾT THÚC: Các hàm trợ giúp trích xuất và điền dữ liệu sau khi dịch ======

    def xu_ly_gemini(self):
        """Xử lý file PDF bằng Gemini API khi nhấn button GeminiTool"""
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

            # Hiển thị thông báo bắt đầu xử lý
            print("\n" + "="*70)
            print("🚀 BẮT ĐẦU XỬ LÝ PDF BẰNG GEMINI")
            print("="*70)
            print(f"📄 File: {file_path}")

            # Vô hiệu hóa button trong khi xử lý
            self.GeminiTool.setEnabled(False)
            self.GeminiTool.setText("Đang xử lý...")

            # Chuẩn bị prompts từ Google Sheet để gửi Gemini (ghi ra 'key: prompt' cho lần xử lý này)
            print("📑 Đang chuẩn bị prompts từ Google Sheet để gửi Gemini...")
            self._prepare_prompts_for_gemini()

            # Gọi hàm xử lý từ XulybangGemini
            result = process_with_geminitool(file_path)

            # Kích hoạt lại button
            self.GeminiTool.setEnabled(True)
            self.GeminiTool.setText("Xử lý")

            # Hiển thị kết quả
            if result:
                # Tìm file English.docx
                eng_docx_for_extract = self._locate_english_docx(file_path)
                if not eng_docx_for_extract:
                    print("❌ Không tìm thấy file English.docx")
                    # Khởi tạo dữ liệu rỗng
                    mapping = {}
                    processed_table = []
                    processed_diem10 = []
                    processed_diem11 = []
                    processed_diem12 = []
                    processed_xeploai10 = []
                    processed_xeploai11 = []
                    processed_xeploai12 = []
                else:
                    print(f"✅ Tìm thấy file: {os.path.basename(eng_docx_for_extract)}")

                    # GỌI GEMINI 1 LẦN DUY NHẤT ĐỂ CHIẾT XUẤT TẤT CẢ
                    print("\n🚀 GỌI GEMINI 1 LẦN DUY NHẤT ĐỂ CHIẾT XUẤT TẤT CẢ DỮ LIỆU")
                    print("="*70)

                    all_data = self._extract_all_data_with_gemini_once(eng_docx_for_extract)

                    if all_data:
                        # Tách dữ liệu từ response
                        mapping = all_data.get('fields', {})
                        processed_table = all_data.get('HB_namtruonglop', [])
                        processed_diem10 = all_data.get('HB_diem10', [])
                        processed_diem11 = all_data.get('HB_diem11', [])
                        processed_diem12 = all_data.get('HB_diem12', [])
                        processed_xeploai10 = all_data.get('HB_xeploai10', [])
                        processed_xeploai11 = all_data.get('HB_xeploai11', [])
                        processed_xeploai12 = all_data.get('HB_xeploai12', [])

                        print("\n✅ ĐÃ NHẬN TẤT CẢ DỮ LIỆU TỪ GEMINI:")
                        print(f"   • Fields: {len(mapping)} trường")
                        print(f"   • HB_namtruonglop: {len(processed_table)} dòng")
                        print(f"   • HB_diem10: {len(processed_diem10)} dòng")
                        print(f"   • HB_diem11: {len(processed_diem11)} dòng")
                        print(f"   • HB_diem12: {len(processed_diem12)} dòng")
                        print(f"   • HB_xeploai10: {len(processed_xeploai10)} dòng")
                        print(f"   • HB_xeploai11: {len(processed_xeploai11)} dòng")
                        print(f"   • HB_xeploai12: {len(processed_xeploai12)} dòng")
                    else:
                        print("⚠️  Không nhận được dữ liệu từ Gemini")
                        mapping = {}
                        processed_table = []
                        processed_diem10 = []
                        processed_diem11 = []
                        processed_diem12 = []
                        processed_xeploai10 = []
                        processed_xeploai11 = []
                        processed_xeploai12 = []

                # Tạo status messages cho UI
                diem10_status = f"✅ Đã xử lý: {len(processed_diem10)} dòng" if processed_diem10 else "⚠️ Không có dữ liệu"
                diem11_status = f"✅ Đã xử lý: {len(processed_diem11)} dòng" if processed_diem11 else "⚠️ Không có dữ liệu"
                diem12_status = f"✅ Đã xử lý: {len(processed_diem12)} dòng" if processed_diem12 else "⚠️ Không có dữ liệu"
                xeploai10_status = f"✅ Đã xử lý: 4 dòng" if processed_xeploai10 else "⚠️ Không có dữ liệu"
                xeploai11_status = f"✅ Đã xử lý: 4 dòng" if processed_xeploai11 else "⚠️ Không có dữ liệu"
                xeploai12_status = f"✅ Đã xử lý: 4 dòng" if processed_xeploai12 else "⚠️ Không có dữ liệu"

                # BƯỚC 2: ĐIỀN DỮ LIỆU VÀO FORM
                print("\n🧠 BƯỚC 2: ĐIỀN DỮ LIỆU VÀO FORM")
                print("\n🧠 BƯỚC 4: ĐIỀN DỮ LIỆU VÀO FORM")
                print("="*70)

                filled_widgets = 0
                if mapping:
                    print(f"📝 Đang điền {len(mapping)} trường vào form...")
                    for key, value in mapping.items():
                        widget = self.findChild(QLineEdit, key)
                        if widget:
                            widget.setText(value if value else "")
                            if value and value != "N/A":
                                filled_widgets += 1
                                print(f"   ✓ {key} = '{value[:50]}{'...' if len(value) > 50 else ''}'")
                        else:
                            widget = self.findChild(QTextEdit, key)
                            if widget:
                                widget.setPlainText(value if value else "")
                                if value and value != "N/A":
                                    filled_widgets += 1
                                    print(f"   ✓ {key} = '{value[:50]}{'...' if len(value) > 50 else ''}'")
                            else:
                                widget = self.findChild(QPlainTextEdit, key)
                                if widget:
                                    widget.setPlainText(value if value else "")
                                    if value and value != "N/A":
                                        filled_widgets += 1
                                        print(f"   ✓ {key} = '{value[:50]}{'...' if len(value) > 50 else ''}'")

                    print(f"✅ Đã điền {filled_widgets}/{len(mapping)} trường vào form")
                else:
                    print("⚠️  Không có dữ liệu để điền vào form")

                # Điền bảng
                if processed_table:
                    print("\n📊 Đang điền bảng HB_namtruonglop...")
                    self._fill_table_widget(processed_table)
                    print("✅ Đã điền bảng HB_namtruonglop")

                if processed_diem10:
                    print("\n📊 Đang điền bảng HB_diem10...")
                    self._fill_bangdiem_table_widget(processed_diem10, 10)
                    print("✅ Đã điền bảng HB_diem10")

                if processed_diem11:
                    print("\n📊 Đang điền bảng HB_diem11...")
                    self._fill_bangdiem_table_widget(processed_diem11, 11)
                    print("✅ Đã điền bảng HB_diem11")

                if processed_diem12:
                    print("\n📊 Đang điền bảng HB_diem12...")
                    self._fill_bangdiem_table_widget(processed_diem12, 12)
                    print("✅ Đã điền bảng HB_diem12")

                # Điền bảng xếp loại
                if processed_xeploai10:
                    print("\n📊 Đang điền bảng HB_xeploai10...")
                    self._fill_xeploai_table_widget(processed_xeploai10, 10)
                    print("✅ Đã điền bảng HB_xeploai10")

                if processed_xeploai11:
                    print("\n📊 Đang điền bảng HB_xeploai11...")
                    self._fill_xeploai_table_widget(processed_xeploai11, 11)
                    print("✅ Đã điền bảng HB_xeploai11")

                if processed_xeploai12:
                    print("\n📊 Đang điền bảng HB_xeploai12...")
                    self._fill_xeploai_table_widget(processed_xeploai12, 12)
                    print("✅ Đã điền bảng HB_xeploai12")

                # XỬ LÝ KEYTHAMCHIEU - Đã được Gemini xử lý trong quá trình chiết xuất
                # Không cần xử lý client-side nữa vì Gemini đã trả về reference_fields
                print("\n🔗 KEYTHAMCHIEU - Đã được xử lý bởi Gemini trong lần gọi API")

                # BƯỚC 3: LƯU EXCEL
                print("\n🧠 BƯỚC 3: LƯU DỮ LIỆU VÀO EXCEL")
                print("="*70)
                excel_path = self.save_to_excel(file_path)
                excel_status = ""
                if excel_path:
                    excel_status = f"\n\n📊 Đã lưu Excel: {os.path.basename(excel_path)}"
                    print(f"✅ Đã lưu file Excel: {os.path.basename(excel_path)}")
                else:
                    excel_status = "\n\n⚠️ Không thể lưu file Excel tự động"
                    print("⚠️  Không thể lưu file Excel tự động")

                # Thống kê kết quả
                filled_count = sum(1 for v in mapping.values() if v and v != "N/A") if mapping else 0
                total_keys = len(mapping) if mapping else 0

                # Tạo thông báo chi tiết
                message_parts = [
                    "✅ ĐÃ XỬ LÝ THÀNH CÔNG!",
                    "",
                    "📁 FILE WORD:",
                    "  • Bản tiếng Việt (*_Vietnamese.docx) - RAW DATA",
                    "  • Bản tiếng Anh (*_English.docx) - Đã dịch theo từ điển",
                    "  → Lưu cùng thư mục với PDF gốc",
                    "",
                    "📝 CHIẾT XUẤT & ĐIỀN FORM:",
                    f"  • Đã chiết xuất từ file English.docx",
                    f"  • Điền được {filled_count}/{total_keys} trường dữ liệu",
                    f"  • Bảng HB_namtruonglop: 3 dòng x 4 cột",
                ]

                if processed_diem10:
                    message_parts.append(f"  • Bảng HB_diem10: {len(processed_diem10)} dòng x 4 cột")
                else:
                    message_parts.append("  • Bảng HB_diem10: Không có dữ liệu")

                if processed_diem11:
                    message_parts.append(f"  • Bảng HB_diem11: {len(processed_diem11)} dòng x 4 cột")
                else:
                    message_parts.append("  • Bảng HB_diem11: Không có dữ liệu")

                if processed_diem12:
                    message_parts.append(f"  • Bảng HB_diem12: {len(processed_diem12)} dòng x 4 cột")
                else:
                    message_parts.append("  • Bảng HB_diem12: Không có dữ liệu")

                if processed_xeploai10:
                    message_parts.append(f"  • Bảng HB_xeploai10: 4 dòng x 2 cột")
                else:
                    message_parts.append("  • Bảng HB_xeploai10: Không có dữ liệu")

                if processed_xeploai11:
                    message_parts.append(f"  • Bảng HB_xeploai11: 4 dòng x 2 cột")
                else:
                    message_parts.append("  • Bảng HB_xeploai11: Không có dữ liệu")

                if processed_xeploai12:
                    message_parts.append(f"  • Bảng HB_xeploai12: 4 dòng x 2 cột")
                else:
                    message_parts.append("  • Bảng HB_xeploai12: Không có dữ liệu")

                if excel_path:
                    message_parts.extend([
                        "",
                        "💾 FILE EXCEL:",
                        f"  • {os.path.basename(excel_path)}",
                        "  → Chứa toàn bộ dữ liệu đã chiết xuất"
                    ])

                QMessageBox.information(
                    self,
                    "Hoàn thành",
                    "\n".join(message_parts)
                )
                print("\n✅ Xử lý hoàn tất!")
            else:
                QMessageBox.critical(
                    self,
                    "Lỗi",
                    "Xử lý thất bại!\n\n"
                    "Vui lòng kiểm tra:\n"
                    "1. File nhaplieuapihienportal.json (credentials)\n"
                    "2. Google Sheets gồm các sheet: 'AgencyList', 'ApiList', 'PromptBHB'\n"
                    "3. API key Gemini ở ô A1 trong sheet ApiList\n"
                    "4. Các thư viện đã được cài đặt đầy đủ\n\n"
                    "Chi tiết lỗi xem trong console."
                )
                print("\n❌ Xử lý thất bại!")

        except Exception as e:
            # Kích hoạt lại button nếu có lỗi
            self.GeminiTool.setEnabled(True)
            self.GeminiTool.setText("Xử lý")

            print(f"⚠️  Lỗi khi xử lý Gemini: {e}")
            import traceback
            traceback.print_exc()

            QMessageBox.critical(
                self,
                "Lỗi",
                f"Có lỗi xảy ra:\n{str(e)}\n\nXem chi tiết trong console."
            )

    def load_provinces_from_agencylist(self):
        """Load danh sách tỉnh từ cột C (từ dòng 2) của sheet AgencyList trên Google Sheets"""
        try:
            from LayDulieubandau import get_agencylist_full_data

            # Lấy toàn bộ dữ liệu từ AgencyList (list of lists)
            data = get_agencylist_full_data()

            if not data or len(data) < 2:  # Cần ít nhất 2 dòng (header + 1 dòng dữ liệu)
                print("⚠️  Không đủ dữ liệu trong AgencyList")
                return []

            print(f"📊 Đang xử lý {len(data)} dòng từ AgencyList...")

            provinces = []
            # Bỏ qua dòng đầu tiên (header), lấy từ dòng 2 trở đi
            for idx, row in enumerate(data[1:], start=2):
                if isinstance(row, (list, tuple)) and len(row) >= 3:
                    # Lấy cột C (index 2)
                    province = str(row[2]).strip()
                    if province and province not in provinces:
                        provinces.append(province)
                        print(f"   ✓ Dòng {idx}: '{province}'")

            if not provinces:
                print("⚠️  Không tìm thấy tỉnh nào trong cột C")
                print(f"   Kiểm tra: Dòng 2 cột C = '{data[1][2] if len(data) > 1 and len(data[1]) > 2 else 'N/A'}'")
            else:
                print(f"✅ Tìm thấy {len(provinces)} tỉnh duy nhất")

            return sorted(provinces)  # Sắp xếp theo thứ tự A-Z

        except Exception as e:
            print(f"⚠️  Lỗi khi load danh sách tỉnh: {e}")
            import traceback
            traceback.print_exc()
            return []

    def show_province_menu(self, position):
        """Hiển thị menu danh sách tỉnh khi click chuột phải vào BC3_tinhchucdanh"""
        try:
            from PyQt6.QtWidgets import QMenu
            from PyQt6.QtGui import QAction

            if not self.danhsach_tinh:
                print("⚠️  Danh sách tỉnh trống")
                return

            # Tạo context menu
            menu = QMenu(self)

            # Thêm các tỉnh vào menu
            for tinh in self.danhsach_tinh:
                action = QAction(tinh, self)
                action.triggered.connect(lambda checked, t=tinh: self.chon_tinh(t))
                menu.addAction(action)

            # Hiển thị menu tại vị trí con trỏ chuột
            menu.exec(self.BC3_tinhchucdanh.mapToGlobal(position))

        except Exception as e:
            print(f"⚠️  Lỗi khi hiển thị menu tỉnh: {e}")
            import traceback
            traceback.print_exc()

    def chon_tinh(self, tinh):
        """Điền tỉnh được chọn vào BC3_tinhchucdanh"""
        try:
            self.BC3_tinhchucdanh.setText(tinh)
            print(f"✓ Đã chọn tỉnh: {tinh}")
        except Exception as e:
            print(f"⚠️  Lỗi khi điền tỉnh: {e}")

    def load_xeploai_from_agencylist(self):
        """Load danh sách xếp loại từ cột D (từ dòng 2) của sheet AgencyList trên Google Sheets"""
        try:
            from LayDulieubandau import get_agencylist_full_data

            # Lấy toàn bộ dữ liệu từ AgencyList (list of lists)
            data = get_agencylist_full_data()

            if not data or len(data) < 2:  # Cần ít nhất 2 dòng (header + 1 dòng dữ liệu)
                print("⚠️  Không đủ dữ liệu trong AgencyList")
                return []

            print(f"📊 Đang xử lý {len(data)} dòng từ AgencyList (cột D)...")

            xeploai_list = []
            # Bỏ qua dòng đầu tiên (header), lấy từ dòng 2 trở đi
            for idx, row in enumerate(data[1:], start=2):
                if isinstance(row, (list, tuple)) and len(row) >= 4:
                    # Lấy cột D (index 3)
                    xeploai = str(row[3]).strip()
                    if xeploai and xeploai not in xeploai_list:
                        xeploai_list.append(xeploai)
                        print(f"   ✓ Dòng {idx}: '{xeploai}'")

            if not xeploai_list:
                print("⚠️  Không tìm thấy xếp loại nào trong cột D")
                print(f"   Kiểm tra: Dòng 2 cột D = '{data[1][3] if len(data) > 1 and len(data[1]) > 3 else 'N/A'}'")
            else:
                print(f"✅ Tìm thấy {len(xeploai_list)} mục xếp loại duy nhất")

            return xeploai_list  # Giữ nguyên thứ tự trong sheet

        except Exception as e:
            print(f"⚠️  Lỗi khi load danh sách xếp loại: {e}")
            import traceback
            traceback.print_exc()
            return []

    def load_monhoc_from_agencylist(self):
        """Load danh sách môn học từ cột E (từ dòng 2) của sheet AgencyList trên Google Sheets"""
        try:
            from LayDulieubandau import get_agencylist_full_data

            # Lấy toàn bộ dữ liệu từ AgencyList (list of lists)
            data = get_agencylist_full_data()

            if not data or len(data) < 2:  # Cần ít nhất 2 dòng (header + 1 dòng dữ liệu)
                print("⚠️  Không đủ dữ liệu trong AgencyList")
                return []

            print(f"📊 Đang xử lý {len(data)} dòng từ AgencyList (cột E - Môn học)...")

            monhoc_list = []
            # Bỏ qua dòng đầu tiên (header), lấy từ dòng 2 trở đi
            for idx, row in enumerate(data[1:], start=2):
                if isinstance(row, (list, tuple)) and len(row) >= 5:
                    # Lấy cột E (index 4)
                    monhoc = str(row[4]).strip()
                    if monhoc and monhoc not in monhoc_list:
                        monhoc_list.append(monhoc)
                        print(f"   ✓ Dòng {idx}: '{monhoc}'")

            if not monhoc_list:
                print("⚠️  Không tìm thấy môn học nào trong cột E")
                print(f"   Kiểm tra: Dòng 2 cột E = '{data[1][4] if len(data) > 1 and len(data[1]) > 4 else 'N/A'}'")
            else:
                print(f"✅ Tìm thấy {len(monhoc_list)} môn học duy nhất")

            return monhoc_list  # Giữ nguyên thứ tự trong sheet

        except Exception as e:
            print(f"⚠️  Lỗi khi load danh sách môn học: {e}")
            import traceback
            traceback.print_exc()
            return []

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

            # Tạo context menu tùy chỉnh (không có menu mặc định như Undo, Redo, Cut, Copy, Paste)
            menu = QMenu(self)
            menu.setStyleSheet("QMenu { font-size: 11pt; }")  # Tùy chỉnh style nếu cần

            # Thêm các mục xếp loại vào menu
            for xeploai in self.danhsach_xeploai:
                action = QAction(xeploai, self)
                action.triggered.connect(lambda checked, x=xeploai, t=table_widget, r=row, c=col: self.apply_xeploai_to_cell(x, t, r, c))
                menu.addAction(action)

            # Hiển thị menu tại vị trí con trỏ chuột (chuyển đổi tọa độ viewport sang global)
            global_pos = table_widget.viewport().mapToGlobal(position)
            menu.exec(global_pos)

        except Exception as e:
            print(f"⚠️  Lỗi khi hiển thị menu xếp loại: {e}")
            import traceback
            traceback.print_exc()

    def apply_xeploai_to_cell(self, xeploai, table_widget, row, col):
        """Áp dụng giá trị xếp loại cho ô được click"""
        try:
            from PyQt6.QtWidgets import QTableWidgetItem

            table_name = table_widget.objectName()

            print(f"\n📝 Đang áp dụng '{xeploai}' cho ô [{row+1},{col+1}] trong bảng {table_name}...")

            # Cập nhật chỉ ô được click
            item = QTableWidgetItem(xeploai)
            table_widget.setItem(row, col, item)

            print(f"✅ Đã cập nhật ô [{row+1},{col+1}] = '{xeploai}' trong {table_name}")

        except Exception as e:
            print(f"⚠️  Lỗi khi áp dụng xếp loại cho ô: {e}")
            import traceback
            traceback.print_exc()

    def show_monhoc_menu(self, position, table_widget):
        """Hiển thị menu danh sách môn học khi click chuột phải vào cột 1 của bảng điểm"""
        try:
            from PyQt6.QtWidgets import QMenu
            from PyQt6.QtGui import QAction

            if not self.danhsach_monhoc:
                print("⚠️  Danh sách môn học trống")
                return

            # Lấy vị trí ô được click
            index = table_widget.indexAt(position)
            if not index.isValid():
                print("⚠️  Không click vào ô hợp lệ nào")
                return

            row = index.row()
            col = index.column()

            # Chỉ hiển thị menu nếu click vào cột 1 (index 0)
            if col != 0:
                print(f"ℹ️  Click vào cột {col+1} - Menu chỉ hiển thị cho cột 1")
                return

            table_name = table_widget.objectName()
            print(f"🖱️  Click chuột phải tại [{row+1},{col+1}] trong {table_name}")

            # Lấy danh sách các ô được chọn
            selected_ranges = table_widget.selectedRanges()
            selected_cells = []

            if selected_ranges:
                for sel_range in selected_ranges:
                    for r in range(sel_range.topRow(), sel_range.bottomRow() + 1):
                        # Chỉ lấy các ô ở cột 1 (index 0)
                        if sel_range.leftColumn() <= 0 <= sel_range.rightColumn():
                            selected_cells.append((r, 0))
                print(f"📍 Số ô được chọn (cột 1): {len(selected_cells)}")
            else:
                # Nếu không có selection, chỉ áp dụng cho ô được click
                selected_cells = [(row, col)]
                print(f"📍 Không có multi-select, chỉ áp dụng cho ô [{row+1},{col+1}]")

            # Tạo context menu
            menu = QMenu(self)
            menu.setStyleSheet("QMenu { font-size: 11pt; }")

            # Thêm các môn học vào menu
            for monhoc in self.danhsach_monhoc:
                action = QAction(monhoc, self)
                action.triggered.connect(
                    lambda checked, m=monhoc, t=table_widget, cells=selected_cells: 
                    self.apply_monhoc_to_cells(m, t, cells)
                )
                menu.addAction(action)

            # Hiển thị menu
            global_pos = table_widget.viewport().mapToGlobal(position)
            menu.exec(global_pos)

        except Exception as e:
            print(f"⚠️  Lỗi khi hiển thị menu môn học: {e}")
            import traceback
            traceback.print_exc()

    def apply_monhoc_to_cells(self, monhoc, table_widget, cells):
        """Áp dụng giá trị môn học cho các ô được chọn"""
        try:
            from PyQt6.QtWidgets import QTableWidgetItem

            table_name = table_widget.objectName()

            print(f"\n📝 Đang áp dụng '{monhoc}' cho {len(cells)} ô trong bảng {table_name}...")

            # Cập nhật tất cả các ô được chọn
            for row, col in cells:
                item = QTableWidgetItem(monhoc)
                table_widget.setItem(row, col, item)
                print(f"   ✓ [{row+1},{col+1}] = '{monhoc}'")

            print(f"✅ Đã cập nhật {len(cells)} ô với môn học '{monhoc}' trong {table_name}")

        except Exception as e:
            print(f"⚠️  Lỗi khi áp dụng môn học cho các ô: {e}")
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


def main():
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == '__main__':
    main()