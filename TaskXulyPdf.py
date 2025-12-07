"""
TaskXulyPdf.py
Module xử lý chức năng Drag & Drop file PDF vào bảng DsPdf
"""

from PyQt6.QtWidgets import QTableWidget, QTableWidgetItem, QMessageBox
from PyQt6.QtCore import Qt
import os


class DsPdfTable(QTableWidget):
    """
    Custom QTableWidget để xử lý drag and drop file PDF
    """

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setup_table()

    def setup_table(self):
        """
        Thiết lập bảng: chế độ chỉ đọc và chấp nhận drag & drop
        """
        # Kích hoạt drag and drop
        self.setAcceptDrops(True)

        # Thiết lập bảng ở chế độ chỉ đọc
        self.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)

        # Thiết lập selection behavior
        self.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)

        # Thiết lập 4 cột nếu chưa có
        if self.columnCount() == 0:
            self.setColumnCount(4)
            self.setHorizontalHeaderLabels(['Trạng thái', 'Tên file', 'Số trang', 'Đường dẫn'])

    def dragEnterEvent(self, event):
        """
        Xử lý sự kiện khi file được kéo vào bảng
        """
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragMoveEvent(self, event):
        """
        Xử lý sự kiện khi file đang được kéo trên bảng
        """
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event):
        """
        Xử lý sự kiện khi file được thả vào bảng
        """
        if event.mimeData().hasUrls():
            urls = event.mimeData().urls()

            for url in urls:
                file_path = url.toLocalFile()
                self.process_dropped_file(file_path)

            event.acceptProposedAction()
        else:
            event.ignore()

    def process_dropped_file(self, file_path):
        """
        Xử lý file được thả vào bảng

        Args:
            file_path: Đường dẫn đầy đủ của file
        """
        file_name = os.path.basename(file_path)
        print(f"\n📥 Đang xử lý file: {file_name}")

        # Điều kiện 1: Kiểm tra file có phải PDF không
        if not self.is_pdf_file(file_path):
            print(f"   ❌ File không phải PDF")
            QMessageBox.warning(
                self,
                "File không hợp lệ",
                "Vui lòng chọn loại file pdf!",
                QMessageBox.StandardButton.Ok
            )
            return

        # Điều kiện 3: Kiểm tra bảng có còn chỗ trống không
        empty_row = self.find_first_empty_row()
        if empty_row == -1:
            print(f"   ❌ Bảng đã đầy")
            QMessageBox.warning(
                self,
                "Bảng đầy",
                "Full - Please wait!",
                QMessageBox.StandardButton.Ok
            )
            return

        print(f"   ✓ File hợp lệ, thêm vào dòng {empty_row + 1}")

        # Xử lý file PDF hợp lệ
        self.add_pdf_to_table(file_path, empty_row)

    def is_pdf_file(self, file_path):
        """
        Kiểm tra file có phải là PDF không

        Args:
            file_path: Đường dẫn file cần kiểm tra

        Returns:
            bool: True nếu là file PDF, False nếu không
        """
        if not os.path.isfile(file_path):
            return False

        # Kiểm tra extension
        _, ext = os.path.splitext(file_path)
        return ext.lower() == '.pdf'

    def get_pdf_page_count(self, file_path):
        """
        Đếm số trang của file PDF với nhiều phương pháp dự phòng

        Args:
            file_path: Đường dẫn file PDF

        Returns:
            int: Số trang của PDF, hoặc 0 nếu có lỗi
        """
        import re

        file_name = os.path.basename(file_path)

        # Phương pháp 1: PyMuPDF (fitz) - Đáng tin cậy nhất
        try:
            import fitz  # PyMuPDF
            doc = fitz.open(file_path)
            page_count = doc.page_count
            doc.close()
            print(f"   📄 [PyMuPDF] {file_name}: {page_count} trang")
            return page_count
        except ImportError:
            pass  # PyMuPDF không được cài đặt
        except Exception as e:
            print(f"   ⚠️ [PyMuPDF] Lỗi: {e}")

        # Phương pháp 2: pypdf (phiên bản mới)
        try:
            from pypdf import PdfReader
            reader = PdfReader(file_path)
            page_count = len(reader.pages)
            print(f"   📄 [pypdf] {file_name}: {page_count} trang")
            return page_count
        except ImportError:
            pass  # pypdf không được cài đặt
        except Exception as e:
            print(f"   ⚠️ [pypdf] Lỗi: {e}")

        # Phương pháp 3: PyPDF2 (phiên bản cũ)
        try:
            from PyPDF2 import PdfReader
            reader = PdfReader(file_path)
            page_count = len(reader.pages)
            print(f"   📄 [PyPDF2] {file_name}: {page_count} trang")
            return page_count
        except ImportError:
            pass  # PyPDF2 không được cài đặt
        except Exception as e:
            print(f"   ⚠️ [PyPDF2] Lỗi: {e}")

        # Phương pháp 4: Đọc trực tiếp từ PDF structure (cải tiến)
        try:
            with open(file_path, 'rb') as f:
                content = f.read()

                # Phương pháp 4a: Tìm /Count trong Catalog
                # Pattern: /Type /Pages ... /Count <number>
                count_pattern = rb'/Type\s*/Pages.*?/Count\s+(\d+)'
                match = re.search(count_pattern, content, re.DOTALL)
                if match:
                    page_count = int(match.group(1))
                    print(f"   📄 [Catalog Count] {file_name}: {page_count} trang")
                    return page_count

                # Phương pháp 4b: Đếm /Type /Page (không phải /Pages)
                # Sử dụng regex để tránh false positive
                page_pattern = rb'/Type\s*/Page[^s]'
                pages = re.findall(page_pattern, content)
                if pages:
                    page_count = len(pages)
                    print(f"   📄 [Page Pattern] {file_name}: {page_count} trang")
                    return page_count

                # Phương pháp 4c: Đếm theo /Page (fallback)
                count = content.count(b'/Type /Page')
                count -= content.count(b'/Type /Pages')
                if count > 0:
                    print(f"   📄 [Fallback Count] {file_name}: {count} trang")
                    return count

                # Nếu không tìm thấy gì, ít nhất là 1 trang
                print(f"   ⚠️ [Unknown] {file_name}: Không xác định được số trang, giả định 1 trang")
                return 1

        except Exception as e:
            print(f"   ❌ [Direct Read] Lỗi khi đọc PDF structure: {e}")

        # Nếu tất cả phương pháp đều thất bại
        print(f"   ❌ Không thể đếm số trang cho {file_name}")
        return 0

    def find_first_empty_row(self):
        """
        Tìm dòng trống đầu tiên trong bảng

        Returns:
            int: Index của dòng trống đầu tiên, hoặc -1 nếu bảng đầy
        """
        # Kiểm tra từng dòng hiện có
        for row in range(self.rowCount()):
            # Kiểm tra cột 2 (tên file) có trống không
            item = self.item(row, 1)
            if item is None or item.text().strip() == "":
                return row

        # Nếu không có dòng trống, thử thêm dòng mới
        # (giả sử bảng có giới hạn, có thể điều chỉnh)
        max_rows = 1000  # Giới hạn tối đa
        if self.rowCount() < max_rows:
            new_row = self.rowCount()
            self.insertRow(new_row)
            return new_row

        return -1  # Bảng đầy

    def add_pdf_to_table(self, file_path, row_index):
        """
        Thêm thông tin file PDF vào bảng

        Args:
            file_path: Đường dẫn đầy đủ của file PDF
            row_index: Index của dòng cần thêm dữ liệu
        """
        # Lấy tên file (không có đường dẫn)
        file_name = os.path.basename(file_path)

        # Đếm số trang
        page_count = self.get_pdf_page_count(file_path)

        # Kiểm tra nếu không đếm được số trang
        if page_count == 0:
            print(f"   ⚠️ Không đếm được số trang, hiển thị 'N/A'")
            page_display = "N/A"
        else:
            page_display = str(page_count)
            print(f"   ✅ Đã thêm vào bảng: {file_name} ({page_count} trang)")

        # Cột 1: Trạng thái "Mới"
        status_item = QTableWidgetItem("Mới")
        status_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
        self.setItem(row_index, 0, status_item)

        # Cột 2: Tên file
        name_item = QTableWidgetItem(file_name)
        self.setItem(row_index, 1, name_item)

        # Cột 3: Số trang
        page_item = QTableWidgetItem(page_display)
        page_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
        self.setItem(row_index, 2, page_item)

        # Cột 4: Đường dẫn đầy đủ
        path_item = QTableWidgetItem(file_path)
        self.setItem(row_index, 3, path_item)

        # Tự động căn chỉnh độ rộng cột
        self.auto_resize_columns()

    def auto_resize_columns(self):
        """
        Tự động căn chỉnh độ rộng cột để vừa với nội dung
        Độ rộng tối thiểu là 100px
        """
        min_width = 100

        for col in range(self.columnCount()):
            # Tự động điều chỉnh theo nội dung
            self.resizeColumnToContents(col)

            # Đảm bảo độ rộng tối thiểu
            if self.columnWidth(col) < min_width:
                self.setColumnWidth(col, min_width)


def setup_dspdf_table(table_widget):
    """
    Hàm tiện ích để thiết lập một QTableWidget thành DsPdfTable
    Sử dụng khi không thể thay thế trực tiếp widget trong UI file

    Args:
        table_widget: QTableWidget cần thiết lập

    Returns:
        DsPdfTable: Instance đã được thiết lập
    """
    # Copy các thuộc tính cơ bản
    dspdf = DsPdfTable(table_widget.parent())
    dspdf.setGeometry(table_widget.geometry())
    dspdf.setObjectName(table_widget.objectName())

    # Copy số dòng và cột nếu có
    if table_widget.rowCount() > 0:
        dspdf.setRowCount(table_widget.rowCount())
    if table_widget.columnCount() > 0:
        dspdf.setColumnCount(table_widget.columnCount())
        # Copy headers nếu có
        headers = []
        for col in range(table_widget.columnCount()):
            item = table_widget.horizontalHeaderItem(col)
            if item:
                headers.append(item.text())
        if headers:
            dspdf.setHorizontalHeaderLabels(headers)

    return dspdf


def integrate_with_form(ui_form, table_name='DsPdf'):
    """
    Tích hợp DsPdfTable vào form UI hiện có

    Args:
        ui_form: Instance của form UI (đã load từ .ui file)
        table_name: Tên của QTableWidget trong UI file (mặc định: 'DsPdf')

    Returns:
        DsPdfTable: Instance mới đã được tích hợp

    Example:
        from PyQt6 import uic
        ui_form = uic.loadUi('VtLotusAIO.ui')
        dspdf_table = integrate_with_form(ui_form, 'DsPdf')
    """
    # Lấy table widget hiện có
    if not hasattr(ui_form, table_name):
        raise ValueError(f"Form không có widget tên '{table_name}'")

    old_table = getattr(ui_form, table_name)
    parent = old_table.parent()

    # Tạo DsPdfTable mới
    new_table = setup_dspdf_table(old_table)

    # Thay thế trong form
    setattr(ui_form, table_name, new_table)

    # Ẩn table cũ và hiển thị table mới
    old_table.hide()
    new_table.show()

    return new_table


# Ví dụ sử dụng độc lập
if __name__ == '__main__':
    from PyQt6.QtWidgets import QApplication
    import sys

    app = QApplication(sys.argv)

    # Tạo bảng demo
    table = DsPdfTable()
    table.setRowCount(10)  # Tạo 10 dòng trống
    table.resize(800, 400)
    table.setWindowTitle("Demo - Drag & Drop PDF Files")
    table.show()

    sys.exit(app.exec())