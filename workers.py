# workers.py

from PyQt6.QtCore import QObject, pyqtSignal
import traceback
import os

# Lưu ý: Chúng ta không import MainWindow ở đây để tránh lỗi "circular import"
# Thay vào đó, chúng ta sẽ truyền đối tượng MainWindow vào khi khởi tạo.

class GeminiWorker(QObject):
    """
    Lớp này chạy trên một luồng (thread) riêng để xử lý các tác vụ nặng với Gemini,
    tránh làm "đơ" giao diện chính.
    """
    # 1. Định nghĩa các tín hiệu (giống như "chuông" báo) để gửi thông tin về giao diện
    finished = pyqtSignal(dict)      # Báo đã xong, gửi kèm kết quả (một dictionary)
    error = pyqtSignal(str)          # Báo có lỗi, gửi kèm thông báo lỗi
    progress = pyqtSignal(str)       # Báo tiến trình, gửi kèm tin nhắn trạng thái

    def __init__(self, main_window, pdf_path):
        super().__init__()
        self.main_window = main_window
        self.pdf_path = pdf_path

    def run(self):
        """
        Đây là hàm sẽ được thực thi trong luồng riêng.
        Toàn bộ code xử lý chậm sẽ được gọi từ đây.
        """
        try:
            # 2. Báo cho giao diện biết chúng ta đang bắt đầu
            self.progress.emit("Đang chuẩn bị prompts...")
            
            # Gọi hàm chuẩn bị prompt (đây là tác vụ nhanh, có thể để ở đây)
            # self.main_window._prepare_prompts_for_gemini() # Đã vô hiệu hóa theo yêu cầu trước

            # 3. Gọi hàm xử lý chính (tác vụ chậm)
            # Hàm này sẽ thực hiện OCR, dịch, phân loại tài liệu,...
            result_data = self.main_window._gemini_call_1_ocr_translate_doclist(self.pdf_path)

            # 4. Khi xong việc, rung chuông "finished" và gửi kết quả về cho giao diện
            self.finished.emit(result_data)

        except Exception as e:
            # 5. Nếu có lỗi ở bất kỳ đâu, rung chuông "error" và gửi thông báo lỗi chi tiết về
            error_message = f"Lỗi trong luồng xử lý Gemini:\n{traceback.format_exc()}"
            self.error.emit(error_message)
