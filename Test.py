import tkinter as tk
from tkinter import filedialog
import docx

def analyze_word_document():
    """
    Mở cửa sổ chọn file .docx, phân tích các bảng, tìm bảng con (nested tables),
    tìm mốc 'beginbang' và 'endbang', điền số tọa độ vào vùng giữa 2 mốc đó,
    và lưu thành một file mới.
    """
    # --- Bước 1: Mở cửa sổ chọn file ---
    root = tk.Tk()
    root.withdraw()  # Ẩn cửa sổ chính của tkinter

    file_path = filedialog.askopenfilename(
        title="Chọn file Word (.docx) để phân tích",
        filetypes=[("Word Documents", "*.docx")]
    )

    if not file_path:
        print("❌ Bạn đã không chọn file nào. Chương trình kết thúc.")
        return

    print(f"📄 Đang phân tích file: {file_path}\n")

    try:
        # --- Bước 2: Mở và phân tích file Word ---
        document = docx.Document(file_path)
        
        total_tables = len(document.tables)
        if total_tables == 0:
            print("ℹ️ Không tìm thấy bảng nào trong tài liệu.")
            return

        print(f"✅ Tìm thấy tổng cộng {total_tables} bảng chính.\n")

        found_nested_table = False
        modified = False

        # --- Bước 3: Duyệt qua từng bảng chính ---
        for i, table in enumerate(document.tables):
            print(f"--- Đang kiểm tra Bảng {i+1} ---")
            
            # --- Bước 4: Duyệt qua từng ô trong bảng ---
            for r, cell_row in enumerate(table.rows):
                for c, cell in enumerate(cell_row.cells):
                    # --- Bước 5: Kiểm tra xem ô có chứa bảng con không ---
                    if cell.tables:
                        found_nested_table = True
                        print(f"  -> nested_table được tìm thấy tại:")
                        print(f"     - Bảng cha: Bảng {i+1}")
                        print(f"     - Vị trí ô: Dòng {r+1}, Cột {c+1}")
                        
                        # --- Bước 6: Duyệt qua các bảng con ---
                        for nt_idx, nested_table in enumerate(cell.tables):
                            num_rows = len(nested_table.rows)
                            num_cols = len(nested_table.columns)
                            print(f"       - Bảng con {nt_idx + 1}: có {num_rows} dòng và {num_cols} cột.")

                            # --- Bước 6a: Tìm vị trí 'beginbang' và 'endbang' ---
                            start_pos = None
                            end_pos = None
                            for r_idx, nt_row in enumerate(nested_table.rows):
                                for c_idx, nt_cell in enumerate(nt_row.cells):
                                    cell_text_stripped = nt_cell.text.strip()
                                    if 'beginbang' in cell_text_stripped:
                                        start_pos = (r_idx, c_idx)
                                    if 'endbang' in cell_text_stripped:
                                        end_pos = (r_idx, c_idx)
                            
                            # --- Bước 6b: Nếu tìm thấy cả hai mốc, tiến hành điền số ---
                            if start_pos and end_pos:
                                modified = True
                                print(f"         -> Tìm thấy 'beginbang' tại (dòng {start_pos[0]+1}, cột {start_pos[1]+1})")
                                print(f"         -> Tìm thấy 'endbang' tại (dòng {end_pos[0]+1}, cột {end_pos[1]+1})")
                                print(f"         -> Đang điền số vào vùng được chỉ định...")

                                # Xác định vùng chữ nhật bao quanh 2 mốc
                                min_r = min(start_pos[0], end_pos[0])
                                max_r = max(start_pos[0], end_pos[0])
                                min_c = min(start_pos[1], end_pos[1])
                                max_c = max(start_pos[1], end_pos[1])

                                # Điền số vào các ô trong vùng chữ nhật đó
                                for r_idx, nt_row in enumerate(nested_table.rows):
                                    for c_idx, nt_cell in enumerate(nt_row.cells):
                                        if min_r <= r_idx <= max_r and min_c <= c_idx <= max_c:
                                            coord_text = f"{r_idx + 1}-{c_idx + 1}"
                                            nt_cell.text = coord_text
                            else:
                                print("         -> ⚠️  Không tìm thấy cặp 'beginbang' và 'endbang'. Bỏ qua điền số cho bảng con này.")

            print("-" * (len(f"--- Đang kiểm tra Bảng {i+1} ---")) + "\n")

        # --- Bước 7: Lưu file mới nếu có thay đổi ---
        if not found_nested_table:
            print("\n✅ Đã kiểm tra tất cả các bảng. Không tìm thấy bảng con (nested_table) nào.")
        elif not modified:
            print("\n✅ Đã kiểm tra, nhưng không có bảng con nào chứa đủ cặp 'beginbang' và 'endbang' để sửa đổi.")
        else:
            print("\n✅ Phân tích hoàn tất. Giờ hãy chọn nơi để lưu file đã sửa đổi.")
            save_path = filedialog.asksaveasfilename(
                title="Lưu file Word đã điền số",
                defaultextension=".docx",
                filetypes=[("Word Documents", "*.docx")]
            )

            if save_path:
                try:
                    document.save(save_path)
                    print(f"💾 Đã lưu file thành công tại: {save_path}")
                except Exception as e:
                    print(f"💥 Lỗi khi lưu file: {e}")
            else:
                print("ℹ️ Bạn đã hủy lưu. File chưa được lưu.")

    except Exception as e:
        print(f"💥 Đã xảy ra lỗi khi đọc hoặc phân tích file: {e}")

if __name__ == "__main__":
    analyze_word_document()
