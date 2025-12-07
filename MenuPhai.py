"""
MenuPhai.py - Module xử lý menu chuột phải động cho QLineEdit và QTableWidget
"""

from PyQt6.QtWidgets import QMenu, QLineEdit, QTableWidget, QLabel
from PyQt6.QtGui import QAction
from PyQt6.QtCore import Qt


def setup_dynamic_context_menus(main_window):
    """Thiết lập menu chuột phải động từ sheet MenuPhai cho các QLineEdit"""
    try:
        print("\n" + "="*70)
        print("📋 BẮT ĐẦU THIẾT LẬP MENU CHUỘT PHẢI ĐỘNG")
        print("="*70)

        # Lấy dữ liệu từ sheet MenuPhai - dùng method mới giống load_provinces
        menuphai_data = load_menuphai_from_cache(main_window)

        if not menuphai_data:
            print("❌ Sheet MenuPhai TRỐNG hoặc KHÔNG TỒN TẠI")
            print("   Kiểm tra:")
            print("   1. Sheet 'MenuPhai' có tồn tại trong Google Sheet không?")
            print("   2. Đã chạy load_initial_data() chưa?")
            print("   3. Sheet có dữ liệu không?")
            return

        if len(menuphai_data) < 2:
            print(f"⚠️  Sheet MenuPhai chỉ có {len(menuphai_data)} dòng (cần ít nhất 2 dòng)")
            print("   Dòng 1: Header (tên QLineEdit)")
            print("   Dòng 2+: Dữ liệu cho menu")
            return

        print(f"✅ Đã tải sheet MenuPhai: {len(menuphai_data)} dòng")

        # Dòng 1: Header (tên các cột/QLineEdit)
        header_row = menuphai_data[0]
        print(f"\n📋 HEADER (Dòng 1): {len(header_row)} cột")
        for idx, col_name in enumerate(header_row[:10]):  # Hiển thị 10 cột đầu
            print(f"   Cột {idx+1}: '{col_name}'")
        if len(header_row) > 10:
            print(f"   ... và {len(header_row)-10} cột khác")

        # Dòng 2 trở đi: Dữ liệu cho menu
        data_rows = menuphai_data[1:]
        print(f"\n📊 DỮ LIỆU: {len(data_rows)} dòng")

        # Hiển thị preview dữ liệu
        if data_rows:
            print(f"   Preview dòng 2: {data_rows[0][:5]}..." if len(data_rows[0]) > 5 else f"   Preview dòng 2: {data_rows[0]}")

        # Lấy tất cả QLineEdit trong form
        all_lineEdits = main_window.findChildren(QLineEdit)
        lineedit_names = {widget.objectName(): widget for widget in all_lineEdits}

        print(f"\n🔍 TÌM THẤY {len(lineedit_names)} QLineEdit TRONG FORM")
        print(f"   Preview 10 QLineEdit đầu:")
        for idx, name in enumerate(list(lineedit_names.keys())[:10]):
            print(f"      {idx+1}. {name}")
        if len(lineedit_names) > 10:
            print(f"      ... và {len(lineedit_names)-10} QLineEdit khác")

        # Dictionary lưu trữ menu data cho mỗi QLineEdit
        main_window.dynamic_menus = {}

        # So khớp header với tên QLineEdit
        matched_count = 0
        print(f"\n🔗 BẮT ĐẦU SO KHỚP HEADER VỚI QLINEEDIT:")
        print("-"*70)

        for col_idx, column_name in enumerate(header_row):
            column_name_original = column_name
            column_name = str(column_name).strip()

            if not column_name:
                print(f"   ○ Cột {col_idx+1}: TRỐNG - bỏ qua")
                continue

            # Kiểm tra xem có QLineEdit nào trùng tên không
            if column_name in lineedit_names:
                widget = lineedit_names[column_name]

                # Thu thập dữ liệu từ cột này (từ dòng 2 trở đi)
                menu_items = []
                for row_idx, row in enumerate(data_rows, start=2):
                    if col_idx < len(row):
                        value = str(row[col_idx]).strip()
                        if value and value.lower() not in ['', 'none', 'null', 'n/a']:
                            menu_items.append(value)

                if menu_items:
                    # Lưu menu data
                    main_window.dynamic_menus[column_name] = menu_items

                    # Thiết lập context menu cho widget này
                    widget.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
                    widget.customContextMenuRequested.connect(
                        lambda pos, w=widget, items=menu_items, name=column_name: show_dynamic_menu(main_window, pos, w, items, name)
                    )

                    matched_count += 1
                    print(f"   ✅ [{matched_count}] '{column_name}': {len(menu_items)} giá trị")
                    print(f"      Preview: {menu_items[:3]}{'...' if len(menu_items) > 3 else ''}")
                else:
                    print(f"   ⚠️  '{column_name}': Tìm thấy QLineEdit nhưng KHÔNG CÓ DỮ LIỆU trong cột")
            else:
                # QLineEdit không tồn tại - giữ menu mặc định
                if column_name:  # Chỉ log nếu tên cột không rỗng
                    print(f"   ○ '{column_name}': Không tìm thấy QLineEdit (giữ menu mặc định)")

        print("-"*70)
        print(f"\n✅ KẾT QUẢ: Đã thiết lập menu động cho {matched_count}/{len([c for c in header_row if str(c).strip()])} cột có tên")
        print(f"ℹ️  Các QLineEdit khác ({len(lineedit_names) - matched_count}) giữ nguyên menu mặc định")
        print("="*70)

    except Exception as e:
        print(f"\n❌ LỖI KHI THIẾT LẬP MENU ĐỘNG: {e}")
        import traceback
        traceback.print_exc()


def show_dynamic_menu(main_window, position, widget, menu_items, widget_name=""):
    """Hiển thị menu chuột phải động cho QLineEdit

    Args:
        main_window: MainWindow instance
        position: Vị trí chuột
        widget: QLineEdit widget
        menu_items: List các giá trị cho menu
        widget_name: Tên widget (cho debug)
    """
    try:
        widget_name = widget_name or widget.objectName()
        print(f"\n🖱️  Chuột phải trên '{widget_name}' - Hiển thị menu với {len(menu_items)} mục")

        if not menu_items:
            print(f"⚠️  Không có menu items cho {widget_name}")
            return

        # Tạo context menu
        menu = QMenu(main_window)
        menu.setStyleSheet("QMenu { font-size: 11pt; }")

        # Thêm các mục vào menu
        for item_value in menu_items:
            action = QAction(item_value, main_window)
            action.triggered.connect(
                lambda checked, v=item_value, w=widget: set_lineedit_value(w, v)
            )
            menu.addAction(action)

        print(f"   ✓ Đã tạo menu với {len(menu_items)} mục")

        # Hiển thị menu tại vị trí con trỏ chuột
        menu.exec(widget.mapToGlobal(position))

    except Exception as e:
        print(f"❌ Lỗi khi hiển thị menu động cho '{widget_name}': {e}")
        import traceback
        traceback.print_exc()


def set_lineedit_value(widget, value):
    """Set giá trị cho QLineEdit khi chọn từ menu

    Args:
        widget: QLineEdit widget
        value: Giá trị cần set
    """
    try:
        widget.setText(value)
        # Clear focus để đảm bảo menu đóng hoàn toàn
        widget.clearFocus()
        print(f"✓ Đã set {widget.objectName()} = '{value}'")
    except Exception as e:
        print(f"⚠️  Lỗi khi set giá trị: {e}")


def setup_table_context_menus(main_window):
    """Thiết lập menu chuột phải cho QTableWidget dựa vào sheet MenuPhaiBang"""
    try:
        print("\n" + "="*70)
        print("📋 BẮT ĐẦU THIẾT LẬP MENU CHUỘT PHẢI CHO BẢNG")
        print("="*70)

        # Lấy dữ liệu từ sheet MenuPhaiBang
        from LayDulieubandau import get_sheet_data
        menuphaibang_data = get_sheet_data('MenuPhaiBang')

        if not menuphaibang_data or len(menuphaibang_data) < 4:
            print("⚠️  Sheet MenuPhaiBang trống hoặc không đủ dữ liệu")
            print("   Cần ít nhất 4 dòng: Header + Tên bảng + Cột + Dòng + Dữ liệu")
            return

        print(f"✅ Đã tải sheet MenuPhaiBang: {len(menuphaibang_data)} dòng")

        # Lấy tất cả QTableWidget trong form
        all_tables = main_window.findChildren(QTableWidget)
        table_dict = {widget.objectName(): widget for widget in all_tables}

        print(f"\n🔍 TÌM THẤY {len(table_dict)} QTableWidget TRONG FORM")

        # Dictionary lưu trữ cấu hình menu cho từng bảng
        main_window.table_menus_config = {}

        # Set để track các bảng đã connect signal (tránh connect nhiều lần)
        connected_tables = set()

        # Xử lý dữ liệu theo từng nhóm (mỗi bảng là một nhóm)
        col_idx = 0
        while col_idx < len(menuphaibang_data[0]):
            # Dòng 1: Tên bảng
            table_name = str(menuphaibang_data[0][col_idx]).strip() if col_idx < len(menuphaibang_data[0]) else ""

            if not table_name:
                col_idx += 1
                continue

            print(f"\n📊 Xử lý cấu hình cho bảng: '{table_name}'")

            # Kiểm tra bảng có tồn tại không
            matching_tables = [name for name in table_dict.keys() if table_name in name]

            if not matching_tables:
                print(f"   ⚠️  Không tìm thấy bảng nào chứa tên '{table_name}'")
                col_idx += 1
                continue

            print(f"   ✓ Tìm thấy {len(matching_tables)} bảng: {', '.join(matching_tables)}")

            # Dòng 2: Chỉ định cột
            col_spec = str(menuphaibang_data[1][col_idx]).strip() if len(menuphaibang_data) > 1 and col_idx < len(menuphaibang_data[1]) else ""
            target_cols = _parse_column_row_spec(col_spec)

            # Dòng 3: Chỉ định dòng
            row_spec = str(menuphaibang_data[2][col_idx]).strip() if len(menuphaibang_data) > 2 and col_idx < len(menuphaibang_data[2]) else ""
            target_rows = _parse_column_row_spec(row_spec)

            print(f"   • Cột được chỉ định: {target_cols if target_cols else 'TẤT CẢ'}")
            print(f"   • Dòng được chỉ định: {target_rows if target_rows else 'TẤT CẢ'}")

            # Dòng 4 trở đi: Dữ liệu menu
            menu_items = []
            for row_idx in range(3, len(menuphaibang_data)):
                if col_idx < len(menuphaibang_data[row_idx]):
                    value = str(menuphaibang_data[row_idx][col_idx]).strip()
                    if value and value.lower() not in ['', 'none', 'null', 'n/a']:
                        menu_items.append(value)

            if not menu_items:
                print(f"   ⚠️  Không có dữ liệu menu")
                col_idx += 1
                continue

            print(f"   • Số lượng menu items: {len(menu_items)}")
            print(f"   • Preview: {menu_items[:3]}{'...' if len(menu_items) > 3 else ''}")

            # Lưu cấu hình cho từng bảng tìm được
            for matched_table_name in matching_tables:
                if matched_table_name not in main_window.table_menus_config:
                    main_window.table_menus_config[matched_table_name] = []

                main_window.table_menus_config[matched_table_name].append({
                    'target_cols': target_cols,
                    'target_rows': target_rows,
                    'menu_items': menu_items
                })

                # CHỈ connect signal MỘT LẦN cho mỗi bảng (quan trọng!)
                if matched_table_name not in connected_tables:
                    table_widget = table_dict[matched_table_name]
                    table_widget.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
                    table_widget.customContextMenuRequested.connect(
                        lambda pos, t=table_widget: show_table_context_menu(main_window, pos, t)
                    )
                    connected_tables.add(matched_table_name)
                    print(f"   ✅ Đã connect signal menu cho '{matched_table_name}'")
                else:
                    print(f"   ➕ Thêm cấu hình menu cho '{matched_table_name}' (signal đã connect)")

            col_idx += 1

        print("\n" + "="*70)
        print(f"✅ HOÀN TẤT: Đã thiết lập menu cho {len(main_window.table_menus_config)} bảng")
        print("="*70)

    except Exception as e:
        print(f"\n❌ LỖI KHI THIẾT LẬP MENU BẢNG: {e}")
        import traceback
        traceback.print_exc()


def show_table_context_menu(main_window, position, table_widget):
    """Hiển thị menu chuột phải cho QTableWidget

    Args:
        main_window: MainWindow instance
        position: Vị trí chuột (relative to viewport)
        table_widget: QTableWidget instance
    """
    try:
        # Lấy vị trí ô được click
        index = table_widget.indexAt(position)
        if not index.isValid():
            return

        row = index.row()
        col = index.column()

        table_name = table_widget.objectName()

        # Lấy cấu hình menu cho bảng này
        if table_name not in main_window.table_menus_config:
            # Không có cấu hình -> giữ menu mặc định
            return

        configs = main_window.table_menus_config[table_name]

        # Tìm cấu hình phù hợp với ô hiện tại
        applicable_menu_items = []

        for config in configs:
            target_cols = config['target_cols']
            target_rows = config['target_rows']

            # Kiểm tra ô có thuộc cột được chỉ định không
            col_match = (target_cols is None) or (col in target_cols)

            # Kiểm tra ô có thuộc dòng được chỉ định không
            row_match = (target_rows is None) or (row in target_rows)

            if col_match and row_match:
                applicable_menu_items.extend(config['menu_items'])

        if not applicable_menu_items:
            # Không có menu items cho ô này -> giữ menu mặc định
            return

        print(f"\n🖱️  Menu cho ô [{row+1},{col+1}] trong '{table_name}': {len(applicable_menu_items)} items")

        # Đóng editor nếu đang mở (chỉ khi có item)
        current_item = table_widget.item(row, col)
        if current_item:
            table_widget.closePersistentEditor(current_item)

        # Tạo menu tùy chỉnh (vô hiệu hóa menu mặc định)
        menu = QMenu(main_window)
        menu.setStyleSheet("QMenu { font-size: 11pt; }")

        # Thêm các menu items với lambda đóng menu
        for item_value in applicable_menu_items:
            action = QAction(item_value, main_window)
            action.triggered.connect(
                lambda checked, v=item_value, t=table_widget, r=row, c=col, m=menu: 
                    _set_and_close_table_menu(t, r, c, v, m)
            )
            menu.addAction(action)

        # Hiển thị menu
        global_pos = table_widget.viewport().mapToGlobal(position)
        menu.exec(global_pos)

    except Exception as e:
        print(f"❌ Lỗi hiển thị menu bảng: {e}")
        import traceback
        traceback.print_exc()


def set_table_cell_value(table_widget, row, col, value):
    """Set giá trị cho ô trong bảng

    Args:
        table_widget: QTableWidget instance
        row: Row index (0-based)
        col: Column index (0-based)
        value: Giá trị cần set
    """
    try:
        from PyQt6.QtWidgets import QTableWidgetItem

        table_name = table_widget.objectName()
        item = QTableWidgetItem(value)
        table_widget.setItem(row, col, item)

        # Đóng edit mode và clear selection
        table_widget.closePersistentEditor(item)
        table_widget.clearSelection()
        table_widget.clearFocus()

        print(f"✓ Đã set [{row+1},{col+1}] trong '{table_name}' = '{value}'")

    except Exception as e:
        print(f"⚠️  Lỗi set giá trị ô: {e}")


def load_and_setup_formlist(main_window):
    """Tải file Form từ Google Drive và thiết lập context menu cho label FormList"""
    try:
        print("\n" + "="*70)
        print("📋 TẢI FILE FORM VÀ THIẾT LẬP MENU CHO FORMLIST")
        print("="*70)

        # Tải file từ Google Drive
        from LoadForm import load_forms_to_cache, get_form_file_names
        form_files = load_forms_to_cache()

        if not form_files:
            print("⚠️  Không có file Form nào được tải")
            print("   Label FormList sẽ không có context menu")
            return

        # Lưu danh sách file vào instance variable
        main_window.form_file_names = get_form_file_names()

        print(f"✅ Đã tải {len(main_window.form_file_names)} file Form")

        # Tìm label FormList
        formlist_label = main_window.findChild(QLabel, 'FormList')

        if not formlist_label:
            print("⚠️  Không tìm thấy label 'FormList' trong UI")
            print("   Vui lòng kiểm tra VTLotusAIO.ui")
            return

        # Thiết lập context menu cho label
        formlist_label.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        formlist_label.customContextMenuRequested.connect(
            lambda pos: show_formlist_menu(main_window, pos, formlist_label)
        )

        print(f"✅ Đã thiết lập context menu cho label 'FormList'")
        print(f"   Số lượng file trong menu: {len(main_window.form_file_names)}")
        print("="*70)

    except Exception as e:
        print(f"\n❌ LỖI KHI THIẾT LẬP FORMLIST: {e}")
        import traceback
        traceback.print_exc()


def show_formlist_menu(main_window, position, label_widget):
    """Hiển thị menu chuột phải cho label FormList với danh sách file Form

    Args:
        main_window: MainWindow instance
        position: Vị trí chuột (relative to label)
        label_widget: Label FormList
    """
    try:
        if not hasattr(main_window, 'form_file_names') or not main_window.form_file_names:
            print("⚠️  Không có file Form nào để hiển thị trong menu")
            return

        print(f"\n🖱️  Chuột phải trên FormList - Hiển thị menu với {len(main_window.form_file_names)} file")

        # Tạo context menu
        menu = QMenu(main_window)
        menu.setStyleSheet("QMenu { font-size: 11pt; }")

        # Thêm các file vào menu
        for file_name in main_window.form_file_names:
            action = QAction(file_name, main_window)
            action.triggered.connect(
                lambda checked, name=file_name: select_form_file(main_window, label_widget, name)
            )
            menu.addAction(action)

        # Hiển thị menu tại vị trí con trỏ chuột
        global_pos = label_widget.mapToGlobal(position)
        menu.exec(global_pos)

    except Exception as e:
        print(f"❌ Lỗi khi hiển thị menu FormList: {e}")
        import traceback
        traceback.print_exc()


def select_form_file(main_window, label_widget, file_name):
    """Set tên file được chọn vào label FormList

    Args:
        main_window: MainWindow instance
        label_widget: Label FormList
        file_name: Tên file được chọn
    """
    try:
        from LoadForm import get_form_file_path

        label_widget.setText(file_name)
        print(f"✓ Đã chọn file Form: {file_name}")

        # Optional: Lấy đường dẫn đầy đủ của file nếu cần
        file_path = get_form_file_path(file_name)
        if file_path:
            print(f"   Đường dẫn: {file_path}")

    except Exception as e:
        print(f"⚠️  Lỗi khi chọn file Form: {e}")


def _parse_column_row_spec(spec: str):
    """Parse chuỗi chỉ định cột/dòng

    Args:
        spec: Chuỗi chỉ định (số, danh sách số cách nhau bởi dấu phẩy, hoặc trống)

    Returns:
        list of int (0-based) hoặc None nếu trống (nghĩa là tất cả)
    """
    if not spec:
        return None  # None = tất cả

    try:
        # Parse danh sách số cách nhau bởi dấu phẩy
        parts = [p.strip() for p in spec.split(',')]
        indices = []

        for part in parts:
            if '-' in part:
                # Range: 1-5
                start, end = part.split('-')
                indices.extend(range(int(start)-1, int(end)))  # Convert to 0-based
            else:
                # Single number
                indices.append(int(part) - 1)  # Convert to 0-based

        return sorted(set(indices))  # Remove duplicates and sort
    except Exception as e:
        print(f"⚠️  Lỗi parse spec '{spec}': {e}")
        return None


def _set_and_close_table_menu(table_widget, row, col, value, menu):
    """Set giá trị và đóng menu ngay lập tức"""
    try:
        # Đóng menu TRƯỚC
        menu.close()
        # Set giá trị
        set_table_cell_value(table_widget, row, col, value)
    except Exception as e:
        print(f"⚠️  Lỗi trong _set_and_close_table_menu: {e}")


def load_menuphai_from_cache(main_window):
    """Load dữ liệu từ sheet MenuPhai - y hệt pattern load_provinces_from_agencylist"""
    try:
        from LayDulieubandau import get_menuphai_full_data

        # Lấy toàn bộ dữ liệu từ MenuPhai (list of lists)
        data = get_menuphai_full_data()

        if not data or len(data) < 2:
            print("⚠️  Không đủ dữ liệu trong MenuPhai")
            print(f"   Data type: {type(data)}, Length: {len(data) if data else 0}")
            return []

        print(f"📊 Đang xử lý {len(data)} dòng từ MenuPhai...")

        # Dòng 1: Header
        # Dòng 2+: Data
        return data

    except Exception as e:
        print(f"⚠️  Lỗi khi load MenuPhai: {e}")
        import traceback
        traceback.print_exc()
        return []