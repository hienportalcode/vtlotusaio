import sys
from PyQt6.QtWidgets import QApplication, QMainWindow, QMessageBox, QLabel
from PyQt6 import uic
import pyodbc
from datetime import datetime


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        # Load file UI
        uic.loadUi('formnhapqt6.ui', self)

        # Connect the textChanged signal of nhapngayhanhososo widget to validate and display date
        # This will check and display the formatted date whenever the text changes
        if hasattr(self, 'nhapngayhanhososo'):
            self.nhapngayhanhososo.textChanged.connect(self.validate_and_format_date)

        # Connect the textChanged signal of HsNgayhosoNhap widget to validate and display date
        if hasattr(self, 'HsNgayhosoNhap'):
            self.HsNgayhosoNhap.textChanged.connect(self.validate_HsNgayhosoNhap)

        # Tạo các label hiển thị ngày tháng năm
        self.create_date_labels()

        # Khởi tạo các label hiển thị ngày tháng năm nếu có trong UI
        if not hasattr(self, 'DNhap'):
            self.DNhap = None
        if not hasattr(self, 'Mnhap'):
            self.Mnhap = None
        if not hasattr(self, 'Ynhap'):
            self.Ynhap = None

        # Khởi tạo các biến lưu trữ dữ liệu hồ sơ (đại diện cho các cột trong SQL)
        # Thông tin chung
        self.TT = None
        self.NhapNgaynhanhosoSo = None
        self.NgaynhanhosoSo = None
        self.NhapAgency = None
        self.HsNgayhosoNhapSo = None
        self.HsNgayhosoNhapFormatted = None

        # Thông tin học sinh
        self.NhapTenHS = None
        self.GheptenHs = None
        self.HoTach = None
        self.DemTach = None
        self.TenTach = None
        self.NhapNSHS = None
        self.NshsSo = None
        self.NshsE = None
        self.NsHsEFull = None
        self.yymmddhs = None
        self.ddmmyyhs = None
        self.NhapGioitinh = None
        self.ForM = None
        self.NhapCccdHs = None
        self.CccdHs = None
        self.CccdBo3Hs = None
        self.NhapNcHs = None
        self.NcHsSo = None
        self.NcHsE = None
        self.NcHsEFull = None
        self.NhapHhHs = None
        self.HhHsSo = None
        self.HhHsE = None
        self.yymmddHhHs = None
        self.NguoicapHs = None
        self.NhapNguoicapHs = None
        self.Nhap5soHs = None
        self.Hs1 = None
        self.Hs2 = None
        self.Hs3 = None
        self.Hs4 = None
        self.Hs5 = None
        self.Ndhs = None

        # Thông tin Bố
        self.BatdauBo = None
        self.NhaptenBo = None
        self.GhepTenbo = None
        self.HoBoTach = None
        self.DemBoTach = None
        self.TenBoTach = None
        self.NhapNsBo = None
        self.NsboSo = None
        self.NsboE = None
        self.yymmddbo = None
        self.ddmmyybo = None
        self.NhapCccdBo = None
        self.CccdBo = None
        self.CccdBo3Bo = None
        self.NhapNcBo = None
        self.Ncboso = None
        self.NcboE = None
        self.NhapHhBo = None
        self.HhBoso = None
        self.HhBoE = None
        self.yymmddhhbo = None
        self.NguoicapBo = None
        self.NhapNguoicapbo = None
        self.Nhap5soBo = None
        self.BO1 = None
        self.BO2 = None
        self.BO3 = None
        self.BO4 = None
        self.BO5 = None
        self.NdBo = None

        # Thông tin Mẹ
        self.BatdauME = None
        self.NhaptenMe = None
        self.Gheptenme = None
        self.HoMeTach = None
        self.DemMeTach = None
        self.TenMeTach = None
        self.NhapNsMe = None
        self.NsMeSo = None
        self.NsMeE = None
        self.yymmddme = None
        self.ddmmyyme = None
        self.NhapCccdMe = None
        self.CccdMe = None
        self.CccdBo3Me = None
        self.NhapNcMe = None
        self.NcMeso = None
        self.NcMeE = None
        self.Nhaphhme = None
        self.HhMeSo = None
        self.HhMeE = None
        self.yymmddhhme = None
        self.NguoicapMe = None
        self.Nhapnguoicapme = None
        self.Nhap5some = None
        self.Me1 = None
        self.Me2 = None
        self.Me3 = None
        self.Me4 = None
        self.Me5 = None
        self.NdMe = None

        # Thông tin địa chỉ
        self.Nhapsonha = None
        self.PreDc = None
        self.NhapXaHuyenTinh = None
        self.XHTGhep = None
        self.Xa = None
        self.PreX = None
        self.Huyen = None
        self.PreH = None
        self.Tinh = None
        self.PreT = None
        self.ThonF = None
        self.XaF = None
        self.HuyenF = None
        self.TinhF = None
        self.ThonC = None
        self.XaC = None
        self.HuyenC = None
        self.TinhC = None
        self.ThonFC = None
        self.XaFc = None
        self.HuyenFC = None
        self.TinhFC = None

        # Thông tin trường học
        self.HuyenTruong = None
        self.TinhTruong = None
        self.NhaptenTruong = None
        self.Ten3lop = None

        # Thông tin lớp 10
        self.Tenlop10 = None
        self.NamLop10 = None
        self.Nam101 = None
        self.Nam102 = None

        # Thông tin lớp 11
        self.Tenlop11 = None
        self.NamLop11 = None
        self.Nam111 = None
        self.Nam112 = None

        # Thông tin lớp 12
        self.Tenlop12 = None
        self.NamLop12 = None
        self.Nam121 = None
        self.Nam122 = None

        # Thông tin giáo viên chủ nhiệm và hiệu trưởng
        self.NhapGvcn10 = None
        self.NhapHT10 = None
        self.cdht10 = None
        self.NhapGvcn11 = None
        self.NhapHT11 = None
        self.CdHt11 = None
        self.NhapGvcn12 = None
        self.NhapHT12 = None
        self.CdHt12 = None

        # Thông tin học bạ
        self.NhapMauhocba = None
        self.C146 = None
        self.C147 = None
        self.C148 = None
        self.C149 = None
        self.C150 = None
        self.C151 = None
        self.C152 = None
        self.C153 = None
        self.C154 = None
        self.C155 = None
        self.C156 = None

        # Thông tin hệ thống
        self.Time = None
        self.User = None
        self.MaUpdate = None

        # Kết nối SQL Server connection string
        self.connection_string = (
            "DRIVER={ODBC Driver 17 for SQL Server};"
            "SERVER=localhost\\SQLEXPRESS;"  # Thay đổi tên server của bạn
            "DATABASE=YourDatabaseName;"      # Thay đổi tên database của bạn
            "Trusted_Connection=yes;"
        )

    def create_date_labels(self):
        """Tạo các label hiển thị ngày, tháng, năm."""
        # Tạo label DNhap (Ngày)
        self.DNhap = QLabel(self)
        self.DNhap.setGeometry(50, 100, 60, 30)  # x, y, width, height - điều chỉnh vị trí theo form của bạn
        self.DNhap.setStyleSheet("""
            QLabel {
                border: 1px solid #ccc;
                padding: 5px;
                background-color: white;
                font-size: 12pt;
                font-weight: bold;
            }
        """)
        self.DNhap.setText("")

        # Tạo label Mnhap (Tháng)
        self.Mnhap = QLabel(self)
        self.Mnhap.setGeometry(120, 100, 60, 30)  # Đặt bên cạnh DNhap
        self.Mnhap.setStyleSheet("""
            QLabel {
                border: 1px solid #ccc;
                padding: 5px;
                background-color: white;
                font-size: 12pt;
                font-weight: bold;
            }
        """)
        self.Mnhap.setText("")

        # Tạo label Ynhap (Năm)
        self.Ynhap = QLabel(self)
        self.Ynhap.setGeometry(190, 100, 80, 30)  # Đặt bên cạnh Mnhap
        self.Ynhap.setStyleSheet("""
            QLabel {
                border: 1px solid #ccc;
                padding: 5px;
                background-color: white;
                font-size: 12pt;
                font-weight: bold;
            }
        """)
        self.Ynhap.setText("")

        # Tạo các label mô tả (tùy chọn)
        desc_day = QLabel("Ngày:", self)
        desc_day.setGeometry(50, 75, 60, 20)
        desc_day.setStyleSheet("font-size: 10pt;")

        desc_month = QLabel("Tháng:", self)
        desc_month.setGeometry(120, 75, 60, 20)
        desc_month.setStyleSheet("font-size: 10pt;")

        desc_year = QLabel("Năm:", self)
        desc_year.setGeometry(190, 75, 80, 20)
        desc_year.setStyleSheet("font-size: 10pt;")

    def validate_and_format_date(self):
        """Validate and format the date from nhapngayhanhososo input."""

        date_text = self.nhapngayhanhososo.text()

        # Only validate when we have exactly 6 characters (ddmmyy)
        if len(date_text) != 6:
            self.NhapNgaynhanhosoSo = None
            self.NgaynhanhosoSo = None
            return

        try:
            # Parse the date string assuming ddmmyy format
            date_obj = datetime.strptime(date_text, "%d%m%y")
            # Format the date to "Month day, year" in English
            formatted_date = date_obj.strftime("%B %d, %Y")

            # Store the values in the instance variables
            self.NhapNgaynhanhosoSo = date_text  # Store original input (ddmmyy)
            self.NgaynhanhosoSo = formatted_date  # Store formatted date

            # Display the formatted date in English
            QMessageBox.information(self, "Date Formatted", f"Date: {formatted_date}")
        except ValueError:
            # Handle the case where the date format is incorrect
            QMessageBox.warning(self, "Invalid Date Format", "Please enter a valid date in ddmmyy format.")
            self.NhapNgaynhanhosoSo = None
            self.NgaynhanhosoSo = None

    def validate_HsNgayhosoNhap(self):
        """Validate and format the date from HsNgayhosoNhap input. Only allows numeric input."""

        date_text = self.HsNgayhosoNhap.text()

        # Filter out non-numeric characters
        numeric_only = ''.join(filter(str.isdigit, date_text))

        # If the filtered text is different from input, update the textbox
        if numeric_only != date_text:
            # Block signals to prevent recursive calls
            self.HsNgayhosoNhap.blockSignals(True)
            self.HsNgayhosoNhap.setText(numeric_only)
            self.HsNgayhosoNhap.blockSignals(False)
            date_text = numeric_only

        # Only validate when we have exactly 6 characters (ddmmyy)
        if len(date_text) != 6:
            self.HsNgayhosoNhapSo = None
            self.HsNgayhosoNhapFormatted = None
            # Xóa text các label khi chưa đủ 6 ký tự
            if self.DNhap:
                self.DNhap.setText("")
            if self.Mnhap:
                self.Mnhap.setText("")
            if self.Ynhap:
                self.Ynhap.setText("")
            return

        try:
            # Parse the date string assuming ddmmyy format
            date_obj = datetime.strptime(date_text, "%d%m%y")
            # Format the date to "Month day, year" in English
            formatted_date = date_obj.strftime("%B %d, %Y")

            # Store the values in the instance variables
            self.HsNgayhosoNhapSo = date_text  # Store original input (ddmmyy)
            self.HsNgayhosoNhapFormatted = formatted_date  # Store formatted date

            # Trích xuất ngày, tháng, năm
            dd = date_text[:2]  # 2 ký tự đầu
            mm = date_text[2:4]  # 2 ký tự giữa
            yy = date_text[4:6]  # 2 ký tự cuối
            yyyy = date_obj.strftime("%Y")  # Năm đầy đủ 4 số

            # Hiển thị vào các label nếu có
            if self.DNhap:
                self.DNhap.setText(dd)
            if self.Mnhap:
                self.Mnhap.setText(mm)
            if self.Ynhap:
                self.Ynhap.setText(yyyy)

            # Display the formatted date in English
            QMessageBox.information(self, "Date Formatted", f"Date: {formatted_date}")
        except ValueError:
            # Handle the case where the date format is incorrect
            QMessageBox.warning(self, "Invalid Date Format", "Please enter a valid date in ddmmyy format.")
            self.HsNgayhosoNhapSo = None
            self.HsNgayhosoNhapFormatted = None
            # Xóa text các label khi ngày không hợp lệ
            if self.DNhap:
                self.DNhap.setText("")
            if self.Mnhap:
                self.Mnhap.setText("")
            if self.Ynhap:
                self.Ynhap.setText("")

    def lay_du_lieu_tu_form(self):
        """Lấy dữ liệu từ các controls trên form và lưu vào biến"""
        try:
            # Lấy dữ liệu từ các controls trên form
            # Bạn cần thay đổi tên controls theo tên thực tế trong file .ui của bạn
            # Ví dụ:
            # self.TT = self.txtTT.text()
            # self.NhapTenHS = self.txtNhapTenHS.text()
            # self.NhapNSHS = self.dateNhapNSHS.date().toString("yyyy-MM-dd")
            # self.NhapGioitinh = self.cboNhapGioitinh.currentText()
            # ... và các trường khác

            # Cập nhật thời gian hiện tại
            from datetime import datetime
            self.Time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

            return True
        except Exception as e:
            QMessageBox.critical(self, "Lỗi", f"Lỗi khi lấy dữ liệu: {str(e)}")
            return False

    def chen_du_lieu(self):
        """Chèn dữ liệu mới vào SQL Server"""
        if not self.lay_du_lieu_tu_form():
            return

        try:
            conn = pyodbc.connect(self.connection_string)
            cursor = conn.cursor()

            query = """
                INSERT INTO HoSoHocSinh 
                (TT, NhapNgaynhanhosoSo, NgaynhanhosoSo, NhapAgency, 
                 NhapTenHS, GheptenHs, HoTach, DemTach, TenTach, NhapNSHS, NshsSo, NshsE, NsHsEFull, 
                 yymmddhs, ddmmyyhs, NhapGioitinh, ForM, NhapCccdHs, CccdHs, CccdBo3Hs, 
                 NhapNcHs, NcHsSo, NcHsE, NcHsEFull, NhapHhHs, HhHsSo, HhHsE, yymmddHhHs, 
                 NguoicapHs, NhapNguoicapHs, Nhap5soHs, Hs1, Hs2, Hs3, Hs4, Hs5, Ndhs,
                 BatdauBo, NhaptenBo, GhepTenbo, HoBoTach, DemBoTach, TenBoTach, NhapNsBo, 
                 NsboSo, NsboE, yymmddbo, ddmmyybo, NhapCccdBo, CccdBo, CccdBo3Bo, 
                 NhapNcBo, Ncboso, NcboE, NhapHhBo, HhBoso, HhBoE, yymmddhhbo, 
                 NguoicapBo, NhapNguoicapbo, Nhap5soBo, BO1, BO2, BO3, BO4, BO5, NdBo,
                 BatdauME, NhaptenMe, Gheptenme, HoMeTach, DemMeTach, TenMeTach, NhapNsMe, 
                 NsMeSo, NsMeE, yymmddme, ddmmyyme, NhapCccdMe, CccdMe, CccdBo3Me, 
                 NhapNcMe, NcMeso, NcMeE, Nhaphhme, HhMeSo, HhMeE, yymmddhhme, 
                 NguoicapMe, Nhapnguoicapme, Nhap5some, Me1, Me2, Me3, Me4, Me5, NdMe,
                 Nhapsonha, PreDc, NhapXaHuyenTinh, XHTGhep, Xa, PreX, Huyen, PreH, Tinh, PreT, 
                 ThonF, XaF, HuyenF, TinhF, ThonC, XaC, HuyenC, TinhC, ThonFC, XaFc, HuyenFC, TinhFC,
                 HuyenTruong, TinhTruong, NhaptenTruong, Ten3lop, 
                 Tenlop10, NamLop10, Nam101, Nam102, 
                 Tenlop11, NamLop11, Nam111, Nam112, 
                 Tenlop12, NamLop12, Nam121, Nam122,
                 NhapGvcn10, NhapHT10, cdht10, NhapGvcn11, NhapHT11, CdHt11, NhapGvcn12, NhapHT12, CdHt12,
                 NhapMauhocba, C146, C147, C148, C149, C150, C151, C152, C153, C154, C155, C156,
                 Time, User, MaUpdate)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 
                        ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,
                        ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,
                        ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,
                        ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,
                        ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,
                        ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """

            cursor.execute(query, (
                self.TT, self.NhapNgaynhanhosoSo, self.NgaynhanhosoSo, self.NhapAgency,
                self.NhapTenHS, self.GheptenHs, self.HoTach, self.DemTach, self.TenTach, 
                self.NhapNSHS, self.NshsSo, self.NshsE, self.NsHsEFull, self.yymmddhs, self.ddmmyyhs,
                self.NhapGioitinh, self.ForM, self.NhapCccdHs, self.CccdHs, self.CccdBo3Hs,
                self.NhapNcHs, self.NcHsSo, self.NcHsE, self.NcHsEFull, self.NhapHhHs, 
                self.HhHsSo, self.HhHsE, self.yymmddHhHs, self.NguoicapHs, self.NhapNguoicapHs,
                self.Nhap5soHs, self.Hs1, self.Hs2, self.Hs3, self.Hs4, self.Hs5, self.Ndhs,
                self.BatdauBo, self.NhaptenBo, self.GhepTenbo, self.HoBoTach, self.DemBoTach, 
                self.TenBoTach, self.NhapNsBo, self.NsboSo, self.NsboE, self.yymmddbo, self.ddmmyybo,
                self.NhapCccdBo, self.CccdBo, self.CccdBo3Bo, self.NhapNcBo, self.Ncboso, self.NcboE,
                self.NhapHhBo, self.HhBoso, self.HhBoE, self.yymmddhhbo, self.NguoicapBo, 
                self.NhapNguoicapbo, self.Nhap5soBo, self.BO1, self.BO2, self.BO3, self.BO4, self.BO5, self.NdBo,
                self.BatdauME, self.NhaptenMe, self.Gheptenme, self.HoMeTach, self.DemMeTach, 
                self.TenMeTach, self.NhapNsMe, self.NsMeSo, self.NsMeE, self.yymmddme, self.ddmmyyme,
                self.NhapCccdMe, self.CccdMe, self.CccdBo3Me, self.NhapNcMe, self.NcMeso, self.NcMeE,
                self.Nhaphhme, self.HhMeSo, self.HhMeE, self.yymmddhhme, self.NguoicapMe, 
                self.Nhapnguoicapme, self.Nhap5some, self.Me1, self.Me2, self.Me3, self.Me4, self.Me5, self.NdMe,
                self.Nhapsonha, self.PreDc, self.NhapXaHuyenTinh, self.XHTGhep, self.Xa, self.PreX, 
                self.Huyen, self.PreH, self.Tinh, self.PreT, self.ThonF, self.XaF, self.HuyenF, self.TinhF,
                self.ThonC, self.XaC, self.HuyenC, self.TinhC, self.ThonFC, self.XaFc, self.HuyenFC, self.TinhFC,
                self.HuyenTruong, self.TinhTruong, self.NhaptenTruong, self.Ten3lop,
                self.Tenlop10, self.NamLop10, self.Nam101, self.Nam102,
                self.Tenlop11, self.NamLop11, self.Nam111, self.Nam112,
                self.Tenlop12, self.NamLop12, self.Nam121, self.Nam122,
                self.NhapGvcn10, self.NhapHT10, self.cdht10, self.NhapGvcn11, self.NhapHT11, self.CdHt11,
                self.NhapGvcn12, self.NhapHT12, self.CdHt12, self.NhapMauhocba,
                self.C146, self.C147, self.C148, self.C149, self.C150, self.C151, 
                self.C152, self.C153, self.C154, self.C155, self.C156,
                self.Time, self.User, self.MaUpdate
            ))

            conn.commit()
            conn.close()

            QMessageBox.information(self, "Thành công", "Đã thêm hồ sơ thành công!")

        except Exception as e:
            QMessageBox.critical(self, "Lỗi", f"Lỗi khi chèn dữ liệu: {str(e)}")

    def cap_nhat_du_lieu(self):
        """Cập nhật dữ liệu trong SQL Server"""
        if not self.lay_du_lieu_tu_form():
            return

        try:
            conn = pyodbc.connect(self.connection_string)
            cursor = conn.cursor()

            query = """
                UPDATE HoSoHocSinh 
                SET NhapNgaynhanhosoSo=?, NgaynhanhosoSo=?, NhapAgency=?, 
                    NhapTenHS=?, GheptenHs=?, HoTach=?, DemTach=?, TenTach=?, NhapNSHS=?, 
                    NshsSo=?, NshsE=?, NsHsEFull=?, yymmddhs=?, ddmmyyhs=?, 
                    NhapGioitinh=?, ForM=?, NhapCccdHs=?, CccdHs=?, CccdBo3Hs=?, 
                    NhapNcHs=?, NcHsSo=?, NcHsE=?, NcHsEFull=?, NhapHhHs=?, HhHsSo=?, HhHsE=?, 
                    yymmddHhHs=?, NguoicapHs=?, NhapNguoicapHs=?, Nhap5soHs=?, 
                    Hs1=?, Hs2=?, Hs3=?, Hs4=?, Hs5=?, Ndhs=?,
                    BatdauBo=?, NhaptenBo=?, GhepTenbo=?, HoBoTach=?, DemBoTach=?, TenBoTach=?, 
                    NhapNsBo=?, NsboSo=?, NsboE=?, yymmddbo=?, ddmmyybo=?, 
                    NhapCccdBo=?, CccdBo=?, CccdBo3Bo=?, NhapNcBo=?, Ncboso=?, NcboE=?, 
                    NhapHhBo=?, HhBoso=?, HhBoE=?, yymmddhhbo=?, NguoicapBo=?, NhapNguoicapbo=?, 
                    Nhap5soBo=?, BO1=?, BO2=?, BO3=?, BO4=?, BO5=?, NdBo=?,
                    BatdauME=?, NhaptenMe=?, Gheptenme=?, HoMeTach=?, DemMeTach=?, TenMeTach=?, 
                    NhapNsMe=?, NsMeSo=?, NsMeE=?, yymmddme=?, ddmmyyme=?, 
                    NhapCccdMe=?, CccdMe=?, CccdBo3Me=?, NhapNcMe=?, NcMeso=?, NcMeE=?, 
                    Nhaphhme=?, HhMeSo=?, HhMeE=?, yymmddhhme=?, NguoicapMe=?, Nhapnguoicapme=?, 
                    Nhap5some=?, Me1=?, Me2=?, Me3=?, Me4=?, Me5=?, NdMe=?,
                    Nhapsonha=?, PreDc=?, NhapXaHuyenTinh=?, XHTGhep=?, Xa=?, PreX=?, 
                    Huyen=?, PreH=?, Tinh=?, PreT=?, ThonF=?, XaF=?, HuyenF=?, TinhF=?,
                    ThonC=?, XaC=?, HuyenC=?, TinhC=?, ThonFC=?, XaFc=?, HuyenFC=?, TinhFC=?,
                    HuyenTruong=?, TinhTruong=?, NhaptenTruong=?, Ten3lop=?,
                    Tenlop10=?, NamLop10=?, Nam101=?, Nam102=?,
                    Tenlop11=?, NamLop11=?, Nam111=?, Nam112=?,
                    Tenlop12=?, NamLop12=?, Nam121=?, Nam122=?,
                    NhapGvcn10=?, NhapHT10=?, cdht10=?, NhapGvcn11=?, NhapHT11=?, CdHt11=?,
                    NhapGvcn12=?, NhapHT12=?, CdHt12=?, NhapMauhocba=?,
                    C146=?, C147=?, C148=?, C149=?, C150=?, C151=?, C152=?, C153=?, C154=?, C155=?, C156=?,
                    Time=?, User=?, MaUpdate=?
                WHERE TT=?
            """

            cursor.execute(query, (
                self.NhapNgaynhanhosoSo, self.NgaynhanhosoSo, self.NhapAgency,
                self.NhapTenHS, self.GheptenHs, self.HoTach, self.DemTach, self.TenTach, 
                self.NhapNSHS, self.NshsSo, self.NshsE, self.NsHsEFull, self.yymmddhs, self.ddmmyyhs,
                self.NhapGioitinh, self.ForM, self.NhapCccdHs, self.CccdHs, self.CccdBo3Hs,
                self.NhapNcHs, self.NcHsSo, self.NcHsE, self.NcHsEFull, self.NhapHhHs, 
                self.HhHsSo, self.HhHsE, self.yymmddHhHs, self.NguoicapHs, self.NhapNguoicapHs,
                self.Nhap5soHs, self.Hs1, self.Hs2, self.Hs3, self.Hs4, self.Hs5, self.Ndhs,
                self.BatdauBo, self.NhaptenBo, self.GhepTenbo, self.HoBoTach, self.DemBoTach, 
                self.TenBoTach, self.NhapNsBo, self.NsboSo, self.NsboE, self.yymmddbo, self.ddmmyybo,
                self.NhapCccdBo, self.CccdBo, self.CccdBo3Bo, self.NhapNcBo, self.Ncboso, self.NcboE,
                self.NhapHhBo, self.HhBoso, self.HhBoE, self.yymmddhhbo, self.NguoicapBo, 
                self.NhapNguoicapbo, self.Nhap5soBo, self.BO1, self.BO2, self.BO3, self.BO4, self.BO5, self.NdBo,
                self.BatdauME, self.NhaptenMe, self.Gheptenme, self.HoMeTach, self.DemMeTach, 
                self.TenMeTach, self.NhapNsMe, self.NsMeSo, self.NsMeE, self.yymmddme, self.ddmmyyme,
                self.NhapCccdMe, self.CccdMe, self.CccdBo3Me, self.NhapNcMe, self.NcMeso, self.NcMeE,
                self.Nhaphhme, self.HhMeSo, self.HhMeE, self.yymmddhhme, self.NguoicapMe, 
                self.Nhapnguoicapme, self.Nhap5some, self.Me1, self.Me2, self.Me3, self.Me4, self.Me5, self.NdMe,
                self.Nhapsonha, self.PreDc, self.NhapXaHuyenTinh, self.XHTGhep, self.Xa, self.PreX, 
                self.Huyen, self.PreH, self.Tinh, self.PreT, self.ThonF, self.XaF, self.HuyenF, self.TinhF,
                self.ThonC, self.XaC, self.HuyenC, self.TinhC, self.ThonFC, self.XaFc, self.HuyenFC, self.TinhFC,
                self.HuyenTruong, self.TinhTruong, self.NhaptenTruong, self.Ten3lop,
                self.Tenlop10, self.NamLop10, self.Nam101, self.Nam102,
                self.Tenlop11, self.NamLop11, self.Nam111, self.Nam112,
                self.Tenlop12, self.NamLop12, self.Nam121, self.Nam122,
                self.NhapGvcn10, self.NhapHT10, self.cdht10, self.NhapGvcn11, self.NhapHT11, self.CdHt11,
                self.NhapGvcn12, self.NhapHT12, self.CdHt12, self.NhapMauhocba,
                self.C146, self.C147, self.C148, self.C149, self.C150, self.C151, 
                self.C152, self.C153, self.C154, self.C155, self.C156,
                self.Time, self.User, self.MaUpdate,
                self.TT  # WHERE clause
            ))

            conn.commit()
            conn.close()

            QMessageBox.information(self, "Thành công", "Đã cập nhật hồ sơ thành công!")

        except Exception as e:
            QMessageBox.critical(self, "Lỗi", f"Lỗi khi cập nhật dữ liệu: {str(e)}")


def main():
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == '__main__':
    main()