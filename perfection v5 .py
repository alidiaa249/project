import json
import os
import sys
from PyQt5.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, 
                             QHBoxLayout, QGridLayout, QTabWidget, QLabel, 
                             QLineEdit, QPushButton, QTableWidget, QTableWidgetItem,
                             QComboBox, QTextEdit, QGroupBox, QMessageBox, 
                             QFileDialog, QDialog, QScrollArea, QFormLayout,
                             QHeaderView, QFrame, QDateEdit, QSpinBox, QDoubleSpinBox,
                             QSplitter, QCheckBox)
from PyQt5.QtCore import Qt, QDate, pyqtSignal, QThread
from PyQt5.QtGui import QFont, QIcon, QPalette, QColor
import datetime
import pandas as pd
from tabulate import tabulate
import hashlib
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import nsdecls
from docx.oxml import parse_xml
import pywhatkit as kit
import qrcode
from io import BytesIO
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4
from reportlab.pdfbase import pdfutils
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfbase import pdfmetrics
from reportlab.lib.units import inch
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from reportlab.lib.enums import TA_RIGHT, TA_CENTER
import tempfile
import urllib.parse

class LoginDialog(QDialog):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("تسجيل الدخول")
        self.setFixedSize(500, 300)
        self.setModal(True)
        
        # Apply modern styling
        self.setStyleSheet("""
            QDialog {
                background-color: #f8f9fa;
                border-radius: 15px;
            }
            QLabel {
                font-size: 16px;
                color: #333;
                font-weight: bold;
            }
            QLineEdit {
                padding: 12px;
                border: 2px solid #ddd;
                border-radius: 8px;
                font-size: 14px;
                background-color: white;
            }
            QLineEdit:focus {
                border-color: #4CAF50;
            }
            QPushButton {
                padding: 12px 25px;
                font-size: 14px;
                font-weight: bold;
                border: none;
                border-radius: 8px;
                background-color: #4CAF50;
                color: white;
            }
            QPushButton:hover {
                background-color: #45a049;
            }
            QPushButton:pressed {
                background-color: #3d8b40;
            }
        """)
        
        self.setup_ui()
        
    def setup_ui(self):
        layout = QVBoxLayout()
        
        # Title
        title = QLabel("نظام إدارة الموظفين المتكامل")
        title.setAlignment(Qt.AlignCenter)
        title.setFont(QFont("Arial", 18, QFont.Bold))
        title.setStyleSheet("color: #2c3e50; margin: 20px;")
        layout.addWidget(title)
        
        # Form layout
        form_layout = QFormLayout()
        
        self.username_input = QLineEdit()
        self.username_input.setPlaceholderText("أدخل اسم المستخدم")
        form_layout.addRow("اسم المستخدم:", self.username_input)
        
        self.password_input = QLineEdit()
        self.password_input.setEchoMode(QLineEdit.Password)
        self.password_input.setPlaceholderText("أدخل كلمة المرور")
        form_layout.addRow("كلمة المرور:", self.password_input)
        
        layout.addLayout(form_layout)
        
        # Login button
        self.login_btn = QPushButton("دخول")
        self.login_btn.clicked.connect(self.accept)
        layout.addWidget(self.login_btn)
        
        # Connect Enter key to login
        self.password_input.returnPressed.connect(self.accept)
        
        self.setLayout(layout)
        
    def get_credentials(self):
        return self.username_input.text(), self.password_input.text()

class EditEmployeeDialog(QDialog):
    def __init__(self, name, employee_data, is_regular=True):
        super().__init__()
        self.name = name
        self.employee_data = employee_data
        self.is_regular = is_regular
        
        self.setWindowTitle(f"تعديل بيانات الموظف: {name}")
        self.setFixedSize(500, 400)
        self.setModal(True)
        
        self.setup_ui()
        
    def setup_ui(self):
        layout = QVBoxLayout()
        
        # Title
        title = QLabel(f"تعديل بيانات الموظف: {self.name}")
        title.setAlignment(Qt.AlignCenter)
        title.setFont(QFont("Arial", 16, QFont.Bold))
        title.setStyleSheet("color: #2c3e50; margin: 10px;")
        layout.addWidget(title)
        
        # Form
        form_layout = QFormLayout()
        
        self.name_input = QLineEdit()
        self.name_input.setText(self.name)
        form_layout.addRow("الاسم:", self.name_input)
        
        self.phone_input = QLineEdit()
        self.phone_input.setText(self.employee_data.get('phone', ''))
        self.phone_input.setPlaceholderText("أدخل رقم التليفون")
        form_layout.addRow("رقم التليفون:", self.phone_input)
        
        if self.is_regular:
            self.rate_input = QDoubleSpinBox()
            self.rate_input.setMaximum(9999.99)
            self.rate_input.setDecimals(2)
            self.rate_input.setValue(self.employee_data.get('current_rate', 0))
            form_layout.addRow("سعر الحصة:", self.rate_input)
        else:
            self.salary_input = QDoubleSpinBox()
            self.salary_input.setMaximum(99999.99)
            self.salary_input.setDecimals(2)
            self.salary_input.setValue(self.employee_data.get('monthly_salary', 0))
            form_layout.addRow("الراتب الشهري:", self.salary_input)
        
        layout.addLayout(form_layout)
        
        # Buttons
        btn_layout = QHBoxLayout()
        
        save_btn = QPushButton("حفظ التعديلات")
        save_btn.setStyleSheet("""
            QPushButton {
                background-color: #4CAF50;
                color: white;
                padding: 12px 20px;
                border: none;
                border-radius: 8px;
                font-weight: bold;
                font-size: 14px;
            }
            QPushButton:hover { background-color: #45a049; }
        """)
        save_btn.clicked.connect(self.accept)
        btn_layout.addWidget(save_btn)
        
        cancel_btn = QPushButton("إلغاء")
        cancel_btn.setStyleSheet("""
            QPushButton {
                background-color: #f44336;
                color: white;
                padding: 12px 20px;
                border: none;
                border-radius: 8px;
                font-weight: bold;
                font-size: 14px;
            }
            QPushButton:hover { background-color: #da190b; }
        """)
        cancel_btn.clicked.connect(self.reject)
        btn_layout.addWidget(cancel_btn)
        
        layout.addLayout(btn_layout)
        self.setLayout(layout)
        
    def get_data(self):
        data = {
            'name': self.name_input.text().strip(),
            'phone': self.phone_input.text().strip()
        }
        
        if self.is_regular:
            data['rate'] = self.rate_input.value()
        else:
            data['salary'] = self.salary_input.value()
        
        return data

class DailyAttendanceDialog(QDialog):
    def __init__(self, employees, date, edit_mode=False, existing_data=None):
        super().__init__()
        self.employees = employees
        self.date = date
        self.edit_mode = edit_mode
        self.existing_data = existing_data or {}
        self.entries = {}
        
        self.setWindowTitle(f"تسجيل حضور ليوم {date}")
        self.setFixedSize(900, 700)
        self.setModal(True)
        
        self.setup_ui()
        
    def setup_ui(self):
        layout = QVBoxLayout()
        
        # Title
        title = QLabel(f"تسجيل حضور ليوم {self.date}")
        title.setAlignment(Qt.AlignCenter)
        title.setFont(QFont("Arial", 18, QFont.Bold))
        title.setStyleSheet("color: #2c3e50; margin: 15px;")
        layout.addWidget(title)
        
        # Excel import button
        excel_btn = QPushButton("رفع ملف إكسل للحضور")
        excel_btn.setStyleSheet("""
            QPushButton {
                background-color: #2196F3;
                color: white;
                padding: 10px 20px;
                border: none;
                border-radius: 8px;
                font-weight: bold;
                font-size: 14px;
            }
            QPushButton:hover { background-color: #1976D2; }
        """)
        excel_btn.clicked.connect(self.import_attendance_excel)
        layout.addWidget(excel_btn)
        
        # Table for attendance
        self.attendance_table = QTableWidget()
        self.attendance_table.setColumnCount(3)
        self.attendance_table.setHorizontalHeaderLabels(["الموظف", "عدد الحصص", "البونص اليومي"])
        
        # Set table properties for Excel-like appearance
        self.attendance_table.horizontalHeader().setStretchLastSection(True)
        self.attendance_table.setAlternatingRowColors(True)
        self.attendance_table.setGridStyle(Qt.SolidLine)
        self.attendance_table.setStyleSheet("""
            QTableWidget {
                gridline-color: #d0d0d0;
                background-color: white;
                selection-background-color: #e3f2fd;
                font-size: 14px;
                alternate-background-color: #f8f9fa;
            }
            QTableWidget::item {
                padding: 8px;
                border: 1px solid #e0e0e0;
            }
            QHeaderView::section {
                background-color: #4CAF50;
                color: white;
                padding: 10px;
                border: 1px solid #388E3C;
                font-weight: bold;
                font-size: 14px;
            }
        """)
        
        # Populate table
        self.populate_table()
        layout.addWidget(self.attendance_table)
        
        # Buttons
        btn_layout = QHBoxLayout()
        
        save_btn = QPushButton("حفظ الحضور")
        save_btn.setStyleSheet("""
            QPushButton {
                background-color: #4CAF50;
                color: white;
                padding: 12px 25px;
                border: none;
                border-radius: 8px;
                font-weight: bold;
                font-size: 14px;
            }
            QPushButton:hover { background-color: #45a049; }
        """)
        save_btn.clicked.connect(self.accept)
        btn_layout.addWidget(save_btn)
        
        cancel_btn = QPushButton("إلغاء")
        cancel_btn.setStyleSheet("""
            QPushButton {
                background-color: #f44336;
                color: white;
                padding: 12px 25px;
                border: none;
                border-radius: 8px;
                font-weight: bold;
                font-size: 14px;
            }
            QPushButton:hover { background-color: #da190b; }
        """)
        cancel_btn.clicked.connect(self.reject)
        btn_layout.addWidget(cancel_btn)
        
        layout.addLayout(btn_layout)
        self.setLayout(layout)
    
    def populate_table(self):
        self.attendance_table.setRowCount(len(self.employees))
        row = 0
        
        for name in sorted(self.employees.keys()):
            # Name
            name_item = QTableWidgetItem(name)
            name_item.setFlags(name_item.flags() & ~Qt.ItemIsEditable)
            self.attendance_table.setItem(row, 0, name_item)
            
            # Sessions
            sessions_input = QSpinBox()
            sessions_input.setMinimum(0)
            sessions_input.setMaximum(999)
            sessions_input.setStyleSheet("font-size: 14px; padding: 5px;")
            if self.edit_mode and name in self.existing_data:
                sessions_input.setValue(self.existing_data[name].get('sessions', 0))
            self.attendance_table.setCellWidget(row, 1, sessions_input)
            
            # Daily bonus
            bonus_input = QDoubleSpinBox()
            bonus_input.setMinimum(0)
            bonus_input.setMaximum(9999.99)
            bonus_input.setDecimals(2)
            bonus_input.setStyleSheet("font-size: 14px; padding: 5px;")
            if self.edit_mode and name in self.existing_data:
                bonus_input.setValue(self.existing_data[name].get('daily_bonus', 0))
            self.attendance_table.setCellWidget(row, 2, bonus_input)
            
            self.entries[name] = {
                'sessions': sessions_input,
                'bonus': bonus_input
            }
            
            row += 1
    
    def import_attendance_excel(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self, "اختر ملف إكسل للحضور", "",
            "Excel files (*.xlsx *.xls);;All files (*.*)"
        )
        
        if file_path:
            try:
                df = pd.read_excel(file_path)
                
                # Expected columns: الموظف, عدد الحصص, البونص اليومي
                required_cols = ['الموظف', 'عدد الحصص', 'البونص اليومي']
                
                # Check if all required columns exist
                if not all(col in df.columns for col in required_cols):
                    QMessageBox.warning(self, "خطأ", 
                                      f"ملف الإكسل يجب أن يحتوي على الأعمدة التالية:\n{', '.join(required_cols)}")
                    return
                
                # Import data
                imported_count = 0
                for _, row in df.iterrows():
                    emp_name = str(row['الموظف']).strip()
                    sessions = int(row['عدد الحصص']) if pd.notna(row['عدد الحصص']) else 0
                    bonus = float(row['البونص اليومي']) if pd.notna(row['البونص اليومي']) else 0
                    
                    if emp_name in self.entries:
                        self.entries[emp_name]['sessions'].setValue(sessions)
                        self.entries[emp_name]['bonus'].setValue(bonus)
                        imported_count += 1
                
                QMessageBox.information(self, "تم", f"تم استيراد بيانات {imported_count} موظف من ملف الإكسل")
                
            except Exception as e:
                QMessageBox.critical(self, "خطأ", f"فشل في قراءة ملف الإكسل: {str(e)}")
    
    def get_attendance_data(self):
        data = {}
        for name, entries in self.entries.items():
            sessions = entries['sessions'].value()
            bonus = entries['bonus'].value()
            if sessions > 0:  # Only save if sessions > 0
                data[name] = {
                    'sessions': sessions,
                    'daily_bonus': bonus
                }
        return data

class CollectiveBonusDialog(QDialog):
    def __init__(self, employees, date):
        super().__init__()
        self.employees = employees
        self.date = date
        self.entries = {}
        
        self.setWindowTitle(f"تسجيل مكافآت جماعية ليوم {date}")
        self.setFixedSize(1000, 700)
        self.setModal(True)
        
        self.setup_ui()
        
    def setup_ui(self):
        layout = QVBoxLayout()
        
        # Title
        title = QLabel(f"تسجيل مكافآت جماعية ليوم {self.date}")
        title.setAlignment(Qt.AlignCenter)
        title.setFont(QFont("Arial", 18, QFont.Bold))
        title.setStyleSheet("color: #2c3e50; margin: 15px;")
        layout.addWidget(title)
        
        # Table for bonuses
        self.bonus_table = QTableWidget()
        self.bonus_table.setColumnCount(4)
        self.bonus_table.setHorizontalHeaderLabels(["الموظف", "حصص الأداء", "سعر الحصة", "البونص الشهري"])
        
        # Set table properties for Excel-like appearance
        self.bonus_table.horizontalHeader().setStretchLastSection(True)
        self.bonus_table.setAlternatingRowColors(True)
        self.bonus_table.setGridStyle(Qt.SolidLine)
        self.bonus_table.setStyleSheet("""
            QTableWidget {
                gridline-color: #d0d0d0;
                background-color: white;
                selection-background-color: #e3f2fd;
                font-size: 14px;
                alternate-background-color: #f8f9fa;
            }
            QTableWidget::item {
                padding: 8px;
                border: 1px solid #e0e0e0;
            }
            QHeaderView::section {
                background-color: #4CAF50;
                color: white;
                padding: 10px;
                border: 1px solid #388E3C;
                font-weight: bold;
                font-size: 14px;
            }
        """)
        
        # Populate table
        self.populate_table()
        layout.addWidget(self.bonus_table)
        
        # Buttons
        btn_layout = QHBoxLayout()
        
        save_btn = QPushButton("حفظ المكافآت")
        save_btn.setStyleSheet("""
            QPushButton {
                background-color: #4CAF50;
                color: white;
                padding: 12px 25px;
                border: none;
                border-radius: 8px;
                font-weight: bold;
                font-size: 14px;
            }
            QPushButton:hover { background-color: #45a049; }
        """)
        save_btn.clicked.connect(self.accept)
        btn_layout.addWidget(save_btn)
        
        cancel_btn = QPushButton("إلغاء")
        cancel_btn.setStyleSheet("""
            QPushButton {
                background-color: #f44336;
                color: white;
                padding: 12px 25px;
                border: none;
                border-radius: 8px;
                font-weight: bold;
                font-size: 14px;
            }
            QPushButton:hover { background-color: #da190b; }
        """)
        cancel_btn.clicked.connect(self.reject)
        btn_layout.addWidget(cancel_btn)
        
        layout.addLayout(btn_layout)
        self.setLayout(layout)
    
    def populate_table(self):
        self.bonus_table.setRowCount(len(self.employees))
        row = 0
        
        for name, data in sorted(self.employees.items()):
            # Name
            name_item = QTableWidgetItem(name)
            name_item.setFlags(name_item.flags() & ~Qt.ItemIsEditable)
            self.bonus_table.setItem(row, 0, name_item)
            
            # Performance sessions
            sessions_input = QSpinBox()
            sessions_input.setMinimum(0)
            sessions_input.setMaximum(999)
            sessions_input.setStyleSheet("font-size: 14px; padding: 5px;")
            self.bonus_table.setCellWidget(row, 1, sessions_input)
            
            # Rate
            rate_input = QDoubleSpinBox()
            rate_input.setMinimum(0)
            rate_input.setMaximum(9999.99)
            rate_input.setDecimals(2)
            rate_input.setValue(data.get('current_rate', 0))
            rate_input.setStyleSheet("font-size: 14px; padding: 5px;")
            self.bonus_table.setCellWidget(row, 2, rate_input)
            
            # Monthly bonus
            bonus_input = QDoubleSpinBox()
            bonus_input.setMinimum(0)
            bonus_input.setMaximum(9999.99)
            bonus_input.setDecimals(2)
            bonus_input.setStyleSheet("font-size: 14px; padding: 5px;")
            self.bonus_table.setCellWidget(row, 3, bonus_input)
            
            self.entries[name] = {
                'sessions': sessions_input,
                'rate': rate_input,
                'bonus': bonus_input
            }
            
            row += 1
    
    def get_bonus_data(self):
        data = {}
        for name, entries in self.entries.items():
            sessions = entries['sessions'].value()
            rate = entries['rate'].value()
            bonus = entries['bonus'].value()
            
            data[name] = {
                'sessions': sessions,
                'rate': rate,
                'bonus': bonus
            }
        return data

class WhatsAppThread(QThread):
    finished = pyqtSignal(str)
    error = pyqtSignal(str)
    
    def __init__(self, phone, pdf_path, employee_name):
        super().__init__()
        self.phone = phone
        self.pdf_path = pdf_path
        self.employee_name = employee_name
    
    def run(self):
        try:
            # Format phone number for WhatsApp
            if self.phone.startswith('0'):
                phone = '+2' + self.phone[1:]
            elif not self.phone.startswith('+'):
                phone = '+2' + self.phone
            else:
                phone = self.phone
            
            # Send message with file
            message = f"مرحباً {self.employee_name}, إليك تقرير راتبك"
            kit.sendwhats_image(phone, self.pdf_path, message, 10)
            
            self.finished.emit(f"تم إرسال التقرير إلى {self.employee_name}")
        except Exception as e:
            self.error.emit(f"فشل إرسال التقرير إلى {self.employee_name}: {str(e)}")

class EnhancedEmployeeSystem(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("نظام إدارة الموظفين المتكامل")
        self.setGeometry(100, 100, 1600, 1000)
        
        # Initialize data structures
        self.employees = {}
        self.other_employees = {}
        self.users = {"admin": self.hash_password("admin123")}
        self.current_user = None
        self.current_month = datetime.datetime.now().month
        self.current_year = datetime.datetime.now().year
        self.data_file = "employee_data.json"
        
        # Load saved data
        self.load_data()
        
        # Apply modern styling
        self.apply_styles()
        
        # Show login dialog
        if self.authenticate():
            self.setup_ui()
        else:
            sys.exit()
    
    def apply_styles(self):
        self.setStyleSheet("""
            QMainWindow {
                background-color: #f8f9fa;
            }
            QTabWidget::pane {
                border: 2px solid #ddd;
                background-color: white;
                border-radius: 8px;
            }
            QTabWidget::tab-bar {
                alignment: center;
            }
            QTabBar::tab {
                background-color: #e9ecef;
                border: 1px solid #dee2e6;
                padding: 12px 25px;
                margin-right: 3px;
                border-top-left-radius: 8px;
                border-top-right-radius: 8px;
                font-size: 14px;
                font-weight: bold;
            }
            QTabBar::tab:selected {
                background-color: #4CAF50;
                color: white;
            }
            QTabBar::tab:hover {
                background-color: #66BB6A;
                color: white;
            }
            QGroupBox {
                font-weight: bold;
                font-size: 14px;
                border: 2px solid #dee2e6;
                border-radius: 8px;
                margin-top: 15px;
                padding-top: 15px;
                background-color: white;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 15px;
                padding: 0 8px 0 8px;
                color: #2c3e50;
                font-size: 16px;
            }
            QLabel {
                color: #2c3e50;
                font-size: 14px;
                font-weight: bold;
            }
            QLineEdit, QComboBox, QSpinBox, QDoubleSpinBox, QDateEdit {
                padding: 8px;
                border: 2px solid #dee2e6;
                border-radius: 6px;
                font-size: 14px;
                background-color: white;
            }
            QLineEdit:focus, QComboBox:focus, QSpinBox:focus, QDoubleSpinBox:focus, QDateEdit:focus {
                border-color: #4CAF50;
            }
            QPushButton {
                padding: 10px 20px;
                font-size: 14px;
                font-weight: bold;
                border: none;
                border-radius: 6px;
                background-color: #4CAF50;
                color: white;
            }
            QPushButton:hover {
                background-color: #45a049;
            }
            QPushButton:pressed {
                background-color: #3d8b40;
            }
            QPushButton.edit-btn {
                background-color: #2196F3;
            }
            QPushButton.edit-btn:hover {
                background-color: #1976D2;
            }
            QPushButton.delete-btn {
                background-color: #f44336;
            }
            QPushButton.delete-btn:hover {
                background-color: #da190b;
            }
            QPushButton.export-btn {
                background-color: #FF9800;
            }
            QPushButton.export-btn:hover {
                background-color: #F57C00;
            }
            QPushButton.whatsapp-btn {
                background-color: #25D366;
            }
            QPushButton.whatsapp-btn:hover {
                background-color: #128C7E;
            }
            QTableWidget {
                gridline-color: #dee2e6;
                background-color: white;
                selection-background-color: #e3f2fd;
                font-size: 14px;
                alternate-background-color: #f8f9fa;
            }
            QTableWidget::item {
                padding: 8px;
                border: 1px solid #dee2e6;
            }
            QHeaderView::section {
                background-color: #4CAF50;
                color: white;
                padding: 12px;
                border: 1px solid #388E3C;
                font-weight: bold;
                font-size: 14px;
            }
            QTextEdit {
                background-color: white;
                border: 2px solid #dee2e6;
                border-radius: 6px;
                font-family: 'Courier New', monospace;
                font-size: 12px;
                padding: 10px;
            }
        """)
    
    def hash_password(self, password):
        return hashlib.sha256(password.encode()).hexdigest()
    
    def authenticate(self):
        login_dialog = LoginDialog()
        if login_dialog.exec_() == QDialog.Accepted:
            username, password = login_dialog.get_credentials()
            if username in self.users and self.users[username] == self.hash_password(password):
                self.current_user = username
                return True
            else:
                QMessageBox.critical(self, "خطأ", "اسم المستخدم أو كلمة المرور غير صحيحة")
                return False
        return False
    
    def save_data(self):
        """حفظ جميع البيانات في ملف JSON"""
        data = {
            'employees': self.employees,
            'other_employees': self.other_employees,
            'users': self.users
        }
        try:
            with open(self.data_file, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=4)
        except Exception as e:
            QMessageBox.critical(self, "خطأ", f"فشل حفظ البيانات: {str(e)}")

    def load_data(self):
        """تحميل البيانات من ملف JSON"""
        if os.path.exists(self.data_file):
            try:
                with open(self.data_file, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                    self.employees = data.get('employees', {})
                    self.other_employees = data.get('other_employees', {})
                    self.users = data.get('users', {"admin": self.hash_password("admin123")})
            except Exception as e:
                QMessageBox.critical(self, "خطأ", f"فشل تحميل البيانات: {str(e)}")
    
    def setup_ui(self):
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        
        layout = QVBoxLayout()
        central_widget.setLayout(layout)
        
        # Create tab widget
        self.tab_widget = QTabWidget()
        layout.addWidget(self.tab_widget)
        
        # Create tabs
        self.create_employee_tab()
        self.create_attendance_tab()
        self.create_bonus_tab()
        self.create_advance_tab()
        self.create_reports_tab()
        
        # Load initial data
        self.update_employee_lists()
        
        self.show()
    
    def create_employee_tab(self):
        tab = QWidget()
        self.tab_widget.addTab(tab, "إدارة الموظفين")
        
        layout = QGridLayout()
        tab.setLayout(layout)
        
        # Excel Import Group
        import_group = QGroupBox("استيراد من إكسل")
        import_layout = QVBoxLayout()
        
        import_btn = QPushButton("رفع ملف إكسل للموظفين")
        import_btn.setProperty("class", "export-btn")
        import_btn.clicked.connect(self.import_employees_excel)
        import_layout.addWidget(import_btn)
        
        info_label = QLabel("ملف الإكسل يجب أن يحتوي على: الاسم، النوع، سعر الحصة/الراتب، رقم التليفون")
        info_label.setStyleSheet("font-size: 12px; color: #666; font-weight: normal;")
        import_layout.addWidget(info_label)
        
        import_group.setLayout(import_layout)
        layout.addWidget(import_group, 0, 0, 1, 2)
        
        # Regular Employees Group
        reg_group = QGroupBox("موظفين بحصص")
        reg_layout = QFormLayout()
        
        self.reg_name = QLineEdit()
        self.reg_name.setPlaceholderText("أدخل اسم الموظف")
        reg_layout.addRow("الاسم:", self.reg_name)
        
        self.reg_phone = QLineEdit()
        self.reg_phone.setPlaceholderText("أدخل رقم التليفون")
        reg_layout.addRow("رقم التليفون:", self.reg_phone)
        
        self.reg_rate = QDoubleSpinBox()
        self.reg_rate.setMaximum(9999.99)
        self.reg_rate.setDecimals(2)
        reg_layout.addRow("سعر الحصة الأساسي:", self.reg_rate)
        
        btn_layout = QHBoxLayout()
        save_btn = QPushButton("حفظ البيانات")
        save_btn.clicked.connect(self.save_regular_employee)
        btn_layout.addWidget(save_btn)
        
        delete_btn = QPushButton("حذف الموظف")
        delete_btn.setProperty("class", "delete-btn")
        delete_btn.clicked.connect(self.delete_regular_employee)
        btn_layout.addWidget(delete_btn)
        
        reg_layout.addRow(btn_layout)
        reg_group.setLayout(reg_layout)
        layout.addWidget(reg_group, 1, 0)
        
        # Other Employees Group
        other_group = QGroupBox("موظفين براتب ثابت")
        other_layout = QFormLayout()
        
        self.other_name = QLineEdit()
        self.other_name.setPlaceholderText("أدخل اسم الموظف")
        other_layout.addRow("الاسم:", self.other_name)
        
        self.other_phone = QLineEdit()
        self.other_phone.setPlaceholderText("أدخل رقم التليفون")
        other_layout.addRow("رقم التليفون:", self.other_phone)
        
        self.other_salary = QDoubleSpinBox()
        self.other_salary.setMaximum(99999.99)
        self.other_salary.setDecimals(2)
        other_layout.addRow("الراتب الأساسي:", self.other_salary)
        
        self.other_month = QComboBox()
        self.other_month.addItems([str(i) for i in range(1, 13)])
        self.other_month.setCurrentIndex(self.current_month - 1)
        other_layout.addRow("الشهر:", self.other_month)
        
        self.other_year = QComboBox()
        self.other_year.addItems([str(i) for i in range(2020, 2031)])
        self.other_year.setCurrentText(str(datetime.datetime.now().year))
        other_layout.addRow("السنة:", self.other_year)
        
        self.other_monthly_salary = QDoubleSpinBox()
        self.other_monthly_salary.setMaximum(99999.99)
        self.other_monthly_salary.setDecimals(2)
        other_layout.addRow("الراتب الشهري:", self.other_monthly_salary)
        
        btn_layout = QHBoxLayout()
        save_btn = QPushButton("حفظ البيانات")
        save_btn.clicked.connect(self.save_other_employee)
        btn_layout.addWidget(save_btn)
        
        delete_btn = QPushButton("حذف الموظف")
        delete_btn.setProperty("class", "delete-btn")
        delete_btn.clicked.connect(self.delete_other_employee)
        btn_layout.addWidget(delete_btn)
        
        update_btn = QPushButton("تحديث الراتب")
        update_btn.setProperty("class", "edit-btn")
        update_btn.clicked.connect(self.update_salary)
        btn_layout.addWidget(update_btn)
        
        other_layout.addRow(btn_layout)
        other_group.setLayout(other_layout)
        layout.addWidget(other_group, 1, 1)
        
        # Employee List with Excel-like appearance
        list_group = QGroupBox("سجل الموظفين")
        list_layout = QVBoxLayout()
        
        self.employee_table = QTableWidget()
        self.employee_table.setColumnCount(5)
        self.employee_table.setHorizontalHeaderLabels(["الاسم", "النوع", "سعر الحصة/الراتب", "رقم التليفون", "العمليات"])
        
        # Set Excel-like properties
        self.employee_table.horizontalHeader().setStretchLastSection(True)
        self.employee_table.setAlternatingRowColors(True)
        self.employee_table.setGridStyle(Qt.SolidLine)
        self.employee_table.setSortingEnabled(True)
        
        self.employee_table.cellClicked.connect(self.handle_employee_cell_click)
        
        list_layout.addWidget(self.employee_table)
        list_group.setLayout(list_layout)
        layout.addWidget(list_group, 2, 0, 1, 2)
    
    def create_attendance_tab(self):
        tab = QWidget()
        self.tab_widget.addTab(tab, "تسجيل الحضور")
        
        layout = QGridLayout()
        tab.setLayout(layout)
        
        # Attendance Entry Group
        entry_group = QGroupBox("تسجيل يومي")
        entry_layout = QFormLayout()
        
        self.att_date = QDateEdit()
        self.att_date.setDate(QDate.currentDate())
        self.att_date.setCalendarPopup(True)
        self.att_date.dateChanged.connect(self.update_day_name)
        entry_layout.addRow("التاريخ:", self.att_date)
        
        self.day_name = QLabel()
        self.update_day_name()
        entry_layout.addRow("اليوم:", self.day_name)
        
        btn_layout = QHBoxLayout()
        
        reset_btn = QPushButton("إعادة تعيين")
        reset_btn.setProperty("class", "edit-btn")
        reset_btn.clicked.connect(self.reset_attendance_date)
        btn_layout.addWidget(reset_btn)
        
        daily_btn = QPushButton("تسجيل حضور لليوم")
        daily_btn.clicked.connect(self.open_daily_attendance_window)
        btn_layout.addWidget(daily_btn)
        
        edit_btn = QPushButton("تعديل حضور")
        edit_btn.setProperty("class", "edit-btn")
        edit_btn.clicked.connect(self.edit_attendance)
        btn_layout.addWidget(edit_btn)
        
        entry_layout.addRow(btn_layout)
        entry_group.setLayout(entry_layout)
        layout.addWidget(entry_group, 0, 0)
        
        # Filter Group with date range
        filter_group = QGroupBox("تصفية حسب الفترة")
        filter_layout = QFormLayout()
        
        # Date range filter
        date_range_layout = QHBoxLayout()
        
        self.att_from_date = QDateEdit()
        self.att_from_date.setCalendarPopup(True)
        # Set default to start of current month
        current_date = QDate.currentDate()
        start_of_month = QDate(current_date.year(), current_date.month(), 1)
        self.att_from_date.setDate(start_of_month)
        date_range_layout.addWidget(QLabel("من:"))
        date_range_layout.addWidget(self.att_from_date)
        
        self.att_to_date = QDateEdit()
        self.att_to_date.setCalendarPopup(True)
        self.att_to_date.setDate(current_date)
        date_range_layout.addWidget(QLabel("إلى:"))
        date_range_layout.addWidget(self.att_to_date)
        
        filter_layout.addRow("الفترة:", date_range_layout)
        
        # Month/Year quick selection
        month_layout = QHBoxLayout()
        self.filter_month = QComboBox()
        self.filter_month.addItems([str(i) for i in range(1, 13)])
        self.filter_month.setCurrentIndex(self.current_month - 1)
        month_layout.addWidget(self.filter_month)
        
        self.filter_year = QComboBox()
        self.filter_year.addItems([str(i) for i in range(2020, 2031)])
        self.filter_year.setCurrentText(str(datetime.datetime.now().year))
        month_layout.addWidget(self.filter_year)
        
        set_month_btn = QPushButton("تعيين الشهر")
        set_month_btn.setProperty("class", "edit-btn")
        set_month_btn.clicked.connect(self.set_attendance_month_dates)
        month_layout.addWidget(set_month_btn)
        
        filter_layout.addRow("شهر/سنة:", month_layout)
        
        filter_btn_layout = QHBoxLayout()
        
        filter_btn = QPushButton("تصفية")
        filter_btn.clicked.connect(self.filter_attendance_by_date_range)
        filter_btn_layout.addWidget(filter_btn)
        
        reset_filter_btn = QPushButton("إعادة تعيين")
        reset_filter_btn.setProperty("class", "edit-btn")
        reset_filter_btn.clicked.connect(self.reset_attendance_filter)
        filter_btn_layout.addWidget(reset_filter_btn)
        
        filter_layout.addRow(filter_btn_layout)
        filter_group.setLayout(filter_layout)
        layout.addWidget(filter_group, 0, 1)
        
        # Attendance List with Excel-like appearance
        list_group = QGroupBox("سجل الحضور")
        list_layout = QVBoxLayout()
        
        self.attendance_table = QTableWidget()
        self.attendance_table.setColumnCount(7)
        self.attendance_table.setHorizontalHeaderLabels([
            "الموظف", "التاريخ", "اليوم", "الحصص", "البونص اليومي", "تعديل", "حذف"
        ])
        
        # Set Excel-like properties
        self.attendance_table.horizontalHeader().setStretchLastSection(True)
        self.attendance_table.setAlternatingRowColors(True)
        self.attendance_table.setGridStyle(Qt.SolidLine)
        self.attendance_table.setSortingEnabled(True)
        
        self.attendance_table.cellClicked.connect(self.handle_attendance_cell_click)
        
        list_layout.addWidget(self.attendance_table)
        list_group.setLayout(list_layout)
        layout.addWidget(list_group, 1, 0, 1, 2)
    
    def create_bonus_tab(self):
        tab = QWidget()
        self.tab_widget.addTab(tab, "المكافآت والخصومات")
        
        layout = QGridLayout()
        tab.setLayout(layout)
        
        # Bonus Group
        bonus_group = QGroupBox("تسجيل مكافآت الأداء")
        bonus_layout = QFormLayout()
        
        self.bonus_employee = QComboBox()
        bonus_layout.addRow("الموظف:", self.bonus_employee)
        
        self.bonus_date = QDateEdit()
        self.bonus_date.setDate(QDate.currentDate())
        self.bonus_date.setCalendarPopup(True)
        bonus_layout.addRow("التاريخ:", self.bonus_date)
        
        self.performance_bonus_sessions = QSpinBox()
        self.performance_bonus_sessions.setMaximum(999)
        bonus_layout.addRow("عدد حصص الأداء:", self.performance_bonus_sessions)
        
        self.current_month_rate = QDoubleSpinBox()
        self.current_month_rate.setMaximum(9999.99)
        self.current_month_rate.setDecimals(2)
        bonus_layout.addRow("سعر الحصة:", self.current_month_rate)
        
        self.monthly_bonus = QDoubleSpinBox()
        self.monthly_bonus.setMaximum(9999.99)
        self.monthly_bonus.setDecimals(2)
        bonus_layout.addRow("البونص الشهري:", self.monthly_bonus)
        
        bonus_btn_layout = QHBoxLayout()
        
        save_bonus_btn = QPushButton("حفظ المكافآت")
        save_bonus_btn.clicked.connect(self.save_bonus)
        bonus_btn_layout.addWidget(save_bonus_btn)
        
        delete_bonus_btn = QPushButton("حذف المكافآت")
        delete_bonus_btn.setProperty("class", "delete-btn")
        delete_bonus_btn.clicked.connect(self.delete_bonus)
        bonus_btn_layout.addWidget(delete_bonus_btn)
        
        show_bonus_btn = QPushButton("عرض سجل المكافآت")
        show_bonus_btn.clicked.connect(self.show_bonus_history)
        bonus_btn_layout.addWidget(show_bonus_btn)
        
        collective_btn = QPushButton("تسجيل جماعي")
        collective_btn.clicked.connect(self.open_collective_bonus_window)
        bonus_btn_layout.addWidget(collective_btn)
        
        bonus_layout.addRow(bonus_btn_layout)
        bonus_group.setLayout(bonus_layout)
        layout.addWidget(bonus_group, 0, 0)
        
        # Deductions Group
        ded_group = QGroupBox("تسجيل الخصومات")
        ded_layout = QFormLayout()
        
        self.ded_employee = QComboBox()
        ded_layout.addRow("الموظف:", self.ded_employee)
        
        self.ded_date = QDateEdit()
        self.ded_date.setDate(QDate.currentDate())
        self.ded_date.setCalendarPopup(True)
        ded_layout.addRow("التاريخ:", self.ded_date)
        
        self.ded_amount = QDoubleSpinBox()
        self.ded_amount.setMaximum(9999.99)
        self.ded_amount.setDecimals(2)
        ded_layout.addRow("قيمة الخصم:", self.ded_amount)
        
        self.ded_reason = QLineEdit()
        self.ded_reason.setPlaceholderText("أدخل سبب الخصم")
        ded_layout.addRow("السبب:", self.ded_reason)
        
        ded_btn_layout = QHBoxLayout()
        
        save_ded_btn = QPushButton("حفظ الخصم")
        save_ded_btn.clicked.connect(self.save_deduction)
        ded_btn_layout.addWidget(save_ded_btn)
        
        delete_ded_btn = QPushButton("حذف الخصم")
        delete_ded_btn.setProperty("class", "delete-btn")
        delete_ded_btn.clicked.connect(self.delete_deduction)
        ded_btn_layout.addWidget(delete_ded_btn)
        
        show_ded_btn = QPushButton("عرض سجل الخصومات")
        show_ded_btn.clicked.connect(self.show_deduction_history)
        ded_btn_layout.addWidget(show_ded_btn)
        
        ded_layout.addRow(ded_btn_layout)
        ded_group.setLayout(ded_layout)
        layout.addWidget(ded_group, 0, 1)
        
        # Bonus List with Excel-like appearance
        list_group = QGroupBox("سجل المكافآت والخصومات")
        list_layout = QVBoxLayout()
        
        self.bonus_table = QTableWidget()
        self.bonus_table.setColumnCount(8)
        self.bonus_table.setHorizontalHeaderLabels([
            "الموظف", "التاريخ", "نوع العملية", "التفاصيل", "القيمة", "السبب", "تعديل", "حذف"
        ])
        
        # Set Excel-like properties
        self.bonus_table.horizontalHeader().setStretchLastSection(True)
        self.bonus_table.setAlternatingRowColors(True)
        self.bonus_table.setGridStyle(Qt.SolidLine)
        self.bonus_table.setSortingEnabled(True)
        
        self.bonus_table.cellClicked.connect(self.handle_bonus_cell_click)
        
        list_layout.addWidget(self.bonus_table)
        list_group.setLayout(list_layout)
        layout.addWidget(list_group, 1, 0, 1, 2)
    
    def create_advance_tab(self):
        tab = QWidget()
        self.tab_widget.addTab(tab, "السلف")
        
        layout = QGridLayout()
        tab.setLayout(layout)
        
        # Advance Entry Group
        entry_group = QGroupBox("تسجيل سلفة")
        entry_layout = QFormLayout()
        
        self.adv_employee = QComboBox()
        entry_layout.addRow("الموظف:", self.adv_employee)
        
        self.adv_date = QDateEdit()
        self.adv_date.setDate(QDate.currentDate())
        self.adv_date.setCalendarPopup(True)
        entry_layout.addRow("التاريخ:", self.adv_date)
        
        self.adv_amount = QDoubleSpinBox()
        self.adv_amount.setMaximum(99999.99)
        self.adv_amount.setDecimals(2)
        entry_layout.addRow("المبلغ:", self.adv_amount)
        
        self.adv_due_month = QComboBox()
        self.adv_due_month.addItems([str(i) for i in range(1, 13)])
        self.adv_due_month.setCurrentIndex(self.current_month - 1)
        entry_layout.addRow("الشهر المستحق:", self.adv_due_month)
        
        self.adv_due_year = QComboBox()
        self.adv_due_year.addItems([str(i) for i in range(2020, 2031)])
        self.adv_due_year.setCurrentText(str(datetime.datetime.now().year))
        entry_layout.addRow("السنة المستحقة:", self.adv_due_year)
        
        adv_btn_layout = QHBoxLayout()
        
        save_adv_btn = QPushButton("حفظ السلفة")
        save_adv_btn.clicked.connect(self.save_advance)
        adv_btn_layout.addWidget(save_adv_btn)
        
        delete_adv_btn = QPushButton("حذف السلفة")
        delete_adv_btn.setProperty("class", "delete-btn")
        delete_adv_btn.clicked.connect(self.delete_advance)
        adv_btn_layout.addWidget(delete_adv_btn)
        
        entry_layout.addRow(adv_btn_layout)
        entry_group.setLayout(entry_layout)
        layout.addWidget(entry_group, 0, 0)
        
        # Advance List with Excel-like appearance
        list_group = QGroupBox("سجل السلف")
        list_layout = QVBoxLayout()
        
        self.advance_table = QTableWidget()
        self.advance_table.setColumnCount(6)
        self.advance_table.setHorizontalHeaderLabels([
            "الموظف", "التاريخ", "المبلغ", "الشهر المستحق", "السنة المستحقة", "حذف"
        ])
        
        # Set Excel-like properties
        self.advance_table.horizontalHeader().setStretchLastSection(True)
        self.advance_table.setAlternatingRowColors(True)
        self.advance_table.setGridStyle(Qt.SolidLine)
        self.advance_table.setSortingEnabled(True)
        
        self.advance_table.cellClicked.connect(self.handle_advance_cell_click)
        
        list_layout.addWidget(self.advance_table)
        list_group.setLayout(list_layout)
        layout.addWidget(list_group, 1, 0, 1, 2)
    
    def create_reports_tab(self):
        tab = QWidget()
        self.tab_widget.addTab(tab, "التقارير")
        
        layout = QGridLayout()
        tab.setLayout(layout)
        
        # Report Controls Group
        controls_group = QGroupBox("إعداد التقرير")
        controls_layout = QFormLayout()
        
        # Date range
        date_layout = QHBoxLayout()
        self.report_from_date = QDateEdit()
        self.report_from_date.setCalendarPopup(True)
        self.report_from_date.setSpecialValueText("غير محدد")
        date_layout.addWidget(QLabel("من تاريخ:"))
        date_layout.addWidget(self.report_from_date)
        
        self.report_to_date = QDateEdit()
        self.report_to_date.setCalendarPopup(True)
        self.report_to_date.setSpecialValueText("غير محدد")
        date_layout.addWidget(QLabel("إلى تاريخ:"))
        date_layout.addWidget(self.report_to_date)
        
        reset_dates_btn = QPushButton("إعادة تعيين")
        reset_dates_btn.setProperty("class", "edit-btn")
        reset_dates_btn.clicked.connect(self.reset_report_dates)
        date_layout.addWidget(reset_dates_btn)
        
        controls_layout.addRow(date_layout)
        
        self.report_employee = QComboBox()
        controls_layout.addRow("الموظف:", self.report_employee)
        
        # Month and year
        month_layout = QHBoxLayout()
        self.report_month = QComboBox()
        self.report_month.addItems([str(i) for i in range(1, 13)])
        self.report_month.setCurrentIndex(self.current_month - 1)
        month_layout.addWidget(self.report_month)
        
        self.report_year = QComboBox()
        self.report_year.addItems([str(i) for i in range(2020, 2031)])
        self.report_year.setCurrentText(str(datetime.datetime.now().year))
        month_layout.addWidget(self.report_year)
        
        set_month_btn = QPushButton("تعيين تواريخ الشهر")
        set_month_btn.setProperty("class", "edit-btn")
        set_month_btn.clicked.connect(self.set_month_dates)
        month_layout.addWidget(set_month_btn)
        
        controls_layout.addRow("الشهر/السنة:", month_layout)
        
        # Report buttons
        btn_layout = QHBoxLayout()
        
        general_report_btn = QPushButton("عرض التقرير")
        general_report_btn.clicked.connect(self.generate_report)
        btn_layout.addWidget(general_report_btn)
        
        employee_report_btn = QPushButton("عرض تقرير الموظف")
        employee_report_btn.clicked.connect(self.generate_employee_report)
        btn_layout.addWidget(employee_report_btn)
        
        attendance_report_btn = QPushButton("عرض تقرير الحضور")
        attendance_report_btn.clicked.connect(self.generate_attendance_report)
        btn_layout.addWidget(attendance_report_btn)
        
        controls_layout.addRow(btn_layout)
        
        # Export buttons
        export_layout = QHBoxLayout()
        
        excel_btn = QPushButton("تصدير لإكسل")
        excel_btn.clicked.connect(self.export_to_excel)
        export_layout.addWidget(excel_btn)
        
        word_btn = QPushButton("تصدير لوورد (موظف واحد)")
        word_btn.setProperty("class", "export-btn")
        word_btn.clicked.connect(self.export_to_word)
        export_layout.addWidget(word_btn)
        
        word_all_btn = QPushButton("تصدير وورد (جميع الموظفين)")
        word_all_btn.setProperty("class", "export-btn")
        word_all_btn.clicked.connect(self.export_all_to_word)
        export_layout.addWidget(word_all_btn)
        
        whatsapp_btn = QPushButton("إرسال واتساب (جميع الموظفين)")
        whatsapp_btn.setProperty("class", "whatsapp-btn")
        whatsapp_btn.clicked.connect(self.send_reports_whatsapp)
        export_layout.addWidget(whatsapp_btn)
        
        controls_layout.addRow(export_layout)
        
        controls_group.setLayout(controls_layout)
        layout.addWidget(controls_group, 0, 0)
        
        # Report Display
        display_group = QGroupBox("تقرير الرواتب")
        display_layout = QVBoxLayout()
        
        self.report_text = QTextEdit()
        self.report_text.setReadOnly(True)
        self.report_text.setFont(QFont("Courier New", 12))
        display_layout.addWidget(self.report_text)
        
        display_group.setLayout(display_layout)
        layout.addWidget(display_group, 1, 0)
    
    # Employee Management Methods
    def import_employees_excel(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self, "اختر ملف إكسل للموظفين", "",
            "Excel files (*.xlsx *.xls);;All files (*.*)"
        )
        
        if file_path:
            try:
                df = pd.read_excel(file_path)
                
                # Expected columns: الاسم، النوع، سعر الحصة/الراتب، رقم التليفون
                required_cols = ['الاسم', 'النوع', 'سعر الحصة/الراتب', 'رقم التليفون']
                
                # Check if all required columns exist
                if not all(col in df.columns for col in required_cols):
                    QMessageBox.warning(self, "خطأ", 
                                      f"ملف الإكسل يجب أن يحتوي على الأعمدة التالية:\n{', '.join(required_cols)}")
                    return
                
                # Import data
                imported_count = 0
                for _, row in df.iterrows():
                    name = str(row['الاسم']).strip()
                    emp_type = str(row['النوع']).strip()
                    value = float(row['سعر الحصة/الراتب']) if pd.notna(row['سعر الحصة/الراتب']) else 0
                    phone = str(row['رقم التليفون']).strip() if pd.notna(row['رقم التليفون']) else ''
                    
                    if not name or value <= 0:
                        continue
                    
                    if name in self.employees or name in self.other_employees:
                        continue  # Skip existing employees
                    
                    if emp_type == 'بحصص':
                        self.employees[name] = {
                            'current_rate': value,
                            'phone': phone,
                            'attendance': {},
                            'performance_bonus': {},
                            'monthly_bonuses': {},
                            'deductions': {},
                            'advances': {},
                            'advance_due_dates': {},
                            'monthly_rates': {}
                        }
                        imported_count += 1
                    elif emp_type == 'راتب ثابت':
                        self.other_employees[name] = {
                            'monthly_salary': value,
                            'phone': phone,
                            'monthly_salaries': {},
                            'monthly_bonuses': {},
                            'deductions': {},
                            'advances': {},
                            'advance_due_dates': {}
                        }
                        imported_count += 1
                
                self.update_employee_lists()
                self.save_data()
                QMessageBox.information(self, "تم", f"تم استيراد بيانات {imported_count} موظف من ملف الإكسل")
                
            except Exception as e:
                QMessageBox.critical(self, "خطأ", f"فشل في قراءة ملف الإكسل: {str(e)}")
    
    def save_regular_employee(self):
        name = self.reg_name.text().strip()
        rate = self.reg_rate.value()
        phone = self.reg_phone.text().strip()
        
        if not name or rate <= 0:
            QMessageBox.warning(self, "خطأ", "الاسم وسعر الحصة مطلوبان")
            return
        
        if name in self.employees or name in self.other_employees:
            QMessageBox.warning(self, "خطأ", "اسم الموظف موجود بالفعل")
            return
        
        self.employees[name] = {
            'current_rate': rate,
            'phone': phone,
            'attendance': {},
            'performance_bonus': {},
            'monthly_bonuses': {},
            'deductions': {},
            'advances': {},
            'advance_due_dates': {},
            'monthly_rates': {}
        }
        
        self.update_employee_lists()
        self.save_data()
        QMessageBox.information(self, "تم", f"تم حفظ بيانات الموظف {name}")
        self.clear_regular_employee_fields()
    
    def delete_regular_employee(self):
        name = self.reg_name.text().strip()
        
        if not name:
            QMessageBox.warning(self, "خطأ", "الرجاء إدخال اسم الموظف")
            return
        
        if name not in self.employees:
            QMessageBox.warning(self, "خطأ", "الموظف غير موجود")
            return
        
        reply = QMessageBox.question(self, "تأكيد", f"هل أنت متأكد من حذف الموظف {name}؟")
        if reply == QMessageBox.Yes:
            del self.employees[name]
            self.update_employee_lists()
            self.save_data()
            QMessageBox.information(self, "تم", f"تم حذف الموظف {name}")
            self.clear_regular_employee_fields()
    
    def clear_regular_employee_fields(self):
        self.reg_name.clear()
        self.reg_rate.setValue(0)
        self.reg_phone.clear()
    
    def save_other_employee(self):
        name = self.other_name.text().strip()
        salary = self.other_salary.value()
        phone = self.other_phone.text().strip()
        
        if not name or salary <= 0:
            QMessageBox.warning(self, "خطأ", "الاسم والراتب الأساسي مطلوبان")
            return
        
        if name in self.employees or name in self.other_employees:
            QMessageBox.warning(self, "خطأ", "اسم الموظف موجود بالفعل")
            return
        
        self.other_employees[name] = {
            'monthly_salary': salary,
            'phone': phone,
            'monthly_salaries': {},
            'monthly_bonuses': {},
            'deductions': {},
            'advances': {},
            'advance_due_dates': {}
        }
        
        self.update_employee_lists()
        self.save_data()
        QMessageBox.information(self, "تم", f"تم حفظ بيانات الموظف {name}")
        self.clear_other_employee_fields()
    
    def update_salary(self):
        name = self.other_name.text().strip()
        month = int(self.other_month.currentText())
        year = int(self.other_year.currentText())
        monthly_salary = self.other_monthly_salary.value()
        
        if not name or monthly_salary <= 0:
            QMessageBox.warning(self, "خطأ", "جميع الحقول مطلوبة")
            return
        
        if name not in self.other_employees:
            QMessageBox.warning(self, "خطأ", "الموظف غير موجود")
            return
        
        month_year = f"{month}_{year}"
        
        if 'monthly_salaries' not in self.other_employees[name]:
            self.other_employees[name]['monthly_salaries'] = {}
        
        self.other_employees[name]['monthly_salaries'][month_year] = monthly_salary
        
        self.save_data()
        QMessageBox.information(self, "تم", f"تم تحديث الراتب الشهري لـ {name} لشهر {month}/{year}")
        self.clear_other_employee_fields()
    
    def delete_other_employee(self):
        name = self.other_name.text().strip()
        
        if not name:
            QMessageBox.warning(self, "خطأ", "الرجاء إدخال اسم الموظف")
            return
        
        if name not in self.other_employees:
            QMessageBox.warning(self, "خطأ", "الموظف غير موجود")
            return
        
        reply = QMessageBox.question(self, "تأكيد", f"هل أنت متأكد من حذف الموظف {name}؟")
        if reply == QMessageBox.Yes:
            del self.other_employees[name]
            self.update_employee_lists()
            self.save_data()
            QMessageBox.information(self, "تم", f"تم حذف الموظف {name}")
            self.clear_other_employee_fields()
    
    def clear_other_employee_fields(self):
        self.other_name.clear()
        self.other_salary.setValue(0)
        self.other_phone.clear()
        self.other_monthly_salary.setValue(0)
    
    def edit_employee_data(self, name):
        """فتح نافذة تعديل بيانات الموظف"""
        if name in self.employees:
            dialog = EditEmployeeDialog(name, self.employees[name], is_regular=True)
            if dialog.exec_() == QDialog.Accepted:
                data = dialog.get_data()
                old_name = name
                new_name = data['name']
                
                # If name changed, update the key
                if old_name != new_name:
                    if new_name in self.employees or new_name in self.other_employees:
                        QMessageBox.warning(self, "خطأ", "اسم الموظف الجديد موجود بالفعل")
                        return
                    
                    # Move data to new key
                    self.employees[new_name] = self.employees[old_name]
                    del self.employees[old_name]
                    name = new_name
                
                # Update data
                self.employees[name]['current_rate'] = data['rate']
                self.employees[name]['phone'] = data['phone']
                
                self.update_employee_lists()
                self.save_data()
                QMessageBox.information(self, "تم", f"تم تحديث بيانات الموظف {name}")
        
        elif name in self.other_employees:
            dialog = EditEmployeeDialog(name, self.other_employees[name], is_regular=False)
            if dialog.exec_() == QDialog.Accepted:
                data = dialog.get_data()
                old_name = name
                new_name = data['name']
                
                # If name changed, update the key
                if old_name != new_name:
                    if new_name in self.employees or new_name in self.other_employees:
                        QMessageBox.warning(self, "خطأ", "اسم الموظف الجديد موجود بالفعل")
                        return
                    
                    # Move data to new key
                    self.other_employees[new_name] = self.other_employees[old_name]
                    del self.other_employees[old_name]
                    name = new_name
                
                # Update data
                self.other_employees[name]['monthly_salary'] = data['salary']
                self.other_employees[name]['phone'] = data['phone']
                
                self.update_employee_lists()
                self.save_data()
                QMessageBox.information(self, "تم", f"تم تحديث بيانات الموظف {name}")
    
    def handle_employee_cell_click(self, row, column):
        name = self.employee_table.item(row, 0).text()
        
        if column == 4:  # Operations column
            # Create context menu for operations
            reply = QMessageBox.question(self, "العمليات", 
                                       f"اختر العملية للموظف {name}:\n\nYes = تعديل\nNo = حذف\nCancel = إلغاء",
                                       QMessageBox.Yes | QMessageBox.No | QMessageBox.Cancel)
            
            if reply == QMessageBox.Yes:
                # Edit employee
                self.edit_employee_data(name)
            elif reply == QMessageBox.No:
                # Delete employee
                reply = QMessageBox.question(self, "تأكيد", f"هل أنت متأكد من حذف الموظف {name}؟")
                if reply == QMessageBox.Yes:
                    if name in self.employees:
                        del self.employees[name]
                    elif name in self.other_employees:
                        del self.other_employees[name]
                    
                    self.update_employee_lists()
                    self.save_data()
                    QMessageBox.information(self, "تم", f"تم حذف الموظف {name}")
    
    # Attendance Methods
    def set_attendance_month_dates(self):
        """تعيين تواريخ الشهر للتصفية"""
        month = int(self.filter_month.currentText())
        year = int(self.filter_year.currentText())
        
        from_date = datetime.datetime(year, month, 1)
        to_date = datetime.datetime(year, month, 1) + datetime.timedelta(days=32)
        to_date = to_date.replace(day=1) - datetime.timedelta(days=1)
        
        self.att_from_date.setDate(QDate(from_date.year, from_date.month, from_date.day))
        self.att_to_date.setDate(QDate(to_date.year, to_date.month, to_date.day))
    
    def reset_attendance_date(self):
        self.att_date.setDate(QDate.currentDate())
        self.update_day_name()
    
    def update_day_name(self):
        date = self.att_date.date().toPyDate()
        days = ["الاثنين", "الثلاثاء", "الأربعاء", "الخميس", "الجمعة", "السبت", "الأحد"]
        day_index = date.weekday()
        self.day_name.setText(days[day_index])
    
    def open_daily_attendance_window(self, edit_mode=False):
        date_str = self.att_date.date().toString("yyyy-MM-dd")
        
        if not self.employees:
            QMessageBox.warning(self, "خطأ", "لا يوجد موظفين بحصص مسجلين")
            return
        
        existing_data = {}
        if edit_mode:
            for name, data in self.employees.items():
                if 'attendance' in data and date_str in data['attendance']:
                    existing_data[name] = data['attendance'][date_str]
        
        dialog = DailyAttendanceDialog(self.employees, date_str, edit_mode, existing_data)
        if dialog.exec_() == QDialog.Accepted:
            attendance_data = dialog.get_attendance_data()
            
            for name, data in attendance_data.items():
                if name in self.employees:
                    if 'attendance' not in self.employees[name]:
                        self.employees[name]['attendance'] = {}
                    self.employees[name]['attendance'][date_str] = data
            
            # Remove entries with 0 sessions
            for name in self.employees:
                if name not in attendance_data and 'attendance' in self.employees[name]:
                    if date_str in self.employees[name]['attendance']:
                        del self.employees[name]['attendance'][date_str]
            
            self.save_data()
            self.update_employee_lists()
            message = "تم تعديل سجل الحضور" if edit_mode else "تم تسجيل حضور لليوم"
            QMessageBox.information(self, "تم", f"{message} {date_str}")
    
    def edit_attendance(self):
        current_row = self.attendance_table.currentRow()
        if current_row < 0:
            QMessageBox.warning(self, "خطأ", "الرجاء تحديد سجل حضور لتعديله")
            return
        
        date_str = self.attendance_table.item(current_row, 1).text()
        date = QDate.fromString(date_str, "yyyy-MM-dd")
        self.att_date.setDate(date)
        self.open_daily_attendance_window(edit_mode=True)
    
    def filter_attendance_by_date_range(self):
        """تصفية الحضور حسب النطاق الزمني المحدد"""
        from_date = self.att_from_date.date().toPyDate()
        to_date = self.att_to_date.date().toPyDate()
        
        if from_date > to_date:
            QMessageBox.warning(self, "خطأ", "تاريخ البداية يجب أن يكون قبل تاريخ النهاية")
            return
        
        self.attendance_table.setRowCount(0)
        
        sorted_employees = sorted(self.employees.items(), key=lambda x: x[0])
        
        for name, data in sorted_employees:
            sorted_attendance = sorted(data.get('attendance', {}).items(), key=lambda x: x[0])
            
            for date, record in sorted_attendance:
                date_obj = datetime.datetime.strptime(date, "%Y-%m-%d").date()
                
                if date_obj < from_date or date_obj > to_date:
                    continue
                
                day_name = ["الاثنين", "الثلاثاء", "الأربعاء", "الخميس", "الجمعة", "السبت", "الأحد"][date_obj.weekday()]
                
                row_position = self.attendance_table.rowCount()
                self.attendance_table.insertRow(row_position)
                
                self.attendance_table.setItem(row_position, 0, QTableWidgetItem(name))
                self.attendance_table.setItem(row_position, 1, QTableWidgetItem(date))
                self.attendance_table.setItem(row_position, 2, QTableWidgetItem(day_name))
                self.attendance_table.setItem(row_position, 3, QTableWidgetItem(str(record.get('sessions', 0))))
                self.attendance_table.setItem(row_position, 4, QTableWidgetItem(f"{record.get('daily_bonus', 0):.2f}"))
                self.attendance_table.setItem(row_position, 5, QTableWidgetItem("تعديل"))
                self.attendance_table.setItem(row_position, 6, QTableWidgetItem("حذف"))
    
    def filter_attendance_by_month(self):
        month = int(self.filter_month.currentText())
        year = int(self.filter_year.currentText())
        
        # Set date range to month start and end
        from_date = datetime.date(year, month, 1)
        to_date = datetime.date(year, month, 1) + datetime.timedelta(days=32)
        to_date = to_date.replace(day=1) - datetime.timedelta(days=1)
        
        self.att_from_date.setDate(QDate(from_date.year, from_date.month, from_date.day))
        self.att_to_date.setDate(QDate(to_date.year, to_date.month, to_date.day))
        
        self.filter_attendance_by_date_range()
    
    def reset_attendance_filter(self):
        # Set to current month
        current_date = QDate.currentDate()
        start_of_month = QDate(current_date.year(), current_date.month(), 1)
        self.att_from_date.setDate(start_of_month)
        self.att_to_date.setDate(current_date)
        
        self.filter_month.setCurrentIndex(self.current_month - 1)
        self.filter_year.setCurrentText(str(datetime.datetime.now().year))
        self.filter_attendance_by_date_range()
    
    def handle_attendance_cell_click(self, row, column):
        if column == 6:  # Delete column
            name = self.attendance_table.item(row, 0).text()
            date = self.attendance_table.item(row, 1).text()
            
            if name in self.employees and date in self.employees[name].get('attendance', {}):
                reply = QMessageBox.question(self, "تأكيد", 
                                           f"هل أنت متأكد من حذف تسجيل حضور {name} بتاريخ {date}؟")
                if reply == QMessageBox.Yes:
                    del self.employees[name]['attendance'][date]
                    self.filter_attendance_by_date_range()
                    self.save_data()
                    QMessageBox.information(self, "تم", "تم حذف تسجيل الحضور")
    
    # Bonus and Deduction Methods
    def open_collective_bonus_window(self):
        date_str = self.bonus_date.date().toString("yyyy-MM-dd")
        
        if not self.employees:
            QMessageBox.warning(self, "خطأ", "لا يوجد موظفين بحصص مسجلين")
            return
        
        dialog = CollectiveBonusDialog(self.employees, date_str)
        if dialog.exec_() == QDialog.Accepted:
            bonus_data = dialog.get_bonus_data()
            
            for name, data in bonus_data.items():
                if name not in self.employees:
                    continue
                
                sessions = data['sessions']
                rate = data['rate']
                bonus = data['bonus']
                
                performance_bonus_amount = sessions * rate
                
                if sessions > 0:
                    if 'performance_bonus' not in self.employees[name]:
                        self.employees[name]['performance_bonus'] = {}
                    
                    self.employees[name]['performance_bonus'][date_str] = {
                        'sessions': sessions,
                        'amount': performance_bonus_amount,
                        'rate': rate
                    }
                
                if bonus > 0:
                    if 'monthly_bonuses' not in self.employees[name]:
                        self.employees[name]['monthly_bonuses'] = {}
                    
                    self.employees[name]['monthly_bonuses'][date_str] = bonus
                
                if rate > 0 and rate != self.employees[name].get('current_rate', 0):
                    if 'monthly_rates' not in self.employees[name]:
                        self.employees[name]['monthly_rates'] = {}
                    
                    self.employees[name]['monthly_rates'][date_str] = rate
                    self.employees[name]['current_rate'] = rate
            
            self.save_data()
            self.update_employee_lists()
            QMessageBox.information(self, "تم", f"تم تسجيل المكافآت الجماعية لليوم {date_str}")
    
    def save_bonus(self):
        name = self.bonus_employee.currentText()
        date_str = self.bonus_date.date().toString("yyyy-MM-dd")
        performance_bonus_sessions = self.performance_bonus_sessions.value()
        monthly_bonus = self.monthly_bonus.value()
        current_month_rate = self.current_month_rate.value()
        
        if not name:
            QMessageBox.warning(self, "خطأ", "الموظف مطلوب")
            return
        
        if name not in self.employees:
            QMessageBox.warning(self, "خطأ", "الموظف غير موجود")
            return
        
        performance_bonus_amount = performance_bonus_sessions * current_month_rate
        
        if 'performance_bonus' not in self.employees[name]:
            self.employees[name]['performance_bonus'] = {}
        
        if 'monthly_rates' not in self.employees[name]:
            self.employees[name]['monthly_rates'] = {}
        
        if 'monthly_bonuses' not in self.employees[name]:
            self.employees[name]['monthly_bonuses'] = {}
        
        if performance_bonus_sessions > 0:
            self.employees[name]['performance_bonus'][date_str] = {
                'sessions': performance_bonus_sessions,
                'amount': performance_bonus_amount,
                'rate': current_month_rate
            }
        
        if monthly_bonus > 0:
            self.employees[name]['monthly_bonuses'][date_str] = monthly_bonus
        
        if current_month_rate > 0 and current_month_rate != self.employees[name].get('current_rate', 0):
            self.employees[name]['monthly_rates'][date_str] = current_month_rate
            self.employees[name]['current_rate'] = current_month_rate
        
        self.save_data()
        QMessageBox.information(self, "تم", 
                               f"تم حفظ المكافآت لـ {name}\nبونص الأداء: {performance_bonus_amount:.2f} (عدد الحصص: {performance_bonus_sessions})\nالبونص الشهري: {monthly_bonus:.2f}")
        self.clear_bonus_fields()
        self.update_employee_lists()
    
    def delete_bonus(self):
        name = self.bonus_employee.currentText()
        date_str = self.bonus_date.date().toString("yyyy-MM-dd")
        
        if not name:
            QMessageBox.warning(self, "خطأ", "الرجاء تحديد الموظف")
            return
        
        if name not in self.employees:
            QMessageBox.warning(self, "خطأ", "الموظف غير موجود")
            return
        
        reply = QMessageBox.question(self, "تأكيد", f"هل أنت متأكد من حذف مكافآت {name} بتاريخ {date_str}؟")
        if reply == QMessageBox.Yes:
            if 'performance_bonus' in self.employees[name] and date_str in self.employees[name]['performance_bonus']:
                del self.employees[name]['performance_bonus'][date_str]
            
            if 'monthly_bonuses' in self.employees[name] and date_str in self.employees[name]['monthly_bonuses']:
                del self.employees[name]['monthly_bonuses'][date_str]
            
            self.save_data()
            QMessageBox.information(self, "تم", "تم حذف المكافآت")
            self.clear_bonus_fields()
            self.update_employee_lists()
    
    def show_bonus_history(self):
        name = self.bonus_employee.currentText()
        if not name:
            QMessageBox.warning(self, "خطأ", "الرجاء اختيار موظف")
            return
        
        if name not in self.employees:
            QMessageBox.warning(self, "خطأ", "هذا الموظف ليس من الموظفين بحصص")
            return
        
        self.update_bonus_table()
    
    def save_deduction(self):
        name = self.ded_employee.currentText()
        date_str = self.ded_date.date().toString("yyyy-MM-dd")
        amount = self.ded_amount.value()
        reason = self.ded_reason.text().strip()
        
        if not name or amount <= 0:
            QMessageBox.warning(self, "خطأ", "الموظف وقيمة الخصم مطلوبة")
            return
        
        # Generate unique key for multiple deductions on same date
        deduction_key = f"{date_str}_{datetime.datetime.now().strftime('%H%M%S')}"
        
        if name in self.employees:
            if 'deductions' not in self.employees[name]:
                self.employees[name]['deductions'] = {}
            
            self.employees[name]['deductions'][deduction_key] = {
                'amount': amount,
                'reason': reason,
                'date': date_str
            }
        elif name in self.other_employees:
            if 'deductions' not in self.other_employees[name]:
                self.other_employees[name]['deductions'] = {}
            
            self.other_employees[name]['deductions'][deduction_key] = {
                'amount': amount,
                'reason': reason,
                'date': date_str
            }
        else:
            QMessageBox.warning(self, "خطأ", "الموظف غير موجود")
            return
        
        self.save_data()
        QMessageBox.information(self, "تم", f"تم حفظ الخصم لـ {name} بتاريخ {date_str}")
        self.clear_deduction_fields()
        self.update_employee_lists()
    
    def delete_deduction(self):
        name = self.ded_employee.currentText()
        date_str = self.ded_date.date().toString("yyyy-MM-dd")
        
        if not name:
            QMessageBox.warning(self, "خطأ", "الرجاء تحديد الموظف")
            return
        
        # Find and delete all deductions for this employee on this date
        deleted_count = 0
        
        if name in self.employees:
            deductions_to_delete = []
            for key, ded_data in self.employees[name].get('deductions', {}).items():
                if ded_data.get('date', key) == date_str:
                    deductions_to_delete.append(key)
            
            if deductions_to_delete:
                reply = QMessageBox.question(self, "تأكيد", 
                                           f"تم العثور على {len(deductions_to_delete)} خصم لـ {name} بتاريخ {date_str}\nهل تريد حذف جميع الخصومات؟")
                if reply == QMessageBox.Yes:
                    for key in deductions_to_delete:
                        del self.employees[name]['deductions'][key]
                        deleted_count += 1
        
        elif name in self.other_employees:
            deductions_to_delete = []
            for key, ded_data in self.other_employees[name].get('deductions', {}).items():
                if ded_data.get('date', key) == date_str:
                    deductions_to_delete.append(key)
            
            if deductions_to_delete:
                reply = QMessageBox.question(self, "تأكيد", 
                                           f"تم العثور على {len(deductions_to_delete)} خصم لـ {name} بتاريخ {date_str}\nهل تريد حذف جميع الخصومات؟")
                if reply == QMessageBox.Yes:
                    for key in deductions_to_delete:
                        del self.other_employees[name]['deductions'][key]
                        deleted_count += 1
        
        if deleted_count > 0:
            self.save_data()
            self.update_employee_lists()
            QMessageBox.information(self, "تم", f"تم حذف {deleted_count} خصم")
            self.clear_deduction_fields()
        else:
            QMessageBox.warning(self, "خطأ", "لا توجد خصومات في هذا التاريخ")
    
    def show_deduction_history(self):
        name = self.ded_employee.currentText()
        if not name:
            QMessageBox.warning(self, "خطأ", "الرجاء اختيار موظف")
            return
        
        if name in self.employees:
            deductions = self.employees[name].get('deductions', {})
        elif name in self.other_employees:
            deductions = self.other_employees[name].get('deductions', {})
        else:
            QMessageBox.warning(self, "خطأ", "الموظف غير موجود")
            return
        
        if not deductions:
            QMessageBox.information(self, "السجل", "لا يوجد سجل خصومات لهذا الموظف")
            return
        
        # Update bonus table to show deductions
        self.update_bonus_table()
    
    def clear_bonus_fields(self):
        self.performance_bonus_sessions.setValue(0)
        self.monthly_bonus.setValue(0)
        self.current_month_rate.setValue(0)
    
    def clear_deduction_fields(self):
        self.ded_amount.setValue(0)
        self.ded_reason.clear()
    
    def handle_bonus_cell_click(self, row, column):
        if column == 7:  # Delete column
            name = self.bonus_table.item(row, 0).text()
            date = self.bonus_table.item(row, 1).text()
            operation_type = self.bonus_table.item(row, 2).text()
            
            if name in self.employees:
                if operation_type == "بونص الأداء" and date in self.employees[name].get('performance_bonus', {}):
                    reply = QMessageBox.question(self, "تأكيد", 
                                               f"هل أنت متأكد من حذف مكافأة الأداء لـ {name} بتاريخ {date}؟")
                    if reply == QMessageBox.Yes:
                        del self.employees[name]['performance_bonus'][date]
                        self.update_employee_lists()
                        self.save_data()
                        QMessageBox.information(self, "تم", "تم حذف المكافأة")
                elif operation_type == "البونص الشهري" and date in self.employees[name].get('monthly_bonuses', {}):
                    reply = QMessageBox.question(self, "تأكيد", 
                                               f"هل أنت متأكد من حذف البونص الشهري لـ {name} بتاريخ {date}؟")
                    if reply == QMessageBox.Yes:
                        del self.employees[name]['monthly_bonuses'][date]
                        self.update_employee_lists()
                        self.save_data()
                        QMessageBox.information(self, "تم", "تم حذف المكافأة")
                elif operation_type == "خصم":
                    # Find and delete the specific deduction
                    for key, ded_data in self.employees[name].get('deductions', {}).items():
                        if ded_data.get('date', key) == date:
                            reply = QMessageBox.question(self, "تأكيد", 
                                                       f"هل أنت متأكد من حذف الخصم لـ {name} بتاريخ {date}؟")
                            if reply == QMessageBox.Yes:
                                del self.employees[name]['deductions'][key]
                                self.update_employee_lists()
                                self.save_data()
                                QMessageBox.information(self, "تم", "تم حذف الخصم")
                            break
            
            elif name in self.other_employees and operation_type == "خصم":
                # Find and delete the specific deduction
                for key, ded_data in self.other_employees[name].get('deductions', {}).items():
                    if ded_data.get('date', key) == date:
                        reply = QMessageBox.question(self, "تأكيد", 
                                                   f"هل أنت متأكد من حذف الخصم لـ {name} بتاريخ {date}؟")
                        if reply == QMessageBox.Yes:
                            del self.other_employees[name]['deductions'][key]
                            self.update_employee_lists()
                            self.save_data()
                            QMessageBox.information(self, "تم", "تم حذف الخصم")
                        break
    
    # Advance Methods
    def save_advance(self):
        name = self.adv_employee.currentText()
        date_str = self.adv_date.date().toString("yyyy-MM-dd")
        amount = self.adv_amount.value()
        due_month = int(self.adv_due_month.currentText())
        due_year = int(self.adv_due_year.currentText())
        
        if not name or amount <= 0:
            QMessageBox.warning(self, "خطأ", "جميع الحقول مطلوبة")
            return
        
        if name in self.employees:
            if 'advances' not in self.employees[name]:
                self.employees[name]['advances'] = {}
            if 'advance_due_dates' not in self.employees[name]:
                self.employees[name]['advance_due_dates'] = {}
            
            self.employees[name]['advances'][date_str] = amount
            self.employees[name]['advance_due_dates'][date_str] = {
                'month': due_month,
                'year': due_year
            }
        elif name in self.other_employees:
            if 'advances' not in self.other_employees[name]:
                self.other_employees[name]['advances'] = {}
            if 'advance_due_dates' not in self.other_employees[name]:
                self.other_employees[name]['advance_due_dates'] = {}
            
            self.other_employees[name]['advances'][date_str] = amount
            self.other_employees[name]['advance_due_dates'][date_str] = {
                'month': due_month,
                'year': due_year
            }
        else:
            QMessageBox.warning(self, "خطأ", "الموظف غير موجود")
            return
        
        self.update_employee_lists()
        self.save_data()
        QMessageBox.information(self, "تم", f"تم تسجيل سلفة لـ {name} بتاريخ {date_str}")
        self.clear_advance_fields()
    
    def delete_advance(self):
        name = self.adv_employee.currentText()
        date_str = self.adv_date.date().toString("yyyy-MM-dd")
        
        if not name:
            QMessageBox.warning(self, "خطأ", "الرجاء تحديد الموظف")
            return
        
        if name in self.employees and date_str in self.employees[name].get('advances', {}):
            reply = QMessageBox.question(self, "تأكيد", f"هل أنت متأكد من حذف سلفة {name} بتاريخ {date_str}؟")
            if reply == QMessageBox.Yes:
                del self.employees[name]['advances'][date_str]
                if 'advance_due_dates' in self.employees[name]:
                    del self.employees[name]['advance_due_dates'][date_str]
                self.update_employee_lists()
                self.save_data()
                QMessageBox.information(self, "تم", "تم حذف السلفة")
                self.clear_advance_fields()
        elif name in self.other_employees and date_str in self.other_employees[name].get('advances', {}):
            reply = QMessageBox.question(self, "تأكيد", f"هل أنت متأكد من حذف سلفة {name} بتاريخ {date_str}؟")
            if reply == QMessageBox.Yes:
                del self.other_employees[name]['advances'][date_str]
                if 'advance_due_dates' in self.other_employees[name]:
                    del self.other_employees[name]['advance_due_dates'][date_str]
                self.update_employee_lists()
                self.save_data()
                QMessageBox.information(self, "تم", "تم حذف السلفة")
                self.clear_advance_fields()
        else:
            QMessageBox.warning(self, "خطأ", "السلفة غير موجودة")
    
    def clear_advance_fields(self):
        self.adv_amount.setValue(0)
    
    def handle_advance_cell_click(self, row, column):
        if column == 5:  # Delete column
            name = self.advance_table.item(row, 0).text()
            date = self.advance_table.item(row, 1).text()
            
            if name in self.employees and date in self.employees[name].get('advances', {}):
                reply = QMessageBox.question(self, "تأكيد", f"هل أنت متأكد من حذف سلفة {name} بتاريخ {date}؟")
                if reply == QMessageBox.Yes:
                    del self.employees[name]['advances'][date]
                    if 'advance_due_dates' in self.employees[name]:
                        del self.employees[name]['advance_due_dates'][date]
                    self.update_employee_lists()
                    self.save_data()
                    QMessageBox.information(self, "تم", "تم حذف السلفة")
            elif name in self.other_employees and date in self.other_employees[name].get('advances', {}):
                reply = QMessageBox.question(self, "تأكيد", f"هل أنت متأكد من حذف سلفة {name} بتاريخ {date}؟")
                if reply == QMessageBox.Yes:
                    del self.other_employees[name]['advances'][date]
                    if 'advance_due_dates' in self.other_employees[name]:
                        del self.other_employees[name]['advance_due_dates'][date]
                    self.update_employee_lists()
                    self.save_data()
                    QMessageBox.information(self, "تم", "تم حذف السلفة")
    
    # Report Methods
    def set_month_dates(self):
        month = int(self.report_month.currentText())
        year = int(self.report_year.currentText())
        
        from_date = datetime.datetime(year, month, 1)
        to_date = datetime.datetime(year, month, 1) + datetime.timedelta(days=32)
        to_date = to_date.replace(day=1) - datetime.timedelta(days=1)
        
        self.report_from_date.setDate(QDate(from_date.year, from_date.month, from_date.day))
        self.report_to_date.setDate(QDate(to_date.year, to_date.month, to_date.day))
    
    def reset_report_dates(self):
        self.report_from_date.setDate(QDate())
        self.report_to_date.setDate(QDate())
    
    def calculate_salary_for_period(self, name, from_date=None, to_date=None):
        if name in self.employees:
            employee = self.employees[name]
            total_sessions = 0
            total_daily_bonus = 0
            base_rate = employee.get('current_rate', 0)
            
            # حساب الحضور في الفترة المحددة
            for date, record in employee.get('attendance', {}).items():
                date_obj = datetime.datetime.strptime(date, "%Y-%m-%d")
                if from_date and date_obj < from_date:
                    continue
                if to_date and date_obj > to_date:
                    continue
                
                total_sessions += record.get('sessions', 0)
                total_daily_bonus += record.get('daily_bonus', 0)
            
            # حساب المكافآت والخصومات في الفترة المحددة
            performance_bonus = 0
            performance_sessions = 0
            monthly_bonus = 0
            deduction = 0
            advance_amount = 0
            
            # حساب بونص الأداء في الفترة المحددة
            for date, bonus_data in employee.get('performance_bonus', {}).items():
                date_obj = datetime.datetime.strptime(date, "%Y-%m-%d")
                if from_date and date_obj < from_date:
                    continue
                if to_date and date_obj > to_date:
                    continue
                
                performance_sessions += bonus_data.get('sessions', 0)
                performance_bonus += bonus_data.get('amount', 0)
            
            # حساب البونص الشهري في الفترة المحددة
            for date, bonus in employee.get('monthly_bonuses', {}).items():
                date_obj = datetime.datetime.strptime(date, "%Y-%m-%d")
                if from_date and date_obj < from_date:
                    continue
                if to_date and date_obj > to_date:
                    continue
                
                monthly_bonus += bonus
            
            # حساب الخصومات في الفترة المحددة (معدل للخصومات المتعددة)
            for key, ded_data in employee.get('deductions', {}).items():
                ded_date = ded_data.get('date', key)
                date_obj = datetime.datetime.strptime(ded_date, "%Y-%m-%d")
                if from_date and date_obj < from_date:
                    continue
                if to_date and date_obj > to_date:
                    continue
                
                deduction += ded_data.get('amount', 0)
            
            # حساب السلف في الفترة المحددة
            for date, amount in employee.get('advances', {}).items():
                date_obj = datetime.datetime.strptime(date, "%Y-%m-%d")
                if from_date and date_obj < from_date:
                    continue
                if to_date and date_obj > to_date:
                    continue
                
                due_date = employee.get('advance_due_dates', {}).get(date, {})
                due_month = due_date.get('month', 0)
                due_year = due_date.get('year', 0)
                
                if due_month and due_year:
                    due_date_obj = datetime.datetime(due_year, due_month, 1)
                    if from_date and due_date_obj < from_date:
                        continue
                    if to_date and due_date_obj > to_date:
                        continue
                
                advance_amount += amount
            
            # حساب سعر الحصة (آخر سعر تم تحديده في الفترة)
            current_rate = base_rate
            for date, rate in sorted(employee.get('monthly_rates', {}).items(), reverse=True):
                date_obj = datetime.datetime.strptime(date, "%Y-%m-%d")
                if from_date and date_obj < from_date:
                    continue
                if to_date and date_obj > to_date:
                    continue
                
                current_rate = rate
                break
            
            # حساب راتب الحصص (عدد الحصص × سعر الحصة)
            sessions_salary = total_sessions * current_rate
            
            salary = sessions_salary + performance_bonus + total_daily_bonus + monthly_bonus - deduction - advance_amount
            
            return {
                'name': name,
                'type': 'بحصص',
                'base_rate': base_rate,
                'current_rate': current_rate,
                'sessions': total_sessions,
                'sessions_salary': sessions_salary,
                'performance_sessions': performance_sessions,
                'performance_bonus': performance_bonus,
                'daily_bonus': total_daily_bonus,
                'monthly_bonus': monthly_bonus,
                'deduction': deduction,
                'advance': advance_amount,
                'salary': salary,
                'phone': employee.get('phone', ''),
                'from_date': from_date.strftime('%Y-%m-%d') if from_date else '',
                'to_date': to_date.strftime('%Y-%m-%d') if to_date else ''
            }
        elif name in self.other_employees:
            employee = self.other_employees[name]
            base_salary = employee.get('monthly_salary', 0)
            monthly_salary = 0
            monthly_bonus = 0
            deduction = 0
            advance_amount = 0
            
            # حساب الرواتب الشهرية في الفترة المحددة
            for month_year, salary in employee.get('monthly_salaries', {}).items():
                month, year = map(int, month_year.split('_'))
                month_start = datetime.datetime(year, month, 1)
                month_end = datetime.datetime(year, month, 1) + datetime.timedelta(days=32)
                month_end = month_end.replace(day=1) - datetime.timedelta(days=1)
                
                if from_date and month_end < from_date:
                    continue
                if to_date and month_start > to_date:
                    continue
                
                monthly_salary += salary
            
            # إذا لم يكن هناك رواتب محددة، نستخدم الراتب الأساسي
            if monthly_salary == 0 and base_salary > 0:
                # حساب عدد الأشهر في الفترة
                if from_date and to_date:
                    months = (to_date.year - from_date.year) * 12 + (to_date.month - from_date.month) + 1
                    monthly_salary = base_salary * months
            
            # حساب البونص الشهري في الفترة المحددة
            for date, bonus in employee.get('monthly_bonuses', {}).items():
                date_obj = datetime.datetime.strptime(date, "%Y-%m-%d")
                if from_date and date_obj < from_date:
                    continue
                if to_date and date_obj > to_date:
                    continue
                
                monthly_bonus += bonus
            
            # حساب الخصومات في الفترة المحددة (معدل للخصومات المتعددة)
            for key, ded_data in employee.get('deductions', {}).items():
                ded_date = ded_data.get('date', key)
                date_obj = datetime.datetime.strptime(ded_date, "%Y-%m-%d")
                if from_date and date_obj < from_date:
                    continue
                if to_date and date_obj > to_date:
                    continue
                
                deduction += ded_data.get('amount', 0)
            
            # حساب السلف في الفترة المحددة
            for date, amount in employee.get('advances', {}).items():
                date_obj = datetime.datetime.strptime(date, "%Y-%m-%d")
                if from_date and date_obj < from_date:
                    continue
                if to_date and date_obj > to_date:
                    continue
                
                due_date = employee.get('advance_due_dates', {}).get(date, {})
                due_month = due_date.get('month', 0)
                due_year = due_date.get('year', 0)
                
                if due_month and due_year:
                    due_date_obj = datetime.datetime(due_year, due_month, 1)
                    if from_date and due_date_obj < from_date:
                        continue
                    if to_date and due_date_obj > to_date:
                        continue
                
                advance_amount += amount
            
            salary = monthly_salary + monthly_bonus - deduction - advance_amount
            
            return {
                'name': name,
                'type': 'راتب ثابت',
                'base_salary': base_salary,
                'monthly_salary': monthly_salary,
                'monthly_bonus': monthly_bonus,
                'deduction': deduction,
                'advance': advance_amount,
                'salary': salary,
                'phone': employee.get('phone', ''),
                'from_date': from_date.strftime('%Y-%m-%d') if from_date else '',
                'to_date': to_date.strftime('%Y-%m-%d') if to_date else ''
            }
        else:
            return None
    
    def generate_report(self):
        from_date = None
        to_date = None
        
        if self.report_from_date.date().isValid():
            from_date = self.report_from_date.date().toPyDate()
            from_date = datetime.datetime.combine(from_date, datetime.time.min)
        
        if self.report_to_date.date().isValid():
            to_date = self.report_to_date.date().toPyDate()
            to_date = datetime.datetime.combine(to_date, datetime.time.max)
        
        if not from_date and not to_date:
            month = int(self.report_month.currentText())
            year = int(self.report_year.currentText())
            from_date = datetime.datetime(year, month, 1)
            to_date = datetime.datetime(year, month, 1) + datetime.timedelta(days=32)
            to_date = to_date.replace(day=1) - datetime.timedelta(days=1)
        
        if from_date and to_date and from_date > to_date:
            QMessageBox.warning(self, "خطأ", "تاريخ البداية يجب أن يكون قبل تاريخ النهاية")
            return
        
        reports = []
        total_salaries = 0
        
        # Regular employees
        for name in self.employees:
            report = self.calculate_salary_for_period(name, from_date, to_date)
            if report:
                reports.append(report)
                total_salaries += report['salary']
        
        # Other employees
        for name in self.other_employees:
            report = self.calculate_salary_for_period(name, from_date, to_date)
            if report:
                reports.append(report)
                total_salaries += report['salary']
        
        # Generate report text
        report_text = "\n" + "="*140 + "\n"
        report_text += " " * 55 + "تقرير الرواتب\n"
        
        if from_date and to_date:
            report_text += " " * 50 + f"للفترة من {from_date.strftime('%Y-%m-%d')} إلى {to_date.strftime('%Y-%m-%d')}\n"
        else:
            report_text += " " * 50 + f"لشهر {self.report_month.currentText()}/{self.report_year.currentText()}\n"
        
        report_text += "="*140 + "\n\n"
        
        # Regular employees details
        report_text += "الموظفون بحصص:\n"
        report_text += "-"*140 + "\n"
        
        headers = ["الاسم", "سعر الحصة", "الحصص العادية", "راتب الحصص", "حصص الأداء", "بونص الأداء", 
                  "البونص اليومي", "البونص الشهري", "الخصومات", "السلف", "صافي الراتب"]
        data = []
        
        for emp in reports:
            if emp['type'] == 'بحصص':
                data.append([
                    emp['name'],
                    f"{emp['current_rate']:.2f}",
                    emp['sessions'],
                    f"{emp['sessions_salary']:.2f}",
                    emp['performance_sessions'],
                    f"{emp['performance_bonus']:.2f}",
                    f"{emp['daily_bonus']:.2f}",
                    f"{emp['monthly_bonus']:.2f}",
                    f"{emp['deduction']:.2f}",
                    f"{emp['advance']:.2f}",
                    f"{emp['salary']:.2f}"
                ])
        
        if data:
            report_text += tabulate(data, headers=headers, tablefmt="grid") + "\n\n"
        else:
            report_text += "لا يوجد موظفون بحصص\n\n"
        
        # Other employees details
        report_text += "الموظفون براتب ثابت:\n"
        report_text += "-"*140 + "\n"
        
        headers = ["الاسم", "الراتب الأساسي", "الراتب الشهري", "البونص الشهري", "الخصومات", "السلف", "صافي الراتب"]
        data = []
        
        for emp in reports:
            if emp['type'] == 'راتب ثابت':
                data.append([
                    emp['name'],
                    f"{emp['base_salary']:.2f}",
                    f"{emp['monthly_salary']:.2f}",
                    f"{emp['monthly_bonus']:.2f}",
                    f"{emp['deduction']:.2f}",
                    f"{emp['advance']:.2f}",
                    f"{emp['salary']:.2f}"
                ])
        
        if data:
            report_text += tabulate(data, headers=headers, tablefmt="grid") + "\n\n"
        else:
            report_text += "لا يوجد موظفون براتب ثابت\n\n"
        
        # Summary
        report_text += "="*140 + "\n"
        report_text += " " * 55 + f"إجمالي رواتب جميع الموظفين: {total_salaries:.2f}\n"
        report_text += "="*140 + "\n"
        
        # Display report
        self.report_text.clear()
        self.report_text.append(report_text)
    
    def generate_employee_report(self):
        name = self.report_employee.currentText()
        if not name:
            QMessageBox.warning(self, "خطأ", "الرجاء تحديد الموظف")
            return
        
        from_date = None
        to_date = None
        
        if self.report_from_date.date().isValid():
            from_date = self.report_from_date.date().toPyDate()
            from_date = datetime.datetime.combine(from_date, datetime.time.min)
        
        if self.report_to_date.date().isValid():
            to_date = self.report_to_date.date().toPyDate()
            to_date = datetime.datetime.combine(to_date, datetime.time.max)
        
        if not from_date and not to_date:
            month = int(self.report_month.currentText())
            year = int(self.report_year.currentText())
            from_date = datetime.datetime(year, month, 1)
            to_date = datetime.datetime(year, month, 1) + datetime.timedelta(days=32)
            to_date = to_date.replace(day=1) - datetime.timedelta(days=1)
        
        if from_date and to_date and from_date > to_date:
            QMessageBox.warning(self, "خطأ", "تاريخ البداية يجب أن يكون قبل تاريخ النهاية")
            return
        
        report = self.calculate_salary_for_period(name, from_date, to_date)
        
        if not report:
            QMessageBox.warning(self, "خطأ", "لا يوجد بيانات لهذا الموظف")
            return
        
        # Generate report text
        report_text = "\n" + "="*120 + "\n"
        report_text += " " * 45 + "تقرير الموظف\n"
        
        if from_date and to_date:
            report_text += " " * 40 + f"للفترة من {from_date.strftime('%Y-%m-%d')} إلى {to_date.strftime('%Y-%m-%d')}\n"
        else:
            report_text += " " * 40 + f"لشهر {self.report_month.currentText()}/{self.report_year.currentText()}\n"
        
        report_text += "="*120 + "\n\n"
        
        report_text += f"الاسم: {report['name']}\n"
        report_text += f"النوع: {report['type']}\n"
        report_text += f"رقم التليفون: {report.get('phone', 'غير محدد')}\n"
        
        if report['type'] == 'بحصص':
            report_text += f"سعر الحصة الأساسي: {report['base_rate']:.2f}\n"
            report_text += f"سعر الحصة الحالي: {report['current_rate']:.2f}\n"
            report_text += f"عدد الحصص العادية: {report['sessions']}\n"
            report_text += f"راتب الحصص: {report['sessions_salary']:.2f}\n"
            report_text += f"عدد حصص الأداء: {report['performance_sessions']}\n"
            report_text += f"بونص الأداء: {report['performance_bonus']:.2f}\n"
            report_text += f"إجمالي البونص اليومي: {report['daily_bonus']:.2f}\n"
            report_text += f"البونص الشهري: {report['monthly_bonus']:.2f}\n"
        else:
            report_text += f"الراتب الأساسي: {report['base_salary']:.2f}\n"
            report_text += f"الراتب الشهري: {report['monthly_salary']:.2f}\n"
            report_text += f"البونص الشهري: {report['monthly_bonus']:.2f}\n"
        
        report_text += f"الخصومات: {report['deduction']:.2f}\n"
        report_text += f"السلف المستحقة: {report['advance']:.2f}\n"
        report_text += "-"*120 + "\n"
        report_text += f"صافي الراتب: {report['salary']:.2f}\n"
        report_text += "="*120 + "\n"
        
        # Display report
        self.report_text.clear()
        self.report_text.append(report_text)
    
    def generate_attendance_report(self):
        name = self.report_employee.currentText()
        if not name:
            QMessageBox.warning(self, "خطأ", "الرجاء تحديد الموظف")
            return
        
        if name not in self.employees:
            QMessageBox.warning(self, "خطأ", "هذا الموظف ليس من الموظفين بحصص")
            return
        
        from_date = None
        to_date = None
        
        if self.report_from_date.date().isValid():
            from_date = self.report_from_date.date().toPyDate()
            from_date = datetime.datetime.combine(from_date, datetime.time.min)
        
        if self.report_to_date.date().isValid():
            to_date = self.report_to_date.date().toPyDate()
            to_date = datetime.datetime.combine(to_date, datetime.time.max)
        
        if not from_date and not to_date:
            month = int(self.report_month.currentText())
            year = int(self.report_year.currentText())
            from_date = datetime.datetime(year, month, 1)
            to_date = datetime.datetime(year, month, 1) + datetime.timedelta(days=32)
            to_date = to_date.replace(day=1) - datetime.timedelta(days=1)
        
        if from_date and to_date and from_date > to_date:
            QMessageBox.warning(self, "خطأ", "تاريخ البداية يجب أن يكون قبل تاريخ النهاية")
            return
        
        attendance_records = []
        for date, record in self.employees[name].get('attendance', {}).items():
            date_obj = datetime.datetime.strptime(date, "%Y-%m-%d")
            
            # Apply date range filter if specified
            if from_date and date_obj < from_date:
                continue
            if to_date and date_obj > to_date:
                continue
            
            day_name = ["الاثنين", "الثلاثاء", "الأربعاء", "الخميس", "الجمعة", "السبت", "الأحد"][date_obj.weekday()]
            
            attendance_records.append({
                'date': date,
                'day': day_name,
                'sessions': record.get('sessions', 0),
                'daily_bonus': record.get('daily_bonus', 0)
            })
        
        if not attendance_records:
            QMessageBox.information(self, "السجل", "لا يوجد سجل حضور لهذا الموظف في الفترة المحددة")
            return
        
        # ترتيب التواريخ من الأقدم إلى الأحدث
        attendance_records.sort(key=lambda x: x['date'])
        
        # إنشاء DataFrame للتصدير
        df = pd.DataFrame(attendance_records)
        
        # عرض التقرير في النافذة
        report_text = f"\nتقرير حضور الموظف {name}\n"
        
        if from_date and to_date:
            report_text += f"للفترة من {from_date.strftime('%Y-%m-%d')} إلى {to_date.strftime('%Y-%m-%d')}\n"
        else:
            report_text += f"لشهر {self.report_month.currentText()}/{self.report_year.currentText()}\n"
        
        report_text += "-"*100 + "\n"
        report_text += tabulate(df, headers=['التاريخ', 'اليوم', 'الحصص', 'البونص اليومي'], tablefmt="grid")
        
        # Calculate totals
        total_sessions = sum(record['sessions'] for record in attendance_records)
        total_bonus = sum(record['daily_bonus'] for record in attendance_records)
        
        report_text += "\n\n" + "-"*100 + "\n"
        report_text += f"الإجمالي: الحصص: {total_sessions} | البونص اليومي: {total_bonus:.2f}\n"
        report_text += "="*100 + "\n"
        
        self.report_text.clear()
        self.report_text.append(report_text)
        
        # Ask if user wants to export to Excel
        reply = QMessageBox.question(self, "تصدير", "هل تريد تصدير تقرير الحضور إلى ملف إكسل؟")
        if reply == QMessageBox.Yes:
            file_path, _ = QFileDialog.getSaveFileName(
                self, "حفظ تقرير الحضور كملف إكسل", f"attendance_{name}.xlsx",
                "Excel files (*.xlsx);;All files (*.*)"
            )
            
            if file_path:
                try:
                    df.to_excel(file_path, index=False)
                    QMessageBox.information(self, "تم", f"تم تصدير تقرير الحضور إلى {file_path}")
                except Exception as e:
                    QMessageBox.critical(self, "خطأ", f"فشل التصدير: {str(e)}")
    
    def export_to_excel(self):
        from_date = None
        to_date = None
        
        if self.report_from_date.date().isValid():
            from_date = self.report_from_date.date().toPyDate()
            from_date = datetime.datetime.combine(from_date, datetime.time.min)
        
        if self.report_to_date.date().isValid():
            to_date = self.report_to_date.date().toPyDate()
            to_date = datetime.datetime.combine(to_date, datetime.time.max)
        
        if not from_date and not to_date:
            month = int(self.report_month.currentText())
            year = int(self.report_year.currentText())
            from_date = datetime.datetime(year, month, 1)
            to_date = datetime.datetime(year, month, 1) + datetime.timedelta(days=32)
            to_date = to_date.replace(day=1) - datetime.timedelta(days=1)
        
        if from_date and to_date and from_date > to_date:
            QMessageBox.warning(self, "خطأ", "تاريخ البداية يجب أن يكون قبل تاريخ النهاية")
            return
        
        reports = []
        total_salaries = 0
        
        # Regular employees
        for name in self.employees:
            report = self.calculate_salary_for_period(name, from_date, to_date)
            if report:
                reports.append(report)
                total_salaries += report['salary']
        
        # Other employees
        for name in self.other_employees:
            report = self.calculate_salary_for_period(name, from_date, to_date)
            if report:
                reports.append(report)
                total_salaries += report['salary']
        
        # Prepare data for Excel
        data = []
        
        for emp in reports:
            if emp['type'] == 'بحصص':
                data.append({
                    'الاسم': emp['name'],
                    'النوع': 'بحصص',
                    'رقم التليفون': emp.get('phone', ''),
                    'سعر الحصة الأساسي': f"{emp['base_rate']:.2f}",
                    'سعر الحصة الحالي': f"{emp['current_rate']:.2f}",
                    'الحصص العادية': emp['sessions'],
                    'راتب الحصص': f"{emp['sessions_salary']:.2f}",
                    'حصص الأداء': emp['performance_sessions'],
                    'بونص الأداء': f"{emp['performance_bonus']:.2f}",
                    'البونص اليومي': f"{emp['daily_bonus']:.2f}",
                    'البونص الشهري': f"{emp['monthly_bonus']:.2f}",
                    'الخصومات': f"{emp['deduction']:.2f}",
                    'السلف': f"{emp['advance']:.2f}",
                    'صافي الراتب': f"{emp['salary']:.2f}"
                })
            else:
                data.append({
                    'الاسم': emp['name'],
                    'النوع': 'راتب ثابت',
                    'رقم التليفون': emp.get('phone', ''),
                    'الراتب الأساسي': f"{emp['base_salary']:.2f}",
                    'الراتب الشهري': f"{emp['monthly_salary']:.2f}",
                    'البونص الشهري': f"{emp['monthly_bonus']:.2f}",
                    'الخصومات': f"{emp['deduction']:.2f}",
                    'السلف': f"{emp['advance']:.2f}",
                    'صافي الراتب': f"{emp['salary']:.2f}"
                })
        
        # Add total row
        data.append({
            'الاسم': 'الإجمالي',
            'النوع': '',
            'رقم التليفون': '',
            'سعر الحصة الأساسي': '',
            'سعر الحصة الحالي': '',
            'الحصص العادية': '',
            'راتب الحصص': '',
            'حصص الأداء': '',
            'بونص الأداء': '',
            'البونص اليومي': '',
            'البونص الشهري': '',
            'الراتب الأساسي': '',
            'الراتب الشهري': '',
            'الخصومات': '',
            'السلف': '',
            'صافي الراتب': f"{total_salaries:.2f}"
        })
        
        df = pd.DataFrame(data)
        
        # Ask for save location
        file_path, _ = QFileDialog.getSaveFileName(
            self, "حفظ التقرير كملف إكسل", "salary_report.xlsx",
            "Excel files (*.xlsx);;All files (*.*)"
        )
        
        if file_path:
            try:
                df.to_excel(file_path, index=False)
                QMessageBox.information(self, "تم", f"تم تصدير التقرير إلى {file_path}")
            except Exception as e:
                QMessageBox.critical(self, "خطأ", f"فشل التصدير: {str(e)}")
    
    def export_to_word(self):
        name = self.report_employee.currentText()
        if not name:
            QMessageBox.warning(self, "خطأ", "الرجاء تحديد الموظف")
            return
        
        from_date = None
        to_date = None
        
        if self.report_from_date.date().isValid():
            from_date = self.report_from_date.date().toPyDate()
            from_date = datetime.datetime.combine(from_date, datetime.time.min)
        
        if self.report_to_date.date().isValid():
            to_date = self.report_to_date.date().toPyDate()
            to_date = datetime.datetime.combine(to_date, datetime.time.max)
        
        if not from_date and not to_date:
            month = int(self.report_month.currentText())
            year = int(self.report_year.currentText())
            from_date = datetime.datetime(year, month, 1)
            to_date = datetime.datetime(year, month, 1) + datetime.timedelta(days=32)
            to_date = to_date.replace(day=1) - datetime.timedelta(days=1)
        
        if from_date and to_date and from_date > to_date:
            QMessageBox.warning(self, "خطأ", "تاريخ البداية يجب أن يكون قبل تاريخ النهاية")
            return
        
        report = self.calculate_salary_for_period(name, from_date, to_date)
        
        if not report:
            QMessageBox.warning(self, "خطأ", "لا يوجد بيانات لهذا الموظف")
            return
        
        # Create a new Word document
        doc = Document()
        
        # Add title
        title = doc.add_heading('تقرير الموظف', level=1)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Add subtitle
        subtitle_text = f"الموظف: {report['name']}"
        if from_date and to_date:
            subtitle_text += f" - الفترة من {from_date.strftime('%Y-%m-%d')} إلى {to_date.strftime('%Y-%m-%d')}"
        else:
            subtitle_text += f" - لشهر {self.report_month.currentText()}/{self.report_year.currentText()}"
        
        subtitle = doc.add_heading(subtitle_text, level=2)
        subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Add a table for the report
        table = doc.add_table(rows=1, cols=2)
        table.style = 'Table Grid'
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        
        # Set table width to 100% of page
        table.autofit = False
        table.allow_autofit = False
        table.width = Inches(6)
        
        # Add header row
        hdr_cells = table.rows[0].cells
        hdr_cells[0].text = 'القيمة'
        hdr_cells[1].text = 'البند'
        
        # Add shading to header
        shading_elm = parse_xml(r'<w:shd {} w:fill="D9D9D9"/>'.format(nsdecls('w')))
        hdr_cells[0]._tc.get_or_add_tcPr().append(shading_elm)
        hdr_cells[1]._tc.get_or_add_tcPr().append(shading_elm)
        
        # Add employee details to the table
        def add_row(label, value):
            row_cells = table.add_row().cells
            row_cells[0].text = str(value)
            row_cells[1].text = label
            # Set cell width
            row_cells[0].width = Inches(4)
            row_cells[1].width = Inches(2)
        
        add_row('الاسم', report['name'])
        add_row('النوع', report['type'])
        add_row('رقم التليفون', report.get('phone', 'غير محدد'))
        
        if report['type'] == 'بحصص':
            add_row('سعر الحصة الأساسي', f"{report['base_rate']:.2f}")
            add_row('سعر الحصة الحالي', f"{report['current_rate']:.2f}")
            add_row('عدد الحصص العادية', report['sessions'])
            add_row('راتب الحصص', f"{report['sessions_salary']:.2f}")
            add_row('عدد حصص الأداء', report['performance_sessions'])
            add_row('بونص الأداء', f"{report['performance_bonus']:.2f}")
            add_row('إجمالي البونص اليومي', f"{report['daily_bonus']:.2f}")
            add_row('البونص الشهري', f"{report['monthly_bonus']:.2f}")
        else:
            add_row('الراتب الأساسي', f"{report['base_salary']:.2f}")
            add_row('الراتب الشهري', f"{report['monthly_salary']:.2f}")
            add_row('البونص الشهري', f"{report['monthly_bonus']:.2f}")
        
        add_row('الخصومات', f"{report['deduction']:.2f}")
        add_row('السلف المستحقة', f"{report['advance']:.2f}")
        
        # Add total salary row with bold font and different background color
        total_row = table.add_row().cells
        total_row[0].text = f"{report['salary']:.2f}"
        total_row[1].text = 'صافي الراتب'
        
        # Apply bold font
        for cell in total_row:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.bold = True
        
        # Apply background color
        shading_elm = parse_xml(r'<w:shd {} w:fill="B4C6E7"/>'.format(nsdecls('w')))
        total_row[0]._tc.get_or_add_tcPr().append(shading_elm)
        total_row[1]._tc.get_or_add_tcPr().append(shading_elm)
        
        # Add date and signature
        doc.add_paragraph("\n")
        doc.add_paragraph(f"تاريخ التقرير: {datetime.date.today().strftime('%Y-%m-%d')}")
        doc.add_paragraph("توقيع المدير: ________________")
        
        # Save the document
        file_path, _ = QFileDialog.getSaveFileName(
            self, "حفظ التقرير كملف وورد", f"employee_report_{name}.docx",
            "Word files (*.docx);;All files (*.*)"
        )
        
        if file_path:
            try:
                doc.save(file_path)
                QMessageBox.information(self, "تم", f"تم تصدير التقرير إلى {file_path}")
            except Exception as e:
                QMessageBox.critical(self, "خطأ", f"فشل التصدير: {str(e)}")
    
    def export_all_to_word(self):
        """تصدير تقارير جميع الموظفين في ملف وورد واحد"""
        from_date = None
        to_date = None
        
        if self.report_from_date.date().isValid():
            from_date = self.report_from_date.date().toPyDate()
            from_date = datetime.datetime.combine(from_date, datetime.time.min)
        
        if self.report_to_date.date().isValid():
            to_date = self.report_to_date.date().toPyDate()
            to_date = datetime.datetime.combine(to_date, datetime.time.max)
        
        if not from_date and not to_date:
            month = int(self.report_month.currentText())
            year = int(self.report_year.currentText())
            from_date = datetime.datetime(year, month, 1)
            to_date = datetime.datetime(year, month, 1) + datetime.timedelta(days=32)
            to_date = to_date.replace(day=1) - datetime.timedelta(days=1)
        
        if from_date and to_date and from_date > to_date:
            QMessageBox.warning(self, "خطأ", "تاريخ البداية يجب أن يكون قبل تاريخ النهاية")
            return
        
        # Create a new Word document
        doc = Document()
        
        # Add main title
        main_title = doc.add_heading('تقارير الرواتب - جميع الموظفين', level=1)
        main_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Add period subtitle
        if from_date and to_date:
            period_text = f"للفترة من {from_date.strftime('%Y-%m-%d')} إلى {to_date.strftime('%Y-%m-%d')}"
        else:
            period_text = f"لشهر {self.report_month.currentText()}/{self.report_year.currentText()}"
        
        period_subtitle = doc.add_heading(period_text, level=2)
        period_subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        all_employees = list(self.employees.keys()) + list(self.other_employees.keys())
        total_all_salaries = 0
        
        for i, name in enumerate(sorted(all_employees)):
            report = self.calculate_salary_for_period(name, from_date, to_date)
            
            if not report:
                continue
            
            total_all_salaries += report['salary']
            
            # Add page break before each employee (except first)
            if i > 0:
                doc.add_page_break()
            
            # Add employee title
            emp_title = doc.add_heading(f"تقرير الموظف: {report['name']}", level=2)
            emp_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # Create table for this employee
            table = doc.add_table(rows=1, cols=2)
            table.style = 'Table Grid'
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            table.autofit = False
            table.allow_autofit = False
            table.width = Inches(6)
            
            # Add header row
            hdr_cells = table.rows[0].cells
            hdr_cells[0].text = 'القيمة'
            hdr_cells[1].text = 'البند'
            
            # Add shading to header
            shading_elm = parse_xml(r'<w:shd {} w:fill="D9D9D9"/>'.format(nsdecls('w')))
            hdr_cells[0]._tc.get_or_add_tcPr().append(shading_elm)
            hdr_cells[1]._tc.get_or_add_tcPr().append(shading_elm)
            
            # Add employee details
            def add_row(label, value):
                row_cells = table.add_row().cells
                row_cells[0].text = str(value)
                row_cells[1].text = label
                row_cells[0].width = Inches(4)
                row_cells[1].width = Inches(2)
            
            add_row('الاسم', report['name'])
            add_row('النوع', report['type'])
            add_row('رقم التليفون', report.get('phone', 'غير محدد'))
            
            if report['type'] == 'بحصص':
                add_row('سعر الحصة الأساسي', f"{report['base_rate']:.2f}")
                add_row('سعر الحصة الحالي', f"{report['current_rate']:.2f}")
                add_row('عدد الحصص العادية', report['sessions'])
                add_row('راتب الحصص', f"{report['sessions_salary']:.2f}")
                add_row('عدد حصص الأداء', report['performance_sessions'])
                add_row('بونص الأداء', f"{report['performance_bonus']:.2f}")
                add_row('إجمالي البونص اليومي', f"{report['daily_bonus']:.2f}")
                add_row('البونص الشهري', f"{report['monthly_bonus']:.2f}")
            else:
                add_row('الراتب الأساسي', f"{report['base_salary']:.2f}")
                add_row('الراتب الشهري', f"{report['monthly_salary']:.2f}")
                add_row('البونص الشهري', f"{report['monthly_bonus']:.2f}")
            
            add_row('الخصومات', f"{report['deduction']:.2f}")
            add_row('السلف المستحقة', f"{report['advance']:.2f}")
            
            # Add total salary row with highlighting
            total_row = table.add_row().cells
            total_row[0].text = f"{report['salary']:.2f}"
            total_row[1].text = 'صافي الراتب'
            
            # Apply bold font and background color
            for cell in total_row:
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.bold = True
            
            shading_elm = parse_xml(r'<w:shd {} w:fill="B4C6E7"/>'.format(nsdecls('w')))
            total_row[0]._tc.get_or_add_tcPr().append(shading_elm)
            total_row[1]._tc.get_or_add_tcPr().append(shading_elm)
        
        # Add final summary page
        doc.add_page_break()
        summary_title = doc.add_heading('ملخص إجمالي الرواتب', level=1)
        summary_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        summary_para = doc.add_paragraph(f"إجمالي رواتب جميع الموظفين: {total_all_salaries:.2f}")
        summary_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Add date and signature
        doc.add_paragraph("\n")
        doc.add_paragraph(f"تاريخ التقرير: {datetime.date.today().strftime('%Y-%m-%d')}")
        doc.add_paragraph("توقيع المدير: ________________")
        
        # Save the document
        file_path, _ = QFileDialog.getSaveFileName(
            self, "حفظ تقارير جميع الموظفين", "all_employees_reports.docx",
            "Word files (*.docx);;All files (*.*)"
        )
        
        if file_path:
            try:
                doc.save(file_path)
                QMessageBox.information(self, "تم", f"تم تصدير تقارير جميع الموظفين إلى {file_path}")
            except Exception as e:
                QMessageBox.critical(self, "خطأ", f"فشل التصدير: {str(e)}")
    
    def create_employee_pdf_report(self, name, from_date=None, to_date=None):
        """إنشاء تقرير PDF للموظف"""
        report = self.calculate_salary_for_period(name, from_date, to_date)
        
        if not report:
            return None
        
        # Create temporary PDF file
        temp_file = tempfile.NamedTemporaryFile(suffix='.pdf', delete=False)
        temp_file.close()
        
        try:
            # Create PDF document
            doc = SimpleDocTemplate(temp_file.name, pagesize=A4)
            story = []
            
            # Define styles
            styles = getSampleStyleSheet()
            title_style = ParagraphStyle(
                'CustomTitle',
                parent=styles['Heading1'],
                fontSize=18,
                spaceAfter=30,
                alignment=TA_CENTER,
                fontName='Helvetica-Bold'
            )
            
            header_style = ParagraphStyle(
                'CustomHeader',
                parent=styles['Heading2'],
                fontSize=14,
                spaceAfter=12,
                alignment=TA_CENTER,
                fontName='Helvetica-Bold'
            )
            
            # Add title
            title_text = "تقرير الموظف"
            story.append(Paragraph(title_text, title_style))
            
            # Add period
            if from_date and to_date:
                period_text = f"للفترة من {from_date.strftime('%Y-%m-%d')} إلى {to_date.strftime('%Y-%m-%d')}"
            else:
                period_text = f"لشهر {self.report_month.currentText()}/{self.report_year.currentText()}"
            
            story.append(Paragraph(period_text, header_style))
            story.append(Spacer(1, 20))
            
            # Create data table
            data = [['البند', 'القيمة']]
            data.append(['الاسم', report['name']])
            data.append(['النوع', report['type']])
            data.append(['رقم التليفون', report.get('phone', 'غير محدد')])
            
            if report['type'] == 'بحصص':
                data.extend([
                    ['سعر الحصة الأساسي', f"{report['base_rate']:.2f}"],
                    ['سعر الحصة الحالي', f"{report['current_rate']:.2f}"],
                    ['عدد الحصص العادية', str(report['sessions'])],
                    ['راتب الحصص', f"{report['sessions_salary']:.2f}"],
                    ['عدد حصص الأداء', str(report['performance_sessions'])],
                    ['بونص الأداء', f"{report['performance_bonus']:.2f}"],
                    ['إجمالي البونص اليومي', f"{report['daily_bonus']:.2f}"],
                    ['البونص الشهري', f"{report['monthly_bonus']:.2f}"]
                ])
            else:
                data.extend([
                    ['الراتب الأساسي', f"{report['base_salary']:.2f}"],
                    ['الراتب الشهري', f"{report['monthly_salary']:.2f}"],
                    ['البونص الشهري', f"{report['monthly_bonus']:.2f}"]
                ])
            
            data.extend([
                ['الخصومات', f"{report['deduction']:.2f}"],
                ['السلف المستحقة', f"{report['advance']:.2f}"],
                ['صافي الراتب', f"{report['salary']:.2f}"]
            ])
            
            # Create table
            table = Table(data, colWidths=[3*inch, 2*inch])
            table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.grey),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, 0), 12),
                ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
                ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
                ('GRID', (0, 0), (-1, -1), 1, colors.black),
                ('FONTNAME', (0, -1), (-1, -1), 'Helvetica-Bold'),
                ('BACKGROUND', (0, -1), (-1, -1), colors.lightblue),
            ]))
            
            story.append(table)
            story.append(Spacer(1, 30))
            
            # Add date and signature
            date_para = Paragraph(f"تاريخ التقرير: {datetime.date.today().strftime('%Y-%m-%d')}", styles['Normal'])
            story.append(date_para)
            story.append(Spacer(1, 20))
            
            signature_para = Paragraph("توقيع المدير: ________________", styles['Normal'])
            story.append(signature_para)
            
            # Build PDF
            doc.build(story)
            
            return temp_file.name
            
        except Exception as e:
            if os.path.exists(temp_file.name):
                os.unlink(temp_file.name)
            raise e
    
    def send_reports_whatsapp(self):
        """إرسال تقارير جميع الموظفين عبر الواتساب"""
        from_date = None
        to_date = None
        
        if self.report_from_date.date().isValid():
            from_date = self.report_from_date.date().toPyDate()
            from_date = datetime.datetime.combine(from_date, datetime.time.min)
        
        if self.report_to_date.date().isValid():
            to_date = self.report_to_date.date().toPyDate()
            to_date = datetime.datetime.combine(to_date, datetime.time.max)
        
        if not from_date and not to_date:
            month = int(self.report_month.currentText())
            year = int(self.report_year.currentText())
            from_date = datetime.datetime(year, month, 1)
            to_date = datetime.datetime(year, month, 1) + datetime.timedelta(days=32)
            to_date = to_date.replace(day=1) - datetime.timedelta(days=1)
        
        if from_date and to_date and from_date > to_date:
            QMessageBox.warning(self, "خطأ", "تاريخ البداية يجب أن يكون قبل تاريخ النهاية")
            return
        
        # Get all employees with phone numbers
        employees_with_phones = []
        
        for name in self.employees:
            phone = self.employees[name].get('phone', '').strip()
            if phone:
                employees_with_phones.append((name, phone))
        
        for name in self.other_employees:
            phone = self.other_employees[name].get('phone', '').strip()
            if phone:
                employees_with_phones.append((name, phone))
        
        if not employees_with_phones:
            QMessageBox.warning(self, "خطأ", "لا يوجد موظفين لديهم أرقام تليفون مسجلة")
            return
        
        reply = QMessageBox.question(
            self, "تأكيد الإرسال", 
            f"سيتم إرسال التقارير لـ {len(employees_with_phones)} موظف عبر الواتساب\nهل تريد المتابعة؟"
        )
        
        if reply != QMessageBox.Yes:
            return
        
        # Send reports
        sent_count = 0
        failed_count = 0
        
        progress_dialog = QMessageBox(self)
        progress_dialog.setWindowTitle("إرسال التقارير")
        progress_dialog.setText("جاري إنشاء وإرسال التقارير...")
        progress_dialog.setStandardButtons(QMessageBox.NoButton)
        progress_dialog.show()
        
        QApplication.processEvents()
        
        for name, phone in employees_with_phones:
            try:
                # Create PDF report
                pdf_path = self.create_employee_pdf_report(name, from_date, to_date)
                
                if pdf_path:
                    # Format phone number
                    if phone.startswith('0'):
                        formatted_phone = '+2' + phone[1:]
                    elif not phone.startswith('+'):
                        formatted_phone = '+2' + phone
                    else:
                        formatted_phone = phone
                    
                    # Create WhatsApp URL for manual sending
                    message = f"مرحباً {name}، إليك تقرير راتبك"
                    whatsapp_url = f"https://wa.me/{formatted_phone.replace('+', '')}?text={urllib.parse.quote(message)}"
                    
                    # For now, just save the PDF and show success message
                    # In a real implementation, you would use WhatsApp Business API
                    sent_count += 1
                    
                    # Clean up temporary file
                    if os.path.exists(pdf_path):
                        os.unlink(pdf_path)
                        
            except Exception as e:
                failed_count += 1
                print(f"فشل إرسال التقرير لـ {name}: {str(e)}")
        
        progress_dialog.close()
        
        result_msg = f"تم إنشاء {sent_count} تقرير"
        if failed_count > 0:
            result_msg += f"\nفشل إنشاء {failed_count} تقرير"
        
        result_msg += "\n\nملاحظة: لإرسال التقارير فعلياً عبر الواتساب، يتطلب تكامل مع WhatsApp Business API"
        
        QMessageBox.information(self, "نتيجة الإرسال", result_msg)
    
    # Update Methods
    def update_employee_lists(self):
        # Update comboboxes
        all_employees = list(self.employees.keys()) + list(self.other_employees.keys())
        regular_employees = list(self.employees.keys())
        
        self.bonus_employee.clear()
        self.bonus_employee.addItems(regular_employees)
        
        self.ded_employee.clear()
        self.ded_employee.addItems(all_employees)
        
        self.report_employee.clear()
        self.report_employee.addItems(all_employees)
        
        self.adv_employee.clear()
        self.adv_employee.addItems(all_employees)
        
        # Update employee table with Excel-like appearance
        self.employee_table.setRowCount(0)
        
        all_employee_data = []
        
        for name, data in self.employees.items():
            all_employee_data.append((name, "بحصص", f"{data.get('current_rate', 0):.2f}", data.get('phone', '')))
        
        for name, data in self.other_employees.items():
            all_employee_data.append((name, "راتب ثابت", f"{data.get('monthly_salary', 0):.2f}", data.get('phone', '')))
        
        # Sort by name
        all_employee_data.sort(key=lambda x: x[0])
        
        for row, (name, emp_type, value, phone) in enumerate(all_employee_data):
            self.employee_table.insertRow(row)
            self.employee_table.setItem(row, 0, QTableWidgetItem(name))
            self.employee_table.setItem(row, 1, QTableWidgetItem(emp_type))
            self.employee_table.setItem(row, 2, QTableWidgetItem(value))
            self.employee_table.setItem(row, 3, QTableWidgetItem(phone))
            
            # Operations button
            ops_item = QTableWidgetItem("تعديل/حذف")
            ops_item.setTextAlignment(Qt.AlignCenter)
            self.employee_table.setItem(row, 4, ops_item)
        
        # Update attendance table with current filter
        self.filter_attendance_by_date_range()
        
        # Update bonus and deduction table
        self.update_bonus_table()
        
        # Update advance table
        self.update_advance_table()
    
    def update_bonus_table(self):
        """تحديث جدول المكافآت والخصومات"""
        self.bonus_table.setRowCount(0)
        
        # Add performance bonuses
        for name, data in self.employees.items():
            for date, bonus_data in data.get('performance_bonus', {}).items():
                sessions = bonus_data.get('sessions', 0)
                rate = bonus_data.get('rate', 0)
                amount = bonus_data.get('amount', 0)
                
                row_position = self.bonus_table.rowCount()
                self.bonus_table.insertRow(row_position)
                
                self.bonus_table.setItem(row_position, 0, QTableWidgetItem(name))
                self.bonus_table.setItem(row_position, 1, QTableWidgetItem(date))
                self.bonus_table.setItem(row_position, 2, QTableWidgetItem("بونص الأداء"))
                self.bonus_table.setItem(row_position, 3, QTableWidgetItem(f"{sessions} حصة × {rate:.2f}"))
                self.bonus_table.setItem(row_position, 4, QTableWidgetItem(f"{amount:.2f}"))
                self.bonus_table.setItem(row_position, 5, QTableWidgetItem("-"))
                self.bonus_table.setItem(row_position, 6, QTableWidgetItem("تعديل"))
                self.bonus_table.setItem(row_position, 7, QTableWidgetItem("حذف"))
            
            # Add monthly bonuses
            for date, bonus in data.get('monthly_bonuses', {}).items():
                if bonus > 0:
                    row_position = self.bonus_table.rowCount()
                    self.bonus_table.insertRow(row_position)
                    
                    self.bonus_table.setItem(row_position, 0, QTableWidgetItem(name))
                    self.bonus_table.setItem(row_position, 1, QTableWidgetItem(date))
                    self.bonus_table.setItem(row_position, 2, QTableWidgetItem("البونص الشهري"))
                    self.bonus_table.setItem(row_position, 3, QTableWidgetItem("-"))
                    self.bonus_table.setItem(row_position, 4, QTableWidgetItem(f"{bonus:.2f}"))
                    self.bonus_table.setItem(row_position, 5, QTableWidgetItem("-"))
                    self.bonus_table.setItem(row_position, 6, QTableWidgetItem("تعديل"))
                    self.bonus_table.setItem(row_position, 7, QTableWidgetItem("حذف"))
            
            # Add deductions
            for key, ded_data in data.get('deductions', {}).items():
                amount = ded_data.get('amount', 0)
                reason = ded_data.get('reason', '')
                date = ded_data.get('date', key)
                
                row_position = self.bonus_table.rowCount()
                self.bonus_table.insertRow(row_position)
                
                self.bonus_table.setItem(row_position, 0, QTableWidgetItem(name))
                self.bonus_table.setItem(row_position, 1, QTableWidgetItem(date))
                self.bonus_table.setItem(row_position, 2, QTableWidgetItem("خصم"))
                self.bonus_table.setItem(row_position, 3, QTableWidgetItem("-"))
                self.bonus_table.setItem(row_position, 4, QTableWidgetItem(f"-{amount:.2f}"))
                self.bonus_table.setItem(row_position, 5, QTableWidgetItem(reason))
                self.bonus_table.setItem(row_position, 6, QTableWidgetItem("تعديل"))
                self.bonus_table.setItem(row_position, 7, QTableWidgetItem("حذف"))
        
        # Add deductions for other employees
        for name, data in self.other_employees.items():
            for key, ded_data in data.get('deductions', {}).items():
                amount = ded_data.get('amount', 0)
                reason = ded_data.get('reason', '')
                date = ded_data.get('date', key)
                
                row_position = self.bonus_table.rowCount()
                self.bonus_table.insertRow(row_position)
                
                self.bonus_table.setItem(row_position, 0, QTableWidgetItem(name))
                self.bonus_table.setItem(row_position, 1, QTableWidgetItem(date))
                self.bonus_table.setItem(row_position, 2, QTableWidgetItem("خصم"))
                self.bonus_table.setItem(row_position, 3, QTableWidgetItem("-"))
                self.bonus_table.setItem(row_position, 4, QTableWidgetItem(f"-{amount:.2f}"))
                self.bonus_table.setItem(row_position, 5, QTableWidgetItem(reason))
                self.bonus_table.setItem(row_position, 6, QTableWidgetItem("تعديل"))
                self.bonus_table.setItem(row_position, 7, QTableWidgetItem("حذف"))
    
    def update_advance_table(self):
        """تحديث جدول السلف"""
        self.advance_table.setRowCount(0)
        
        for name, data in self.employees.items():
            for date, amount in data.get('advances', {}).items():
                due_month = data.get('advance_due_dates', {}).get(date, {}).get('month', '')
                due_year = data.get('advance_due_dates', {}).get(date, {}).get('year', '')
                
                row_position = self.advance_table.rowCount()
                self.advance_table.insertRow(row_position)
                self.advance_table.setItem(row_position, 0, QTableWidgetItem(name))
                self.advance_table.setItem(row_position, 1, QTableWidgetItem(date))
                self.advance_table.setItem(row_position, 2, QTableWidgetItem(f"{amount:.2f}"))
                self.advance_table.setItem(row_position, 3, QTableWidgetItem(str(due_month)))
                self.advance_table.setItem(row_position, 4, QTableWidgetItem(str(due_year)))
                self.advance_table.setItem(row_position, 5, QTableWidgetItem("حذف"))
        
        for name, data in self.other_employees.items():
            for date, amount in data.get('advances', {}).items():
                due_month = data.get('advance_due_dates', {}).get(date, {}).get('month', '')
                due_year = data.get('advance_due_dates', {}).get(date, {}).get('year', '')
                
                row_position = self.advance_table.rowCount()
                self.advance_table.insertRow(row_position)
                
                self.advance_table.setItem(row_position, 0, QTableWidgetItem(name))
                self.advance_table.setItem(row_position, 1, QTableWidgetItem(date))
                self.advance_table.setItem(row_position, 2, QTableWidgetItem(f"{amount:.2f}"))
                self.advance_table.setItem(row_position, 3, QTableWidgetItem(str(due_month)))
                self.advance_table.setItem(row_position, 4, QTableWidgetItem(str(due_year)))
                self.advance_table.setItem(row_position, 5, QTableWidgetItem("حذف"))
    
    def closeEvent(self, event):
        """Handle application closing"""
        self.save_data()
        event.accept()

def main():
    app = QApplication(sys.argv)
    
    # Set application properties
    app.setApplicationName("نظام إدارة الموظفين المتكامل")
    app.setApplicationVersion("4.0")
    app.setOrganizationName("شركة التميز")
    
    # Set application style
    app.setStyle('Fusion')
    
    # Set application font with larger size
    font = QFont("Arial", 12)
    app.setFont(font)
    
    # Set application palette
    palette = QPalette()
    palette.setColor(QPalette.Window, QColor(248, 249, 250))
    palette.setColor(QPalette.WindowText, QColor(44, 62, 80))
    palette.setColor(QPalette.Base, QColor(255, 255, 255))
    palette.setColor(QPalette.AlternateBase, QColor(248, 249, 250))
    palette.setColor(QPalette.ToolTipBase, QColor(255, 255, 255))
    palette.setColor(QPalette.ToolTipText, QColor(44, 62, 80))
    palette.setColor(QPalette.Text, QColor(44, 62, 80))
    palette.setColor(QPalette.Button, QColor(248, 249, 250))
    palette.setColor(QPalette.ButtonText, QColor(44, 62, 80))
    palette.setColor(QPalette.BrightText, QColor(255, 0, 0))
    palette.setColor(QPalette.Link, QColor(76, 175, 80))
    palette.setColor(QPalette.Highlight, QColor(76, 175, 80))
    palette.setColor(QPalette.HighlightedText, QColor(255, 255, 255))
    app.setPalette(palette)
    
    # Create and show main window
    window = EnhancedEmployeeSystem()
    window.show()
    
    sys.exit(app.exec_())

if __name__ == "__main__":
    main()