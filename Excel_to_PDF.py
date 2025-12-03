import sys
import os
from PyQt5.QtWidgets import (QApplication, QMainWindow, QPushButton, QFileDialog,
                             QVBoxLayout, QHBoxLayout, QWidget, QLineEdit, QLabel,
                             QMessageBox, QStatusBar, QProgressBar, QFrame, QCheckBox)
from PyQt5.QtCore import Qt, QThread, pyqtSignal
import win32com.client
import pythoncom

class ConvertThread(QThread):
    progress = pyqtSignal(int)
    status = pyqtSignal(str)
    finished = pyqtSignal(bool, str)

    def __init__(self, path, is_file, add_borders=False):
        super().__init__()
        self.path = path
        self.is_file = is_file
        self.add_borders = add_borders

    def run(self):
        pythoncom.CoInitialize()
        excel = None
        try:
            excel = win32com.client.Dispatch("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False

            if self.is_file:
                self.convert_single_file(excel, self.path)
                self.progress.emit(100)
            else:
                excel_files = [f for f in os.listdir(self.path) if f.endswith(('.xlsx', '.xls'))]
                total = len(excel_files)
                for i, file in enumerate(excel_files):
                    self.status.emit(f'正在转换: {file}')
                    file_path = os.path.join(self.path, file)
                    self.convert_single_file(excel, file_path)
                    self.progress.emit(int((i + 1) / total * 100))
            
            self.finished.emit(True, "转换完成！")
        except Exception as e:
            self.finished.emit(False, str(e))
        finally:
            if excel:
                try:
                    excel.Quit()
                except:
                    pass
            pythoncom.CoUninitialize()

    def convert_single_file(self, excel, file_path):
        if not file_path.endswith(('.xlsx', '.xls')) or file_path.startswith('~$'):
            return

        abs_path = os.path.abspath(file_path)
        pdf_path = os.path.splitext(abs_path)[0] + '.pdf'
        
        wb = None
        try:
            wb = excel.Workbooks.Open(abs_path)
            
            if self.add_borders:
                try:
                    # xlContinuous = 1, xlThin = 2
                    for sheet in wb.Sheets:
                        # 仅处理可见工作表
                        if sheet.Visible == -1:
                            used_range = sheet.UsedRange
                            # 检查是否有内容
                            if used_range.Count > 1 or used_range.Value is not None:
                                used_range.Borders.LineStyle = 1
                                used_range.Borders.Weight = 2
                except Exception as e:
                    print(f"添加边框警告: {str(e)}")

            wb.ExportAsFixedFormat(0, pdf_path)
        except Exception as e:
            raise e
        finally:
            if wb:
                wb.Close(False)

class ExcelToPdfConverter(QMainWindow):
    def __init__(self):
        super().__init__()
        self.initUI()
        self.setAcceptDrops(True)

    def initUI(self):
        self.setWindowTitle('Excel转PDF工具')
        self.setGeometry(300, 300, 600, 450)
        self.setMinimumSize(600, 750)
        
        # 设置整体样式
        self.setStyleSheet("""
            QMainWindow {
                background-color: #f5f6fa;
            }
            QWidget {
                font-family: 'Segoe UI', 'Microsoft YaHei', sans-serif;
                font-size: 14px;
            }
            QFrame#DropArea {
                border: 2px dashed #a4b0be;
                border-radius: 10px;
                background-color: #ffffff;
            }
            QFrame#DropArea:hover {
                border-color: #2ecc71;
                background-color: #f0fff4;
            }
            QLineEdit {
                padding: 10px;
                border: 1px solid #dcdde1;
                border-radius: 5px;
                background-color: white;
                color: #2f3542;
            }
            QPushButton {
                padding: 10px 20px;
                border-radius: 5px;
                font-weight: bold;
                border: none;
            }
            QPushButton#SelectBtn {
                background-color: #747d8c;
                color: white;
            }
            QPushButton#SelectBtn:hover {
                background-color: #57606f;
            }
            QPushButton#ConvertBtn {
                background-color: #2ecc71;
                color: white;
                font-size: 16px;
                padding: 12px;
            }
            QPushButton#ConvertBtn:hover {
                background-color: #27ae60;
            }
            QPushButton#ConvertBtn:disabled {
                background-color: #bdc3c7;
            }
            QProgressBar {
                border: none;
                background-color: #dfe4ea;
                border-radius: 5px;
                height: 10px;
                text-align: center;
            }
            QProgressBar::chunk {
                background-color: #2ecc71;
                border-radius: 5px;
            }
            QLabel#Title {
                font-size: 24px;
                font-weight: bold;
                color: #2f3542;
                margin-bottom: 20px;
            }
            QLabel#Subtitle {
                color: #747d8c;
            }
            QCheckBox {
                font-size: 14px;
                color: #2f3542;
                spacing: 8px;
            }
            QCheckBox::indicator {
                width: 18px;
                height: 18px;
            }
        """)

        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        layout = QVBoxLayout(central_widget)
        layout.setSpacing(20)
        layout.setContentsMargins(40, 40, 40, 40)

        # 标题
        title_label = QLabel('Excel 转 PDF 转换器')
        title_label.setObjectName('Title')
        title_label.setAlignment(Qt.AlignCenter)
        layout.addWidget(title_label)

        # 拖放区域
        self.drop_area = QFrame()
        self.drop_area.setObjectName('DropArea')
        drop_layout = QVBoxLayout(self.drop_area)
        
        drop_icon = QLabel('📂')
        drop_icon.setStyleSheet("font-size: 48px;")
        drop_icon.setAlignment(Qt.AlignCenter)
        
        drop_text = QLabel('拖拽文件/文件夹到此处\n或点击下方按钮选择')
        drop_text.setObjectName('Subtitle')
        drop_text.setAlignment(Qt.AlignCenter)
        
        drop_layout.addStretch()
        drop_layout.addWidget(drop_icon)
        drop_layout.addWidget(drop_text)
        drop_layout.addStretch()
        
        layout.addWidget(self.drop_area, 1)

        # 路径显示
        self.path_input = QLineEdit()
        self.path_input.setPlaceholderText('未选择文件...')
        self.path_input.setReadOnly(True)
        layout.addWidget(self.path_input)

        # 按钮区域
        btn_layout = QHBoxLayout()
        select_file_btn = QPushButton('选择文件')
        select_file_btn.setObjectName('SelectBtn')
        select_file_btn.clicked.connect(self.select_file)
        
        select_folder_btn = QPushButton('选择文件夹')
        select_folder_btn.setObjectName('SelectBtn')
        select_folder_btn.clicked.connect(self.select_folder)
        
        btn_layout.addWidget(select_file_btn)
        btn_layout.addWidget(select_folder_btn)
        layout.addLayout(btn_layout)

        # 选项区域
        options_layout = QHBoxLayout()
        self.add_borders_cb = QCheckBox("添加边框")
        self.add_borders_cb.setToolTip("勾选后，将在转换时自动为所有有内容的单元格添加黑色边框")
        options_layout.addWidget(self.add_borders_cb)
        options_layout.addStretch()
        layout.addLayout(options_layout)

        # 转换按钮
        self.convert_btn = QPushButton('开始转换')
        self.convert_btn.setObjectName('ConvertBtn')
        self.convert_btn.clicked.connect(self.start_conversion)
        layout.addWidget(self.convert_btn)

        # 进度条
        self.progress_bar = QProgressBar()
        self.progress_bar.hide()
        layout.addWidget(self.progress_bar)

        # 状态栏
        self.statusBar = QStatusBar()
        self.setStatusBar(self.statusBar)
        self.statusBar.showMessage('准备就绪')

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.accept()
            self.drop_area.setStyleSheet("""
                QFrame#DropArea {
                    border: 2px dashed #2ecc71;
                    border-radius: 10px;
                    background-color: #f0fff4;
                }
            """)
        else:
            event.ignore()

    def dragLeaveEvent(self, event):
        self.drop_area.setStyleSheet("""
            QFrame#DropArea {
                border: 2px dashed #a4b0be;
                border-radius: 10px;
                background-color: #ffffff;
            }
            QFrame#DropArea:hover {
                border-color: #2ecc71;
                background-color: #f0fff4;
            }
        """)

    def dropEvent(self, event):
        self.dragLeaveEvent(event) # 恢复样式
        files = [u.toLocalFile() for u in event.mimeData().urls()]
        if files:
            path = files[0]
            if os.path.isfile(path) and path.endswith(('.xlsx', '.xls')):
                self.path_input.setText(path)
                self.statusBar.showMessage(f'已选择文件: {os.path.basename(path)}')
            elif os.path.isdir(path):
                self.path_input.setText(path)
                self.statusBar.showMessage(f'已选择文件夹: {os.path.basename(path)}')
            else:
                self.statusBar.showMessage('不支持的文件格式')

    def select_file(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self, "选择Excel文件", "", "Excel Files (*.xlsx *.xls)"
        )
        if file_path:
            self.path_input.setText(file_path)
            self.statusBar.showMessage(f'已选择文件: {os.path.basename(file_path)}')

    def select_folder(self):
        folder_path = QFileDialog.getExistingDirectory(self, "选择文件夹")
        if folder_path:
            self.path_input.setText(folder_path)
            self.statusBar.showMessage(f'已选择文件夹: {os.path.basename(folder_path)}')

    def start_conversion(self):
        path = self.path_input.text()
        if not path:
            QMessageBox.warning(self, '提示', '请先选择Excel文件或文件夹！')
            return

        self.convert_btn.setEnabled(False)
        self.progress_bar.setValue(0)
        self.progress_bar.show()
        
        is_file = os.path.isfile(path)
        add_borders = self.add_borders_cb.isChecked()
        
        self.thread = ConvertThread(path, is_file, add_borders)
        self.thread.progress.connect(self.progress_bar.setValue)
        self.thread.status.connect(self.statusBar.showMessage)
        self.thread.finished.connect(self.conversion_finished)
        self.thread.start()

    def conversion_finished(self, success, message):
        self.convert_btn.setEnabled(True)
        if success:
            self.statusBar.showMessage('转换完成')
            QMessageBox.information(self, '成功', message)
        else:
            self.statusBar.showMessage('转换失败')
            QMessageBox.critical(self, '错误', f'转换出错: {message}')
        self.progress_bar.hide()

if __name__ == '__main__':
    app = QApplication(sys.argv)
    app.setStyle('Fusion')  # 使用Fusion风格，跨平台一致性好
    ex = ExcelToPdfConverter()
    ex.show()
    sys.exit(app.exec_())
