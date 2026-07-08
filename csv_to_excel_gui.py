# -*- coding: UTF-8 -*-
'''
CSV to Excel Converter with Styling Options
A PyQt5 GUI application for converting CSV files to Excel with customizable styling
'''

import sys
import os
import csv
from pathlib import Path

from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QLineEdit, QFileDialog, QTabWidget,
    QGroupBox, QFormLayout, QFontComboBox, QSpinBox, QCheckBox,
    QColorDialog, QComboBox, QListWidget, QMessageBox, QProgressBar,
    QTextEdit
)
from PyQt5.QtCore import Qt, QThread, pyqtSignal
from PyQt5.QtGui import QFont, QColor

from pyexcelerate import Workbook, Style, Font as PyFont, Fill, Color as PyColor, Alignment, Format


class CSVToExcelConverter(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("CSV to Excel 转换器")
        self.setGeometry(100, 100, 800, 600)
        self.setStyleSheet("""
            QMainWindow {
                background-color: #ffffff;
                color: #333333;
            }
            QWidget {
                font-family: "Microsoft YaHei", "Segoe UI", sans-serif;
                font-size: 10pt;
            }
            QPushButton {
                background-color: #4a90e2;
                color: white;
                border: none;
                padding: 8px 16px;
                border-radius: 4px;
            }
            QPushButton:hover {
                background-color: #357abd;
            }
            QPushButton:pressed {
                background-color: #2a63a3;
            }
            QLineEdit, QTextEdit, QListWidget {
                background-color: #f8f8f8;
                border: 1px solid #cccccc;
                color: #333333;
                padding: 4px;
                border-radius: 3px;
            }
            QGroupBox {
                border: 1px solid #cccccc;
                margin-top: 10px;
                padding-top: 15px;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 10px;
                padding: 0 5px;
                color: #333333;
            }
            QTabWidget::pane {
                border: 1px solid #cccccc;
                border-radius: 3px;
            }
            QTabBar::tab {
                background: #f0f0f0;
                color: #333333;
                padding: 8px 16px;
                margin-right: 2px;
                border-top-left-radius: 3px;
                border-top-right-radius: 3px;
            }
            QTabBar::tab:selected {
                background: #4a90e2;
                color: white;
            }
            QProgressBar {
                border: 1px solid #cccccc;
                border-radius: 3px;
                text-align: center;
            }
            QProgressBar::chunk {
                background-color: #4a90e2;
                width: 10px;
            }
        """)
        
        self.csv_files = []
        self.output_dir = ""
        self.init_ui()
    
    def init_ui(self):
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)
        
        # 文件选择区域
        file_group = QGroupBox("文件选择")
        file_layout = QVBoxLayout()
        
        # CSV文件选择
        csv_layout = QHBoxLayout()
        csv_label = QLabel("CSV文件:")
        self.csv_line_edit = QLineEdit()
        self.csv_line_edit.setPlaceholderText("选择一个或多个CSV文件")
        self.csv_button = QPushButton("选择文件")
        self.csv_button.clicked.connect(self.select_csv_files)
        csv_layout.addWidget(csv_label)
        csv_layout.addWidget(self.csv_line_edit)
        csv_layout.addWidget(self.csv_button)
        file_layout.addLayout(csv_layout)
        
        # 输出目录选择
        output_layout = QHBoxLayout()
        output_label = QLabel("输出目录:")
        self.output_line_edit = QLineEdit()
        self.output_line_edit.setPlaceholderText("选择输出目录")
        self.output_button = QPushButton("选择目录")
        self.output_button.clicked.connect(self.select_output_dir)
        output_layout.addWidget(output_label)
        output_layout.addWidget(self.output_line_edit)
        output_layout.addWidget(self.output_button)
        file_layout.addLayout(output_layout)
        
        file_group.setLayout(file_layout)
        main_layout.addWidget(file_group)
        
        # 样式设置选项卡
        self.tab_widget = QTabWidget()
        
        # 表头样式设置
        self.header_tab = self.create_header_style_tab()
        self.tab_widget.addTab(self.header_tab, "表头样式")
        
        # 单元格样式设置
        self.cell_tab = self.create_cell_style_tab()
        self.tab_widget.addTab(self.cell_tab, "单元格样式")
        
        # 数字格式设置
        self.number_tab = self.create_number_format_tab()
        self.tab_widget.addTab(self.number_tab, "数字格式")
        
        main_layout.addWidget(self.tab_widget)
        
        # 转换按钮和进度条
        button_layout = QHBoxLayout()
        self.convert_button = QPushButton("开始转换")
        self.convert_button.clicked.connect(self.start_conversion)
        self.progress_bar = QProgressBar()
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        button_layout.addWidget(self.convert_button)
        button_layout.addWidget(self.progress_bar)
        main_layout.addLayout(button_layout)
        
        # 日志输出
        log_group = QGroupBox("操作日志")
        log_layout = QVBoxLayout()
        self.log_text = QTextEdit()
        self.log_text.setReadOnly(True)
        log_layout.addWidget(self.log_text)
        log_group.setLayout(log_layout)
        main_layout.addWidget(log_group)
    
    def create_header_style_tab(self):
        tab = QWidget()
        layout = QFormLayout(tab)
        
        # 字体选择
        self.header_font_combo = QFontComboBox()
        self.header_font_combo.setCurrentFont(QFont("Microsoft YaHei"))
        layout.addRow("字体:", self.header_font_combo)
        
        # 字体大小
        self.header_size_spin = QSpinBox()
        self.header_size_spin.setRange(8, 72)
        self.header_size_spin.setValue(10)
        layout.addRow("字体大小:", self.header_size_spin)
        
        # 粗体
        self.header_bold_check = QCheckBox("粗体")
        self.header_bold_check.setChecked(True)
        layout.addRow("粗体:", self.header_bold_check)
        
        # 字体颜色选择
        font_color_layout = QHBoxLayout()
        self.header_font_color_label = QLabel()
        self.header_font_color_label.setFixedSize(20, 20)
        self.header_font_color_label.setStyleSheet("background-color: black; border: 1px solid white;")
        self.header_font_color_button = QPushButton("选择字体颜色")
        self.header_font_color_button.clicked.connect(self.select_header_font_color)
        self.header_font_color = QColor(0, 0, 0)  # 黑色
        font_color_layout.addWidget(self.header_font_color_label)
        font_color_layout.addWidget(self.header_font_color_button)
        layout.addRow("字体颜色:", font_color_layout)
        
        # 背景颜色选择
        bg_color_layout = QHBoxLayout()
        self.header_bg_color_label = QLabel()
        self.header_bg_color_label.setFixedSize(20, 20)
        self.header_bg_color_label.setStyleSheet("background-color: white; border: 1px solid black;")
        self.header_bg_color_button = QPushButton("选择背景颜色")
        self.header_bg_color_button.clicked.connect(self.select_header_bg_color)
        self.header_bg_color = QColor(255, 255, 255)  # 白色
        bg_color_layout.addWidget(self.header_bg_color_label)
        bg_color_layout.addWidget(self.header_bg_color_button)
        layout.addRow("背景颜色:", bg_color_layout)
        
        # 对齐方式
        self.header_align_combo = QComboBox()
        self.header_align_combo.addItems(["居中", "左对齐", "右对齐"])
        self.header_align_combo.setCurrentIndex(0)
        layout.addRow("对齐方式:", self.header_align_combo)
        
        return tab
    
    def create_cell_style_tab(self):
        tab = QWidget()
        layout = QFormLayout(tab)
        
        # 字体选择
        self.cell_font_combo = QFontComboBox()
        self.cell_font_combo.setCurrentFont(QFont("Microsoft YaHei"))
        layout.addRow("字体:", self.cell_font_combo)
        
        # 字体大小
        self.cell_size_spin = QSpinBox()
        self.cell_size_spin.setRange(8, 72)
        self.cell_size_spin.setValue(9)
        layout.addRow("字体大小:", self.cell_size_spin)
        
        # 字体颜色选择
        font_color_layout = QHBoxLayout()
        self.cell_font_color_label = QLabel()
        self.cell_font_color_label.setFixedSize(20, 20)
        self.cell_font_color_label.setStyleSheet("background-color: black; border: 1px solid white;")
        self.cell_font_color_button = QPushButton("选择字体颜色")
        self.cell_font_color_button.clicked.connect(self.select_cell_font_color)
        self.cell_font_color = QColor(0, 0, 0)  # 黑色
        font_color_layout.addWidget(self.cell_font_color_label)
        font_color_layout.addWidget(self.cell_font_color_button)
        layout.addRow("字体颜色:", font_color_layout)
        
        # 背景颜色选择
        bg_color_layout = QHBoxLayout()
        self.cell_bg_color_label = QLabel()
        self.cell_bg_color_label.setFixedSize(20, 20)
        self.cell_bg_color_label.setStyleSheet("background-color: white; border: 1px solid black;")
        self.cell_bg_color_button = QPushButton("选择背景颜色")
        self.cell_bg_color_button.clicked.connect(self.select_cell_bg_color)
        self.cell_bg_color = QColor(255, 255, 255)  # 白色
        bg_color_layout.addWidget(self.cell_bg_color_label)
        bg_color_layout.addWidget(self.cell_bg_color_button)
        layout.addRow("背景颜色:", bg_color_layout)
        
        # 对齐方式
        self.cell_align_combo = QComboBox()
        self.cell_align_combo.addItems(["居中", "左对齐", "右对齐"])
        self.cell_align_combo.setCurrentIndex(0)
        layout.addRow("对齐方式:", self.cell_align_combo)
        
        return tab
    
    def create_number_format_tab(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)
        
        # 列名输入
        column_layout = QHBoxLayout()
        column_label = QLabel("数字格式列名 (每行列一个):")
        column_layout.addWidget(column_label)
        layout.addLayout(column_layout)
        
        self.number_columns_list = QListWidget()
        self.number_columns_list.setMaximumHeight(100)
        layout.addWidget(self.number_columns_list)
        
        # 添加/删除按钮
        button_layout = QHBoxLayout()
        self.add_column_button = QPushButton("添加列名")
        self.add_column_button.clicked.connect(self.add_number_column)
        self.remove_column_button = QPushButton("删除选中")
        self.remove_column_button.clicked.connect(self.remove_number_column)
        button_layout.addWidget(self.add_column_button)
        button_layout.addWidget(self.remove_column_button)
        layout.addLayout(button_layout)
        
        # 格式说明
        format_label = QLabel("数字格式将自动应用为 #,##0.00 (例如: 1,234.56)")
        layout.addWidget(format_label)
        
        return tab
    
    def select_header_font_color(self):
        color = QColorDialog.getColor(self.header_font_color, self, "选择表头字体颜色")
        if color.isValid():
            self.header_font_color = color
            self.header_font_color_label.setStyleSheet(f"background-color: {color.name()}; border: 1px solid white;")
    
    def select_header_bg_color(self):
        color = QColorDialog.getColor(self.header_bg_color, self, "选择表头背景颜色")
        if color.isValid():
            self.header_bg_color = color
            self.header_bg_color_label.setStyleSheet(f"background-color: {color.name()}; border: 1px solid black;")
    
    def select_cell_font_color(self):
        color = QColorDialog.getColor(self.cell_font_color, self, "选择单元格字体颜色")
        if color.isValid():
            self.cell_font_color = color
            self.cell_font_color_label.setStyleSheet(f"background-color: {color.name()}; border: 1px solid white;")
    
    def select_cell_bg_color(self):
        color = QColorDialog.getColor(self.cell_bg_color, self, "选择单元格背景颜色")
        if color.isValid():
            self.cell_bg_color = color
            self.cell_bg_color_label.setStyleSheet(f"background-color: {color.name()}; border: 1px solid black;")
    
    def add_number_column(self):
        column_name, ok = QInputDialog.getText(self, "添加列名", "请输入列名:")
        if ok and column_name.strip():
            self.number_columns_list.addItem(column_name.strip())
    
    def remove_number_column(self):
        current_row = self.number_columns_list.currentRow()
        if current_row >= 0:
            self.number_columns_list.takeItem(current_row)
    
    def select_csv_files(self):
        files, _ = QFileDialog.getOpenFileNames(
            self, "选择CSV文件", "", "CSV Files (*.csv);;All Files (*)"
        )
        if files:
            self.csv_files = files
            self.csv_line_edit.setText("; ".join([os.path.basename(f) for f in files]))
    
    def select_output_dir(self):
        directory = QFileDialog.getExistingDirectory(self, "选择输出目录")
        if directory:
            self.output_dir = directory
            self.output_line_edit.setText(directory)
    
    def start_conversion(self):
        if not self.csv_files:
            QMessageBox.warning(self, "警告", "请先选择CSV文件!")
            return
        
        if not self.output_dir:
            QMessageBox.warning(self, "警告", "请先选择输出目录!")
            return
        
        # 获取数字格式列名
        number_columns = []
        for i in range(self.number_columns_list.count()):
            number_columns.append(self.number_columns_list.item(i).text())
        
        # 创建转换线程
        self.converter = CSVConverterThread(
            self.csv_files,
            self.output_dir,
            self.get_header_style(),
            self.get_cell_style(),
            number_columns
        )
        self.converter.progress_updated.connect(self.update_progress)
        self.converter.log_message.connect(self.add_log_message)
        self.converter.conversion_finished.connect(self.conversion_complete)
        self.converter.start()
        
        self.convert_button.setEnabled(False)
        self.progress_bar.setValue(0)
        self.add_log_message("开始转换...")
    
    def get_header_style(self):
        font_family = self.header_font_combo.currentFont().family()
        font_size = self.header_size_spin.value()
        bold = self.header_bold_check.isChecked()
        font_color = self.header_font_color
        bg_color = self.header_bg_color
        
        alignment_map = {"居中": "center", "左对齐": "left", "右对齐": "right"}
        alignment = alignment_map[self.header_align_combo.currentText()]
        
        return {
            'font_family': font_family,
            'font_size': font_size,
            'bold': bold,
            'font_color': (font_color.red(), font_color.green(), font_color.blue()),
            'bg_color': (bg_color.red(), bg_color.green(), bg_color.blue()),
            'alignment': alignment
        }
    
    def get_cell_style(self):
        font_family = self.cell_font_combo.currentFont().family()
        font_size = self.cell_size_spin.value()
        font_color = self.cell_font_color
        bg_color = self.cell_bg_color
        
        alignment_map = {"居中": "center", "左对齐": "left", "右对齐": "right"}
        alignment = alignment_map[self.cell_align_combo.currentText()]
        
        return {
            'font_family': font_family,
            'font_size': font_size,
            'font_color': (font_color.red(), font_color.green(), font_color.blue()),
            'bg_color': (bg_color.red(), bg_color.green(), bg_color.blue()),
            'alignment': alignment
        }
    
    def update_progress(self, value):
        self.progress_bar.setValue(value)
    
    def add_log_message(self, message):
        self.log_text.append(message)
    
    def conversion_complete(self, success, message):
        self.convert_button.setEnabled(True)
        if success:
            QMessageBox.information(self, "完成", message)
        else:
            QMessageBox.critical(self, "错误", message)


class CSVConverterThread(QThread):
    progress_updated = pyqtSignal(int)
    log_message = pyqtSignal(str)
    conversion_finished = pyqtSignal(bool, str)
    
    def __init__(self, csv_files, output_dir, header_style, cell_style, number_columns):
        super().__init__()
        self.csv_files = csv_files
        self.output_dir = output_dir
        self.header_style = header_style
        self.cell_style = cell_style
        self.number_columns = number_columns
    
    def run(self):
        try:
            total_files = len(self.csv_files)
            
            for idx, csv_file in enumerate(self.csv_files):
                self.log_message.emit(f"处理文件: {os.path.basename(csv_file)}")
                
                # 读取CSV文件
                with open(csv_file, 'r', encoding='utf-8') as f:
                    rows = list(csv.reader(f))
                    if not rows:
                        continue
                    header = rows[0]
                    data = rows[1:]
                
                # 创建Excel工作簿
                wb = Workbook()
                sheet_name = os.path.splitext(os.path.basename(csv_file))[0]
                ws = wb.new_sheet(sheet_name[:31])  # Excel sheet name max 31 chars
                
                # 准备所有数据
                all_data = [header] + data
                
                # 创建样式对象
                header_py_style = self.create_header_style()
                cell_py_style = self.create_cell_style()
                number_py_style = self.create_number_style()
                
                # 找出需要数字格式的列索引
                number_col_indices = []
                for col_name in self.number_columns:
                    if col_name in header:
                        number_col_indices.append(header.index(col_name) + 1)  # +1 because Excel columns start at 1
                
                # 写入数据并应用样式
                total_rows = len(all_data)
                for row_idx, row_data in enumerate(all_data, start=1):
                    for col_idx, value in enumerate(row_data, start=1):
                        ws.set_cell_value(row_idx, col_idx, value)
                        
                        # 应用样式
                        if row_idx == 1:  # 表头行
                            ws.set_cell_style(row_idx, col_idx, header_py_style)
                        else:
                            if col_idx in number_col_indices:
                                # 尝试转换为数字
                                try:
                                    num_value = float(value.replace(',', '')) if value else 0.0
                                    ws.set_cell_value(row_idx, col_idx, num_value)
                                    ws.set_cell_style(row_idx, col_idx, number_py_style)
                                except (ValueError, AttributeError):
                                    ws.set_cell_style(row_idx, col_idx, cell_py_style)
                            else:
                                ws.set_cell_style(row_idx, col_idx, cell_py_style)
                
                # 保存文件
                output_path = os.path.join(self.output_dir, f"{sheet_name}.xlsx")
                wb.save(output_path)
                
                # 更新进度
                progress = int((idx + 1) / total_files * 100)
                self.progress_updated.emit(progress)
            
            self.conversion_finished.emit(True, f"成功转换 {total_files} 个文件!")
            
        except Exception as e:
            self.conversion_finished.emit(False, f"转换失败: {str(e)}")
    
    def create_header_style(self):
        alignment_map = {
            'center': Alignment(horizontal='center', vertical='center'),
            'left': Alignment(horizontal='left', vertical='center'),
            'right': Alignment(horizontal='right', vertical='center')
        }
        
        return Style(
            font=PyFont(
                family=self.header_style['font_family'],
                bold=self.header_style['bold'],
                size=self.header_style['font_size'],
                color=PyColor(*self.header_style['font_color'])
            ),
            fill=Fill(background=PyColor(*self.header_style['bg_color'])),
            alignment=alignment_map[self.header_style['alignment']]
        )
    
    def create_cell_style(self):
        alignment_map = {
            'center': Alignment(horizontal='center', vertical='center'),
            'left': Alignment(horizontal='left', vertical='center'),
            'right': Alignment(horizontal='right', vertical='center')
        }
        
        return Style(
            font=PyFont(
                size=self.cell_style['font_size'],
                color=PyColor(*self.cell_style['font_color'])
            ),
            fill=Fill(background=PyColor(*self.cell_style['bg_color'])),
            alignment=alignment_map[self.cell_style['alignment']]
        )
    
    def create_number_style(self):
        alignment_map = {
            'center': Alignment(horizontal='center', vertical='center'),
            'left': Alignment(horizontal='left', vertical='center'),
            'right': Alignment(horizontal='right', vertical='center')
        }
        
        # 使用cell_style的对齐方式
        alignment_key = self.cell_style['alignment']
        
        return Style(
            font=PyFont(
                size=self.cell_style['font_size'],
                color=PyColor(*self.cell_style['color'])
            ),
            alignment=alignment_map[alignment_key],
            format=Format('#,##0.00')
        )


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = CSVToExcelConverter()
    window.show()
    sys.exit(app.exec_())