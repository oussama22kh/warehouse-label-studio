import sys
import os
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QPushButton, QSlider, QSpinBox, QTableWidget, QTableWidgetItem,
    QComboBox, QDialog, QDialogButtonBox, QFormLayout, QFileDialog,
    QMessageBox, QScrollArea, QFrame, QGraphicsView, QGraphicsScene,
    QGraphicsRectItem, QGraphicsTextItem
)
from PyQt6.QtCore import Qt, QRectF, QSizeF, QPointF
from PyQt6.QtGui import QFont, QPainter, QPdfWriter, QPageSize, QPageLayout, QColor, QPen, QBrush, QPolygonF
from PyQt6.QtPrintSupport import QPrinter, QPrintDialog, QPrintPreviewDialog
import openpyxl

A4_WIDTH_MM = 210
A4_HEIGHT_MM = 297
MM_TO_PIXEL = 3.78


class Label:
    def __init__(self, location: str, arrow: str = "none"):
        self.location = location.upper()
        self.arrow = arrow.lower() if arrow else "none"


class LabelSettings:
    def __init__(self):
        self.rows_per_page = 5
        self.top_margin = 15
        self.bottom_margin = 15
        self.label_padding = 5
        self.cutting_gap = 5
        self.font_scale = 70


class AddLabelDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Add Label")
        layout = QFormLayout(self)
        
        self.location_input = QLabel()
        self.location_input.setText("")
        location_layout = QHBoxLayout()
        self.location_edit = QComboBox()
        self.location_edit.setEditable(True)
        self.location_edit.setPlaceholderText("Enter location (e.g., A-01-01)")
        location_layout.addWidget(self.location_edit)
        layout.addRow("Location:", location_layout)
        
        self.arrow_combo = QComboBox()
        self.arrow_combo.addItems(["None", "Up", "Down"])
        layout.addRow("Arrow Direction:", self.arrow_combo)
        
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addRow(buttons)
        
    def get_label(self):
        location = self.location_edit.currentText().strip()
        if not location:
            return None
        arrow_map = {"Up": "up", "Down": "down", "None": "none"}
        arrow = arrow_map[self.arrow_combo.currentText()]
        return Label(location, arrow)


class LabelGraphicsItem(QGraphicsRectItem):
    def __init__(self, label: Label, width_mm: float, height_mm: float, padding_mm: float, font_scale: float):
        super().__init__(0, 0, width_mm * MM_TO_PIXEL, height_mm * MM_TO_PIXEL)
        self.label_data = label
        self.width_mm = width_mm
        self.height_mm = height_mm
        self.padding_mm = padding_mm
        self.font_scale = font_scale
        self.setBrush(QBrush(QColor("#FFFFFF")))
        self.setPen(QPen(QColor("#000000"), 1))
        
    def paint(self, painter: QPainter, option, widget):
        painter.setBrush(QBrush(QColor("#FFFFFF")))
        painter.setPen(QPen(QColor("#000000"), 1))
        painter.drawRect(self.rect())
        
        font_height = int(self.height_mm * self.font_scale / 100 * MM_TO_PIXEL * 0.8)
        font = QFont("Arial", font_height, QFont.Weight.Bold)
        painter.setFont(font)
        
        location_text = self.label_data.location
        text_rect = QRectF(
            self.padding_mm * MM_TO_PIXEL,
            self.padding_mm * MM_TO_PIXEL,
            self.width_mm * MM_TO_PIXEL - self.padding_mm * MM_TO_PIXEL * 2 - (self.height_mm * 0.85 * MM_TO_PIXEL),
            self.height_mm * MM_TO_PIXEL - self.padding_mm * MM_TO_PIXEL * 2
        )
        
        painter.drawText(text_rect, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, location_text)
        
        if self.label_data.arrow in ["up", "down"]:
            arrow_size = self.height_mm * 0.85 * MM_TO_PIXEL
            arrow_x = self.width_mm * MM_TO_PIXEL - self.padding_mm * MM_TO_PIXEL - arrow_size
            arrow_y = (self.height_mm * MM_TO_PIXEL - arrow_size) / 2
            
            if self.label_data.arrow == "up":
                painter.setBrush(QBrush(QColor("#28A745")))
            else:
                painter.setBrush(QBrush(QColor("#DC3545")))
            
            painter.setPen(QPen(QColor("#000000"), 1))
            
            if self.label_data.arrow == "up":
                points = [
                    (arrow_x + arrow_size / 2, arrow_y),
                    (arrow_x + arrow_size, arrow_y + arrow_size),
                    (arrow_x, arrow_y + arrow_size)
                ]
            else:
                points = [
                    (arrow_x + arrow_size / 2, arrow_y + arrow_size),
                    (arrow_x + arrow_size, arrow_y),
                    (arrow_x, arrow_y)
                ]
            
            polygon = QPolygonF()
            for px, py in points:
                polygon.append(QPointF(px, py))
            painter.drawPolygon(polygon)
        
        pen = QPen(QColor("#333333"), 2)
        pen.setStyle(Qt.PenStyle.DashLine)
        painter.setPen(pen)
        y_line = int(self.height_mm * MM_TO_PIXEL - 1)
        painter.drawLine(0, y_line, int(self.width_mm * MM_TO_PIXEL), y_line)


class LabelPreviewWidget(QGraphicsView):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.scene = QGraphicsScene(self)
        self.setScene(self.scene)
        self.setRenderHint(QPainter.RenderHint.Antialiasing)
        self.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft)
        
    def update_preview(self, labels: list, settings: LabelSettings):
        self.scene.clear()
        
        left_margin_mm = 10
        right_margin_mm = 10
        
        available_width = A4_WIDTH_MM - left_margin_mm - right_margin_mm
        available_height = A4_HEIGHT_MM - settings.top_margin - settings.bottom_margin
        gap = settings.cutting_gap
        rows = settings.rows_per_page
        
        label_height = (available_height - (rows - 1) * gap) / rows if rows > 0 else available_height
        label_width = available_width
        
        page_width_px = A4_WIDTH_MM * MM_TO_PIXEL
        page_height_px = A4_HEIGHT_MM * MM_TO_PIXEL
        self.scene.setSceneRect(0, 0, page_width_px, page_height_px)
        
        left_margin_px = left_margin_mm * MM_TO_PIXEL
        top_margin_px = settings.top_margin * MM_TO_PIXEL
        
        for i, label in enumerate(labels[:rows]):
            y_pos = top_margin_px + i * (label_height + gap) * MM_TO_PIXEL
            item = LabelGraphicsItem(label, label_width, label_height, settings.label_padding, settings.font_scale)
            item.setPos(left_margin_px, y_pos)
            self.scene.addItem(item)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.labels = []
        self.settings = LabelSettings()
        
        self.setWindowTitle("Warehouse Label Studio")
        self.setMinimumSize(1200, 800)
        
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QHBoxLayout(central_widget)
        
        self.setup_sidebar()
        self.setup_preview_area()
        
        main_layout.addWidget(self.sidebar)
        main_layout.addWidget(self.preview_container, 1)
        
        self.update_dimensions()
        self.update_preview()
        
    def setup_sidebar(self):
        self.sidebar = QFrame()
        self.sidebar.setFrameShape(QFrame.Shape.StyledPanel)
        self.sidebar.setMaximumWidth(320)
        sidebar_layout = QVBoxLayout(self.sidebar)
        
        title = QLabel("Warehouse Label Studio")
        title.setStyleSheet("font-size: 18px; font-weight: bold; color: #1E3A5F;")
        sidebar_layout.addWidget(title)
        
        sidebar_layout.addSpacing(20)
        
        controls_group = QLabel("Layout Settings")
        controls_group.setStyleSheet("font-weight: bold; font-size: 14px;")
        sidebar_layout.addWidget(controls_group)
        
        self.rows_spin = QSpinBox()
        self.rows_spin.setRange(1, 10)
        self.rows_spin.setValue(5)
        self.rows_spin.valueChanged.connect(self.on_settings_changed)
        sidebar_layout.addWidget(QLabel("Rows per Page:"))
        sidebar_layout.addWidget(self.rows_spin)
        
        self.top_margin_slider = QSlider(Qt.Orientation.Horizontal)
        self.top_margin_slider.setRange(5, 30)
        self.top_margin_slider.setValue(15)
        self.top_margin_slider.valueChanged.connect(self.on_settings_changed)
        sidebar_layout.addWidget(QLabel("Top Margin (mm):"))
        sidebar_layout.addWidget(self.top_margin_slider)
        
        self.bottom_margin_slider = QSlider(Qt.Orientation.Horizontal)
        self.bottom_margin_slider.setRange(5, 30)
        self.bottom_margin_slider.setValue(15)
        self.bottom_margin_slider.valueChanged.connect(self.on_settings_changed)
        sidebar_layout.addWidget(QLabel("Bottom Margin (mm):"))
        sidebar_layout.addWidget(self.bottom_margin_slider)
        
        self.padding_slider = QSlider(Qt.Orientation.Horizontal)
        self.padding_slider.setRange(2, 15)
        self.padding_slider.setValue(5)
        self.padding_slider.valueChanged.connect(self.on_settings_changed)
        sidebar_layout.addWidget(QLabel("Label Padding (mm):"))
        sidebar_layout.addWidget(self.padding_slider)
        
        self.gap_slider = QSlider(Qt.Orientation.Horizontal)
        self.gap_slider.setRange(0, 20)
        self.gap_slider.setValue(5)
        self.gap_slider.valueChanged.connect(self.on_settings_changed)
        sidebar_layout.addWidget(QLabel("Cutting Gap (mm):"))
        sidebar_layout.addWidget(self.gap_slider)
        
        self.font_slider = QSlider(Qt.Orientation.Horizontal)
        self.font_slider.setRange(10, 100)
        self.font_slider.setValue(70)
        self.font_slider.valueChanged.connect(self.on_settings_changed)
        sidebar_layout.addWidget(QLabel("Font Size Scale (%):"))
        sidebar_layout.addWidget(self.font_slider)
        
        sidebar_layout.addSpacing(20)
        
        self.dimensions_label = QLabel()
        self.dimensions_label.setStyleSheet("font-weight: bold; color: #1E3A5F; padding: 10px; background: #F5F7FA; border-radius: 5px;")
        sidebar_layout.addWidget(self.dimensions_label)
        
        sidebar_layout.addSpacing(20)
        
        actions_group = QLabel("Actions")
        actions_group.setStyleSheet("font-weight: bold; font-size: 14px;")
        sidebar_layout.addWidget(actions_group)
        
        add_btn = QPushButton("Add Label")
        add_btn.setStyleSheet("background: #1E3A5F; color: white; padding: 10px; border-radius: 5px;")
        add_btn.clicked.connect(self.add_label)
        sidebar_layout.addWidget(add_btn)
        
        import_btn = QPushButton("Import Excel")
        import_btn.setStyleSheet("background: #6C757D; color: white; padding: 10px; border-radius: 5px;")
        import_btn.clicked.connect(self.import_excel)
        sidebar_layout.addWidget(import_btn)
        
        sidebar_layout.addSpacing(10)
        
        self.print_btn = QPushButton("Print")
        self.print_btn.setStyleSheet("background: #28A745; color: white; padding: 12px; border-radius: 5px; font-weight: bold;")
        self.print_btn.clicked.connect(self.print_labels)
        sidebar_layout.addWidget(self.print_btn)
        
        self.pdf_btn = QPushButton("Download PDF")
        self.pdf_btn.setStyleSheet("background: #007BFF; color: white; padding: 12px; border-radius: 5px; font-weight: bold;")
        self.pdf_btn.clicked.connect(self.download_pdf)
        sidebar_layout.addWidget(self.pdf_btn)
        
        sidebar_layout.addSpacing(20)
        
        labels_label = QLabel("Labels")
        labels_label.setStyleSheet("font-weight: bold; font-size: 14px;")
        sidebar_layout.addWidget(labels_label)
        
        self.labels_table = QTableWidget()
        self.labels_table.setColumnCount(3)
        self.labels_table.setHorizontalHeaderLabels(["Location", "Arrow", "Action"])
        self.labels_table.setMaximumHeight(200)
        sidebar_layout.addWidget(self.labels_table)
        
        sidebar_layout.addStretch()
        
    def setup_preview_area(self):
        self.preview_container = QFrame()
        self.preview_container.setFrameShape(QFrame.Shape.StyledPanel)
        layout = QVBoxLayout(self.preview_container)
        
        title = QLabel("Preview - A4 Paper")
        title.setStyleSheet("font-weight: bold; font-size: 16px;")
        layout.addWidget(title)
        
        self.preview = LabelPreviewWidget()
        layout.addWidget(self.preview)
        
    def on_settings_changed(self):
        self.settings.rows_per_page = self.rows_spin.value()
        self.settings.top_margin = self.top_margin_slider.value()
        self.settings.bottom_margin = self.bottom_margin_slider.value()
        self.settings.label_padding = self.padding_slider.value()
        self.settings.cutting_gap = self.gap_slider.value()
        self.settings.font_scale = self.font_slider.value()
        
        self.update_dimensions()
        self.update_preview()
        
    def update_dimensions(self):
        left_margin_mm = 10
        right_margin_mm = 10
        
        available_width = A4_WIDTH_MM - left_margin_mm - right_margin_mm
        available_height = A4_HEIGHT_MM - self.settings.top_margin - self.settings.bottom_margin
        gap = self.settings.cutting_gap
        rows = self.settings.rows_per_page
        
        label_height = (available_height - (rows - 1) * gap) / rows if rows > 0 else available_height
        label_width = available_width
        
        self.dimensions_label.setText(f"Label Size: {label_width:.1f}mm × {label_height:.1f}mm")
        
    def update_preview(self):
        self.update_labels_table()
        self.preview.update_preview(self.labels, self.settings)
        
    def update_labels_table(self):
        self.labels_table.setRowCount(len(self.labels))
        for i, label in enumerate(self.labels):
            self.labels_table.setItem(i, 0, QTableWidgetItem(label.location))
            arrow_text = "↑ Up" if label.arrow == "up" else "↓ Down" if label.arrow == "down" else "—"
            self.labels_table.setItem(i, 1, QTableWidgetItem(arrow_text))
            
            delete_btn = QPushButton("Delete")
            delete_btn.setStyleSheet("background: #DC3545; color: white; padding: 5px; border-radius: 3px;")
            delete_btn.clicked.connect(lambda checked, idx=i: self.delete_label(idx))
            self.labels_table.setCellWidget(i, 2, delete_btn)
        
    def add_label(self):
        dialog = AddLabelDialog(self)
        if dialog.exec():
            label = dialog.get_label()
            if label:
                self.labels.append(label)
                self.update_preview()
                
    def delete_label(self, index):
        if 0 <= index < len(self.labels):
            self.labels.pop(index)
            self.update_preview()
            
    def import_excel(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self, "Import Excel File", "", "Excel Files (*.xlsx *.xls)"
        )
        if not file_path:
            return
            
        try:
            wb = openpyxl.load_workbook(file_path)
            ws = wb.active
            
            headers = [cell.value for cell in ws[1]]
            location_col = None
            arrow_col = None
            
            for i, header in enumerate(headers):
                if header and "location" in str(header).lower():
                    location_col = i
                if header and "arrow" in str(header).lower():
                    arrow_col = i
            
            if location_col is None:
                QMessageBox.warning(self, "Error", "Could not find 'Location' column in Excel file")
                return
            
            imported = 0
            for row in ws.iter_rows(min_row=2, values_only=True):
                location = row[location_col] if location_col < len(row) else None
                if location:
                    arrow = row[arrow_col] if arrow_col is not None and arrow_col < len(row) else ""
                    self.labels.append(Label(str(location), str(arrow)))
                    imported += 1
            
            self.update_preview()
            QMessageBox.information(self, "Success", f"Imported {imported} labels successfully")
            
        except Exception as e:
            QMessageBox.critical(self, "Error", f"Failed to import Excel file: {str(e)}")
            
    def print_labels(self):
        if not self.labels:
            QMessageBox.warning(self, "No Labels", "Please add labels before printing")
            return
            
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        preview = QPrintPreviewDialog(printer, self)
        preview.setWindowTitle("Print Preview")
        preview.paintRequested.connect(self.render_to_printer)
        preview.exec()
        
    def render_to_printer(self, printer: QPrinter):
        painter = QPainter(printer)
        
        dpi = printer.resolution()
        mm_to_px = dpi / 25.4
        
        page_width_px = painter.viewport().width()
        page_height_px = painter.viewport().height()
        
        page_width_mm = page_width_px / mm_to_px
        page_height_mm = page_height_px / mm_to_px
        
        left_margin_mm = 10
        right_margin_mm = 10
        top_margin_mm = self.settings.top_margin
        bottom_margin_mm = self.settings.bottom_margin
        
        available_width = page_width_mm - left_margin_mm - right_margin_mm
        available_height = page_height_mm - top_margin_mm - bottom_margin_mm
        
        gap = self.settings.cutting_gap
        rows = self.settings.rows_per_page
        
        label_height = (available_height - (rows - 1) * gap) / rows if rows > 0 else available_height
        label_width = available_width
        
        left_margin_px = int(left_margin_mm * mm_to_px)
        top_margin_px = int(top_margin_mm * mm_to_px)
        
        labels_per_page = rows
        
        page = 0
        labels_on_page = 0
        
        for i, label in enumerate(self.labels):
            if labels_on_page >= labels_per_page:
                if i > 0:
                    printer.newPage()
                    painter = QPainter(printer)
                page += 1
                labels_on_page = 0
            
            y_pos = int(top_margin_px + labels_on_page * (label_height + gap) * mm_to_px)
            x_pos = left_margin_px
            
            label_width_px = int(label_width * mm_to_px)
            label_height_px = int(label_height * mm_to_px)
            
            painter.setBrush(QBrush(QColor("#FFFFFF")))
            painter.setPen(QPen(QColor("#000000"), 1))
            painter.drawRect(x_pos, y_pos, label_width_px, label_height_px)
            
            font_height = int(label_height * self.settings.font_scale / 100 * mm_to_px * 0.6)
            font = QFont("Arial", font_height, QFont.Weight.Bold)
            painter.setFont(font)
            
            padding_px = int(self.settings.label_padding * mm_to_px)
            text_x = x_pos + padding_px
            text_y = y_pos + padding_px
            text_width = int(label_width_px - padding_px * 2 - (label_height * 0.85 * mm_to_px))
            text_height = int(label_height_px - padding_px * 2)
            
            painter.drawText(text_x, text_y, text_width, text_height, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, label.location)
            
            if label.arrow in ["up", "down"]:
                arrow_size = label_height * 0.85 * mm_to_px
                arrow_x = x_pos + label_width_px - padding_px - arrow_size
                arrow_y = y_pos + (label_height_px - arrow_size) / 2
                
                if label.arrow == "up":
                    painter.setBrush(QBrush(QColor("#28A745")))
                else:
                    painter.setBrush(QBrush(QColor("#DC3545")))
                
                painter.setPen(QPen(QColor("#000000"), 1))
                
                if label.arrow == "up":
                    points = [
                        (arrow_x + arrow_size / 2, arrow_y),
                        (arrow_x + arrow_size, arrow_y + arrow_size),
                        (arrow_x, arrow_y + arrow_size)
                    ]
                else:
                    points = [
                        (arrow_x + arrow_size / 2, arrow_y + arrow_size),
                        (arrow_x + arrow_size, arrow_y),
                        (arrow_x, arrow_y)
                    ]
                
                polygon = QPolygonF()
                for px, py in points:
                    polygon.append(QPointF(px, py))
                painter.drawPolygon(polygon)
            
            pen = QPen(QColor("#333333"), 2)
            pen.setStyle(Qt.PenStyle.DashLine)
            painter.setPen(pen)
            y_line = y_pos + label_height_px - 1
            painter.drawLine(x_pos, y_line, x_pos + label_width_px, y_line)
            
            labels_on_page += 1
        
        painter.end()
        
    def download_pdf(self):
        if not self.labels:
            QMessageBox.warning(self, "No Labels", "Please add labels before downloading PDF")
            return
            
        file_path, _ = QFileDialog.getSaveFileName(
            self, "Save PDF", "warehouse-labels.pdf", "PDF Files (*.pdf)"
        )
        if not file_path:
            return
            
        writer = QPdfWriter(file_path)
        writer.setPageSize(QPageSize(QPageSize.PageSizeId.A4))
        writer.setResolution(300)
        
        painter = QPainter(writer)
        
        dpi = 300
        mm_to_px = dpi / 25.4
        
        page_width_px = painter.viewport().width()
        page_height_px = painter.viewport().height()
        
        page_width_mm = page_width_px / mm_to_px
        page_height_mm = page_height_px / mm_to_px
        
        left_margin_mm = 10
        right_margin_mm = 10
        top_margin_mm = self.settings.top_margin
        bottom_margin_mm = self.settings.bottom_margin
        
        available_width = page_width_mm - left_margin_mm - right_margin_mm
        available_height = page_height_mm - top_margin_mm - bottom_margin_mm
        
        gap = self.settings.cutting_gap
        rows = self.settings.rows_per_page
        
        label_height = (available_height - (rows - 1) * gap) / rows if rows > 0 else available_height
        label_width = available_width
        
        left_margin_px = int(left_margin_mm * mm_to_px)
        top_margin_px = int(top_margin_mm * mm_to_px)
        
        labels_per_page = rows
        
        page = 0
        labels_on_page = 0
        
        for i, label in enumerate(self.labels):
            if labels_on_page >= labels_per_page:
                if i > 0:
                    writer.newPage()
                    painter = QPainter(writer)
                page += 1
                labels_on_page = 0
            
            y_pos = int(top_margin_px + labels_on_page * (label_height + gap) * mm_to_px)
            x_pos = left_margin_px
            
            label_width_px = int(label_width * mm_to_px)
            label_height_px = int(label_height * mm_to_px)
            
            painter.setBrush(QBrush(QColor("#FFFFFF")))
            painter.setPen(QPen(QColor("#000000"), 1))
            painter.drawRect(x_pos, y_pos, label_width_px, label_height_px)
            
            font_height = int(label_height * self.settings.font_scale / 100 * mm_to_px * 0.6)
            font = QFont("Arial", font_height, QFont.Weight.Bold)
            painter.setFont(font)
            
            padding_px = int(self.settings.label_padding * mm_to_px)
            text_x = x_pos + padding_px
            text_y = y_pos + padding_px
            text_width = int(label_width_px - padding_px * 2 - (label_height * 0.85 * mm_to_px))
            text_height = int(label_height_px - padding_px * 2)
            
            painter.drawText(text_x, text_y, text_width, text_height, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, label.location)
            
            if label.arrow in ["up", "down"]:
                arrow_size = label_height * 0.85 * mm_to_px
                arrow_x = x_pos + label_width_px - padding_px - arrow_size
                arrow_y = y_pos + (label_height_px - arrow_size) / 2
                
                if label.arrow == "up":
                    painter.setBrush(QBrush(QColor("#28A745")))
                else:
                    painter.setBrush(QBrush(QColor("#DC3545")))
                
                painter.setPen(QPen(QColor("#000000"), 1))
                
                if label.arrow == "up":
                    points = [
                        (arrow_x + arrow_size / 2, arrow_y),
                        (arrow_x + arrow_size, arrow_y + arrow_size),
                        (arrow_x, arrow_y + arrow_size)
                    ]
                else:
                    points = [
                        (arrow_x + arrow_size / 2, arrow_y + arrow_size),
                        (arrow_x + arrow_size, arrow_y),
                        (arrow_x, arrow_y)
                    ]
                
                polygon = QPolygonF()
                for px, py in points:
                    polygon.append(QPointF(px, py))
                painter.drawPolygon(polygon)
            
            pen = QPen(QColor("#333333"), 2)
            pen.setStyle(Qt.PenStyle.DashLine)
            painter.setPen(pen)
            y_line = y_pos + label_height_px - 1
            painter.drawLine(x_pos, y_line, x_pos + label_width_px, y_line)
            
            labels_on_page += 1
        
        painter.end()
        
        QMessageBox.information(self, "Success", f"PDF saved to: {file_path}")


if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    window = MainWindow()
    window.show()
    sys.exit(app.exec())
