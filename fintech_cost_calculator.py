import sys
import pandas as pd
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QPushButton, QLabel, QVBoxLayout, QWidget,
    QListWidget, QTableWidget, QTableWidgetItem, QDateTimeEdit, QStackedWidget, 
    QMessageBox, QComboBox, QFileDialog, QSpinBox, QDoubleSpinBox, QHBoxLayout,
    QProgressBar, QTextEdit, QScrollArea, QGridLayout, QLineEdit, QFrame,
    QGraphicsDropShadowEffect, QSizePolicy, QCheckBox, QButtonGroup, QRadioButton
)
from PyQt5.QtCore import QDateTime, Qt, QTimer, pyqtSignal, QPropertyAnimation, QEasingCurve, QRect
from PyQt5.QtGui import QFont, QPalette, QColor, QPainter, QPen, QBrush, QPixmap, QLinearGradient
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name
from openpyxl import load_workbook

class ProgressStepper(QWidget):
    """Visual progress stepper for the 6-step workflow"""
    def __init__(self):
        super().__init__()
        self.current_step = 0
        self.steps = ["Markets", "Audiences", "CPI Config", "Timing", "Values", "Process"]
        self.init_ui()
    
    def init_ui(self):
        self.setFixedHeight(80)
        self.setStyleSheet("""
            ProgressStepper {
                background: rgba(30, 41, 59, 0.8);
                border-bottom: 1px solid rgba(0, 212, 255, 0.3);
                border-radius: 0px;
            }
        """)
    
    def set_step(self, step):
        self.current_step = step
        self.update()
    
    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        
        # Colors
        primary_bg = QColor(15, 23, 42)
        secondary_bg = QColor(30, 41, 59)
        neon_blue = QColor(0, 212, 255)
        completed_color = QColor(46, 213, 115)
        text_inactive = QColor(148, 163, 184)
        
        # Draw background
        painter.fillRect(self.rect(), secondary_bg)
        
        # Calculate positions
        width = self.width()
        height = self.height()
        step_width = width // len(self.steps)
        
        for i, step in enumerate(self.steps):
            x = i * step_width + step_width // 2
            y = height // 2
            
            # Draw connecting line (except for last step)
            if i < len(self.steps) - 1:
                line_start_x = x + 20
                line_end_x = (i + 1) * step_width + step_width // 2 - 20
                
                if i < self.current_step:
                    painter.setPen(QPen(completed_color, 2))
                elif i == self.current_step - 1:
                    painter.setPen(QPen(neon_blue, 2))
                else:
                    painter.setPen(QPen(text_inactive, 1))
                
                painter.drawLine(line_start_x, y, line_end_x, y)
            
            # Draw step circle
            circle_radius = 18
            if i < self.current_step:
                # Completed step
                painter.setBrush(QBrush(completed_color))
                painter.setPen(QPen(completed_color, 2))
                painter.drawEllipse(x - circle_radius, y - circle_radius, 
                                  circle_radius * 2, circle_radius * 2)
                
                # Draw checkmark
                painter.setPen(QPen(primary_bg, 3))
                painter.drawLine(x - 8, y, x - 3, y + 5)
                painter.drawLine(x - 3, y + 5, x + 8, y - 6)
                
            elif i == self.current_step:
                # Current step
                painter.setBrush(QBrush(neon_blue))
                painter.setPen(QPen(neon_blue, 3))
                painter.drawEllipse(x - circle_radius, y - circle_radius, 
                                  circle_radius * 2, circle_radius * 2)
                
                # Draw step number
                painter.setPen(QPen(primary_bg))
                painter.setFont(QFont("Arial", 10, QFont.Bold))
                painter.drawText(x - 5, y + 4, str(i + 1))
                
            else:
                # Future step
                painter.setBrush(QBrush(text_inactive))
                painter.setPen(QPen(text_inactive, 1))
                painter.drawEllipse(x - circle_radius, y - circle_radius, 
                                  circle_radius * 2, circle_radius * 2)
                
                # Draw step number
                painter.setPen(QPen(primary_bg))
                painter.setFont(QFont("Arial", 9))
                painter.drawText(x - 5, y + 3, str(i + 1))
            
            # Draw step label
            if i == self.current_step:
                painter.setPen(QPen(neon_blue))
                painter.setFont(QFont("Arial", 9, QFont.Bold))
            elif i < self.current_step:
                painter.setPen(QPen(completed_color))
                painter.setFont(QFont("Arial", 9))
            else:
                painter.setPen(QPen(text_inactive))
                painter.setFont(QFont("Arial", 9))
            
            text_rect = painter.fontMetrics().boundingRect(step)
            painter.drawText(x - text_rect.width() // 2, y + 35, step)

class SelectionCard(QFrame):
    """Reusable card component with hover effects and selection states"""
    clicked = pyqtSignal(str)
    
    def __init__(self, title, subtitle="", emoji="", selectable=True):
        super().__init__()
        self.title = title
        self.subtitle = subtitle
        self.emoji = emoji
        self.selectable = selectable
        self.selected = False
        self.init_ui()
    
    def init_ui(self):
        self.setFixedSize(220, 130)
        self.setFrameStyle(QFrame.Box)
        self.setStyleSheet(self.get_base_style())
        
        layout = QVBoxLayout()
        layout.setContentsMargins(18, 12, 18, 12)
        
        # Emoji
        if self.emoji:
            emoji_label = QLabel(self.emoji)
            emoji_label.setAlignment(Qt.AlignCenter)
            emoji_label.setStyleSheet("font-size: 24px; margin-bottom: 5px;")
            layout.addWidget(emoji_label)
        
        # Title
        title_label = QLabel(self.title)
        title_label.setAlignment(Qt.AlignCenter)
        title_label.setWordWrap(True)
        title_label.setStyleSheet("font-size: 12px; font-weight: bold; color: #e2e8f0; margin-bottom: 2px;")
        layout.addWidget(title_label)
        
        # Subtitle
        if self.subtitle:
            subtitle_label = QLabel(self.subtitle)
            subtitle_label.setAlignment(Qt.AlignCenter)
            subtitle_label.setWordWrap(True)
            subtitle_label.setStyleSheet("font-size: 10px; color: #94a3b8; margin-top: 2px;")
            layout.addWidget(subtitle_label)
        
        self.setLayout(layout)
        
        # Add drop shadow
        shadow = QGraphicsDropShadowEffect()
        shadow.setBlurRadius(10)
        shadow.setColor(QColor(0, 0, 0, 80))
        shadow.setOffset(0, 4)
        self.setGraphicsEffect(shadow)
    
    def get_base_style(self):
        if self.selected:
            return """
                SelectionCard {
                    background: rgba(51, 65, 85, 0.95);
                    border: 3px solid #00d4ff;
                    border-radius: 12px;
                }
                SelectionCard:hover {
                    background: rgba(51, 65, 85, 1);
                    border: 3px solid #00d4ff;
                }
            """
        else:
            return """
                SelectionCard {
                    background: rgba(30, 41, 59, 0.8);
                    border: 1px solid rgba(71, 85, 105, 0.5);
                    border-radius: 12px;
                }
                SelectionCard:hover {
                    background: rgba(51, 65, 85, 0.9);
                    border: 2px solid #00d4ff;
                }
            """
    
    def set_selected(self, selected):
        self.selected = selected
        self.setStyleSheet(self.get_base_style())
    
    def mousePressEvent(self, event):
        if self.selectable and event.button() == Qt.LeftButton:
            self.clicked.emit(self.title)
        super().mousePressEvent(event)

class SelectionChip(QFrame):
    """Reusable selection chip component with remove functionality"""
    remove_clicked = pyqtSignal(str)
    
    def __init__(self, text):
        super().__init__()
        self.text = text
        self.init_ui()
    
    def init_ui(self):
        self.setFixedHeight(32)
        self.setStyleSheet("""
            SelectionChip {
                background: rgba(0, 212, 255, 0.2);
                border: 1px solid #00d4ff;
                border-radius: 16px;
                margin: 2px;
            }
        """)
        
        layout = QHBoxLayout()
        layout.setContentsMargins(12, 4, 8, 4)
        layout.setSpacing(6)
        
        # Text label
        label = QLabel(self.text)
        label.setStyleSheet("color: #00d4ff; font-size: 11px; font-weight: 500;")
        layout.addWidget(label)
        
        # Remove button
        remove_btn = QPushButton("×")
        remove_btn.setFixedSize(20, 20)
        remove_btn.setStyleSheet("""
            QPushButton {
                background: rgba(255, 71, 87, 0.8);
                color: white;
                border: none;
                border-radius: 10px;
                font-size: 14px;
                font-weight: bold;
            }
            QPushButton:hover {
                background: #ff4757;
            }
        """)
        remove_btn.clicked.connect(lambda: self.remove_clicked.emit(self.text))
        layout.addWidget(remove_btn)
        
        self.setLayout(layout)

class MessageCard(QFrame):
    """Styled message card for errors, warnings, and success messages"""
    def __init__(self, message, message_type="info"):
        super().__init__()
        self.message = message
        self.message_type = message_type
        self.init_ui()
    
    def init_ui(self):
        self.setFrameStyle(QFrame.Box)
        
        colors = {
            "error": {"bg": "rgba(255, 71, 87, 0.1)", "border": "#ff4757", "text": "#ff6b7a"},
            "warning": {"bg": "rgba(255, 165, 2, 0.1)", "border": "#ffa502", "text": "#ffc048"},
            "success": {"bg": "rgba(46, 213, 115, 0.1)", "border": "#2ed573", "text": "#55efc4"},
            "info": {"bg": "rgba(0, 212, 255, 0.1)", "border": "#00d4ff", "text": "#74b9ff"}
        }
        
        color_set = colors.get(self.message_type, colors["info"])
        
        self.setStyleSheet(f"""
            MessageCard {{
                background: {color_set["bg"]};
                border: 1px solid {color_set["border"]};
                border-radius: 8px;
                padding: 12px;
                margin: 8px 0;
            }}
        """)
        
        layout = QHBoxLayout()
        layout.setContentsMargins(12, 8, 12, 8)
        
        # Icon
        icons = {"error": "⚠", "warning": "⚠", "success": "✓", "info": "ℹ"}
        icon_label = QLabel(icons.get(self.message_type, "ℹ"))
        icon_label.setStyleSheet(f"font-size: 16px; color: {color_set['text']};")
        layout.addWidget(icon_label)
        
        # Message
        message_label = QLabel(self.message)
        message_label.setWordWrap(True)
        message_label.setStyleSheet(f"color: {color_set['text']}; font-size: 12px; margin-left: 8px;")
        layout.addWidget(message_label)
        
        self.setLayout(layout)

class AnimatedProgressWidget(QWidget):
    """Modern animated progress widget for Step 6"""
    def __init__(self):
        super().__init__()
        self.progress = 0
        self.processing_steps = [
            "Loading survey data...",
            "Processing market configurations...",
            "Calculating CPI periods...",
            "Generating cost sheets...",
            "Applying formatting...",
            "Finalizing output..."
        ]
        self.current_step = 0
        self.timer = QTimer()
        self.timer.timeout.connect(self.update_progress)
        self.init_ui()
    
    def init_ui(self):
        self.setFixedSize(400, 300)
        self.setStyleSheet("""
            AnimatedProgressWidget {
                background: rgba(30, 41, 59, 0.9);
                border: 1px solid rgba(0, 212, 255, 0.3);
                border-radius: 16px;
            }
        """)
        
        layout = QVBoxLayout()
        layout.setAlignment(Qt.AlignCenter)
        layout.setSpacing(20)
        
        # Title
        title = QLabel("Processing Survey Data")
        title.setAlignment(Qt.AlignCenter)
        title.setStyleSheet("font-size: 18px; font-weight: bold; color: #00d4ff; margin-bottom: 10px;")
        layout.addWidget(title)
        
        # Progress circle would go here (simplified with text for now)
        self.progress_label = QLabel("0%")
        self.progress_label.setAlignment(Qt.AlignCenter)
        self.progress_label.setStyleSheet("font-size: 36px; font-weight: bold; color: #00d4ff; margin: 20px;")
        layout.addWidget(self.progress_label)
        
        # Current step
        self.step_label = QLabel("Initializing...")
        self.step_label.setAlignment(Qt.AlignCenter)
        self.step_label.setStyleSheet("font-size: 14px; color: #e2e8f0; margin-bottom: 20px;")
        layout.addWidget(self.step_label)
        
        # Estimated time
        self.time_label = QLabel("Estimated time: 30 seconds")
        self.time_label.setAlignment(Qt.AlignCenter)
        self.time_label.setStyleSheet("font-size: 12px; color: #94a3b8;")
        layout.addWidget(self.time_label)
        
        self.setLayout(layout)
    
    def start_processing(self):
        self.progress = 0
        self.current_step = 0
        self.timer.start(500)  # Update every 500ms
    
    def update_progress(self):
        self.progress += 16  # Roughly 6 steps * 16 = 96%
        if self.progress >= 100:
            self.progress = 100
            self.timer.stop()
        
        self.progress_label.setText(f"{self.progress}%")
        
        if self.current_step < len(self.processing_steps):
            self.step_label.setText(self.processing_steps[self.current_step])
            if self.progress >= (self.current_step + 1) * 16:
                self.current_step += 1

class FintechCostCalculator(QMainWindow):
    def __init__(self):
        super().__init__()
        print("Initializing Fintech Cost Calculator...")  
        self.setWindowTitle("Study Cost Calculator - Fintech Edition")
        
        # Fix window sizing to ensure navigation buttons are always visible
        self.setGeometry(100, 100, 1200, 950)  # Increased height from 800 to 950
        self.setMinimumSize(1200, 900)  # Ensure minimum size accommodates all content
        
        # Ensure window is properly resizable
        from PyQt5.QtWidgets import QSizePolicy
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        
        # Apply fintech theme
        self.apply_fintech_theme()
        
        # Initialize data storage (keeping all original functionality)
        self.selected_markets = []
        self.selected_audiences = []
        self.market_audience_combinations = []
        self.audience_cpi_counts = {}
        self.cpi_time_inputs = {}
        self.cpi_values = {}
        self.configuration_data = []
        self.survey_file_path = ""
        
        # Initialize UI
        self.init_ui()
        
        print("Fintech Cost Calculator initialized successfully!")
    
    def apply_fintech_theme(self):
        """Apply the fintech color scheme and styling"""
        self.setStyleSheet("""
            QMainWindow {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:1,
                    stop:0 #0f172a, stop:1 #1e293b);
            }
            
            QWidget {
                background: transparent;
                color: #e2e8f0;
                font-family: 'Segoe UI', 'Arial', sans-serif;
            }
            
            QPushButton {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                    stop:0 rgba(0, 212, 255, 0.8), stop:1 rgba(0, 170, 204, 0.8));
                border: 1px solid #00d4ff;
                border-radius: 8px;
                color: white;
                font-weight: 600;
                font-size: 13px;
                padding: 10px 20px;
                min-width: 100px;
            }
            
            QPushButton:hover {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                    stop:0 rgba(0, 212, 255, 1), stop:1 rgba(0, 170, 204, 1));
                border: 2px solid #00d4ff;
            }
            
            QPushButton:pressed {
                background: rgba(0, 170, 204, 0.6);
            }
            
            QPushButton:disabled {
                background: rgba(71, 85, 105, 0.5);
                border: 1px solid rgba(71, 85, 105, 0.3);
                color: #64748b;
            }
            
            QLabel {
                color: #e2e8f0;
                font-size: 13px;
            }
            
            QLineEdit {
                background: rgba(30, 41, 59, 0.8);
                border: 1px solid rgba(71, 85, 105, 0.5);
                border-radius: 6px;
                padding: 8px 12px;
                font-size: 13px;
                color: #e2e8f0;
            }
            
            QLineEdit:focus {
                border: 2px solid #00d4ff;
                background: rgba(30, 41, 59, 1);
            }
            
            QScrollArea {
                background: transparent;
                border: none;
            }
            
            QScrollBar:vertical {
                background: rgba(30, 41, 59, 0.5);
                width: 12px;
                border-radius: 6px;
            }
            
            QScrollBar::handle:vertical {
                background: rgba(0, 212, 255, 0.6);
                border-radius: 6px;
                min-height: 20px;
            }
            
            QScrollBar::handle:vertical:hover {
                background: rgba(0, 212, 255, 0.8);
            }
            
            QComboBox {
                background: rgba(30, 41, 59, 0.8);
                border: 1px solid rgba(71, 85, 105, 0.5);
                border-radius: 8px;
                padding: 12px 16px;
                min-width: 150px;
                min-height: 40px;
                color: #e2e8f0;
                font-size: 15px;
                font-weight: 600;
            }
            
            QComboBox:hover {
                background: rgba(51, 65, 85, 0.9);
                border: 2px solid rgba(0, 212, 255, 0.7);
            }
            
            QComboBox:focus {
                border: 2px solid #00d4ff;
                background: rgba(51, 65, 85, 1);
            }
            
            QComboBox::drop-down {
                border: none;
                width: 30px;
                border-left: 1px solid rgba(0, 212, 255, 0.3);
                border-radius: 0px 8px 8px 0px;
            }
            
            QComboBox::drop-down:hover {
                background: rgba(0, 212, 255, 0.1);
            }
            
            QComboBox::down-arrow {
                image: none;
                border-left: 6px solid transparent;
                border-right: 6px solid transparent;
                border-top: 8px solid #00d4ff;
                margin: 6px;
            }
            
            QComboBox QAbstractItemView {
                background: rgba(30, 41, 59, 0.95);
                border: 2px solid #00d4ff;
                border-radius: 8px;
                color: #e2e8f0;
                selection-background-color: rgba(0, 212, 255, 0.3);
                font-size: 14px;
                padding: 4px;
            }
            
            QComboBox QAbstractItemView::item {
                padding: 8px 12px;
                border-bottom: 1px solid rgba(71, 85, 105, 0.2);
            }
            
            QComboBox QAbstractItemView::item:hover {
                background: rgba(0, 212, 255, 0.2);
            }
            
            QSpinBox, QDoubleSpinBox {
                background: rgba(30, 41, 59, 0.8);
                border: 1px solid rgba(71, 85, 105, 0.5);
                border-radius: 6px;
                padding: 6px;
                color: #e2e8f0;
            }
            
            QSpinBox:focus, QDoubleSpinBox:focus {
                border: 2px solid #00d4ff;
            }
            
            QTableWidget {
                background: rgba(30, 41, 59, 0.8);
                border: 1px solid rgba(71, 85, 105, 0.3);
                border-radius: 8px;
                gridline-color: rgba(71, 85, 105, 0.3);
            }
            
            QTableWidget::item {
                padding: 8px;
                border-bottom: 1px solid rgba(71, 85, 105, 0.2);
            }
            
            QTableWidget::item:selected {
                background: rgba(0, 212, 255, 0.2);
            }
            
            QHeaderView::section {
                background: rgba(51, 65, 85, 0.8);
                border: 1px solid rgba(71, 85, 105, 0.3);
                padding: 8px;
                font-weight: 600;
                color: #00d4ff;
            }
            
            QTextEdit {
                background: rgba(30, 41, 59, 0.8);
                border: 1px solid rgba(71, 85, 105, 0.3);
                border-radius: 8px;
                padding: 12px;
                color: #e2e8f0;
            }
            
            QDateTimeEdit {
                background: rgba(30, 41, 59, 0.8);
                border: 1px solid rgba(71, 85, 105, 0.5);
                border-radius: 6px;
                padding: 6px;
                color: #e2e8f0;
            }
            
            QDateTimeEdit:focus {
                border: 2px solid #00d4ff;
            }
        """)
    
    def init_ui(self):
        """Initialize the main UI structure"""
        # Create main container
        main_widget = QWidget()
        main_layout = QVBoxLayout()
        main_layout.setContentsMargins(0, 0, 0, 0)
        main_layout.setSpacing(0)
        
        # Add progress stepper
        self.progress_stepper = ProgressStepper()
        main_layout.addWidget(self.progress_stepper)
        
        # Create stacked widget for steps
        self.pages = QStackedWidget()
        self.pages.setStyleSheet("QStackedWidget { background: transparent; }")
        main_layout.addWidget(self.pages)
        
        # Initialize step widgets
        self.step1_widget = QWidget()
        self.step2_widget = QWidget()
        self.step3_widget = QWidget()
        self.step4_widget = QWidget()
        self.step5_widget = QWidget()
        self.step6_widget = QWidget()
        
        self.pages.addWidget(self.step1_widget)
        self.pages.addWidget(self.step2_widget)
        self.pages.addWidget(self.step3_widget)
        self.pages.addWidget(self.step4_widget)
        self.pages.addWidget(self.step5_widget)
        self.pages.addWidget(self.step6_widget)
        
        main_widget.setLayout(main_layout)
        self.setCentralWidget(main_widget)
        
        # Initialize validation messages container
        self.validation_messages = []
        
        # Setup initial step
        self.setup_step1()

    # Country data with emojis
    COUNTRIES_WITH_FLAGS = {
        "United States": "🇺🇸", "United Kingdom": "🇬🇧", "Albania": "🇦🇱", "Argentina": "🇦🇷", 
        "Armenia": "🇦🇲", "Aruba": "🇦🇼", "Australia": "🇦🇺", "Austria": "🇦🇹", 
        "Azerbaijan": "🇦🇿", "Bangladesh": "🇧🇩", "Belgium": "🇧🇪", "Bolivia": "🇧🇴",
        "Brazil": "🇧🇷", "Bulgaria": "🇧🇬", "Cambodia": "🇰🇭", "Canada": "🇨🇦", 
        "Chile": "🇨🇱", "China": "🇨🇳", "Colombia": "🇨🇴", "Cook Islands": "🇨🇰", 
        "Costa Rica": "🇨🇷", "Croatia": "🇭🇷", "Cuba": "🇨🇺", "Czech Republic": "🇨🇿", 
        "Denmark": "🇩🇰", "Dominican Republic": "🇩🇴", "Ecuador": "🇪🇨", "Egypt": "🇪🇬", 
        "El Salvador": "🇸🇻", "Fiji": "🇫🇯", "Finland": "🇫🇮", "France": "🇫🇷", 
        "Germany": "🇩🇪", "Greece": "🇬🇷", "Guatemala": "🇬🇹", "Hong Kong": "🇭🇰", 
        "Iceland": "🇮🇸", "India": "🇮🇳", "Indonesia": "🇮🇩", "Ireland": "🇮🇪", 
        "Italy": "🇮🇹", "Jamaica": "🇯🇲", "Japan": "🇯🇵", "Kenya": "🇰🇪", 
        "Lebanon": "🇱🇧", "Macedonia": "🇲🇰", "Malaysia": "🇲🇾", "Malta": "🇲🇹", 
        "Mexico": "🇲🇽", "Mongolia": "🇲🇳", "Montenegro": "🇲🇪", "Morocco": "🇲🇦", 
        "Netherlands": "🇳🇱", "New Caledonia": "🇳🇨", "New Zealand": "🇳🇿", "Nicaragua": "🇳🇮", 
        "Norway": "🇳🇴", "Panama": "🇵🇦", "Peru": "🇵🇪", "Philippines": "🇵🇭", 
        "Poland": "🇵🇱", "Portugal": "🇵🇹", "Puerto Rico": "🇵🇷", "Romania": "🇷🇴", 
        "Saudi Arabia": "🇸🇦", "Seychelles": "🇸🇨", "Singapore": "🇸🇬", "South Africa": "🇿🇦", 
        "South Korea": "🇰🇷", "Spain": "🇪🇸", "Sweden": "🇸🇪", "Switzerland": "🇨🇭", 
        "Taiwan": "🇹🇼", "Tanzania": "🇹🇿", "Thailand": "🇹🇭", "Tunisia": "🇹🇳", 
        "Turkey": "🇹🇷", "Turks and Caicos Islands": "🇹🇨", "United Arab Emirates": "🇦🇪", 
        "Uzbekistan": "🇺🇿", "Vanuatu": "🇻🇺", "Vietnam": "🇻🇳"
    }
    
    AUDIENCE_INFO = {
        "GENERAL SAMPLE": {},
        "OVER SAMPLE": {},
        "PARENTS": {},
        "KIDS": {},
        "18-24": {},
        "TEENS": {},
        "VIEWERS": {},
        "NON-VIEWERS": {},
        "IOS USERS": {}
    }
    
    def setup_step1(self):
        """Step 1: Market Selection with modern card-based UI"""
        self.clear_layout(self.step1_widget)
        self.progress_stepper.set_step(0)
        
        layout = QVBoxLayout()
        layout.setContentsMargins(20, 15, 20, 15)  # Reduced margins to prevent overflow
        layout.setSpacing(15)  # Reduced spacing to fit more content
        
        # Header
        header_layout = QVBoxLayout()
        title = QLabel("Select Markets")
        title.setStyleSheet("font-size: 28px; font-weight: 700; color: #00d4ff; margin-bottom: 8px;")
        header_layout.addWidget(title)
        
        subtitle = QLabel("Choose the markets that will be included in your study")
        subtitle.setStyleSheet("font-size: 16px; color: #94a3b8; margin-bottom: 20px;")
        header_layout.addWidget(subtitle)
        
        layout.addLayout(header_layout)
        
        # Search filter
        search_layout = QHBoxLayout()
        search_label = QLabel("Search markets:")
        search_label.setStyleSheet("font-size: 14px; color: #e2e8f0; margin-right: 10px;")
        search_layout.addWidget(search_label)
        
        self.market_search = QLineEdit()
        self.market_search.setPlaceholderText("Type to filter markets...")
        self.market_search.textChanged.connect(self.filter_markets)
        search_layout.addWidget(self.market_search)
        
        search_layout.addStretch()
        layout.addLayout(search_layout)
        
        # Selection counter
        self.market_counter_label = QLabel("0 markets selected")
        self.market_counter_label.setStyleSheet("font-size: 16px; color: #00d4ff; font-weight: 600; margin: 10px 0;")
        layout.addWidget(self.market_counter_label)
        
        # Markets grid
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setStyleSheet("QScrollArea { border: none; background: transparent; }")
        
        self.markets_container = QWidget()
        self.markets_grid = QGridLayout()
        self.markets_grid.setSpacing(25)
        self.markets_container.setLayout(self.markets_grid)
        
        self.create_market_cards()
        
        scroll.setWidget(self.markets_container)
        layout.addWidget(scroll)
        
        # Navigation
        nav_layout = QHBoxLayout()
        nav_layout.addStretch()
        
        self.next_step1_btn = QPushButton("Next: Select Audiences →")
        self.next_step1_btn.setStyleSheet(self.get_primary_button_style())
        self.next_step1_btn.clicked.connect(self.validate_and_go_to_step2)
        self.next_step1_btn.setEnabled(False)  # Disabled until validation passes
        nav_layout.addWidget(self.next_step1_btn)
        
        layout.addLayout(nav_layout)
        
        # Validation messages area
        self.validation_container_step1 = QVBoxLayout()
        layout.addLayout(self.validation_container_step1)
        
        self.step1_widget.setLayout(layout)
    
    def create_market_cards(self):
        """Create market selection cards"""
        self.market_cards = {}
        countries = list(self.COUNTRIES_WITH_FLAGS.keys())
        
        # Clear existing cards
        for i in reversed(range(self.markets_grid.count())):
            self.markets_grid.itemAt(i).widget().setParent(None)
        
        # Create cards in grid
        cols = 4
        for i, country in enumerate(countries):
            if hasattr(self, 'market_search') and self.market_search.text():
                if self.market_search.text().lower() not in country.lower():
                    continue
            
            row = i // cols
            col = i % cols
            
            card = SelectionCard(
                title=country,
                emoji=self.COUNTRIES_WITH_FLAGS[country]
            )
            card.clicked.connect(self.toggle_market_selection)
            
            # Set selected state if already selected
            if country in self.selected_markets:
                card.set_selected(True)
            
            self.market_cards[country] = card
            self.markets_grid.addWidget(card, row, col)
    
    def filter_markets(self):
        """Filter market cards based on search text"""
        self.create_market_cards()
    
    def toggle_market_selection(self, market):
        """Toggle market selection and update UI"""
        if market in self.selected_markets:
            self.selected_markets.remove(market)
            self.market_cards[market].set_selected(False)
        else:
            self.selected_markets.append(market)
            self.market_cards[market].set_selected(True)
        
        self.update_market_counter()
        self.validate_step1()
    
    def update_market_counter(self):
        """Update the selection counter display"""
        count = len(self.selected_markets)
        if count == 0:
            self.market_counter_label.setText("0 markets selected")
            self.market_counter_label.setStyleSheet("font-size: 16px; color: #94a3b8; font-weight: 600; margin: 10px 0;")
        elif count == 1:
            self.market_counter_label.setText("1 market selected")
            self.market_counter_label.setStyleSheet("font-size: 16px; color: #00d4ff; font-weight: 600; margin: 10px 0;")
        else:
            self.market_counter_label.setText(f"{count} markets selected")
            self.market_counter_label.setStyleSheet("font-size: 16px; color: #00d4ff; font-weight: 600; margin: 10px 0;")
    
    
    def validate_step1(self):
        """Validate Step 1 and show appropriate messages"""
        # Clear existing validation messages
        self.clear_validation_messages(self.validation_container_step1)
        
        if len(self.selected_markets) == 0:
            msg = MessageCard("Please select at least one market to continue.", "error")
            self.validation_container_step1.addWidget(msg)
            self.next_step1_btn.setEnabled(False)
            return False
        
        # Success state
        msg = MessageCard(f"Great! {len(self.selected_markets)} markets selected.", "success")
        self.validation_container_step1.addWidget(msg)
        self.next_step1_btn.setEnabled(True)
        return True
    
    def validate_and_go_to_step2(self):
        """Validate and proceed to step 2"""
        if self.validate_step1():
            print(f"Selected Markets: {self.selected_markets}")
            self.setup_step2()
            self.pages.setCurrentWidget(self.step2_widget)
            self.update()  # Force UI update
            QApplication.processEvents()  # Process pending UI events
    
    def setup_step2(self):
        """Step 2: Audience Selection with descriptive cards"""
        self.clear_layout(self.step2_widget)
        self.progress_stepper.set_step(1)
        
        layout = QVBoxLayout()
        layout.setContentsMargins(20, 15, 20, 15)  # Reduced margins to prevent overflow
        layout.setSpacing(15)  # Reduced spacing to fit more content
        
        # Header
        title = QLabel("Select Audiences")
        title.setStyleSheet("font-size: 28px; font-weight: 700; color: #00d4ff; margin-bottom: 8px;")
        layout.addWidget(title)
        
        subtitle = QLabel("Choose the audience types for your study")
        subtitle.setStyleSheet("font-size: 16px; color: #94a3b8; margin-bottom: 20px;")
        layout.addWidget(subtitle)
        
        # Selection counter
        self.audience_counter_label = QLabel("0 audiences selected")
        self.audience_counter_label.setStyleSheet("font-size: 16px; color: #00d4ff; font-weight: 600; margin: 10px 0;")
        layout.addWidget(self.audience_counter_label)
        
        # Audience cards
        audiences_layout = QGridLayout()
        audiences_layout.setSpacing(15)  # Reduced spacing between cards
        
        self.audience_cards = {}
        audiences = list(self.AUDIENCE_INFO.keys())
        
        for i, audience in enumerate(audiences):
            row = i // 2
            col = i % 2
            
            card = SelectionCard(
                title=audience
            )
            card.clicked.connect(self.toggle_audience_selection)
            
            # Set selected state if already selected
            if audience in self.selected_audiences:
                card.set_selected(True)
            
            self.audience_cards[audience] = card
            audiences_layout.addWidget(card, row, col)
        
        layout.addLayout(audiences_layout)
        
        # Navigation
        nav_layout = QHBoxLayout()
        back_btn = QPushButton("← Back")
        back_btn.setStyleSheet(self.get_secondary_button_style())
        back_btn.clicked.connect(self.go_back_to_step1)
        nav_layout.addWidget(back_btn)
        
        nav_layout.addStretch()
        
        self.next_step2_btn = QPushButton("Next: Configure CPI →")
        self.next_step2_btn.setStyleSheet(self.get_primary_button_style())
        self.next_step2_btn.clicked.connect(self.validate_and_go_to_step3)
        self.next_step2_btn.setEnabled(False)
        nav_layout.addWidget(self.next_step2_btn)
        
        layout.addLayout(nav_layout)
        
        # Validation messages
        self.validation_container_step2 = QVBoxLayout()
        layout.addLayout(self.validation_container_step2)
        
        self.step2_widget.setLayout(layout)
        
        # Update counter display
        self.update_audience_counter()
        self.validate_step2()
    
    def toggle_audience_selection(self, audience):
        """Toggle audience selection"""
        if audience in self.selected_audiences:
            self.selected_audiences.remove(audience)
            self.audience_cards[audience].set_selected(False)
        else:
            self.selected_audiences.append(audience)
            self.audience_cards[audience].set_selected(True)
        
        self.update_audience_counter()
        self.validate_step2()
    
    def update_audience_counter(self):
        """Update audience selection counter"""
        count = len(self.selected_audiences)
        if count == 0:
            self.audience_counter_label.setText("0 audiences selected")
            self.audience_counter_label.setStyleSheet("font-size: 16px; color: #94a3b8; font-weight: 600; margin: 10px 0;")
        elif count == 1:
            self.audience_counter_label.setText("1 audience selected")
            self.audience_counter_label.setStyleSheet("font-size: 16px; color: #00d4ff; font-weight: 600; margin: 10px 0;")
        else:
            self.audience_counter_label.setText(f"{count} audiences selected")
            self.audience_counter_label.setStyleSheet("font-size: 16px; color: #00d4ff; font-weight: 600; margin: 10px 0;")
    
    
    def validate_step2(self):
        """Validate Step 2"""
        self.clear_validation_messages(self.validation_container_step2)
        
        if len(self.selected_audiences) == 0:
            msg = MessageCard("Please select at least one audience to continue.", "error")
            self.validation_container_step2.addWidget(msg)
            self.next_step2_btn.setEnabled(False)
            return False
        
        msg = MessageCard(f"Perfect! {len(self.selected_audiences)} audiences selected.", "success")
        self.validation_container_step2.addWidget(msg)
        self.next_step2_btn.setEnabled(True)
        return True
    
    def validate_and_go_to_step3(self):
        """Validate and proceed to step 3"""
        if self.validate_step2():
            print(f"Selected Audiences: {self.selected_audiences}")
            self.identify_combinations()
    
    def identify_combinations(self):
        """Generate market-audience combinations and proceed to step 3"""
        self.market_audience_combinations = [
            (market, audience) for market in self.selected_markets for audience in self.selected_audiences
        ]
        print(f"Generated {len(self.market_audience_combinations)} Market x Audience combinations")
        self.setup_step3()
        self.pages.setCurrentWidget(self.step3_widget)
        self.update()  # Force UI update
        QApplication.processEvents()  # Process pending UI events
    
    # Helper methods for styling and validation
    def get_primary_button_style(self):
        return """
            QPushButton {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                    stop:0 rgba(0, 212, 255, 0.9), stop:1 rgba(0, 170, 204, 0.9));
                border: 2px solid #00d4ff;
                border-radius: 10px;
                color: white;
                font-weight: 700;
                font-size: 14px;
                padding: 12px 24px;
                min-width: 150px;
            }
            QPushButton:hover {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                    stop:0 rgba(0, 212, 255, 1), stop:1 rgba(0, 170, 204, 1));
                border: 2px solid #00d4ff;
            }
            QPushButton:disabled {
                background: rgba(71, 85, 105, 0.5);
                border: 1px solid rgba(71, 85, 105, 0.3);
                color: #64748b;
            }
        """
    
    def get_secondary_button_style(self):
        return """
            QPushButton {
                background: rgba(51, 65, 85, 0.8);
                border: 1px solid rgba(71, 85, 105, 0.5);
                border-radius: 8px;
                color: #e2e8f0;
                font-weight: 600;
                font-size: 13px;
                padding: 10px 20px;
                min-width: 100px;
            }
            QPushButton:hover {
                background: rgba(51, 65, 85, 1);
                border: 1px solid #00d4ff;
            }
        """
    
    def clear_validation_messages(self, layout):
        """Clear validation messages from a layout"""
        for i in reversed(range(layout.count())):
            child = layout.takeAt(i)
            if child.widget():
                child.widget().deleteLater()
    
    def clear_layout(self, widget):
        """Clear widget layout"""
        if widget.layout():
            while widget.layout().count():
                child = widget.layout().takeAt(0)
                if child.widget():
                    child.widget().deleteLater()
                elif child.layout():
                    self.clear_child_layout(child.layout())
            widget.layout().deleteLater()
            widget.setLayout(None)
    
    def clear_child_layout(self, layout):
        """Recursively clear child layouts"""
        while layout.count():
            child = layout.takeAt(0)
            if child.widget():
                child.widget().deleteLater()
            elif child.layout():
                self.clear_child_layout(child.layout())
    
    # Keep all the original functionality methods for steps 3-6
    # (I'll add the fintech styling to these in the next steps)
    
    def setup_step3(self):
        """Step 3: Enter CPI Increase Counts with fintech styling"""
        self.clear_layout(self.step3_widget)
        self.progress_stepper.set_step(2)
        
        layout = QVBoxLayout()
        layout.setContentsMargins(20, 15, 20, 15)  # Reduced margins
        layout.setSpacing(15)  # Reduced spacing
        
        # Header
        title = QLabel("Configure CPI Increases")
        title.setStyleSheet("font-size: 28px; font-weight: 700; color: #00d4ff; margin-bottom: 8px;")
        layout.addWidget(title)
        
        subtitle = QLabel("Set the number of CPI increases for each market-audience combination")
        subtitle.setStyleSheet("font-size: 16px; color: #94a3b8; margin-bottom: 20px;")
        layout.addWidget(subtitle)
        
        # Create scrollable area for combinations
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll_widget = QWidget()
        scroll_layout = QVBoxLayout()
        
        # Create styled table
        self.cpi_table = QTableWidget(len(self.market_audience_combinations), 2)
        self.cpi_table.setHorizontalHeaderLabels(["Market-Audience Combination", "Number of CPI Increases"])
        self.cpi_table.horizontalHeader().setStretchLastSection(True)
        self.cpi_table.setStyleSheet("""
            QTableWidget {
                background: rgba(30, 41, 59, 0.9);
                border: 1px solid rgba(71, 85, 105, 0.3);
                border-radius: 12px;
                gridline-color: rgba(71, 85, 105, 0.2);
            }
            QTableWidget::item {
                padding: 15px 12px;
                border-bottom: 1px solid rgba(71, 85, 105, 0.2);
                color: #e2e8f0;
                font-size: 14px;
            }
            QHeaderView::section {
                background: rgba(51, 65, 85, 0.9);
                border: 1px solid rgba(71, 85, 105, 0.3);
                padding: 15px 12px;
                font-weight: 700;
                color: #00d4ff;
                font-size: 15px;
            }
        """)
        
        for row, (market, audience) in enumerate(self.market_audience_combinations):
            # Market-Audience cell
            item = QTableWidgetItem(f"{market} - {audience}")
            item.setFlags(item.flags() & ~Qt.ItemIsEditable)  # Make read-only
            self.cpi_table.setItem(row, 0, item)
            
            # CPI count dropdown
            cpi_count_box = QComboBox()
            cpi_count_box.addItems([str(i) for i in range(11)])
            cpi_count_box.setStyleSheet("""
                QComboBox {
                    background: rgba(51, 65, 85, 0.8);
                    border: 1px solid rgba(0, 212, 255, 0.5);
                    border-radius: 8px;
                    padding: 12px 16px;
                    min-width: 150px;
                    min-height: 40px;
                    color: #e2e8f0;
                    font-size: 15px;
                    font-weight: 600;
                }
                QComboBox:hover {
                    background: rgba(51, 65, 85, 1);
                    border: 2px solid rgba(0, 212, 255, 0.8);
                }
                QComboBox:focus {
                    border: 2px solid #00d4ff;
                    background: rgba(51, 65, 85, 1);
                }
                QComboBox::drop-down {
                    border: none;
                    width: 30px;
                    border-left: 1px solid rgba(0, 212, 255, 0.3);
                }
                QComboBox::down-arrow {
                    border-left: 6px solid transparent;
                    border-right: 6px solid transparent;
                    border-top: 8px solid #00d4ff;
                    margin: 6px;
                }
                QComboBox QAbstractItemView {
                    background: rgba(30, 41, 59, 0.95);
                    border: 2px solid #00d4ff;
                    border-radius: 8px;
                    selection-background-color: rgba(0, 212, 255, 0.3);
                    font-size: 14px;
                }
                QComboBox QAbstractItemView::item {
                    padding: 10px 12px;
                    border-bottom: 1px solid rgba(71, 85, 105, 0.2);
                }
                QComboBox QAbstractItemView::item:hover {
                    background: rgba(0, 212, 255, 0.2);
                }
            """)
            self.cpi_table.setCellWidget(row, 1, cpi_count_box)
            # Set row height for better dropdown visibility
            self.cpi_table.setRowHeight(row, 55)
        
        scroll_layout.addWidget(self.cpi_table)
        scroll_widget.setLayout(scroll_layout)
        scroll.setWidget(scroll_widget)
        layout.addWidget(scroll)
        
        # Navigation
        nav_layout = QHBoxLayout()
        back_btn = QPushButton("← Back")
        back_btn.setStyleSheet(self.get_secondary_button_style())
        back_btn.clicked.connect(self.go_back_to_step2)
        nav_layout.addWidget(back_btn)
        
        nav_layout.addStretch()
        
        next_btn = QPushButton("Next: Set Timing →")
        next_btn.setStyleSheet(self.get_primary_button_style())
        next_btn.clicked.connect(self.go_to_step4)
        nav_layout.addWidget(next_btn)
        
        layout.addLayout(nav_layout)
        self.step3_widget.setLayout(layout)
    
    def go_to_step4(self):
        """Transition to Step 4"""
        self.cpi_time_inputs = {}
        for row, (market, audience) in enumerate(self.market_audience_combinations):
            cpi_count = int(self.cpi_table.cellWidget(row, 1).currentText())
            self.audience_cpi_counts[(market, audience)] = cpi_count
            self.cpi_time_inputs[(market, audience)] = [QDateTimeEdit() for _ in range(cpi_count)]
        
        print(f"Saved CPI Counts: {self.audience_cpi_counts}")
        self.setup_step4()
        self.pages.setCurrentWidget(self.step4_widget)
        self.update()  # Force UI update
        QApplication.processEvents()  # Process pending UI events
    
    def setup_step4(self):
        """Step 4: Enter CPI Increase Times with fintech styling"""
        self.clear_layout(self.step4_widget)
        self.progress_stepper.set_step(3)
        
        layout = QVBoxLayout()
        layout.setContentsMargins(20, 15, 20, 15)  # Reduced margins
        layout.setSpacing(15)  # Reduced spacing
        
        # Header
        title = QLabel("Set CPI Increase Times")
        title.setStyleSheet("font-size: 28px; font-weight: 700; color: #00d4ff; margin-bottom: 8px;")
        layout.addWidget(title)
        
        subtitle = QLabel("Configure when CPI increases will take effect")
        subtitle.setStyleSheet("font-size: 16px; color: #94a3b8; margin-bottom: 10px;")
        layout.addWidget(subtitle)
        
        # Important instruction
        instruction = QLabel("⚠️ IMPORTANT: Set these dates to match your actual survey timeframes, not current dates!")
        instruction.setStyleSheet("font-size: 14px; color: #ffa502; font-weight: 600; margin-bottom: 20px; padding: 10px; background: rgba(255, 165, 2, 0.1); border-radius: 8px;")
        instruction.setWordWrap(True)
        layout.addWidget(instruction)
        
        # Create scrollable area
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll_widget = QWidget()
        scroll_layout = QVBoxLayout()
        
        for (market, audience), time_inputs in self.cpi_time_inputs.items():
            if time_inputs:
                # Section header
                header = QLabel(f"CPI Increase Times for {market} - {audience}")
                header.setStyleSheet("""
                    font-size: 16px; 
                    font-weight: 600; 
                    color: #00d4ff; 
                    background: rgba(51, 65, 85, 0.5);
                    padding: 12px;
                    border-radius: 8px;
                    margin: 10px 0;
                """)
                scroll_layout.addWidget(header)
                
                # Time inputs with sensible recent defaults
                for i, time_input in enumerate(time_inputs):
                    # Set default dates to 2025 (recent survey dates)
                    # Each subsequent increase is 1 month apart
                    base_date = QDateTime(2025, 1, 15, 10, 0, 0)  # January 15, 2025 at 10:00
                    default_date = base_date.addMonths(i)  # Add months for each increase
                    time_input.setDateTime(default_date)
                    time_input.setStyleSheet("""
                        QDateTimeEdit {
                            background: rgba(30, 41, 59, 0.9);
                            border: 1px solid rgba(0, 212, 255, 0.3);
                            border-radius: 8px;
                            padding: 10px;
                            color: #e2e8f0;
                            font-size: 13px;
                            margin: 5px 0;
                        }
                    """)
                    
                    time_layout = QHBoxLayout()
                    label = QLabel(f"Increase {i+1}:")
                    label.setStyleSheet("color: #e2e8f0; font-size: 14px; min-width: 100px;")
                    time_layout.addWidget(label)
                    time_layout.addWidget(time_input)
                    time_layout.addStretch()
                    
                    scroll_layout.addLayout(time_layout)
        
        scroll_widget.setLayout(scroll_layout)
        scroll.setWidget(scroll_widget)
        layout.addWidget(scroll)
        
        # Navigation
        nav_layout = QHBoxLayout()
        back_btn = QPushButton("← Back")
        back_btn.setStyleSheet(self.get_secondary_button_style())
        back_btn.clicked.connect(self.go_back_to_step3)
        nav_layout.addWidget(back_btn)
        
        nav_layout.addStretch()
        
        next_btn = QPushButton("Next: Set CPI Values →")
        next_btn.setStyleSheet(self.get_primary_button_style())
        next_btn.clicked.connect(self.go_to_step5)
        nav_layout.addWidget(next_btn)
        
        layout.addLayout(nav_layout)
        self.step4_widget.setLayout(layout)
    
    def go_to_step5(self):
        """Transition to Step 5 - CPI Values Entry"""
        self.setup_step5()
        self.pages.setCurrentWidget(self.step5_widget)
        self.update()  # Force UI update
        QApplication.processEvents()  # Process pending UI events
    
    def setup_step5(self):
        """Step 5: Enter CPI Values for Each Time Period with fintech styling"""
        self.clear_layout(self.step5_widget)
        self.progress_stepper.set_step(4)
        
        layout = QVBoxLayout()
        layout.setContentsMargins(20, 15, 20, 15)  # Reduced margins
        layout.setSpacing(15)  # Reduced spacing
        
        # Header
        title = QLabel("Set CPI Values")
        title.setStyleSheet("font-size: 28px; font-weight: 700; color: #00d4ff; margin-bottom: 8px;")
        layout.addWidget(title)
        
        subtitle = QLabel("Configure Cost Per Interview for each time period")
        subtitle.setStyleSheet("font-size: 16px; color: #94a3b8; margin-bottom: 20px;")
        layout.addWidget(subtitle)
        
        # Quick setup section with fintech styling
        quick_setup_frame = QFrame()
        quick_setup_frame.setStyleSheet("""
            QFrame {
                background: rgba(30, 41, 59, 0.6);
                border: 1px solid rgba(0, 212, 255, 0.3);
                border-radius: 12px;
                padding: 16px;
            }
        """)
        
        quick_setup_layout = QHBoxLayout()
        quick_label = QLabel("Quick Setup - Apply same CPI to all periods:")
        quick_label.setStyleSheet("color: #e2e8f0; font-size: 14px; font-weight: 600;")
        quick_setup_layout.addWidget(quick_label)
        
        self.global_cpi_input = QDoubleSpinBox()
        self.global_cpi_input.setRange(0.0, 999.99)
        self.global_cpi_input.setSingleStep(0.50)
        self.global_cpi_input.setPrefix("$")
        self.global_cpi_input.setStyleSheet("""
            QDoubleSpinBox {
                background: rgba(51, 65, 85, 0.8);
                border: 1px solid rgba(0, 212, 255, 0.5);
                border-radius: 6px;
                padding: 8px;
                color: #e2e8f0;
                font-size: 14px;
                font-weight: 600;
                min-width: 100px;
            }
        """)
        quick_setup_layout.addWidget(self.global_cpi_input)
        
        apply_all_btn = QPushButton("Apply to All")
        apply_all_btn.setStyleSheet(self.get_primary_button_style())
        apply_all_btn.clicked.connect(self.apply_global_cpi)
        quick_setup_layout.addWidget(apply_all_btn)
        
        quick_setup_layout.addStretch()
        quick_setup_frame.setLayout(quick_setup_layout)
        layout.addWidget(quick_setup_frame)
        
        # Create scrollable area for CPI entries
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll_widget = QWidget()
        scroll_layout = QVBoxLayout()
        
        self.cpi_value_inputs = {}
        
        for (market, audience) in self.market_audience_combinations:
            num_increases = self.audience_cpi_counts.get((market, audience), 0)
            num_periods = num_increases + 1
            
            # Section container with modern styling
            section_frame = QFrame()
            section_frame.setStyleSheet("""
                QFrame {
                    background: rgba(30, 41, 59, 0.5);
                    border: 1px solid rgba(71, 85, 105, 0.3);
                    border-radius: 12px;
                    margin: 10px 0;
                }
            """)
            
            section_layout = QVBoxLayout()
            section_layout.setContentsMargins(20, 15, 20, 15)
            
            # Section header
            header_label = QLabel(f"{market} - {audience} ({num_periods} time periods)")
            header_label.setStyleSheet("""
                font-weight: 700; 
                font-size: 16px; 
                color: #00d4ff; 
                padding: 8px 0; 
                border-bottom: 1px solid rgba(0, 212, 255, 0.3);
                margin-bottom: 15px;
            """)
            section_layout.addWidget(header_label)
            
            # Create grid for this combination's CPI values
            grid_layout = QGridLayout()
            grid_layout.setSpacing(10)
            
            # Headers
            period_header = QLabel("Period")
            period_header.setStyleSheet("font-weight: 600; color: #94a3b8; font-size: 12px;")
            grid_layout.addWidget(period_header, 0, 0)
            
            desc_header = QLabel("Description")
            desc_header.setStyleSheet("font-weight: 600; color: #94a3b8; font-size: 12px;")
            grid_layout.addWidget(desc_header, 0, 1)
            
            cpi_header = QLabel("CPI Value")
            cpi_header.setStyleSheet("font-weight: 600; color: #94a3b8; font-size: 12px;")
            grid_layout.addWidget(cpi_header, 0, 2)
            
            combination_inputs = []
            
            for period in range(num_periods):
                period_num = period + 1
                
                # Period number
                period_label = QLabel(str(period_num))
                period_label.setStyleSheet("color: #e2e8f0; font-weight: 600; font-size: 14px;")
                grid_layout.addWidget(period_label, period_num, 0)
                
                # Period description
                if period == 0:
                    description = "Initial period"
                else:
                    description = f"After increase #{period}"
                
                desc_label = QLabel(description)
                desc_label.setStyleSheet("color: #94a3b8; font-size: 13px;")
                grid_layout.addWidget(desc_label, period_num, 1)
                
                # CPI input
                cpi_input = QDoubleSpinBox()
                cpi_input.setRange(0.0, 999.99)
                cpi_input.setSingleStep(0.50)
                cpi_input.setPrefix("$")
                cpi_input.setValue(0.0)
                cpi_input.setStyleSheet("""
                    QDoubleSpinBox {
                        background: rgba(51, 65, 85, 0.8);
                        border: 1px solid rgba(0, 212, 255, 0.3);
                        border-radius: 6px;
                        padding: 8px;
                        color: #e2e8f0;
                        font-size: 13px;
                        min-width: 100px;
                    }
                    QDoubleSpinBox:focus {
                        border: 2px solid #00d4ff;
                        background: rgba(51, 65, 85, 1);
                    }
                """)
                
                combination_inputs.append(cpi_input)
                grid_layout.addWidget(cpi_input, period_num, 2)
            
            self.cpi_value_inputs[(market, audience)] = combination_inputs
            section_layout.addLayout(grid_layout)
            section_frame.setLayout(section_layout)
            scroll_layout.addWidget(section_frame)
        
        scroll_widget.setLayout(scroll_layout)
        scroll.setWidget(scroll_widget)
        layout.addWidget(scroll)
        
        # Navigation
        nav_layout = QHBoxLayout()
        back_btn = QPushButton("← Back")
        back_btn.setStyleSheet(self.get_secondary_button_style())
        back_btn.clicked.connect(self.go_back_to_step4)
        nav_layout.addWidget(back_btn)
        
        nav_layout.addStretch()
        
        next_btn = QPushButton("Next: Process Data →")
        next_btn.setStyleSheet(self.get_primary_button_style())
        next_btn.clicked.connect(self.go_to_step6)
        nav_layout.addWidget(next_btn)
        
        layout.addLayout(nav_layout)
        self.step5_widget.setLayout(layout)
    
    def apply_global_cpi(self):
        """Apply global CPI value to all time periods"""
        global_value = self.global_cpi_input.value()
        for (market, audience), input_widgets in self.cpi_value_inputs.items():
            for input_widget in input_widgets:
                input_widget.setValue(global_value)
        
        # Show success message
        msg = QMessageBox(self)
        msg.setWindowTitle("Applied Successfully")
        msg.setText(f"Applied ${global_value:.2f} to all time periods.")
        msg.setStyleSheet("""
            QMessageBox {
                background: rgba(30, 41, 59, 0.95);
                color: #e2e8f0;
            }
            QMessageBox QPushButton {
                background: rgba(0, 212, 255, 0.8);
                border: 1px solid #00d4ff;
                border-radius: 6px;
                color: white;
                font-weight: 600;
                padding: 8px 16px;
                min-width: 80px;
            }
        """)
        msg.exec_()
    
    def go_to_step6(self):
        """Collect CPI values and move to final step"""
        self.cpi_values = {}
        for (market, audience), input_widgets in self.cpi_value_inputs.items():
            period_values = []
            for input_widget in input_widgets:
                period_values.append(input_widget.value())
            self.cpi_values[(market, audience)] = period_values
        
        print(f"\n=== CPI CONFIGURATION SUMMARY ===")
        print(f"CPI values collected: {self.cpi_values}")
        print(f"CPI time inputs: {[(key, len(inputs)) for key, inputs in self.cpi_time_inputs.items()]}")
        
        # Validation checks
        for key, values in self.cpi_values.items():
            if len(set(values)) == 1:
                print(f"WARNING: All CPI values for {key} are the same: {values[0]}")
            if not self.cpi_time_inputs.get(key, []):
                print(f"WARNING: No CPI increase times configured for {key}")
        
        self.setup_step6()
        self.pages.setCurrentWidget(self.step6_widget)
        self.update()  # Force UI update
        QApplication.processEvents()  # Process pending UI events
    
    def setup_step6(self):
        """Step 6: Final Processing and Generation with modern animated interface"""
        self.clear_layout(self.step6_widget)
        self.progress_stepper.set_step(5)
        
        layout = QVBoxLayout()
        layout.setContentsMargins(20, 15, 20, 15)  # Reduced margins
        layout.setSpacing(15)  # Reduced spacing
        
        # Header
        title = QLabel("Process Survey Data & Generate Final Costs")
        title.setStyleSheet("font-size: 28px; font-weight: 700; color: #00d4ff; margin-bottom: 8px;")
        layout.addWidget(title)
        
        subtitle = QLabel("Review your configuration and generate the final cost sheet")
        subtitle.setStyleSheet("font-size: 16px; color: #94a3b8; margin-bottom: 20px;")
        layout.addWidget(subtitle)
        
        # Configuration summary with modern styling
        summary_frame = QFrame()
        summary_frame.setStyleSheet("""
            QFrame {
                background: rgba(30, 41, 59, 0.6);
                border: 1px solid rgba(0, 212, 255, 0.3);
                border-radius: 16px;
                padding: 20px;
            }
        """)
        
        summary_layout = QVBoxLayout()
        summary_title = QLabel("Configuration Summary")
        summary_title.setStyleSheet("font-size: 18px; font-weight: 700; color: #00d4ff; margin-bottom: 15px;")
        summary_layout.addWidget(summary_title)
        
        # Summary stats
        combinations_with_cpi = 0
        total_cpi_periods = 0
        for cpi_list in self.cpi_values.values():
            total_cpi_periods += len(cpi_list)
            if any(cpi > 0 for cpi in cpi_list):
                combinations_with_cpi += 1
        
        stats_layout = QGridLayout()
        stats_data = [
            ("Markets Selected:", len(self.selected_markets)),
            ("Audiences Selected:", len(self.selected_audiences)),
            ("Total Combinations:", len(self.market_audience_combinations)),
            ("Combinations with CPI:", f"{combinations_with_cpi} of {len(self.cpi_values)}"),
            ("Total CPI Periods:", total_cpi_periods)
        ]
        
        for i, (label, value) in enumerate(stats_data):
            row = i // 2
            col = (i % 2) * 2
            
            label_widget = QLabel(label)
            label_widget.setStyleSheet("color: #94a3b8; font-size: 14px; font-weight: 600;")
            stats_layout.addWidget(label_widget, row, col)
            
            value_widget = QLabel(str(value))
            value_widget.setStyleSheet("color: #00d4ff; font-size: 14px; font-weight: 700; margin-left: 10px;")
            stats_layout.addWidget(value_widget, row, col + 1)
        
        summary_layout.addLayout(stats_layout)
        summary_frame.setLayout(summary_layout)
        layout.addWidget(summary_frame)
        
        # File selection with modern styling
        file_frame = QFrame()
        file_frame.setStyleSheet("""
            QFrame {
                background: rgba(30, 41, 59, 0.4);
                border: 1px solid rgba(71, 85, 105, 0.3);
                border-radius: 12px;
                padding: 20px;
            }
        """)
        
        file_layout = QVBoxLayout()
        file_title = QLabel("Survey Data File")
        file_title.setStyleSheet("font-size: 16px; font-weight: 600; color: #e2e8f0; margin-bottom: 10px;")
        file_layout.addWidget(file_title)
        
        file_select_layout = QHBoxLayout()
        self.file_path_label = QLabel("No file selected")
        self.file_path_label.setStyleSheet("color: #94a3b8; font-size: 13px; padding: 8px;")
        file_select_layout.addWidget(self.file_path_label)
        
        browse_btn = QPushButton("Browse Files...")
        browse_btn.setStyleSheet(self.get_secondary_button_style())
        browse_btn.clicked.connect(self.select_survey_file)
        file_select_layout.addWidget(browse_btn)
        
        file_layout.addLayout(file_select_layout)
        file_frame.setLayout(file_layout)
        layout.addWidget(file_frame)
        
        # Processing animation area
        self.processing_widget = AnimatedProgressWidget()
        self.processing_widget.setVisible(False)
        layout.addWidget(self.processing_widget, 0, Qt.AlignCenter)
        
        # Process button
        self.process_btn = QPushButton("🚀 Generate Final Cost Sheet")
        self.process_btn.setStyleSheet("""
            QPushButton {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                    stop:0 rgba(46, 213, 115, 0.9), stop:1 rgba(39, 174, 96, 0.9));
                border: 2px solid #2ed573;
                border-radius: 12px;
                color: white;
                font-weight: 700;
                font-size: 16px;
                padding: 16px 32px;
                min-width: 250px;
            }
            QPushButton:hover {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                    stop:0 rgba(46, 213, 115, 1), stop:1 rgba(39, 174, 96, 1));
                border: 2px solid #2ed573;
            }
            QPushButton:disabled {
                background: rgba(71, 85, 105, 0.5);
                border: 1px solid rgba(71, 85, 105, 0.3);
                color: #64748b;
            }
        """)
        self.process_btn.clicked.connect(self.process_final_data)
        self.process_btn.setEnabled(False)
        
        process_layout = QHBoxLayout()
        process_layout.addStretch()
        process_layout.addWidget(self.process_btn)
        process_layout.addStretch()
        layout.addLayout(process_layout)
        
        # Navigation
        nav_layout = QHBoxLayout()
        back_btn = QPushButton("← Back")
        back_btn.setStyleSheet(self.get_secondary_button_style())
        back_btn.clicked.connect(self.go_back_to_step5)
        nav_layout.addWidget(back_btn)
        
        nav_layout.addStretch()
        
        restart_btn = QPushButton("🔄 Start New Configuration")
        restart_btn.setStyleSheet(self.get_secondary_button_style())
        restart_btn.clicked.connect(self.restart_app)
        nav_layout.addWidget(restart_btn)
        
        layout.addLayout(nav_layout)
        self.step6_widget.setLayout(layout)
    
    def select_survey_file(self):
        """Select survey data file with better feedback"""
        file_path, _ = QFileDialog.getOpenFileName(
            self, "Select Survey Data Excel File", "", "Excel Files (*.xlsx *.xls)"
        )
        if file_path:
            self.survey_file_path = file_path
            filename = file_path.split('/')[-1].split('\\')[-1]  # Handle both Unix and Windows paths
            self.file_path_label.setText(f"✅ Selected: {filename}")
            self.file_path_label.setStyleSheet("color: #2ed573; font-size: 13px; font-weight: 600; padding: 8px;")
            self.process_btn.setEnabled(True)
    
    def process_final_data(self):
        """Process everything and generate final cost sheet with animated feedback"""
        if not self.survey_file_path:
            msg = QMessageBox(self)
            msg.setWindowTitle("Error")
            msg.setText("Please select a survey data file.")
            msg.setStyleSheet("""
                QMessageBox {
                    background: rgba(30, 41, 59, 0.95);
                    color: #e2e8f0;
                }
                QMessageBox QPushButton {
                    background: rgba(255, 71, 87, 0.8);
                    border: 1px solid #ff4757;
                    border-radius: 6px;
                    color: white;
                    font-weight: 600;
                    padding: 8px 16px;
                    min-width: 80px;
                }
            """)
            msg.exec_()
            return
        
        # Show processing animation
        self.processing_widget.setVisible(True)
        self.process_btn.setEnabled(False)
        self.processing_widget.start_processing()
        
        # Generate configuration data first
        self.finalize_configuration()
        
        # Choose output location
        output_path, _ = QFileDialog.getSaveFileName(
            self, "Save Final Cost Sheet", "final_cost_sheet.xlsx", "Excel Files (*.xlsx)"
        )
        
        if not output_path:
            self.processing_widget.setVisible(False)
            self.process_btn.setEnabled(True)
            return
        
        try:
            QApplication.processEvents()
            
            # Convert configuration to DataFrame
            config_df = pd.DataFrame(self.configuration_data, columns=["Market", "Audience", "Start Time", "End Time"])
            
            QApplication.processEvents()
            
            # Process using adapted processor logic
            result = self.process_excel_with_costs(self.survey_file_path, config_df, output_path)
            
            QApplication.processEvents()
            
            # Success message
            success_msg = QMessageBox(self)
            success_msg.setWindowTitle("Success!")
            success_msg.setText(f"Final cost sheet generated successfully!\n\nSaved to: {result}")
            success_msg.setStyleSheet("""
                QMessageBox {
                    background: rgba(30, 41, 59, 0.95);
                    color: #e2e8f0;
                }
                QMessageBox QPushButton {
                    background: rgba(46, 213, 115, 0.8);
                    border: 1px solid #2ed573;
                    border-radius: 6px;
                    color: white;
                    font-weight: 600;
                    padding: 8px 16px;
                    min-width: 80px;
                }
            """)
            success_msg.exec_()
            
        except Exception as e:
            error_msg = QMessageBox(self)
            error_msg.setWindowTitle("Error")
            error_msg.setText(f"Error processing data:\n{str(e)}")
            error_msg.setStyleSheet("""
                QMessageBox {
                    background: rgba(30, 41, 59, 0.95);
                    color: #e2e8f0;
                }
                QMessageBox QPushButton {
                    background: rgba(255, 71, 87, 0.8);
                    border: 1px solid #ff4757;
                    border-radius: 6px;
                    color: white;
                    font-weight: 600;
                    padding: 8px 16px;
                    min-width: 80px;
                }
            """)
            error_msg.exec_()
        finally:
            self.processing_widget.setVisible(False)
            self.process_btn.setEnabled(True)
    
    # Keep all the original processing methods unchanged
    def finalize_configuration(self):
        """Generate configuration data from timing inputs"""
        self.configuration_data = []
        for (market, audience), time_inputs in self.cpi_time_inputs.items():
            cpi_times = [time_input.dateTime().toString("yyyy-MM-dd HH:mm:ss") for time_input in time_inputs]
            if cpi_times:
                self.configuration_data.append([market, audience, "start", cpi_times[0]])
                for i in range(len(cpi_times) - 1):
                    self.configuration_data.append([market, audience, cpi_times[i], cpi_times[i + 1]])
                self.configuration_data.append([market, audience, cpi_times[-1], "end"])
            else:
                self.configuration_data.append([market, audience, "start", "end"])
    
    def process_excel_with_costs(self, file_path, config_df, output_path):
        """Adapted processor with integrated cost calculations"""
        # Load survey data
        records_df = pd.read_excel(file_path)
        
        # Normalize column names
        records_df.columns = records_df.columns.str.strip().str.upper()
        
        # Rename columns to standard names
        records_df.rename(columns={
            "MRK_SAMPLE_SOURCE: SAMPLES": "Vendor",
            "MRK_COUNTRY": "Market",
            "FINAL_AUDIENCE_TYPE: *** HIDDEN VARIABLE - SAMPLE_TYPE": "Audience",
            "START_DATE: SURVEY START TIME": "Start Time",
            "RESPONDENT_STATUS: SAMPLE TYPE": "Status"
        }, inplace=True)
        
        # Convert "Start Time" to datetime
        records_df["Start Time"] = pd.to_datetime(
            records_df["Start Time"], errors='coerce', infer_datetime_format=True
        )
        
        # Determine overall time range
        earliest_start = records_df["Start Time"].min()
        latest_end = records_df["Start Time"].max()
        
        # Process configuration DataFrame
        config_df.columns = config_df.columns.str.strip().str.upper()
        config_df.rename(columns={
            "MARKET": "Market", "AUDIENCE": "Audience", 
            "START TIME": "Start Time", "END TIME": "End Time"
        }, inplace=True)
        
        # Replace 'start' and 'end' with actual times
        config_df["Start Time"] = config_df["Start Time"].apply(
            lambda x: earliest_start if str(x).strip().lower() == "start" else pd.to_datetime(x, errors='coerce')
        )
        config_df["End Time"] = config_df["End Time"].apply(
            lambda x: latest_end if str(x).strip().lower() == "end" else pd.to_datetime(x, errors='coerce')
        )
        
        # Get unique vendors
        vendors = records_df["Vendor"].unique()
        
        # Generate cost sheet with professional formatting
        with pd.ExcelWriter(output_path, engine='xlsxwriter') as writer:
            workbook = writer.book
            
            # Define formats
            currency_fmt = workbook.add_format({'num_format': '$#,##0.00', 'border': 1})
            border_fmt = workbook.add_format({'border': 1})
            header_fmt = workbook.add_format({'bold': True, 'border': 1, 'align': 'center'})
            merge_header_fmt = workbook.add_format({'bold': True, 'border': 1, 'align': 'center', 'valign': 'vcenter'})
            
            # Create summary sheet
            summary_ws = workbook.add_worksheet("Summary")
            row_offset = 0
            
            # Process each vendor
            for vendor in vendors:
                vendor_data = config_df.copy()
                
                # Count completes for this vendor
                def count_completes(row):
                    filtered = records_df[
                        (records_df["Vendor"] == vendor) &
                        (records_df["Market"].str.lower() == row["Market"].lower()) &
                        (records_df["Audience"].str.lower() == row["Audience"].lower()) &
                        (records_df["Start Time"] >= row["Start Time"]) &
                        (records_df["Start Time"] <= row["End Time"]) &
                        (records_df["Status"] == "Completed Interview")
                    ]
                    return len(filtered)
                
                vendor_data["COUNTS"] = vendor_data.apply(count_completes, axis=1)
                
                # Add CPI and Cost calculations with detailed debugging
                def add_cost_data(row):
                    key = (row["Market"], row["Audience"])
                    cpi_values_list = self.cpi_values.get(key, [0.0])
                    
                    print(f"\n=== PROCESSING ROW FOR {key} ===")
                    print(f"Available CPI values: {cpi_values_list}")
                    print(f"Config row time range: {row['Start Time']} to {row['End Time']}")
                    print(f"Survey count in this period: {row['COUNTS']}")
                    
                    # CRITICAL VALIDATION: Check if CPI increases are configured
                    time_periods = self.get_time_periods_for_combination(key)
                    if not time_periods:
                        print(f"⚠️  WARNING: NO CPI INCREASES CONFIGURED for {key}!")
                        print(f"⚠️  All surveys will use Period 0 CPI: ${cpi_values_list[0] if cpi_values_list else 0.0}")
                    
                    # Find period index using the config row's start time
                    period_index = self.find_period_for_time_range(row["Start Time"], row["End Time"], time_periods)
                    
                    print(f"Calculated period index: {period_index}")
                    
                    # Get the CPI for the appropriate period
                    if period_index < len(cpi_values_list):
                        cpi = cpi_values_list[period_index]
                        print(f"✅ Using CPI from period {period_index}: ${cpi}")
                    else:
                        cpi = cpi_values_list[0] if cpi_values_list else 0.0
                        print(f"❌ Period {period_index} out of range! Using fallback CPI: ${cpi}")
                    
                    cost = row["COUNTS"] * cpi
                    print(f"Final calculation: {row['COUNTS']} surveys × ${cpi} CPI = ${cost:.2f} cost")
                    print(f"=" * 50)
                    
                    return pd.Series({"CPI": cpi, "Cost": cost})
                
                cost_data = vendor_data.apply(add_cost_data, axis=1)
                vendor_data["CPI"] = cost_data["CPI"]
                vendor_data["Cost"] = cost_data["Cost"]
                
                # Remove timing columns for cleaner output
                vendor_data = vendor_data.drop(columns=["Start Time", "End Time"], errors='ignore')
                
                # Write to individual vendor sheet
                vendor_data.to_excel(writer, sheet_name=str(vendor), index=False)
                vendor_ws = writer.sheets[str(vendor)]
                
                # Format vendor sheet
                data_rows = len(vendor_data)
                data_cols = len(vendor_data.columns)
                
                # Apply borders and currency formatting
                vendor_ws.conditional_format(0, 0, data_rows, data_cols-1, 
                    {'type': 'no_blanks', 'format': border_fmt})
                
                if "CPI" in vendor_data.columns:
                    cpi_col = vendor_data.columns.get_loc("CPI")
                    vendor_ws.set_column(cpi_col, cpi_col, 12, currency_fmt)
                
                if "Cost" in vendor_data.columns:
                    cost_col = vendor_data.columns.get_loc("Cost")
                    vendor_ws.set_column(cost_col, cost_col, 12, currency_fmt)
                
                # Add to summary sheet
                summary_ws.merge_range(row_offset, 0, row_offset, data_cols - 1, str(vendor), merge_header_fmt)
                row_offset += 1
                
                # Add PO# row
                summary_ws.merge_range(row_offset, 0, row_offset, 3, "PO#", merge_header_fmt)
                row_offset += 1
                
                # Write data to summary
                vendor_data.to_excel(writer, sheet_name="Summary", startrow=row_offset, startcol=0, index=False)
                
                # Format summary section
                header_row = row_offset
                start_data_row = row_offset + 1
                end_data_row = row_offset + data_rows
                
                summary_ws.conditional_format(header_row, 0, end_data_row, data_cols - 1,
                    {'type': 'no_blanks', 'format': border_fmt})
                
                if "CPI" in vendor_data.columns and "Cost" in vendor_data.columns:
                    cpi_col = vendor_data.columns.get_loc("CPI")
                    cost_col = vendor_data.columns.get_loc("Cost")
                    
                    summary_ws.set_column(cpi_col, cpi_col, 12, currency_fmt)
                    summary_ws.set_column(cost_col, cost_col, 12, currency_fmt)
                    
                    # Add total calculations
                    total_row = end_data_row + 1
                    summary_ws.merge_range(total_row, 0, total_row, 3, "Total Cost", header_fmt)
                    
                    cost_col_letter = xl_col_to_name(cost_col)
                    sum_start = start_data_row + 1
                    sum_end = end_data_row + 1
                    total_formula = f"=SUM({cost_col_letter}{sum_start}:{cost_col_letter}{sum_end})"
                    summary_ws.write_formula(total_row, cost_col, total_formula, currency_fmt)
                    
                    # 5% Discount
                    discount_row = total_row + 1
                    summary_ws.merge_range(discount_row, 0, discount_row, 3, "5% Discount", header_fmt)
                    total_cell_ref = f"{cost_col_letter}{total_row + 1}"
                    discount_formula = f"={total_cell_ref} * 0.05"
                    summary_ws.write_formula(discount_row, cost_col, discount_formula, currency_fmt)
                    
                    # Final Total
                    final_row = discount_row + 1
                    summary_ws.merge_range(final_row, 0, final_row, 3, "Final Total", header_fmt)
                    discount_cell_ref = f"{cost_col_letter}{discount_row + 1}"
                    final_formula = f"={total_cell_ref} - {discount_cell_ref}"
                    summary_ws.write_formula(final_row, cost_col, final_formula, currency_fmt)
                    
                    row_offset = final_row + 3
                else:
                    row_offset = end_data_row + 2
        
        return output_path
    
    def get_time_periods_for_combination(self, combination_key):
        """Get the time periods (boundaries) for a market-audience combination
        Returns list of datetime boundaries for CPI increases
        """
        time_inputs = self.cpi_time_inputs.get(combination_key, [])
        time_periods = []
        
        if time_inputs:
            for time_input in time_inputs:
                time_periods.append(time_input.dateTime().toPyDateTime())
        
        # Debug output
        print(f"DEBUG: Time periods for {combination_key}: {time_periods}")
        return time_periods
    
    def find_period_for_time_range(self, start_time, end_time, time_periods):
        """Find which CPI period a time range belongs to
        
        Logic:
        - Period 0: Before first CPI increase (initial period)
        - Period 1: After first CPI increase, before second increase
        - Period 2: After second CPI increase, etc.
        
        Args:
            start_time: Survey start time
            end_time: Survey end time (not currently used in logic)
            time_periods: List of CPI increase boundary datetimes
            
        Returns:
            int: Index of the CPI period (matches cpi_values array index)
        """
        if not time_periods:
            # No CPI increases configured, everything uses period 0 (initial CPI)
            period_index = 0
            print(f"DEBUG: No time periods configured, using period {period_index}")
            return period_index
        
        # Find which period this survey falls into
        # Use the survey's start time to determine the period
        for i, period_boundary in enumerate(time_periods):
            if start_time < period_boundary:
                # Survey starts before this CPI increase, so it belongs to period i
                period_index = i
                print(f"DEBUG: Survey start {start_time} < boundary {period_boundary}, using period {period_index}")
                return period_index
        
        # If survey starts after all CPI increase boundaries, it belongs to the final period
        period_index = len(time_periods)
        print(f"DEBUG: Survey start {start_time} after all boundaries, using final period {period_index}")
        return period_index
    
    def go_back_to_step1(self):
        """Safely navigate back to Step 1"""
        self.progress_stepper.set_step(0)
        self.setup_step1()  # Re-setup to avoid layout issues
        self.pages.setCurrentWidget(self.step1_widget)
        self.update()  # Force UI update
        QApplication.processEvents()  # Process pending UI events
    
    def go_back_to_step2(self):
        """Safely navigate back to Step 2"""
        self.progress_stepper.set_step(1)
        self.setup_step2()  # Re-setup to avoid layout issues
        self.pages.setCurrentWidget(self.step2_widget)
        self.update()  # Force UI update
        QApplication.processEvents()  # Process pending UI events
    
    def go_back_to_step3(self):
        """Safely navigate back to Step 3"""
        self.progress_stepper.set_step(2)
        self.setup_step3()  # Re-setup to avoid layout issues
        self.pages.setCurrentWidget(self.step3_widget)
        self.update()  # Force UI update
        QApplication.processEvents()  # Process pending UI events
    
    def go_back_to_step4(self):
        """Safely navigate back to Step 4"""
        self.progress_stepper.set_step(3)
        self.setup_step4()  # Re-setup to avoid layout issues
        self.pages.setCurrentWidget(self.step4_widget)
        self.update()  # Force UI update
        QApplication.processEvents()  # Process pending UI events
    
    def go_back_to_step5(self):
        """Safely navigate back to Step 5"""
        self.progress_stepper.set_step(4)
        self.setup_step5()  # Re-setup to avoid layout issues
        self.pages.setCurrentWidget(self.step5_widget)
        self.update()  # Force UI update
        QApplication.processEvents()  # Process pending UI events

    def restart_app(self):
        """Reset the application to start over"""
        reply = QMessageBox.question(self, "Restart", "Are you sure you want to start a new configuration? All current data will be lost.", 
                                     QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if reply == QMessageBox.Yes:
            # Reset all data
            self.selected_markets = []
            self.selected_audiences = []
            self.market_audience_combinations = []
            self.audience_cpi_counts = {}
            self.cpi_time_inputs = {}
            self.cpi_values = {}
            self.configuration_data = []
            self.survey_file_path = ""
            
            # Clear UI references
            if hasattr(self, 'cpi_value_inputs'):
                self.cpi_value_inputs = {}
            if hasattr(self, 'market_cards'):
                self.market_cards = {}
            if hasattr(self, 'audience_cards'):
                self.audience_cards = {}
            
            # Clear all widgets and restart
            for widget in [self.step1_widget, self.step2_widget, self.step3_widget, 
                          self.step4_widget, self.step5_widget, self.step6_widget]:
                self.clear_layout(widget)
            
            QApplication.processEvents()
            
            self.setup_step1()
            self.pages.setCurrentWidget(self.step1_widget)
            self.progress_stepper.set_step(0)

if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = FintechCostCalculator()
    window.show()
    sys.exit(app.exec_())