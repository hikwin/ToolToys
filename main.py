import sys
import os
import subprocess
import math
import locale
import win32api
import win32gui
import win32con
import win32ui
from pathlib import Path
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QVBoxLayout, QHBoxLayout, QWidget,
    QPushButton, QLabel, QLineEdit, QListWidget, QListWidgetItem,
    QSplitter, QMessageBox, QDialog, QFormLayout, QTextEdit,
    QComboBox, QDialogButtonBox, QScrollArea, QGridLayout,
    QHeaderView, QMenu, QToolBar, QStatusBar, QFrame, QGroupBox,
    QCheckBox, QSpinBox, QFileDialog
)
from PyQt6.QtCore import Qt, QTimer, pyqtSignal, QSize, QSettings
from PyQt6.QtGui import QFont, QPixmap, QPainter, QPen, QColor, QIcon, QPalette, QImage
from database import DatabaseManager

class LanguageManager:
    """语言管理器"""
    
    def __init__(self, db_manager):
        self.db = db_manager
        self.current_language = self.db.get_language_setting()
        self.translations = self.load_translations()
    
    def detect_system_language(self):
        """检测系统语言"""
        try:
            system_locale = locale.getdefaultlocale()[0]
            if system_locale:
                if system_locale.startswith('zh'):
                    return 'zh'
                elif system_locale.startswith('en'):
                    return 'en'
            return 'en'  # 默认英文
        except:
            return 'en'
    
    def load_translations(self):
        """加载翻译文本"""
        return {
            'zh': {
                'toolbox': '聚合工具箱',
                'search': '搜索',
                'search_placeholder': '输入工具名称或描述进行搜索...',
                'settings': '设置',
                'tool_categories': '工具分类',
                'add_category': '添加分类',
                'all_tools': '所有工具',
                'add_tool': '添加工具',
                'language_settings': '语言设置',
                'interface_language': '界面语言',
                'auto_detect': '自动检测',
                'chinese': '中文',
                'english': 'English',
                'category_font_settings': '分类字体设置',
                'font_family': '字体类型',
                'font_size': '字体大小',
                'font_bold': '加粗',
                'click_confirmation_settings': '点击提醒设置',
                'click_confirmation': '运行工具时显示确认对话框',
                'confirm_run_tool': '确认运行工具',
                'confirm_run_message': '您确定要运行',
                'yes': '是',
                'no': '否',
                'ok': '确定',
                'cancel': '取消',
                'apply': '应用',
                'ready': '就绪',
                'add_category_dialog': '添加分类',
                'edit_category_dialog': '编辑分类',
                'category_name': '分类名称',
                'category_description': '分类描述',
                'enter_category_name': '输入分类名称',
                'enter_category_description': '输入分类描述',
                'add_tool_dialog': '添加工具',
                'edit_tool_dialog': '编辑工具',
                'tool_name': '工具名称',
                'tool_description': '工具描述',
                'relative_path': '相对路径',
                'tool_category': '所属分类',
                'enter_tool_name': '输入工具名称',
                'enter_tool_description': '输入工具描述',
                'enter_relative_path': '相对于tools文件夹的路径，如: subfolder/tool.exe',
                'run_tool': '运行工具',
                'edit_tool': '编辑工具',
                'delete_tool': '删除工具',
                'edit_category': '编辑分类',
                'delete_category': '删除分类',
                'error': '错误',
                'warning': '警告',
                'confirm_delete': '确认删除',
                'tool_not_found': '工具信息不存在',
                'file_not_found': '工具文件不存在',
                'tool_started': '已启动工具',
                'start_tool_failed': '启动工具失败',
                'tool_updated': '工具更新成功',
                'update_tool_failed': '更新工具失败',
                'name_path_required': '工具名称和路径不能为空',
                'confirm_delete_tool': '确定要删除工具',
                'tool_deleted': '工具删除成功',
                'delete_tool_failed': '删除工具失败',
                'category_added': '分类添加成功',
                'add_category_failed': '添加分类失败',
                'category_name_required': '分类名称不能为空',
                'add_category_first': '请先添加至少一个分类',
                'tool_added': '工具添加成功',
                'add_tool_failed': '添加工具失败',
                'category_updated': '分类更新成功',
                'update_category_failed': '更新分类失败',
                'confirm_delete_category': '确定要删除分类',
                'delete_category_warning': '吗？\n这将同时删除该分类下的所有工具。',
                'category_deleted': '分类删除成功',
                'delete_category_failed': '删除分类失败',
                'search_result': '搜索结果',
                'tools_loaded': '共加载',
                'tools_found': '找到',
                'tools_count': '个工具',
                'matching_tools': '个匹配的工具',
                'light_theme': '日间模式',
                'dark_theme': '夜间模式',
                'system_theme': '跟随系统',
                'unknown_theme': '未知',
                'switched_to': '已切换到',
                'current_theme': '当前主题',
                'uncategorized': '未分类',
                'create_shortcut': '创建快捷方式',
                'shortcut_created': '快捷方式创建成功',
                'create_shortcut_failed': '创建快捷方式失败',
                'open_file_location': '打开文件位置',
                'category_order_updated': '分类排序已更新'
            },
            'en': {
                'toolbox': 'Toolbox',
                'search': 'Search',
                'search_placeholder': 'Enter tool name or description to search...',
                'settings': 'Settings',
                'tool_categories': 'Tool Categories',
                'add_category': 'Add Category',
                'all_tools': 'All Tools',
                'add_tool': 'Add Tool',
                'language_settings': 'Language Settings',
                'interface_language': 'Interface Language',
                'auto_detect': 'Auto Detect',
                'chinese': '中文',
                'english': 'English',
                'category_font_settings': 'Category Font Settings',
                'font_family': 'Font Family',
                'font_size': 'Font Size',
                'font_bold': 'Bold',
                'click_confirmation_settings': 'Click Confirmation Settings',
                'click_confirmation': 'Show confirmation dialog when running tools',
                'confirm_run_tool': 'Confirm Run Tool',
                'confirm_run_message': 'Are you sure you want to run',
                'yes': 'Yes',
                'no': 'No',
                'ok': 'OK',
                'cancel': 'Cancel',
                'apply': 'Apply',
                'ready': 'Ready',
                'add_category_dialog': 'Add Category',
                'edit_category_dialog': 'Edit Category',
                'category_name': 'Category Name',
                'category_description': 'Category Description',
                'enter_category_name': 'Enter category name',
                'enter_category_description': 'Enter category description',
                'add_tool_dialog': 'Add Tool',
                'edit_tool_dialog': 'Edit Tool',
                'tool_name': 'Tool Name',
                'tool_description': 'Tool Description',
                'relative_path': 'Relative Path',
                'tool_category': 'Tool Category',
                'enter_tool_name': 'Enter tool name',
                'enter_tool_description': 'Enter tool description',
                'enter_relative_path': 'Relative path to tools folder, e.g: subfolder/tool.exe',
                'run_tool': 'Run Tool',
                'edit_tool': 'Edit Tool',
                'delete_tool': 'Delete Tool',
                'edit_category': 'Edit Category',
                'delete_category': 'Delete Category',
                'error': 'Error',
                'warning': 'Warning',
                'confirm_delete': 'Confirm Delete',
                'tool_not_found': 'Tool information not found',
                'file_not_found': 'Tool file not found',
                'tool_started': 'Tool started',
                'start_tool_failed': 'Failed to start tool',
                'tool_updated': 'Tool updated successfully',
                'update_tool_failed': 'Failed to update tool',
                'name_path_required': 'Tool name and path cannot be empty',
                'confirm_delete_tool': 'Are you sure you want to delete tool',
                'tool_deleted': 'Tool deleted successfully',
                'delete_tool_failed': 'Failed to delete tool',
                'category_added': 'Category added successfully',
                'add_category_failed': 'Failed to add category',
                'category_name_required': 'Category name cannot be empty',
                'add_category_first': 'Please add at least one category first',
                'tool_added': 'Tool added successfully',
                'add_tool_failed': 'Failed to add tool',
                'category_updated': 'Category updated successfully',
                'update_category_failed': 'Failed to update category',
                'confirm_delete_category': 'Are you sure you want to delete category',
                'delete_category_warning': '?\nThis will also delete all tools in this category.',
                'category_deleted': 'Category deleted successfully',
                'delete_category_failed': 'Failed to delete category',
                'search_result': 'Search Result',
                'tools_loaded': 'Loaded',
                'tools_found': 'Found',
                'tools_count': 'tools',
                'matching_tools': 'matching tools',
                'light_theme': 'Light Mode',
                'dark_theme': 'Dark Mode',
                'system_theme': 'Follow System',
                'unknown_theme': 'Unknown',
                'switched_to': 'Switched to',
                'current_theme': 'Current Theme',
                'uncategorized': 'Uncategorized',
                'create_shortcut': 'Create Shortcut',
                'shortcut_created': 'Shortcut created successfully',
                'create_shortcut_failed': 'Failed to create shortcut',
                'open_file_location': 'Open File Location',
                'category_order_updated': 'Category order updated'
            }
        }
    
    def get_text(self, key):
        """获取翻译文本"""
        if self.current_language == 'auto':
            lang = self.detect_system_language()
        else:
            lang = self.current_language
        
        return self.translations.get(lang, {}).get(key, key)
    
    def set_language(self, language):
        """设置语言"""
        self.current_language = language
        self.db.update_language_setting(language)

class ThemeManager:
    """主题管理器"""
    
    def __init__(self, db_manager):
        self.db = db_manager
        self.current_theme = self.db.get_theme_setting()
        self.system_settings = QSettings()
    
    def get_theme_styles(self, theme_mode):
        """获取主题样式"""
        if theme_mode == 'dark':
            return {
                'main_bg': '#2b2b2b',
                'secondary_bg': '#3c3c3c',
                'text_color': '#ffffff',
                'secondary_text': '#cccccc',
                'border_color': '#555555',
                'hover_bg': '#404040',
                'button_bg': '#0078d4',
                'button_hover': '#106ebe',
                'card_bg': '#3c3c3c',
                'card_hover': '#4a4a4a',
                'search_bg': '#3c3c3c'
            }
        elif theme_mode == 'light':
            return {
                'main_bg': '#ffffff',
                'secondary_bg': '#f5f5f5',
                'text_color': '#000000',
                'secondary_text': '#666666',
                'border_color': '#dddddd',
                'hover_bg': '#e0e0e0',
                'button_bg': '#0078d4',
                'button_hover': '#106ebe',
                'card_bg': '#f5f5f5',
                'card_hover': '#f0f8ff',
                'search_bg': '#ffffff'
            }
        else:  # system
            # 检测系统主题
            is_dark = self.is_system_dark_theme()
            return self.get_theme_styles('dark' if is_dark else 'light')
    
    def is_system_dark_theme(self):
        """检测系统是否为深色主题"""
        try:
            import winreg
            registry = winreg.ConnectRegistry(None, winreg.HKEY_CURRENT_USER)
            key = winreg.OpenKey(registry, r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize")
            value, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
            winreg.CloseKey(key)
            return value == 0  # 0表示深色主题
        except:
            return False  # 默认浅色主题
    
    def get_theme_icon(self, theme_mode):
        """获取主题图标"""
        if theme_mode == 'dark':
            return "🌞"  # 彩色太阳图标
        elif theme_mode == 'light':
            return "🌙"  # 彩色月亮图标
        else:  # system
            return "🖥️"  # 电脑图标
    
    def cycle_theme(self):
        """循环切换主题"""
        themes = ['light', 'dark', 'system']
        current_index = themes.index(self.current_theme)
        next_index = (current_index + 1) % len(themes)
        self.current_theme = themes[next_index]
        self.db.update_theme_setting(self.current_theme)
        return self.current_theme

class ToolCard(QFrame):
    """工具卡片组件"""
    
    clicked = pyqtSignal(int)  # 发送工具ID信号
    
    def __init__(self, tool_data, theme_styles, language_manager, parent=None):
        super().__init__(parent)
        self.tool_data = tool_data
        self.theme_styles = theme_styles
        self.language_manager = language_manager
        self.main_window = parent
        self.init_ui()
        self.setFixedSize(180, 120)
        self.setFrameStyle(QFrame.Shape.Box)
        self.apply_theme()
    
    def apply_theme(self):
        """应用主题样式"""
        self.setStyleSheet(f"""
            ToolCard {{
                border: 1px solid {self.theme_styles['border_color']};
                border-radius: 8px;
                background-color: {self.theme_styles['card_bg']};
                margin: 5px;
            }}
            ToolCard:hover {{
                border: 2px solid {self.theme_styles['button_bg']};
                background-color: {self.theme_styles['card_hover']};
            }}
        """)
        
        # 更新文字标签的颜色
        if hasattr(self, 'name_label'):
            self.name_label.setStyleSheet(f"color: {self.theme_styles['text_color']}; background-color: transparent;")
        
        if hasattr(self, 'desc_label'):
            self.desc_label.setStyleSheet(f"color: {self.theme_styles['secondary_text']}; background-color: transparent;")
        
        # 更新默认图标的样式（如果没有提取到exe图标）
        if hasattr(self, 'icon_label') and self.icon_label.pixmap() is None:
            self.icon_label.setStyleSheet(f"""
                QLabel {{
                    border: 1px solid {self.theme_styles['border_color']};
                    border-radius: 4px;
                    background-color: {self.theme_styles['secondary_bg']};
                    color: {self.theme_styles['secondary_text']};
                }}
            """)
    
    def init_ui(self):
        main_layout = QVBoxLayout()
        main_layout.setContentsMargins(10, 10, 10, 10)
        main_layout.setSpacing(5)
        
        # 顶部布局：图标和标题
        top_layout = QHBoxLayout()
        top_layout.setSpacing(8)
        
        # 图标
        self.icon_label = QLabel()
        self.icon_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.icon_label.setFixedSize(48, 48)
        
        # 尝试提取exe图标
        icon_pixmap = self.extract_exe_icon()
        if icon_pixmap:
            self.icon_label.setPixmap(icon_pixmap.scaled(48, 48, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation))
        else:
            # 默认图标
            self.icon_label.setStyleSheet(f"""
                QLabel {{
                    border: 1px solid {self.theme_styles['border_color']};
                    border-radius: 4px;
                    background-color: {self.theme_styles['secondary_bg']};
                    color: {self.theme_styles['secondary_text']};
                }}
            """)
            self.icon_label.setText("📦")
            self.icon_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        
        top_layout.addWidget(self.icon_label)
        
        # 工具名称（在图标右侧）
        self.name_label = QLabel(self.tool_data["name"])
        self.name_label.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        # 使用应用程序的默认字体，稍微调整大小
        app_font = QApplication.instance().font()
        name_font = QFont(app_font.family(), app_font.pointSize(), QFont.Weight.Bold)
        self.name_label.setFont(name_font)
        self.name_label.setStyleSheet(f"color: {self.theme_styles['text_color']}; background-color: transparent;")
        self.name_label.setWordWrap(True)
        top_layout.addWidget(self.name_label, 1)  # 设置拉伸因子
        
        main_layout.addLayout(top_layout)
        
        # 工具描述（在图标下方，跨越整个宽度）
        desc_text = self.tool_data["description"][:50] + "..." if len(self.tool_data["description"]) > 50 else self.tool_data["description"]
        self.desc_label = QLabel(desc_text)
        self.desc_label.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop)
        # 使用应用程序的默认字体，稍微缩小
        desc_font = QFont(app_font.family(), max(8, app_font.pointSize() - 2))
        self.desc_label.setFont(desc_font)
        self.desc_label.setStyleSheet(f"color: {self.theme_styles['secondary_text']}; background-color: transparent;")
        self.desc_label.setWordWrap(True)
        main_layout.addWidget(self.desc_label)
        
        # 添加弹性空间
        main_layout.addStretch()
        
        self.setLayout(main_layout)
    
    def extract_exe_icon(self):
        """从exe文件提取图标 - 使用简化方法"""
        try:
            tools_dir = Path("tools")
            tool_path = tools_dir / self.tool_data["relative_path"]
            
            if not tool_path.exists():
                return self.create_file_icon(self.tool_data["name"])
            
            if not tool_path.suffix.lower() == '.exe':
                return self.create_file_icon(self.tool_data["name"])
            
            # 方法1: 使用QIcon直接加载（最简单可靠）
            try:
                icon = QIcon(str(tool_path))
                if not icon.isNull():
                    # 尝试多种尺寸
                    for size in [32, 48, 64, 16]:
                        pixmap = icon.pixmap(size, size)
                        if not pixmap.isNull() and pixmap.width() > 0 and pixmap.height() > 0:
                            # 缩放到标准尺寸
                            return pixmap.scaled(32, 32, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
            except Exception as qicon_error:
                print(f"QIcon 图标提取失败: {qicon_error}")
            
            # 方法2: 使用QFileIconProvider（系统图标提供者）
            try:
                from PyQt6.QtWidgets import QFileIconProvider
                from PyQt6.QtCore import QFileInfo
                
                provider = QFileIconProvider()
                file_info = QFileInfo(str(tool_path))
                icon = provider.icon(file_info)
                
                if not icon.isNull():
                    pixmap = icon.pixmap(32, 32)
                    if not pixmap.isNull() and pixmap.width() > 0 and pixmap.height() > 0:
                        return pixmap
                        
            except Exception as provider_error:
                print(f"QFileIconProvider 图标提取失败: {provider_error}")
            
            # 方法3: 返回带工具名称首字符的图标
            return self.create_file_icon(self.tool_data["name"])
                
        except Exception as e:
            print(f"提取图标失败: {e}")
            return self.create_default_icon()
    

    
    def create_default_icon(self):
        """创建默认图标"""
        pixmap = QPixmap(32, 32)
        pixmap.fill(QColor(100, 149, 237))  # 蓝色背景
        
        painter = QPainter(pixmap)
        painter.setPen(QPen(QColor(255, 255, 255), 2))
        painter.drawRect(8, 8, 16, 16)
        painter.end()
        
        return pixmap
    
    def create_file_icon(self, filename):
        """创建带有文件名首字符的图标"""
        pixmap = QPixmap(32, 32)
        pixmap.fill(QColor(76, 175, 80))  # 绿色背景
        
        painter = QPainter(pixmap)
        painter.setPen(QPen(QColor(255, 255, 255), 1))
        
        # 绘制文件图标轮廓
        painter.drawRect(6, 4, 20, 24)
        painter.drawLine(20, 4, 20, 10)
        painter.drawLine(20, 10, 26, 10)
        
        # 绘制文件名首字符（支持中文和英文）
        if filename:
            first_char = filename[0]
            
            # 判断是否为中文字符
            if '\u4e00' <= first_char <= '\u9fff':
                # 中文字符，使用较大字体
                painter.setFont(QFont("Microsoft YaHei", 10, QFont.Weight.Bold))
                # 居中显示中文字符
                painter.drawText(10, 22, first_char)
            else:
                # 英文字符或其他，转为大写
                painter.setFont(QFont("Arial", 12, QFont.Weight.Bold))
                # 居中显示英文字符
                painter.drawText(12, 22, first_char.upper())
        
        painter.end()
        
        return pixmap
    
    def mousePressEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            self.clicked.emit(self.tool_data["id"])
        super().mousePressEvent(event)
    
    def contextMenuEvent(self, event):
        menu = QMenu(self)
        
        run_action = menu.addAction(self.language_manager.get_text('run_tool'))
        create_shortcut_action = menu.addAction(self.language_manager.get_text('create_shortcut'))
        open_location_action = menu.addAction(self.language_manager.get_text('open_file_location'))
        menu.addSeparator()
        edit_action = menu.addAction(self.language_manager.get_text('edit_tool'))
        delete_action = menu.addAction(self.language_manager.get_text('delete_tool'))
        
        action = menu.exec(event.globalPos())
        
        if action == run_action:
            self.clicked.emit(self.tool_data["id"])
        elif action == create_shortcut_action:
            if self.main_window:
                self.main_window.create_shortcut_by_id(self.tool_data["id"])
        elif action == open_location_action:
            if self.main_window:
                self.main_window.open_file_location_by_id(self.tool_data["id"])
        elif action == edit_action:
            if self.main_window:
                self.main_window.edit_tool_by_id(self.tool_data["id"])
        elif action == delete_action:
            if self.main_window:
                self.main_window.delete_tool_by_id(self.tool_data["id"])

class SettingsDialog(QDialog):
    """设置对话框"""
    
    def __init__(self, parent=None, theme_styles=None):
        super().__init__(parent)
        self.db_manager = DatabaseManager()
        self.parent_window = parent
        self.theme_styles = theme_styles or {}
        self.language_manager = parent.language_manager if parent else LanguageManager(self.db_manager)
        # 设置对话框使用固定字体，不受用户字体设置影响
        fixed_font = QFont("Microsoft YaHei", 9)
        self.setFont(fixed_font)
        self.init_ui()
        self.apply_theme()
        self.load_settings()
        
    def init_ui(self):
         self.setWindowTitle(self.language_manager.get_text('settings'))
         self.setFixedSize(400, 400)
         self.setModal(True)
         
         layout = QVBoxLayout()
         
         # 语言设置组
         language_group = QGroupBox(self.language_manager.get_text('language_settings'))
         language_layout = QVBoxLayout()
         
         self.language_combo = QComboBox()
         self.language_combo.addItems([
             self.language_manager.get_text('auto_detect'), 
             self.language_manager.get_text('chinese'), 
             self.language_manager.get_text('english')
         ])
         language_layout.addWidget(QLabel(self.language_manager.get_text('interface_language') + ":"))
         language_layout.addWidget(self.language_combo)
         
         language_group.setLayout(language_layout)
         
         # 字体设置组
         font_group = QGroupBox(self.language_manager.get_text('category_font_settings'))
         font_layout = QVBoxLayout()
         
         # 字体类型
         self.font_family_combo = QComboBox()
         # 获取系统字体列表
         from PyQt6.QtGui import QFontDatabase
         system_fonts = QFontDatabase.families()
         # 添加常用字体到列表开头
         common_fonts = ["Microsoft YaHei", "SimHei", "Arial", "Times New Roman", "Courier New"]
         font_families = []
         for font in common_fonts:
             if font in system_fonts:
                 font_families.append(font)
         # 添加其他系统字体
         for font in system_fonts:
             if font not in font_families:
                 font_families.append(font)
         self.font_family_combo.addItems(font_families)
         font_layout.addWidget(QLabel(self.language_manager.get_text('font_family') + ":"))
         font_layout.addWidget(self.font_family_combo)
         

         
         # 字体加粗
         self.font_bold_check = QCheckBox(self.language_manager.get_text('font_bold'))
         font_layout.addWidget(self.font_bold_check)
         
         font_group.setLayout(font_layout)
         
         # 点击提醒设置组
         click_group = QGroupBox(self.language_manager.get_text('click_confirmation_settings'))
         click_layout = QVBoxLayout()
         
         self.click_confirmation_check = QCheckBox(self.language_manager.get_text('click_confirmation'))
         click_layout.addWidget(self.click_confirmation_check)
         
         click_group.setLayout(click_layout)
         
         # 按钮
         button_layout = QHBoxLayout()
         self.ok_button = QPushButton(self.language_manager.get_text('ok'))
         self.cancel_button = QPushButton(self.language_manager.get_text('cancel'))
         self.apply_button = QPushButton(self.language_manager.get_text('apply'))
         
         self.ok_button.clicked.connect(self.accept_settings)
         self.cancel_button.clicked.connect(self.reject)
         self.apply_button.clicked.connect(self.apply_settings)
         
         button_layout.addStretch()
         button_layout.addWidget(self.ok_button)
         button_layout.addWidget(self.cancel_button)
         button_layout.addWidget(self.apply_button)
         
         layout.addWidget(language_group)
         layout.addWidget(font_group)
         layout.addWidget(click_group)
         layout.addLayout(button_layout)
         
         self.setLayout(layout)
         
         # 确保所有子控件都使用固定字体
         self.apply_fixed_font_to_children()
        
    def load_settings(self):
        """加载当前设置"""
        settings = self.db_manager.get_user_settings()
        
        # 设置语言
        language_map = {'auto': 0, 'zh': 1, 'en': 2}
        self.language_combo.setCurrentIndex(language_map.get(settings['language'], 0))
        
        # 设置字体
        font_index = self.font_family_combo.findText(settings['font_family'])
        if font_index >= 0:
            self.font_family_combo.setCurrentIndex(font_index)
        

        self.font_bold_check.setChecked(settings['font_bold'])
        self.click_confirmation_check.setChecked(settings['click_confirmation'])
        
    def apply_settings(self):
         """应用设置"""
         language_map = {0: 'auto', 1: 'zh', 2: 'en'}
         language = language_map[self.language_combo.currentIndex()]
         font_family = self.font_family_combo.currentText()

         font_bold = self.font_bold_check.isChecked()
         
         # 检查语言是否改变
         old_language = self.language_manager.current_language
         language_changed = old_language != language
         
         click_confirmation = self.click_confirmation_check.isChecked()
         
         self.db_manager.update_user_settings(
             language=language,
             font_family=font_family,
             font_size=12,  # 使用固定字体大小
             font_bold=font_bold,
             click_confirmation=click_confirmation
         )
         
         # 更新语言管理器
         if language_changed:
             self.language_manager.set_language(language)
             # 刷新对话框界面
             self.refresh_ui()
         
         # 通知主窗口更新界面
         if self.parent_window:
             self.parent_window.apply_user_settings()
             
    def refresh_ui(self):
        """刷新界面文本"""
        self.setWindowTitle(self.language_manager.get_text('settings'))
        # 这里可以添加更多界面元素的刷新
    
    def apply_fixed_font_to_children(self):
        """为所有子控件应用固定字体"""
        fixed_font = QFont("Microsoft YaHei", 9)
        for widget in self.findChildren(QWidget):
            widget.setFont(fixed_font)
    
    def apply_theme(self):
        """应用主题样式"""
        if self.theme_styles:
            self.setStyleSheet(f"""
                QDialog {{
                    background-color: {self.theme_styles['main_bg']};
                    color: {self.theme_styles['text_color']};
                    border: 2px solid {self.theme_styles['border_color']};
                    border-radius: 8px;
                }}
                QGroupBox {{
                    background-color: transparent;
                    border: 1px solid {self.theme_styles['border_color']};
                    border-radius: 5px;
                    color: {self.theme_styles['text_color']};
                    font-weight: bold;
                    padding-top: 10px;
                    margin-top: 5px;
                }}
                QGroupBox::title {{
                    subcontrol-origin: margin;
                    left: 10px;
                    padding: 0 5px 0 5px;
                    color: {self.theme_styles['text_color']};
                    background-color: transparent;
                }}
                QLineEdit, QComboBox, QSpinBox {{
                    background-color: {self.theme_styles['search_bg']};
                    border: 1px solid {self.theme_styles['border_color']};
                    color: {self.theme_styles['text_color']};
                    padding: 5px;
                    border-radius: 3px;
                }}
                QLineEdit:focus, QComboBox:focus, QSpinBox:focus {{
                    border-color: {self.theme_styles['button_bg']};
                }}
                QCheckBox {{
                    color: {self.theme_styles['text_color']};
                    background-color: transparent;
                }}
                QCheckBox::indicator {{
                    width: 16px;
                    height: 16px;
                    border: 1px solid {self.theme_styles['border_color']};
                    border-radius: 3px;
                    background-color: {self.theme_styles['search_bg']};
                }}
                QCheckBox::indicator:checked {{
                    background-color: {self.theme_styles['button_bg']};
                    border-color: {self.theme_styles['button_bg']};
                }}
                QLabel {{
                    color: {self.theme_styles['text_color']};
                    background-color: transparent;
                }}
                QPushButton {{
                    background-color: {self.theme_styles['button_bg']};
                    color: white;
                    border: none;
                    border-radius: 5px;
                    padding: 8px 16px;
                    font-weight: bold;
                }}
                QPushButton:hover {{
                    background-color: {self.theme_styles['button_hover']};
                }}
            """)
            
    def accept_settings(self):
        """确定并关闭"""
        self.apply_settings()
        self.accept()


class ToolDialog(QDialog):
    """工具添加/编辑对话框"""
    
    def __init__(self, parent=None, tool_data=None, categories=None, theme_styles=None):
        super().__init__(parent)
        self.tool_data = tool_data
        self.categories = categories or []
        self.theme_styles = theme_styles or {}
        self.language_manager = parent.language_manager if parent else None
        self.init_ui()
        self.apply_theme()
        
        if tool_data:
            self.load_tool_data()
    
    def apply_theme(self):
        """应用主题样式"""
        if self.theme_styles:
            self.setStyleSheet(f"""
                QDialog {{
                    background-color: {self.theme_styles['main_bg']};
                    color: {self.theme_styles['text_color']};
                }}
                QLineEdit, QTextEdit, QComboBox {{
                    background-color: {self.theme_styles['search_bg']};
                    border: 1px solid {self.theme_styles['border_color']};
                    color: {self.theme_styles['text_color']};
                    padding: 5px;
                }}
                QLabel {{
                    color: {self.theme_styles['text_color']};
                    background-color: transparent;
                }}
            """)
    
    def init_ui(self):
        self.setWindowTitle(self.language_manager.get_text('add_tool_dialog') if not self.tool_data else self.language_manager.get_text('edit_tool_dialog'))
        self.setModal(True)
        self.resize(400, 300)
        
        layout = QVBoxLayout()
        
        # 表单布局
        form_layout = QFormLayout()
        
        self.name_edit = QLineEdit()
        self.name_edit.setPlaceholderText(self.language_manager.get_text('enter_tool_name'))
        form_layout.addRow(f"{self.language_manager.get_text('tool_name')}:", self.name_edit)
        
        self.description_edit = QTextEdit()
        self.description_edit.setPlaceholderText(self.language_manager.get_text('enter_tool_description'))
        self.description_edit.setMaximumHeight(80)
        form_layout.addRow(f"{self.language_manager.get_text('tool_description')}:", self.description_edit)
        
        # 相对路径输入框和文件选择按钮
        path_layout = QHBoxLayout()
        self.path_edit = QLineEdit()
        self.path_edit.setPlaceholderText(self.language_manager.get_text('enter_relative_path'))
        
        self.browse_btn = QPushButton("浏览...")
        self.browse_btn.clicked.connect(self.browse_file)
        self.browse_btn.setMaximumWidth(80)
        
        path_layout.addWidget(self.path_edit)
        path_layout.addWidget(self.browse_btn)
        
        path_widget = QWidget()
        path_widget.setLayout(path_layout)
        form_layout.addRow(f"{self.language_manager.get_text('relative_path')}:", path_widget)
        
        self.category_combo = QComboBox()
        for category in self.categories:
            self.category_combo.addItem(category["name"], category["id"])
        form_layout.addRow(f"{self.language_manager.get_text('tool_category')}:", self.category_combo)
        
        layout.addLayout(form_layout)
        
        # 按钮
        button_box = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        button_box.accepted.connect(self.accept)
        button_box.rejected.connect(self.reject)
        layout.addWidget(button_box)
        
        self.setLayout(layout)
    
    def load_tool_data(self):
        """加载工具数据到表单"""
        self.name_edit.setText(self.tool_data["name"])
        self.description_edit.setPlainText(self.tool_data["description"])
        self.path_edit.setText(self.tool_data["relative_path"])
        
        # 设置分类
        for i in range(self.category_combo.count()):
            if self.category_combo.itemData(i) == self.tool_data["category_id"]:
                self.category_combo.setCurrentIndex(i)
                break
    
    def browse_file(self):
        """浏览文件"""
        from PyQt6.QtWidgets import QFileDialog
        import os
        
        # 打开文件选择对话框
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "选择工具文件",
            "",
            "所有文件 (*.*);; 可执行文件 (*.exe);; 批处理文件 (*.bat);; Python文件 (*.py)"
        )
        
        if file_path:
             # 获取文件名（不包含扩展名）并自动填入工具名称
             file_name = os.path.splitext(os.path.basename(file_path))[0]
             if not self.name_edit.text().strip():  # 只有当名称输入框为空时才自动填入
                 self.name_edit.setText(file_name)
             
             # 获取当前程序目录和tools目录的绝对路径
             current_dir = os.path.abspath(os.getcwd())
             tools_dir = os.path.join(current_dir, "tools")
             file_abs_path = os.path.abspath(file_path)
             
             # 检查文件是否在tools目录下
             if file_abs_path.startswith(tools_dir):
                 # 文件在tools目录下，计算相对路径
                 relative_path = os.path.relpath(file_abs_path, tools_dir)
                 # 将反斜杠转换为正斜杠（统一路径格式）
                 relative_path = relative_path.replace("\\", "/")
                 self.path_edit.setText(relative_path)
             else:
                 # 文件不在tools目录下，显示警告并询问用户
                 reply = QMessageBox.question(
                     self,
                     "确认添加",
                     "该程序位于工作目录外，将采用绝对路径，将不利于备份。\n\n是否确认添加？",
                     QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                     QMessageBox.StandardButton.No
                 )
                 
                 if reply == QMessageBox.StandardButton.Yes:
                     # 用户确认，使用绝对路径
                     self.path_edit.setText(file_abs_path)
    
    def get_tool_data(self):
        """获取表单数据"""
        return {
            "name": self.name_edit.text().strip(),
            "description": self.description_edit.toPlainText().strip(),
            "relative_path": self.path_edit.text().strip(),
            "category_id": self.category_combo.currentData()
        }

class CategoryDialog(QDialog):
    """分类添加/编辑对话框"""
    
    def __init__(self, parent=None, category_data=None, theme_styles=None):
        super().__init__(parent)
        self.category_data = category_data
        self.theme_styles = theme_styles or {}
        self.language_manager = parent.language_manager if parent else None
        self.init_ui()
        self.apply_theme()
        
        if category_data:
            self.load_category_data()
    
    def apply_theme(self):
        """应用主题样式"""
        if self.theme_styles:
            self.setStyleSheet(f"""
                QDialog {{
                    background-color: {self.theme_styles['main_bg']};
                    color: {self.theme_styles['text_color']};
                }}
                QLineEdit, QTextEdit {{
                    background-color: {self.theme_styles['search_bg']};
                    border: 1px solid {self.theme_styles['border_color']};
                    color: {self.theme_styles['text_color']};
                    padding: 5px;
                }}
                QLabel {{
                    color: {self.theme_styles['text_color']};
                    background-color: transparent;
                }}
            """)
    
    def init_ui(self):
        self.setWindowTitle(self.language_manager.get_text('add_category_dialog') if not self.category_data else self.language_manager.get_text('edit_category_dialog'))
        self.setModal(True)
        self.resize(350, 200)
        
        layout = QVBoxLayout()
        
        # 表单布局
        form_layout = QFormLayout()
        
        self.name_edit = QLineEdit()
        self.name_edit.setPlaceholderText(self.language_manager.get_text('enter_category_name'))
        form_layout.addRow(f"{self.language_manager.get_text('category_name')}:", self.name_edit)
        
        self.description_edit = QTextEdit()
        self.description_edit.setPlaceholderText(self.language_manager.get_text('enter_category_description'))
        self.description_edit.setMaximumHeight(80)
        form_layout.addRow(f"{self.language_manager.get_text('category_description')}:", self.description_edit)
        
        layout.addLayout(form_layout)
        
        # 按钮
        button_box = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        button_box.accepted.connect(self.accept)
        button_box.rejected.connect(self.reject)
        layout.addWidget(button_box)
        
        self.setLayout(layout)
    
    def load_category_data(self):
        """加载分类数据到表单"""
        self.name_edit.setText(self.category_data["name"])
        self.description_edit.setPlainText(self.category_data["description"])
    
    def get_category_data(self):
        """获取表单数据"""
        return {
            "name": self.name_edit.text().strip(),
            "description": self.description_edit.toPlainText().strip()
        }

class CategoryListWidget(QListWidget):
    """自定义分类列表，保护"所有工具"项不被拖拽"""
    
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setDragDropMode(QListWidget.DragDropMode.InternalMove)
        self.setDefaultDropAction(Qt.DropAction.MoveAction)
    
    def dropEvent(self, event):
        """重写拖拽事件，防止"所有工具"项被移动或被其他项替换"""
        # 获取拖拽的源项和目标位置
        source_item = self.currentItem()
        if not source_item:
            return
            
        # 获取目标位置
        target_item = self.itemAt(event.position().toPoint())
        if not target_item:
            return
            
        source_row = self.row(source_item)
        target_row = self.row(target_item)
        
        # 如果源项是"所有工具"（第0行），不允许拖拽
        if source_row == 0:
            event.ignore()
            return
            
        # 如果目标位置是"所有工具"的位置（第0行），不允许放置
        if target_row == 0:
            event.ignore()
            return
            
        # 允许其他项之间的拖拽
        super().dropEvent(event)
    
    def startDrag(self, supportedActions):
        """重写开始拖拽事件，防止"所有工具"项被拖拽"""
        current_item = self.currentItem()
        if current_item and self.row(current_item) == 0:
            # "所有工具"项不允许拖拽
            return
        super().startDrag(supportedActions)

class ToolboxMainWindow(QMainWindow):
    """主窗口类"""
    
    def __init__(self):
        super().__init__()
        self.db = DatabaseManager()
        self.theme_manager = ThemeManager(self.db)
        self.language_manager = LanguageManager(self.db)
        self.current_category_id = None
        self.tool_cards = []
        self.init_ui()
        self.apply_theme()
        self.load_categories()
        self.load_tools()
        
        # 加载并应用用户设置
        self.apply_user_settings()
    
    def init_ui(self):
        self.setWindowTitle(f"{self.language_manager.get_text('toolbox')} - ToolToys")
        self.setGeometry(100, 100, 1200, 800)
        
        # 创建中央部件
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        
        # 主布局
        main_layout = QVBoxLayout(central_widget)
        
        # 顶部工具栏
        toolbar_layout = QHBoxLayout()
        
        # 搜索栏
        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText(self.language_manager.get_text('search_placeholder'))
        self.search_edit.textChanged.connect(self.on_search_changed)
        
        # 主题切换图标
        self.theme_label = QLabel()
        self.theme_label.setFixedSize(30, 30)
        self.theme_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.theme_label.setStyleSheet("""
            QLabel {
                font-size: 18px;
                border-radius: 15px;
                background-color: transparent;
            }
            QLabel:hover {
                background-color: rgba(0, 120, 212, 0.1);
            }
        """)
        self.theme_label.mousePressEvent = lambda event: self.toggle_theme() if event.button() == Qt.MouseButton.LeftButton else None
        self.update_theme_button()
        
        # 设置图标
        self.settings_label = QLabel()
        self.settings_label.setFixedSize(30, 30)
        self.settings_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.settings_label.setStyleSheet("""
            QLabel {
                font-size: 18px;
                border-radius: 15px;
                background-color: transparent;
            }
            QLabel:hover {
                background-color: rgba(0, 120, 212, 0.1);
            }
        """)
        self.settings_label.setText("⚙️")
        self.settings_label.setToolTip(self.language_manager.get_text('settings'))
        self.settings_label.mousePressEvent = lambda event: self.show_settings() if event.button() == Qt.MouseButton.LeftButton else None
        
        toolbar_layout.addWidget(self.search_edit)
        toolbar_layout.addStretch()
        toolbar_layout.addWidget(self.theme_label)
        toolbar_layout.addWidget(self.settings_label)
        
        main_layout.addLayout(toolbar_layout)
        
        # 创建分割器
        splitter = QSplitter(Qt.Orientation.Horizontal)
        
        # 左侧分类面板
        left_widget = QWidget()
        left_layout = QVBoxLayout(left_widget)
        
        # 分类标题和按钮
        category_header = QHBoxLayout()
        self.category_title = QLabel(self.language_manager.get_text('tool_categories'))
        # 使用默认字体，稍微增大
        default_font = QApplication.instance().font()
        category_title_font = QFont(default_font.family(), default_font.pointSize() + 4, QFont.Weight.Bold)
        self.category_title.setFont(category_title_font)
        
        self.add_category_btn = QPushButton(self.language_manager.get_text('add_category'))
        self.add_category_btn.clicked.connect(self.add_category)
        
        category_header.addWidget(self.category_title)
        category_header.addStretch()
        category_header.addWidget(self.add_category_btn)
        left_layout.addLayout(category_header)
        
        # 分类列表
        self.category_list = CategoryListWidget()
        self.category_list.itemClicked.connect(self.on_category_selected)
        self.category_list.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.category_list.customContextMenuRequested.connect(self.show_category_context_menu)
        # 连接拖拽完成事件
        self.category_list.model().rowsMoved.connect(self.on_category_order_changed)
        # 使用默认字体，稍微增大
        category_list_font = QFont(default_font.family(), default_font.pointSize() + 1)
        self.category_list.setFont(category_list_font)
        left_layout.addWidget(self.category_list)
        
        # 右侧工具面板
        right_widget = QWidget()
        right_layout = QVBoxLayout(right_widget)
        
        # 工具标题和按钮
        tool_header = QHBoxLayout()
        self.tool_label = QLabel(self.language_manager.get_text('all_tools'))
        # 使用默认字体，稍微增大
        tool_title_font = QFont(default_font.family(), default_font.pointSize() + 2, QFont.Weight.Bold)
        self.tool_label.setFont(tool_title_font)
        
        self.add_tool_btn = QPushButton(self.language_manager.get_text('add_tool'))
        self.add_tool_btn.clicked.connect(self.add_tool)
        
        tool_header.addWidget(self.tool_label)
        tool_header.addStretch()
        tool_header.addWidget(self.add_tool_btn)
        right_layout.addLayout(tool_header)
        
        # 工具卡片容器
        self.scroll_area = QScrollArea()
        self.scroll_area.setWidgetResizable(True)
        self.scroll_area.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.scroll_area.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        
        self.tools_container = QWidget()
        self.tools_layout = QGridLayout(self.tools_container)
        self.tools_layout.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft)
        
        self.scroll_area.setWidget(self.tools_container)
        right_layout.addWidget(self.scroll_area)
        
        # 设置分割器
        splitter.addWidget(left_widget)
        splitter.addWidget(right_widget)
        splitter.setSizes([250, 950])  # 设置初始比例
        
        # 保存splitter引用以便后续调整
        self.splitter = splitter
        
        # 监听splitter尺寸变化
        self.splitter.splitterMoved.connect(self.on_splitter_moved)
        
        main_layout.addWidget(splitter)
        
        # 创建状态栏
        self.status_bar = QStatusBar()
        self.setStatusBar(self.status_bar)
        self.status_bar.showMessage(self.language_manager.get_text('ready'))
        
        # 搜索定时器
        self.search_timer = QTimer()
        self.search_timer.setSingleShot(True)
        self.search_timer.timeout.connect(self.perform_search)
    
    def apply_theme(self):
        """应用主题样式"""
        theme_styles = self.theme_manager.get_theme_styles(self.theme_manager.current_theme)
        
        # 主窗口样式
        self.setStyleSheet(f"""
            QMainWindow {{
                background-color: {theme_styles['main_bg']};
                color: {theme_styles['text_color']};
            }}
            QWidget {{
                background-color: {theme_styles['main_bg']};
                color: {theme_styles['text_color']};
            }}
            QLabel {{
                color: {theme_styles['text_color']};
                background-color: transparent;
            }}
            QLineEdit {{
                background-color: {theme_styles['search_bg']};
                border: 2px solid {theme_styles['border_color']};
                border-radius: 5px;
                padding: 8px;
                font-size: 12px;
                color: {theme_styles['text_color']};
            }}
            QLineEdit:focus {{
                border-color: {theme_styles['button_bg']};
            }}
            QPushButton {{
                background-color: {theme_styles['button_bg']};
                color: white;
                border: none;
                border-radius: 5px;
                padding: 8px 16px;
                font-weight: bold;
            }}
            QPushButton:hover {{
                background-color: {theme_styles['button_hover']};
            }}
            QListWidget {{
                background-color: {theme_styles['secondary_bg']};
                border: 1px solid {theme_styles['border_color']};
                border-radius: 5px;
                color: {theme_styles['text_color']};
                font-size: 14px;
                outline: none;
            }}
            QListWidget::item {{
                padding: 8px;
                border-bottom: 1px solid {theme_styles['border_color']};
                outline: none;
            }}
            QListWidget::item:selected {{
                background-color: {theme_styles['button_bg']} !important;
                color: white !important;
                outline: none;
            }}
            QListWidget::item:focus {{
                outline: none;
                border: none;
            }}
            QListWidget::item:pressed {{
                background-color: {theme_styles['button_bg']} !important;
                color: white !important;
            }}
            QScrollArea {{
                background-color: {theme_styles['main_bg']};
                border: 1px solid {theme_styles['border_color']};
                border-radius: 5px;
            }}
            QStatusBar {{
                background-color: {theme_styles['secondary_bg']};
                color: {theme_styles['text_color']};
                border-top: 1px solid {theme_styles['border_color']};
            }}
        """)
        
        # 更新标题颜色
        if hasattr(self, 'category_title'):
            self.category_title.setStyleSheet(f"color: {theme_styles['text_color']}; background-color: transparent;")
        if hasattr(self, 'tool_label'):
            self.tool_label.setStyleSheet(f"color: {theme_styles['text_color']}; background-color: transparent;")
    
    def update_theme_button(self):
        """更新主题图标"""
        icon = self.theme_manager.get_theme_icon(self.theme_manager.current_theme)
        self.theme_label.setText(icon)
        self.theme_label.setToolTip(f"{self.language_manager.get_text('current_theme')}: {self.get_theme_name(self.theme_manager.current_theme)}")
        
        # 根据当前主题调整图标样式
        theme_styles = self.theme_manager.get_theme_styles(self.theme_manager.current_theme)
        self.theme_label.setStyleSheet(f"""
            QLabel {{
                font-size: 18px;
                border-radius: 15px;
                background-color: transparent;
                color: {theme_styles['text_color']};
            }}
            QLabel:hover {{
                background-color: {theme_styles['hover_bg']};
            }}
        """)
    
    def get_theme_name(self, theme_mode):
        """获取主题名称"""
        names = {
            'light': self.language_manager.get_text('light_theme'),
            'dark': self.language_manager.get_text('dark_theme'),
            'system': self.language_manager.get_text('system_theme')
        }
        return names.get(theme_mode, self.language_manager.get_text('unknown_theme'))
    
    def toggle_theme(self):
        """切换主题"""
        new_theme = self.theme_manager.cycle_theme()
        self.apply_theme()
        self.update_theme_button()
        self.refresh_tool_cards()
        self.status_bar.showMessage(f"{self.language_manager.get_text('switched_to')}{self.get_theme_name(new_theme)}")
    
    def show_settings(self):
        """显示设置对话框"""
        theme_styles = self.theme_manager.get_theme_styles(self.theme_manager.current_theme)
        dialog = SettingsDialog(self, theme_styles)
        dialog.exec()
        
    def apply_user_settings(self):
         """应用用户设置到界面"""
         settings = self.db.get_user_settings()
         
         # 更新语言管理器
         self.language_manager.current_language = settings['language']
         
         # 只对分类列表文字进行字体设置
         if hasattr(self, 'category_list'):
             list_font = QFont(settings['font_family'], 12)  # 使用固定字体大小12
             list_font.setBold(settings['font_bold'])
             self.category_list.setFont(list_font)
         
         # 应用窗口尺寸设置
         self.resize(settings['window_width'], settings['window_height'])
         
         # 应用分类面板宽度设置
         if hasattr(self, 'splitter'):
             total_width = settings['window_width']
             category_width = settings['category_panel_width']
             tools_width = total_width - category_width
             self.splitter.setSizes([category_width, tools_width])
         
         # 刷新界面
         self.refresh_tool_cards()
         self.refresh_ui_text()
         
         # 显示应用成功消息
         self.status_bar.showMessage(self.language_manager.get_text('ready'), 2000)
    
    def resizeEvent(self, event):
        """窗体大小变化事件处理"""
        super().resizeEvent(event)
        # 延迟重新布局，避免频繁调用
        if hasattr(self, 'tool_cards') and self.tool_cards:
            QTimer.singleShot(100, self.relayout_tools)
        # 延迟保存窗口尺寸，避免频繁保存
        QTimer.singleShot(500, self.save_window_size)
    
    def save_window_size(self):
        """保存窗口尺寸到数据库"""
        try:
            current_size = self.size()
            self.db.update_user_settings(
                window_width=current_size.width(),
                window_height=current_size.height()
            )
        except Exception as e:
            print(f"保存窗口尺寸失败: {e}")
    
    def on_splitter_moved(self, pos, index):
        """splitter移动事件处理"""
        # 延迟保存分类面板宽度，避免频繁保存
        QTimer.singleShot(500, self.save_category_panel_width)
    
    def save_category_panel_width(self):
        """保存分类面板宽度到数据库"""
        try:
            sizes = self.splitter.sizes()
            if len(sizes) >= 2:
                category_width = sizes[0]
                self.db.update_user_settings(category_panel_width=category_width)
        except Exception as e:
            print(f"保存分类面板宽度失败: {e}")
         
    def refresh_ui_text(self):
        """刷新界面文本"""
        # 更新窗口标题
        self.setWindowTitle(self.language_manager.get_text('toolbox'))
        
        # 更新搜索框占位符
        self.search_edit.setPlaceholderText(self.language_manager.get_text('search_placeholder'))
        
        # 更新工具提示
        self.theme_label.setToolTip(self.language_manager.get_text('settings'))
        self.settings_label.setToolTip(self.language_manager.get_text('settings'))
    
    def refresh_tool_cards(self):
        """刷新工具卡片主题"""
        theme_styles = self.theme_manager.get_theme_styles(self.theme_manager.current_theme)
        for card in self.tool_cards:
            card.theme_styles = theme_styles
            card.apply_theme()
    
    def load_categories(self):
        """加载分类列表"""
        self.category_list.clear()
        
        # 添加"所有工具"选项
        all_item = QListWidgetItem(self.language_manager.get_text('all_tools'))
        all_item.setData(Qt.ItemDataRole.UserRole, None)
        self.category_list.addItem(all_item)
        
        # 加载分类
        categories = self.db.get_categories()
        for category in categories:
            item = QListWidgetItem(category["name"])
            item.setData(Qt.ItemDataRole.UserRole, category["id"])
            item.setToolTip(category["description"])
            self.category_list.addItem(item)
        
        # 默认选中"所有工具"
        self.category_list.setCurrentRow(0)
    
    def load_tools(self, category_id=None):
        """加载工具卡片"""
        # 清除现有卡片
        for card in self.tool_cards:
            card.deleteLater()
        self.tool_cards.clear()
        
        if category_id:
            tools = self.db.get_tools(category_id)
            category = self.db.get_category_by_id(category_id)
            self.tool_label.setText(f"{category['name']} - 工具列表")
        else:
            tools = self.db.get_tools_with_category()
            self.tool_label.setText(self.language_manager.get_text('all_tools'))
        
        # 创建工具卡片
        theme_styles = self.theme_manager.get_theme_styles(self.theme_manager.current_theme)
        
        for tool in tools:
            card = ToolCard(tool, theme_styles, self.language_manager, self)
            card.clicked.connect(self.run_tool_by_id)
            self.tool_cards.append(card)
        
        # 重新布局工具卡片
        self.relayout_tools()
        
        self.status_bar.showMessage(f"{self.language_manager.get_text('tools_loaded')} {len(tools)} {self.language_manager.get_text('tools_count')}")
    
    def relayout_tools(self):
        """重新布局工具卡片，根据窗体宽度自动调整每行显示数量"""
        if not self.tool_cards:
            return
        
        # 获取滚动区域的可用宽度
        available_width = self.scroll_area.viewport().width()
        
        # 工具卡片的固定宽度（180）加上间距
        card_width = 180
        spacing = self.tools_layout.spacing() if self.tools_layout.spacing() > 0 else 10
        
        # 计算每行可以显示的卡片数量
        max_cols = max(1, (available_width - spacing) // (card_width + spacing))
        
        # 重新排列所有卡片
        row, col = 0, 0
        for card in self.tool_cards:
            self.tools_layout.addWidget(card, row, col)
            
            col += 1
            if col >= max_cols:
                col = 0
                row += 1
    
    def on_category_selected(self, item):
        """分类选择事件"""
        category_id = item.data(Qt.ItemDataRole.UserRole)
        self.current_category_id = category_id
        self.load_tools(category_id)
    
    def on_search_changed(self, text):
        """搜索框文本变化事件"""
        self.search_timer.stop()
        if text.strip():
            self.search_timer.start(300)  # 300ms延迟搜索
        else:
            self.load_tools(self.current_category_id)
    
    def perform_search(self):
        """执行搜索"""
        keyword = self.search_edit.text().strip()
        if keyword:
            # 清除现有卡片
            for card in self.tool_cards:
                card.deleteLater()
            self.tool_cards.clear()
            
            tools = self.db.search_tools(keyword)
            
            # 创建搜索结果卡片
            theme_styles = self.theme_manager.get_theme_styles(self.theme_manager.current_theme)
            row, col = 0, 0
            max_cols = 5
            
            for tool in tools:
                card = ToolCard(tool, theme_styles, self.language_manager, self)
                card.clicked.connect(self.run_tool_by_id)
                self.tool_cards.append(card)
                
                self.tools_layout.addWidget(card, row, col)
                
                col += 1
                if col >= max_cols:
                    col = 0
                    row += 1
            
            self.tool_label.setText(f"{self.language_manager.get_text('search_result')}: {keyword}")
            self.status_bar.showMessage(f"{self.language_manager.get_text('tools_found')} {len(tools)} {self.language_manager.get_text('matching_tools')}")
    
    def run_tool_by_id(self, tool_id):
        """根据ID运行工具"""
        tool = self.db.get_tool_by_id(tool_id)
        
        if not tool:
            QMessageBox.warning(self, self.language_manager.get_text('error'), self.language_manager.get_text('tool_not_found'))
            return
        
        # 检查是否需要显示确认对话框
        settings = self.db.get_user_settings()
        if settings.get('click_confirmation', True):
            reply = QMessageBox.question(
                self, 
                self.language_manager.get_text('confirm_run_tool'),
                f"{self.language_manager.get_text('confirm_run_message')} '{tool['name']}' 吗？",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.Yes
            )
            
            if reply != QMessageBox.StandardButton.Yes:
                return
        
        # 构建完整路径
        tools_dir = Path("tools")
        tool_path = tools_dir / tool["relative_path"]
        
        if not tool_path.exists():
            QMessageBox.warning(self, self.language_manager.get_text('error'), f"{self.language_manager.get_text('file_not_found')}: {tool_path}")
            return
        
        try:
            # 运行工具
            subprocess.Popen(str(tool_path), shell=True)
            self.status_bar.showMessage(f"{self.language_manager.get_text('tool_started')}: {tool['name']}")
        except Exception as e:
            QMessageBox.critical(self, self.language_manager.get_text('error'), f"{self.language_manager.get_text('start_tool_failed')}: {str(e)}")
    
    def edit_tool_by_id(self, tool_id):
        """根据ID编辑工具"""
        tool = self.db.get_tool_by_id(tool_id)
        categories = self.db.get_categories()
        theme_styles = self.theme_manager.get_theme_styles(self.theme_manager.current_theme)
        
        dialog = ToolDialog(self, tool, categories, theme_styles)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            data = dialog.get_tool_data()
            if data["name"] and data["relative_path"]:
                try:
                    self.db.update_tool(
                        tool_id,
                        data["name"],
                        data["description"],
                        data["relative_path"],
                        data["category_id"]
                    )
                    self.load_tools(self.current_category_id)
                    self.status_bar.showMessage(f"{self.language_manager.get_text('tool_updated')} '{data['name']}'")
                except Exception as e:
                    QMessageBox.critical(self, self.language_manager.get_text('error'), f"{self.language_manager.get_text('update_tool_failed')}: {str(e)}")
            else:
                QMessageBox.warning(self, self.language_manager.get_text('warning'), self.language_manager.get_text('name_path_required'))
    
    def delete_tool_by_id(self, tool_id):
        """根据ID删除工具"""
        tool = self.db.get_tool_by_id(tool_id)
        
        reply = QMessageBox.question(
            self, self.language_manager.get_text('confirm_delete'),
            f"{self.language_manager.get_text('confirm_delete_tool')} '{tool['name']}' 吗？",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )
        
        if reply == QMessageBox.StandardButton.Yes:
            try:
                self.db.delete_tool(tool_id)
                self.load_tools(self.current_category_id)
                self.status_bar.showMessage(f"{self.language_manager.get_text('tool_deleted')} '{tool['name']}'")
            except Exception as e:
                QMessageBox.critical(self, self.language_manager.get_text('error'), f"{self.language_manager.get_text('delete_tool_failed')}: {str(e)}")
    
    def create_shortcut_by_id(self, tool_id):
        """根据ID创建工具快捷方式"""
        tool = self.db.get_tool_by_id(tool_id)
        
        if not tool:
            QMessageBox.warning(self, self.language_manager.get_text('error'), self.language_manager.get_text('tool_not_found'))
            return
        
        try:
            import os
            import win32com.client
            
            # 获取桌面路径
            desktop = os.path.join(os.path.expanduser('~'), 'Desktop')
            
            # 构建工具的完整路径
            tools_dir = Path("tools")
            tool_path = tools_dir / tool["relative_path"]
            
            if not tool_path.exists():
                QMessageBox.warning(self, self.language_manager.get_text('error'), f"{self.language_manager.get_text('file_not_found')}: {tool_path}")
                return
            
            # 创建快捷方式文件名
            shortcut_name = f"{tool['name']}.lnk"
            shortcut_path = os.path.join(desktop, shortcut_name)
            
            # 创建快捷方式
            shell = win32com.client.Dispatch("WScript.Shell")
            shortcut = shell.CreateShortCut(shortcut_path)
            shortcut.Targetpath = str(tool_path.absolute())
            shortcut.WorkingDirectory = str(tool_path.parent.absolute())
            shortcut.Description = tool['description']
            shortcut.save()
            
            self.status_bar.showMessage(f"{self.language_manager.get_text('shortcut_created')}: {tool['name']}")
            
        except Exception as e:
            QMessageBox.critical(self, self.language_manager.get_text('error'), f"{self.language_manager.get_text('create_shortcut_failed')}: {str(e)}")
    
    def open_file_location_by_id(self, tool_id):
        """根据ID打开工具文件位置"""
        tool = self.db.get_tool_by_id(tool_id)
        
        if not tool:
            QMessageBox.warning(self, self.language_manager.get_text('error'), self.language_manager.get_text('tool_not_found'))
            return
        
        try:
            import os
            import subprocess
            
            # 构建工具的完整路径
            tools_dir = Path("tools")
            tool_path = tools_dir / tool["relative_path"]
            
            if not tool_path.exists():
                QMessageBox.warning(self, self.language_manager.get_text('error'), f"{self.language_manager.get_text('file_not_found')}: {tool_path}")
                return
            
            # 获取文件所在目录
            file_directory = tool_path.parent.absolute()
            
            # 在Windows资源管理器中打开文件位置并选中文件
            subprocess.run(['explorer', '/select,', str(tool_path.absolute())], shell=True)
            
            self.status_bar.showMessage(f"已打开文件位置: {tool['name']}")
            
        except Exception as e:
            QMessageBox.critical(self, self.language_manager.get_text('error'), f"打开文件位置失败: {str(e)}")
    
    def add_category(self):
        """添加分类"""
        theme_styles = self.theme_manager.get_theme_styles(self.theme_manager.current_theme)
        dialog = CategoryDialog(self, theme_styles=theme_styles)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            data = dialog.get_category_data()
            if data["name"]:
                try:
                    self.db.add_category(data["name"], data["description"])
                    self.load_categories()
                    self.status_bar.showMessage(f"{self.language_manager.get_text('category_added')} '{data['name']}'")
                except Exception as e:
                    QMessageBox.critical(self, self.language_manager.get_text('error'), f"{self.language_manager.get_text('add_category_failed')}: {str(e)}")
            else:
                QMessageBox.warning(self, self.language_manager.get_text('warning'), self.language_manager.get_text('category_name_required'))
    
    def add_tool(self):
        """添加工具"""
        categories = self.db.get_categories()
        if not categories:
            QMessageBox.warning(self, self.language_manager.get_text('warning'), self.language_manager.get_text('add_category_first'))
            return
        
        theme_styles = self.theme_manager.get_theme_styles(self.theme_manager.current_theme)
        dialog = ToolDialog(self, categories=categories, theme_styles=theme_styles)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            data = dialog.get_tool_data()
            if data["name"] and data["relative_path"]:
                try:
                    self.db.add_tool(
                        data["name"],
                        data["description"],
                        data["relative_path"],
                        data["category_id"]
                    )
                    self.load_tools(self.current_category_id)
                    self.status_bar.showMessage(f"{self.language_manager.get_text('tool_added')} '{data['name']}'")
                except Exception as e:
                    QMessageBox.critical(self, self.language_manager.get_text('error'), f"{self.language_manager.get_text('add_tool_failed')}: {str(e)}")
            else:
                QMessageBox.warning(self, self.language_manager.get_text('warning'), self.language_manager.get_text('name_path_required'))
    
    def show_category_context_menu(self, position):
        """显示分类右键菜单"""
        item = self.category_list.itemAt(position)
        if not item or item.data(Qt.ItemDataRole.UserRole) is None:
            return  # 不对"所有工具"显示菜单
        
        menu = QMenu(self)
        
        edit_action = menu.addAction(self.language_manager.get_text('edit_category'))
        delete_action = menu.addAction(self.language_manager.get_text('delete_category'))
        
        action = menu.exec(self.category_list.mapToGlobal(position))
        
        if action == edit_action:
            self.edit_category(item)
        elif action == delete_action:
            self.delete_category(item)
    
    def edit_category(self, item):
        """编辑分类"""
        category_id = item.data(Qt.ItemDataRole.UserRole)
        category = self.db.get_category_by_id(category_id)
        theme_styles = self.theme_manager.get_theme_styles(self.theme_manager.current_theme)
        
        dialog = CategoryDialog(self, category, theme_styles)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            data = dialog.get_category_data()
            if data["name"]:
                try:
                    self.db.update_category(category_id, data["name"], data["description"])
                    self.load_categories()
                    self.status_bar.showMessage(f"{self.language_manager.get_text('category_updated')} '{data['name']}'")
                except Exception as e:
                    QMessageBox.critical(self, self.language_manager.get_text('error'), f"{self.language_manager.get_text('update_category_failed')}: {str(e)}")
            else:
                QMessageBox.warning(self, self.language_manager.get_text('warning'), self.language_manager.get_text('category_name_required'))
    
    def delete_category(self, item):
        """删除分类"""
        category_id = item.data(Qt.ItemDataRole.UserRole)
        category = self.db.get_category_by_id(category_id)
        
        reply = QMessageBox.question(
            self, self.language_manager.get_text('confirm_delete'),
            f"{self.language_manager.get_text('confirm_delete_category')} '{category['name']}' {self.language_manager.get_text('delete_category_warning')}",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )
        
        if reply == QMessageBox.StandardButton.Yes:
            try:
                self.db.delete_category(category_id)
                self.load_categories()
                self.load_tools()
                self.status_bar.showMessage(f"{self.language_manager.get_text('category_deleted')} '{category['name']}'")
            except Exception as e:
                QMessageBox.critical(self, self.language_manager.get_text('error'), f"{self.language_manager.get_text('delete_category_failed')}: {str(e)}")
    
    def on_category_order_changed(self, parent, start, end, destination, row):
        """分类拖拽排序完成事件处理"""
        try:
            # 获取当前所有分类项的顺序
            category_orders = []
            for i in range(self.category_list.count()):
                item = self.category_list.item(i)
                category_id = item.data(Qt.ItemDataRole.UserRole)
                # 跳过"所有工具"项（category_id为None），它始终在第0位
                if category_id is not None:
                    # 计算新的排序值，由于"所有工具"项在第0位，实际分类从第1位开始
                    # 所以排序值应该是 i - 1
                    sort_order = i - 1
                    category_orders.append((sort_order, category_id))
            
            # 批量更新数据库中的排序
            if category_orders:
                self.db.update_category_sort_order(category_orders)
                self.status_bar.showMessage(self.language_manager.get_text('category_order_updated') if hasattr(self.language_manager, 'get_text') else "分类排序已更新")
        except Exception as e:
            print(f"更新分类排序失败: {e}")
            # 重新加载分类以恢复原始顺序
            self.load_categories()

def main():
    app = QApplication(sys.argv)
    
    # 确保tools目录存在
    tools_dir = Path("tools")
    tools_dir.mkdir(exist_ok=True)
    
    window = ToolboxMainWindow()
    window.show()
    
    sys.exit(app.exec())

if __name__ == "__main__":
    main()