import sqlite3
import os
from typing import List, Dict, Optional, Tuple

class DatabaseManager:
    """数据库管理类，负责SQLite数据库的创建和操作"""
    
    def __init__(self, db_path: str = "toolbox.db"):
        self.db_path = db_path
        self.init_database()
    
    def init_database(self):
        """初始化数据库，创建必要的表"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            
            # 创建分类表
            cursor.execute("""
                CREATE TABLE IF NOT EXISTS categories (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    name TEXT NOT NULL UNIQUE,
                    description TEXT,
                    sort_order INTEGER NOT NULL DEFAULT 0,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            """)
            
            # 创建工具表
            cursor.execute("""
                CREATE TABLE IF NOT EXISTS tools (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    name TEXT NOT NULL,
                    description TEXT,
                    relative_path TEXT NOT NULL,
                    category_id INTEGER,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (category_id) REFERENCES categories (id) ON DELETE CASCADE
                )
            """)
            
            # 创建主题设置表
            cursor.execute("""
                CREATE TABLE IF NOT EXISTS theme_settings (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    theme_mode TEXT NOT NULL DEFAULT 'light',
                    updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            """)
            
            # 创建用户设置表
            cursor.execute("""
                CREATE TABLE IF NOT EXISTS user_settings (
                    id INTEGER PRIMARY KEY,
                    language TEXT NOT NULL DEFAULT 'auto',
                    font_family TEXT NOT NULL DEFAULT 'Arial',
                    font_size INTEGER NOT NULL DEFAULT 12,
                    font_bold INTEGER NOT NULL DEFAULT 0,
                    click_confirmation INTEGER NOT NULL DEFAULT 1,
                    window_width INTEGER NOT NULL DEFAULT 1200,
                    window_height INTEGER NOT NULL DEFAULT 800,
                    category_panel_width INTEGER NOT NULL DEFAULT 200,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            """)
            
            # 插入默认主题设置（如果不存在）
            cursor.execute("SELECT COUNT(*) FROM theme_settings")
            if cursor.fetchone()[0] == 0:
                cursor.execute(
                    "INSERT INTO theme_settings (theme_mode) VALUES (?)",
                    ('light',)
                )
                conn.commit()
            
            # 插入默认用户设置（如果不存在）
            cursor.execute("SELECT COUNT(*) FROM user_settings")
            if cursor.fetchone()[0] == 0:
                cursor.execute(
                    "INSERT INTO user_settings (id, language, font_family, font_size, font_bold, click_confirmation, window_width, window_height, category_panel_width) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    (1, 'auto', 'Arial', 12, 0, 1, 1200, 800, 200)
                )
                conn.commit()
            
            # 检查并添加click_confirmation字段（用于已存在的数据库）
            cursor.execute("PRAGMA table_info(user_settings)")
            columns = [column[1] for column in cursor.fetchall()]
            if 'click_confirmation' not in columns:
                cursor.execute("ALTER TABLE user_settings ADD COLUMN click_confirmation INTEGER NOT NULL DEFAULT 1")
                conn.commit()
            
            # 检查并添加窗口尺寸字段（用于已存在的数据库）
            if 'window_width' not in columns:
                cursor.execute("ALTER TABLE user_settings ADD COLUMN window_width INTEGER NOT NULL DEFAULT 1200")
                conn.commit()
            if 'window_height' not in columns:
                cursor.execute("ALTER TABLE user_settings ADD COLUMN window_height INTEGER NOT NULL DEFAULT 800")
                conn.commit()
            if 'category_panel_width' not in columns:
                cursor.execute("ALTER TABLE user_settings ADD COLUMN category_panel_width INTEGER NOT NULL DEFAULT 200")
                conn.commit()
            
            # 检查并添加categories表的sort_order字段（用于已存在的数据库）
            cursor.execute("PRAGMA table_info(categories)")
            category_columns = [column[1] for column in cursor.fetchall()]
            if 'sort_order' not in category_columns:
                cursor.execute("ALTER TABLE categories ADD COLUMN sort_order INTEGER NOT NULL DEFAULT 0")
                # 为现有分类设置默认排序值
                cursor.execute("UPDATE categories SET sort_order = id WHERE sort_order = 0")
                conn.commit()
            
            conn.commit()
            
            # 插入默认分类（如果不存在）
            cursor.execute("SELECT COUNT(*) FROM categories")
            if cursor.fetchone()[0] == 0:
                default_categories = [
                    ("系统工具", "系统相关的实用工具"),
                    ("开发工具", "编程开发相关工具"),
                    ("网络工具", "网络诊断和管理工具"),
                    ("文件工具", "文件处理和管理工具")
                ]
                cursor.executemany(
                    "INSERT INTO categories (name, description) VALUES (?, ?)",
                    default_categories
                )
                conn.commit()
    
    # 分类相关操作
    def add_category(self, name: str, description: str = "") -> int:
        """添加新分类"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute(
                "INSERT INTO categories (name, description) VALUES (?, ?)",
                (name, description)
            )
            conn.commit()
            return cursor.lastrowid
    
    def get_categories(self) -> List[Dict]:
        """获取所有分类"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT id, name, description, sort_order FROM categories ORDER BY sort_order, name")
            return [
                {"id": row[0], "name": row[1], "description": row[2], "sort_order": row[3]}
                for row in cursor.fetchall()
            ]
    
    def update_category(self, category_id: int, name: str, description: str = "") -> bool:
        """更新分类信息"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute(
                "UPDATE categories SET name = ?, description = ? WHERE id = ?",
                (name, description, category_id)
            )
            conn.commit()
            return cursor.rowcount > 0
    
    def update_category_sort_order(self, category_orders: List[tuple]) -> bool:
        """批量更新分类排序"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.executemany(
                "UPDATE categories SET sort_order = ? WHERE id = ?",
                category_orders
            )
            conn.commit()
            return cursor.rowcount > 0
    
    def delete_category(self, category_id: int) -> bool:
        """删除分类（会同时删除该分类下的所有工具）"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute("DELETE FROM categories WHERE id = ?", (category_id,))
            conn.commit()
            return cursor.rowcount > 0
    
    # 工具相关操作
    def add_tool(self, name: str, description: str, relative_path: str, category_id: int) -> int:
        """添加新工具"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute(
                "INSERT INTO tools (name, description, relative_path, category_id) VALUES (?, ?, ?, ?)",
                (name, description, relative_path, category_id)
            )
            conn.commit()
            return cursor.lastrowid
    
    def get_tools(self, category_id: Optional[int] = None) -> List[Dict]:
        """获取工具列表，可按分类筛选"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            if category_id:
                cursor.execute(
                    "SELECT id, name, description, relative_path, category_id FROM tools WHERE category_id = ? ORDER BY name",
                    (category_id,)
                )
            else:
                cursor.execute(
                    "SELECT id, name, description, relative_path, category_id FROM tools ORDER BY name"
                )
            
            return [
                {
                    "id": row[0],
                    "name": row[1],
                    "description": row[2],
                    "relative_path": row[3],
                    "category_id": row[4]
                }
                for row in cursor.fetchall()
            ]
    
    def get_tools_with_category(self) -> List[Dict]:
        """获取工具列表，包含分类信息"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute("""
                SELECT t.id, t.name, t.description, t.relative_path, t.category_id, c.name as category_name
                FROM tools t
                LEFT JOIN categories c ON t.category_id = c.id
                ORDER BY c.name, t.name
            """)
            
            return [
                {
                    "id": row[0],
                    "name": row[1],
                    "description": row[2],
                    "relative_path": row[3],
                    "category_id": row[4],
                    "category_name": row[5] or "未分类"
                }
                for row in cursor.fetchall()
            ]
    
    def update_tool(self, tool_id: int, name: str, description: str, relative_path: str, category_id: int) -> bool:
        """更新工具信息"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute(
                "UPDATE tools SET name = ?, description = ?, relative_path = ?, category_id = ? WHERE id = ?",
                (name, description, relative_path, category_id, tool_id)
            )
            conn.commit()
            return cursor.rowcount > 0
    
    def delete_tool(self, tool_id: int) -> bool:
        """删除工具"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute("DELETE FROM tools WHERE id = ?", (tool_id,))
            conn.commit()
            return cursor.rowcount > 0
    
    def search_tools(self, keyword: str) -> List[Dict]:
        """搜索工具"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            search_pattern = f"%{keyword}%"
            cursor.execute("""
                SELECT t.id, t.name, t.description, t.relative_path, t.category_id, c.name as category_name
                FROM tools t
                LEFT JOIN categories c ON t.category_id = c.id
                WHERE t.name LIKE ? OR t.description LIKE ?
                ORDER BY t.name
            """, (search_pattern, search_pattern))
            
            return [
                {
                    "id": row[0],
                    "name": row[1],
                    "description": row[2],
                    "relative_path": row[3],
                    "category_id": row[4],
                    "category_name": row[5] or "未分类"
                }
                for row in cursor.fetchall()
            ]
    
    def get_tool_by_id(self, tool_id: int) -> Optional[Dict]:
        """根据ID获取工具信息"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute(
                "SELECT id, name, description, relative_path, category_id FROM tools WHERE id = ?",
                (tool_id,)
            )
            row = cursor.fetchone()
            if row:
                return {
                    "id": row[0],
                    "name": row[1],
                    "description": row[2],
                    "relative_path": row[3],
                    "category_id": row[4]
                }
            return None
    
    def get_category_by_id(self, category_id: int) -> Optional[Dict]:
        """根据ID获取分类信息"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute(
                "SELECT id, name, description FROM categories WHERE id = ?",
                (category_id,)
            )
            row = cursor.fetchone()
            if row:
                return {
                    "id": row[0],
                    "name": row[1],
                    "description": row[2]
                }
            return None
    
    # 主题设置相关操作
    def get_theme_setting(self) -> str:
        """获取当前主题设置"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT theme_mode FROM theme_settings ORDER BY id DESC LIMIT 1")
            row = cursor.fetchone()
            return row[0] if row else 'light'
    
    def update_theme_setting(self, theme_mode: str) -> bool:
        """更新主题设置"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute(
                "UPDATE theme_settings SET theme_mode = ?, updated_at = CURRENT_TIMESTAMP WHERE id = 1",
                (theme_mode,)
            )
            conn.commit()
            return cursor.rowcount > 0
    
    def get_user_settings(self) -> Dict:
        """获取用户设置"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT language, font_family, font_size, font_bold, click_confirmation, window_width, window_height, category_panel_width FROM user_settings WHERE id = 1")
            result = cursor.fetchone()
            if result:
                return {
                    'language': result[0],
                    'font_family': result[1],
                    'font_size': result[2],
                    'font_bold': bool(result[3]),
                    'click_confirmation': bool(result[4]),
                    'window_width': result[5],
                    'window_height': result[6],
                    'category_panel_width': result[7]
                }
            return {'language': 'auto', 'font_family': 'Arial', 'font_size': 12, 'font_bold': False, 'click_confirmation': True, 'window_width': 1200, 'window_height': 800, 'category_panel_width': 200}
    
    def update_user_settings(self, language: Optional[str] = None, font_family: Optional[str] = None, 
                           font_size: Optional[int] = None, font_bold: Optional[bool] = None, 
                           click_confirmation: Optional[bool] = None, window_width: Optional[int] = None,
                           window_height: Optional[int] = None, category_panel_width: Optional[int] = None) -> bool:
        """更新用户设置"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            
            # 获取当前设置
            current_settings = self.get_user_settings()
            
            # 更新指定的设置
            new_language = language if language is not None else current_settings['language']
            new_font_family = font_family if font_family is not None else current_settings['font_family']
            new_font_size = font_size if font_size is not None else current_settings['font_size']
            new_font_bold = int(font_bold) if font_bold is not None else int(current_settings['font_bold'])
            new_click_confirmation = int(click_confirmation) if click_confirmation is not None else int(current_settings['click_confirmation'])
            new_window_width = window_width if window_width is not None else current_settings['window_width']
            new_window_height = window_height if window_height is not None else current_settings['window_height']
            new_category_panel_width = category_panel_width if category_panel_width is not None else current_settings['category_panel_width']
            
            cursor.execute(
                "UPDATE user_settings SET language = ?, font_family = ?, font_size = ?, font_bold = ?, click_confirmation = ?, window_width = ?, window_height = ?, category_panel_width = ?, updated_at = CURRENT_TIMESTAMP WHERE id = 1",
                (new_language, new_font_family, new_font_size, new_font_bold, new_click_confirmation, new_window_width, new_window_height, new_category_panel_width)
            )
            conn.commit()
            return cursor.rowcount > 0
    
    def get_language_setting(self) -> str:
        """获取语言设置"""
        settings = self.get_user_settings()
        return settings['language']
    
    def update_language_setting(self, language: str) -> bool:
        """更新语言设置"""
        return self.update_user_settings(language=language)