import sys
import ctypes

# --- DPI-МАСШТАБИРОВАНИЕ (High-Resolution 4K) ---
if sys.platform == 'win32':
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass

import tkinter as tk
from tkinter import ttk, messagebox
import os
import re
import calendar
import logging
import sqlite3
import json
import webbrowser
import urllib.parse
import zipfile
from datetime import datetime, date, timedelta

# ИМПОРТ ДЛЯ ГРАФИКОВ
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

# --- НАСТРОЙКА ЛОГИРОВАНИЯ (Enterprise) ---
logging.basicConfig(
    filename=os.path.join(os.path.dirname(os.path.abspath(__file__)) if not getattr(sys, 'frozen', False) else os.path.dirname(sys.executable), 'app_errors.log'),
    level=logging.ERROR,
    format='%(asctime)s - %(levelname)s - %(message)s'
)

# Попытка импортировать библиотеки
try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl import load_workbook
    EXCEL_AVAILABLE = True
except ImportError:
    EXCEL_AVAILABLE = False
    logging.error("Библиотека openpyxl не установлена.")

try:
    from tkcalendar import Calendar
    CALENDAR_AVAILABLE = True
except ImportError:
    CALENDAR_AVAILABLE = False
    logging.error("Библиотека tkcalendar не установлена.")

try:
    import pystray
    from PIL import Image, ImageDraw
    TRAY_AVAILABLE = True
except ImportError:
    TRAY_AVAILABLE = False
    logging.error("Библиотеки pystray/Pillow не установлены.")

# --- Определяем папку, где лежит сама программа ---
if getattr(sys, 'frozen', False):
    APP_DIR = os.path.dirname(sys.executable)
else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))

DB_FILE = os.path.join(APP_DIR, "app_database.db")
LOG_FILE = os.path.join(APP_DIR, "Общий_журнал_смен.xlsx")

# --- ТЕМЫ ОФОРМЛЕНИЯ (Светлая и Темная) ---
THEMES = {
    'light': {
        'bg': "#F2F3F5", 'card': "#FFFFFF", 'alt': "#FAFBFC", 'border': "#E6E9EB",
        'text': "#001A34", 'text_light': "#707E8C", 'entry_bg': "#FFFFFF",
        'blue': "#005BFF", 'blue_dark': "#0040CC", 'green': "#00A046", 'red': "#FF3D3D"
    },
    'dark': {
        'bg': "#1E1E1E", 'card': "#2B2B2B", 'alt': "#333333", 'border': "#444444",
        'text': "#FFFFFF", 'text_light': "#AAAAAA", 'entry_bg': "#3C3C3C",
        'blue': "#3D7BFF", 'blue_dark': "#2A5DD9", 'green': "#00A046", 'red': "#FF3D3D"
    }
}
FONT_MAIN = "Segoe UI"
FONT_BOLD = "Segoe UI Semibold"

COLOR_BG = THEMES['light']['bg']
COLOR_CARD = THEMES['light']['card']
COLOR_ROW_ALT = THEMES['light']['alt']
COLOR_BORDER = THEMES['light']['border']
COLOR_BLUE = THEMES['light']['blue']
COLOR_BLUE_DARK = THEMES['light']['blue_dark']
COLOR_TEXT = THEMES['light']['text']
COLOR_TEXT_LIGHT = THEMES['light']['text_light']
COLOR_GREEN = THEMES['light']['green']
COLOR_RED = THEMES['light']['red']

SHIFT_COLORS = {
    "Смена А (Alpha)": "#005BFF", "Смена Б (Bravo)": "#00A046",
    "Смена В (Charlie)": "#FF9500", "Смена Г (Delta)": "#9B59B6",
    "Смена 2/2 (1-2 день)": "#00BCD4", "Смена 2/2 (3-4 день)": "#26C6DA",
    "Смена 5/2 (08:00-17:00)": "#FF4081"
}

SHORT_SHIFT_NAMES = {
    "Смена А (Alpha)": "А", "Смена Б (Bravo)": "Б",
    "Смена В (Charlie)": "В", "Смена Г (Delta)": "Г",
    "Смена 2/2 (1-2 день)": "2/2-1", "Смена 2/2 (3-4 день)": "2/2-2",
    "Смена 5/2 (08:00-17:00)": "5/2"
}

SHIFT_ORDER_24_7 = ["Смена А (Alpha)", "Смена Б (Bravo)", "Смена В (Charlie)", "Смена Г (Delta)"]
SHIFT_ORDER_2_2 = ["Смена 2/2 (1-2 день)", "Смена 2/2 (3-4 день)"]
ALL_SHIFTS = list(SHIFT_COLORS.keys())

INITIAL_CARTRIDGES = [
    {"name": "Тонер-Картридж голубой NV Print NV-TK5240C", "prod": 0, "office": 5, "order": 0},
    {"name": "Тонер-Картридж пурпурный NV Print NV-TK5240M", "prod": 0, "office": 6, "order": 0},
    {"name": "Тонер-Картридж желтый NV Print NV-TK5240Y", "prod": 0, "office": 4, "order": 1},
    {"name": "Тонер-Картридж черный NV Print NV-TK5240BK", "prod": 0, "office": 1, "order": 4},
    {"name": "Тонер-Картридж черный NV Print NV-TK3400", "prod": 0, "office": 7, "order": 0},
    {"name": "Тонер-Картридж черный NV Print TK-1160", "prod": 0, "office": 0, "order": 5},
    {"name": "Тонер-Картридж черный CF226 на HP426CF226 с чипом", "prod": 0, "office": 6, "order": 0},
    {"name": "Тонер-Картридж черный 3ED71A (Плоттер)", "prod": 0, "office": 0, "order": 5},
    {"name": "Тонер-Картридж пурпурный 3ED68A (Плоттер)", "prod": 0, "office": 1, "order": 4},
    {"name": "Тонер-Картридж голубой 3ED67A (Плоттер)", "prod": 0, "office": 1, "order": 4},
    {"name": "Тонер-Картридж желтый 3ED69A (Плоттер)", "prod": 0, "office": 1, "order": 4},
]

CHECKLIST_DATA = {
    "Блок 1: Прием смены (08:00 – 09:00)": [
        ("Проверка оперативного резерва и расходников", "Специалист ТП", "warehouse"), 
        ("Проверка Chatzone", "Специалист ТП", False),
        ("Проверка Email", "Специалист ТП", False), ("Проверка Grafana (дашборды, алерты)", "Специалист ТП", False),
        ("Проверка Jira (Service Desk)", "Специалист ТП", True), ("Подписание журнала приема-сдачи дежурства", "Специалист ТП", False),
    ],
    "Блок 2: Обход рабочих мест (09:00 – 10:00)": [
        ("Визуальный осмотр серверной / ЦОД (температура, звуки)", "Специалист ТП", False), ("Проверка состояния рабочих мест и оргтехники", "Специалист ТП", False),
        ("Проверка принтеров/МФУ (бумага, тонер)", "Специалист ТП", False), ("Проверка физической безопасности (двери, доступы)", "Специалист ТП", False),
    ],
    "Блок 3: Основная работа (10:00 – 20:00)": [
        ("Обработка заявок TSAlert", "Специалист ТП", True), ("Обработка заявок Jira", "Специалист ТП", True),
        ("Обновление статусов в комментариях Jira", "Специалист ТП", True), ("Обед (поочередно, дежурство не покидается)", "Специалист ТП", False),
    ],
    "Блок 4: Вечернее дежурство (20:00 – 23:00)": [
        ("Продолжение обработки очереди Jira и TSAlert", "Специалист ТП", True), ("Отключение нештатного оборудования (по графику)", "Специалист ТП", False),
        ("Подготовка вечернего отчета о критических инцидентах", "Специалист ТП", False),
    ],
    "Блок 5: Ночное дежурство (23:00 – 07:00)": [
        ("Обработка ночных алертов TSAlert (аварии на сети)", "Специалист ТП", True), ("Выполнение регламентных ночных задач (бэкапы, патчи)", "Специалист ТП", False),
        ("Чередование отдыха (согласно регламенту)", "Специалист ТП", False),
    ],
    "Блок 6: Подготовка к сдаче смены (07:00 – 08:00)": [
        ("Финальная проверка Grafana", "Специалист ТП", False), ("Финальная проверка очереди Jira", "Специалист ТП", True),
        ("Выполненные заявки Jira, TSAlert (финальная проверка)", "Специалист ТП", True), ("Заполнение 'Журнала сдачи смены'", "Специалист ТП", False),
        ("Передача смены (08:00)", "Специалист ТП", False),
    ]
}

TARGET_IN_PROGRESS = "Финальная проверка очереди Jira"
TARGET_DONE = "Выполненные заявки Jira, TSAlert (финальная проверка)"

def extract_ticket_id_and_url(url):
    url = str(url).strip()
    if not url: return None
    match = re.search(r'(SD911-?\d+)', url, re.IGNORECASE)
    if match:
        display = match.group(1).upper()
        if not display.startswith("SD911-"): display = display.replace("SD911", "SD911-")
        return display, url
    match_num = re.search(r'(\d{3,})', url)
    if match_num: return f"SD911-{match_num.group(1)}", url
    parts = url.rstrip('/').split('/')
    return f"SD911-{parts[-1] if parts else url}", url

# --- МЕНЕДЖЕР БАЗЫ ДАННЫХ SQLite ---
class DatabaseManager:
    def __init__(self, db_path):
        self.db_path = db_path
        self.conn = sqlite3.connect(db_path, check_same_thread=False)
        self.conn.row_factory = sqlite3.Row
        self.init_db()

    def init_db(self):
        cursor = self.conn.cursor()
        cursor.executescript('''
            CREATE TABLE IF NOT EXISTS app_states (key TEXT PRIMARY KEY, data TEXT);
            CREATE TABLE IF NOT EXISTS alarms (id INTEGER PRIMARY KEY AUTOINCREMENT, dt TEXT, note TEXT, monthly INTEGER, weekly INTEGER DEFAULT 0);
            CREATE TABLE IF NOT EXISTS shift_stats (id INTEGER PRIMARY KEY AUTOINCREMENT, date TEXT, shift_name TEXT, readiness REAL, closed_tickets INTEGER);
            CREATE TABLE IF NOT EXISTS ticket_stats (url TEXT PRIMARY KEY, display_id TEXT, start_time TEXT, end_time TEXT, duration_minutes INTEGER, shift_name TEXT);
        ''')
        cursor.execute("PRAGMA table_info(alarms)")
        columns = [col[1] for col in cursor.fetchall()]
        if "weekly" not in columns:
            cursor.execute("ALTER TABLE alarms ADD COLUMN weekly INTEGER DEFAULT 0")
        self.conn.commit()

    def save_state(self, key, data_dict):
        json_data = json.dumps(data_dict, ensure_ascii=False)
        cursor = self.conn.cursor()
        cursor.execute("INSERT OR REPLACE INTO app_states (key, data) VALUES (?, ?)", (key, json_data))
        self.conn.commit()

    def load_state(self, key, default_data=None):
        cursor = self.conn.cursor()
        cursor.execute("SELECT data FROM app_states WHERE key=?", (key,))
        row = cursor.fetchone()
        if row:
            try: return json.loads(row["data"])
            except json.JSONDecodeError: return default_data
        return default_data if default_data is not None else {}

    def save_alarms(self, alarms_list):
        cursor = self.conn.cursor()
        cursor.execute("DELETE FROM alarms")
        for alarm in alarms_list:
            cursor.execute("INSERT INTO alarms (dt, note, monthly, weekly) VALUES (?, ?, ?, ?)",
                           (alarm.get("datetime"), alarm.get("note"), 1 if alarm.get("monthly") else 0, 1 if alarm.get("weekly") else 0))
        self.conn.commit()

    def load_alarms(self):
        cursor = self.conn.cursor()
        cursor.execute("SELECT dt, note, monthly, weekly FROM alarms")
        rows = cursor.fetchall()
        return [{"datetime": r["dt"], "note": r["note"], "monthly": bool(r["monthly"]), "weekly": bool(r["weekly"])} for r in rows]

    def close(self):
        if self.conn: self.conn.close()

# --- КЛАССЫ ДЛЯ ВВОДА ДАННЫХ С КОПИ-ПАСТОМ ---
class CopyPasteEntry(ttk.Entry):
    def __init__(self, master=None, **kwargs):
        super().__init__(master, **kwargs)
        self.bind("<Control-a>", lambda e: self._select_all())
        self.bind("<Button-3>", lambda e: self._show_menu(e))
        self.bind("<Control-Button-1>", lambda e: self._open_url())
        self.menu = tk.Menu(self, tearoff=0)
        self.menu.add_command(label="Копировать", command=lambda: self.event_generate('<<Copy>>'))
        self.menu.add_command(label="Вставить", command=lambda: self.event_generate('<<Paste>>'))
        self.menu.add_command(label="Вырезать", command=lambda: self.event_generate('<<Cut>>'))
        self.menu.add_command(label="Выделить всё", command=self._select_all)
        self.menu.add_separator()
        self.menu.add_command(label="🌐 Открыть в браузере", command=self._open_url)
        
    def _select_all(self): 
        self.select_range(0, tk.END); self.icursor(tk.END); return "break"
    def _show_menu(self, e): self.menu.tk_popup(e.x_root, e.y_root)
    def _open_url(self):
        url = self.get().strip()
        if url:
            if not url.startswith(("http://", "https://")): url = "https://" + url
            try: webbrowser.open(url)
            except Exception as e: logging.error(f"Ошибка открытия ссылки: {e}")

class CopyPasteText(tk.Text):
    def __init__(self, master=None, **kwargs):
        super().__init__(master, **kwargs)
        self.bind("<Control-a>", lambda e: self._select_all())
        self.bind("<Button-3>", lambda e: self._show_menu(e))
        self.menu = tk.Menu(self, tearoff=0)
        self.menu.add_command(label="Копировать", command=lambda: self.event_generate('<<Copy>>'))
        self.menu.add_command(label="Вставить", command=lambda: self.event_generate('<<Paste>>'))
        self.menu.add_command(label="Вырезать", command=lambda: self.event_generate('<<Cut>>'))
        self.menu.add_command(label="Выделить всё", command=self._select_all)
    def _select_all(self): self.tag_add(tk.SEL, "1.0", tk.END); self.mark_set(tk.INSERT, tk.END); return "break"
    def _show_menu(self, e): self.menu.tk_popup(e.x_root, e.y_root)

# --- ОКНО АВТОРИЗАЦИИ ---
class LoginWindow(tk.Toplevel):
    def __init__(self, root):
        super().__init__(root)
        self.title("WorkSTP 0.4 - Авторизация")
        self.geometry("400x540")
        self.configure(bg=COLOR_BG)
        self.resizable(False, False)
        self.grab_set()
        
        self.style = ttk.Style()
        self.style.theme_use('clam')
        self.style.configure('.', background=COLOR_BG, foreground=COLOR_TEXT, font=(FONT_MAIN, 10))
        self.style.configure('Card.TFrame', background=COLOR_CARD)
        self.style.configure('Card.TLabel', background=COLOR_CARD, foreground=COLOR_TEXT, font=(FONT_MAIN, 10))
        self.style.configure('TButton', background=COLOR_CARD, foreground=COLOR_TEXT, font=(FONT_MAIN, 10), borderwidth=1, focusthickness=0, relief='flat')
        self.style.map('TButton', background=[('active', COLOR_BORDER)])
        self.style.configure('Primary.TButton', background=COLOR_BLUE, foreground='white', font=(FONT_BOLD, 10), borderwidth=0, relief='flat')
        self.style.map('Primary.TButton', background=[('active', COLOR_BLUE_DARK)])
        self.style.configure('TEntry', fieldbackground=COLOR_CARD, foreground=COLOR_TEXT, bordercolor=COLOR_BORDER, lightcolor=COLOR_BORDER, darkcolor=COLOR_BORDER, padding=8)

        self.role = None
        self.user_name = "Гость"
        main_frame = ttk.Frame(self, style='Card.TFrame', padding=30)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        header_frame = ttk.Frame(main_frame, style='Card.TFrame')
        header_frame.pack(side=tk.TOP, fill=tk.X, pady=(10, 20))
        ttk.Label(header_frame, text="WorkSTP", style='Card.TLabel', font=(FONT_BOLD, 24), foreground=COLOR_BLUE).pack()
        ttk.Label(header_frame, text="Управление сменой 24/7", style='Card.TLabel', font=(FONT_MAIN, 10), foreground=COLOR_TEXT_LIGHT).pack(pady=(5, 0))
        btn_frame = ttk.Frame(main_frame, style='Card.TFrame')
        btn_frame.pack(side=tk.BOTTOM, fill=tk.X, pady=(20, 0))
        ttk.Button(btn_frame, text="Отмена", command=self.cancel_login).pack(side=tk.LEFT, ipadx=20, ipady=8)
        ttk.Button(btn_frame, text="Вход", style='Primary.TButton', command=self.check_pass).pack(side=tk.RIGHT, ipadx=30, ipady=8)
        form_frame = ttk.Frame(main_frame, style='Card.TFrame')
        form_frame.pack(fill=tk.BOTH, expand=True)
        ttk.Label(form_frame, text="Фамилия (Login):", style='Card.TLabel', font=(FONT_BOLD, 10)).pack(anchor='w', pady=(0, 5))
        self.login_entry = CopyPasteEntry(form_frame, font=(FONT_MAIN, 12))
        self.login_entry.pack(fill=tk.X, ipady=4)
        self.login_entry.bind("<Return>", self.check_pass)
        self.login_entry.focus_set()
        ttk.Label(form_frame, text="Пароль:", style='Card.TLabel', font=(FONT_BOLD, 10)).pack(anchor='w', pady=(15, 5))
        self.pass_entry = ttk.Entry(form_frame, show="*", font=(FONT_MAIN, 12))
        self.pass_entry.pack(fill=tk.X, ipady=4)
        self.pass_entry.bind("<Return>", self.check_pass)
        self.bind("<Escape>", lambda e: self.cancel_login())

    def check_pass(self, event=None):
        pwd = self.pass_entry.get()
        login = self.login_entry.get().strip()
        if pwd == "admin777":
            self.role = "Admin"; self.user_name = "Администратор"; self.destroy()
        elif pwd == "!QAZ2wsx":
            if not login:
                messagebox.showwarning("Внимание", "Пожалуйста, введите вашу фамилию.", parent=self)
                return
            self.role = "User"; self.user_name = login; self.destroy()
        else:
            messagebox.showerror("Ошибка авторизации", "Неверный логин или пароль!", parent=self)

    def cancel_login(self):
        self.role = None; self.user_name = None; self.destroy()

# --- ГЛАВНОЕ ПРИЛОЖЕНИЕ ---
class ShiftChecklistApp:
    def __init__(self, root, role="User", user_name="Гость"):
        self.root = root
        self.role = role
        self.user_name = user_name
        self.root.title(f"WorkSTP 0.4 - Управление сменой 24/7 (Пользователь: {self.user_name})")
        self.root.geometry("1150x780")
        self.root.minsize(900, 600)
        self.root.configure(bg=COLOR_BG)
        self.style = ttk.Style()
        self.style.theme_use('clam')
        self.db = DatabaseManager(DB_FILE)
        self.state_settings = self.db.load_state("settings", {"theme": "light"})
        self.current_theme = self.state_settings.get("theme", "light")
        self.theme_colors = THEMES[self.current_theme]
        self.apply_theme()
        self.auto_backup()
        self.state_checklist = {}
        self.state_personnel = {}
        self.state_cartridges = {}
        self.alarms = []
        self._save_timer = None 
        self.tray_icon = None
        
        self.last_shift_date = None 
        
        self.load_all_states()
        self.check_vars = {}
        self.link_buttons = {}
        self.last_focused_entry_idx = None
        self.build_ui()
        self.setup_tray()
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
        self.update_clock()
        self.check_alarms()

    def apply_theme(self):
        t = self.theme_colors
        self.style.configure('.', background=t['bg'], foreground=t['text'], font=(FONT_MAIN, 10))
        self.style.configure('TFrame', background=t['bg'])
        self.style.configure('Card.TFrame', background=t['card'])
        self.style.configure('Alt.TFrame', background=t['alt']) 
        self.style.configure('TLabel', background=t['bg'], foreground=t['text'], font=(FONT_MAIN, 10))
        self.style.configure('Card.TLabel', background=t['card'], foreground=t['text'], font=(FONT_MAIN, 10))
        self.style.configure('Alt.TLabel', background=t['alt'], foreground=t['text'], font=(FONT_MAIN, 10))
        self.style.configure('TButton', background=t['card'], foreground=t['text'], font=(FONT_MAIN, 10), borderwidth=1, focusthickness=0, relief='flat')
        self.style.map('TButton', background=[('active', t['border'])])
        self.style.configure('Primary.TButton', background=t['blue'], foreground='white', font=(FONT_BOLD, 10), borderwidth=0, relief='flat')
        self.style.map('Primary.TButton', background=[('active', t['blue_dark'])])
        self.style.configure('TCheckbutton', background=t['card'], foreground=t['text'], font=(FONT_MAIN, 10))
        self.style.configure('Alt.TCheckbutton', background=t['alt'], foreground=t['text'], font=(FONT_MAIN, 10))
        self.style.map('TCheckbutton', background=[('active', t['card'])])
        self.style.map('Alt.TCheckbutton', background=[('active', t['alt'])])
        self.style.configure('TEntry', fieldbackground=t['entry_bg'], foreground=t['text'], bordercolor=t['border'], lightcolor=t['border'], darkcolor=t['border'], padding=5)
        self.style.configure('Sel.TEntry', fieldbackground='#E6F0FF', foreground=t['text'], bordercolor=t['blue'], lightcolor=t['blue'], darkcolor=t['blue'], padding=5)
        self.style.configure('Done.TEntry', fieldbackground='#E6F4EA', foreground=t['green'], bordercolor=t['green'], lightcolor=t['green'], darkcolor=t['green'], padding=5)
        self.style.configure('Proc.TEntry', fieldbackground='#FFF3E0', foreground='#E65100', bordercolor='#FF9800', lightcolor='#FF9800', darkcolor='#FF9800', padding=5)
        self.style.configure("Green.Horizontal.TProgressbar", troughcolor=t['border'], background=t['green'], bordercolor=t['border'], lightcolor=t['green'], darkcolor=t['green'])
        self.root.configure(bg=t['bg'])
        if hasattr(self, 'canvas'): self.canvas.config(bg=t['bg'])
        if hasattr(self, 'comm_text'): self.comm_text.config(bg=t['card'], fg=t['text'], highlightbackground=t['border'])
        if hasattr(self, 'progress_label'): self.progress_label.config(fg=t['text_light'])

    def toggle_theme(self):
        self.current_theme = 'dark' if self.current_theme == 'light' else 'light'
        self.theme_colors = THEMES[self.current_theme]
        self.state_settings['theme'] = self.current_theme
        self.db.save_state("settings", self.state_settings)
        self.apply_theme()
        self.render_checklist()
        self.update_current_shift_display()

    def auto_backup(self):
        backup_dir = os.path.join(APP_DIR, 'backups')
        if not os.path.exists(backup_dir):
            try: os.makedirs(backup_dir)
            except Exception as e: logging.error(f"Не удалось создать папку для бэкапов: {e}"); return
        today_str = datetime.now().strftime("%Y-%m-%d")
        backup_filepath = os.path.join(backup_dir, f"backup_{today_str}.zip")
        if not os.path.exists(backup_filepath):
            try:
                with zipfile.ZipFile(backup_filepath, 'w', zipfile.ZIP_DEFLATED) as zf:
                    if os.path.exists(DB_FILE): zf.write(DB_FILE, os.path.basename(DB_FILE))
            except Exception as e: logging.error(f"Ошибка создания бэкапа: {e}")

    def load_all_states(self):
        old_files = {
            "checklist": os.path.join(APP_DIR, "db_checklist.json"),
            "personnel": os.path.join(APP_DIR, "db_personnel.json"),
            "cartridges": os.path.join(APP_DIR, "db_cartridges.json"),
            "alarms": os.path.join(APP_DIR, "db_alarms.json")
        }
        if not os.path.exists(DB_FILE) or os.path.getsize(DB_FILE) == 0:
            migrated = False
            if os.path.exists(old_files["checklist"]):
                try:
                    with open(old_files["checklist"], 'r', encoding='utf-8') as f: self.state_checklist = json.load(f)
                    with open(old_files["personnel"], 'r', encoding='utf-8') as f: self.state_personnel = json.load(f)
                    with open(old_files["cartridges"], 'r', encoding='utf-8') as f: self.state_cartridges = json.load(f)
                    with open(old_files["alarms"], 'r', encoding='utf-8') as f: self.alarms = json.load(f)
                    migrated = True
                except Exception as e: logging.error(f"Ошибка чтения старых JSON: {e}")
            if migrated:
                self.save_all_states(immediate=True)
                for key, path in old_files.items():
                    if os.path.exists(path):
                        try: os.rename(path, path + ".bak")
                        except: pass

        self.state_checklist = self.db.load_state("checklist", {"current_shift": "Смена А (Alpha)", "links": {}, "comments": "", "start_time": "", "end_time": "", "schedule": {}})
        self.state_personnel = self.db.load_state("personnel", {"shifts": {s: {"spec1_name": "", "spec2_name": ""} for s in ALL_SHIFTS}})
        self.state_cartridges = self.db.load_state("cartridges", {"cartridge_data": INITIAL_CARTRIDGES, "cart_info": {"orderer": "", "obj": "", "addr": ""}})
        self.alarms = self.db.load_alarms()

        if "last_actions" not in self.state_cartridges:
            self.state_cartridges["last_actions"] = {"excel_user": "", "excel_time": "", "outlook_user": "", "outlook_time": ""}

        if "schedule" in self.state_checklist:
            for d, s in self.state_checklist["schedule"].items():
                if isinstance(s, str): self.state_checklist["schedule"][d] = [s]
        else: self.state_checklist["schedule"] = {}

        if "links" in self.state_checklist:
            for task, links in self.state_checklist["links"].items():
                if isinstance(links, list):
                    new_links = []
                    for l in links:
                        if isinstance(l, str):
                            new_links.append({"url": l, "status": "new", "comment": ""})
                        elif isinstance(l, dict):
                            if "comment" not in l: l["comment"] = ""
                            new_links.append(l)
                    self.state_checklist["links"][task] = new_links
        
        # --- МИГРАЦИЯ СКЛАДА ---
        wh_data = self.state_checklist.get("warehouse", {"reserve": [], "consumables": []})
        
        # Миграция резерва
        if "reserve" not in wh_data or not isinstance(wh_data.get("reserve"), list):
            wh_data["reserve"] = []
        if wh_data["reserve"] and isinstance(wh_data["reserve"][0], str):
            wh_data["reserve"] = [{"name": x, "vendor": "", "inv_num": ""} for x in wh_data["reserve"] if x]
            
        # Миграция расходников
        if "consumables" not in wh_data or not isinstance(wh_data.get("consumables"), list):
            wh_data["consumables"] = []
        if wh_data["consumables"] and isinstance(wh_data["consumables"][0], str):
            old_names = wh_data.get("consumables", [])
            old_qtys = wh_data.get("consumables_qty", [])
            new_cons = []
            for i in range(len(old_names)):
                qty = old_qtys[i] if i < len(old_qtys) else ""
                if old_names[i] or qty:
                    new_cons.append({"name": old_names[i], "qty": qty})
            wh_data["consumables"] = new_cons
            
        self.state_checklist["warehouse"] = wh_data

    def save_all_states(self, immediate=False):
        if self._save_timer: self.root.after_cancel(self._save_timer)
        if immediate: self._do_save()
        else: self._save_timer = self.root.after(1500, self._do_save)

    def _do_save(self):
        self._save_timer = None
        try:
            if hasattr(self, 'comm_text') and self.state_checklist.get("comments") is not None:
                self.state_checklist["comments"] = self.comm_text.get("1.0", tk.END).strip()
            self.db.save_state("checklist", self.state_checklist)
            self.db.save_state("personnel", self.state_personnel)
            self.db.save_state("cartridges", self.state_cartridges)
            self.db.save_alarms(self.alarms)
        except Exception as e:
            logging.error(f"Ошибка сохранения состояний: {e}")
            messagebox.showwarning("Внимание", "Не удалось сохранить прогресс в БД!")

    def setup_tray(self):
        if not TRAY_AVAILABLE: return
        image = Image.new('RGB', (64, 64), (0, 91, 255))
        draw = ImageDraw.Draw(image)
        draw.ellipse((16, 16, 48, 48), fill=(255, 255, 255))
        def on_tray_click(icon, item): self.root.after(0, self.restore_window)
        def on_tray_exit(icon, item): self.root.after(0, self.exit_app_force)
        def on_tray_autoload(icon, item): self.root.after(0, self.toggle_autoload)
        def on_tray_theme(icon, item): self.root.after(0, self.toggle_theme)
        def is_autoload_enabled():
            if sys.platform != 'win32': return False
            try:
                import winreg
                key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"Software\Microsoft\Windows\CurrentVersion\Run", 0, winreg.KEY_READ)
                winreg.QueryValueEx(key, "ShiftChecklistApp")
                winreg.CloseKey(key)
                return True
            except: return False
        menu = pystray.Menu(
            pystray.MenuItem("Развернуть", on_tray_click, default=True),
            pystray.MenuItem("Автозагрузка (Все пользователи)", on_tray_autoload, checked=lambda item: is_autoload_enabled()),
            pystray.MenuItem("🌙 Ночной режим", on_tray_theme, checked=lambda item: self.current_theme == 'dark'),
            pystray.MenuItem("Полный выход", on_tray_exit)
        )
        self.tray_icon = pystray.Icon("ShiftChecklist", image, "Смена 24/7", menu)
        self.tray_icon.run_detached()

    def toggle_autoload(self):
        if sys.platform != 'win32': messagebox.showwarning("Внимание", "Автозагрузка поддерживается только на Windows."); return
        try:
            import winreg, ctypes
            if not ctypes.windll.shell32.IsUserAnAdmin():
                messagebox.showwarning("Требуются права", "Для настройки автозапуска для всех пользователей запустите программу от имени Администратора.")
                return
            key_path = r"Software\Microsoft\Windows\CurrentVersion\Run"
            try:
                key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, key_path, 0, winreg.KEY_READ)
                winreg.QueryValueEx(key, "ShiftChecklistApp")
                winreg.CloseKey(key)
                exists = True
            except FileNotFoundError: exists = False
            if exists:
                key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, key_path, 0, winreg.KEY_SET_VALUE)
                winreg.DeleteValue(key, "ShiftChecklistApp")
                winreg.CloseKey(key)
                messagebox.showinfo("Автозагрузка", "Убрана из автозапуска для всех пользователей.")
            else:
                key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, key_path, 0, winreg.KEY_SET_VALUE)
                exe_path = sys.executable if getattr(sys, 'frozen', False) else os.path.abspath(__file__)
                winreg.SetValueEx(key, "ShiftChecklistApp", 0, winreg.REG_SZ, f'"{exe_path}"')
                winreg.CloseKey(key)
                messagebox.showinfo("Автозагрузка", "Добавлена в автозапуск для всех пользователей Windows.")
        except Exception as e:
            logging.error(f"Ошибка автозагрузки: {e}")
            messagebox.showerror("Ошибка", "Не удалось изменить настройки автозагрузки.")

    def restore_window(self):
        self.root.deiconify(); self.root.state('normal')
        self.root.attributes('-topmost', True)
        self.root.after(100, lambda: self.root.attributes('-topmost', False))

    def exit_app_force(self):
        self.save_all_states(immediate=True)
        if self.tray_icon: self.tray_icon.stop()
        if hasattr(self, 'db'): self.db.close()
        self.root.destroy()

    def on_closing(self):
        if TRAY_AVAILABLE and self.tray_icon:
            self.root.withdraw()
            self.tray_icon.visible = True
            self.tray_icon.notify("Программа продолжает работать в фоне. Будильники активны.", "Смена 24/7")
        else:
            if messagebox.askyesno("Выход", "Закрыть программу полностью?"):
                self.save_all_states(immediate=True)
                self.export_to_excel(is_draft=True)
                self.exit_app_force()

    def show_about(self):
        info_text = "Программа: WorkSTP 0.4\n\nРазработчик:\nСтарший специалист технической поддержки,\nОзон Технологии,\nБолотников Эрнест Юрьевич\nг. Саратов"
        messagebox.showinfo("О программе", info_text)

    def build_ui(self):
        header_frame = ttk.Frame(self.root, style='Card.TFrame', padding=(15, 10))
        header_frame.pack(fill=tk.X, padx=15, pady=(15, 10))
        row1_frame = ttk.Frame(header_frame, style='Card.TFrame'); row1_frame.pack(fill=tk.X, pady=2)
        ttk.Label(row1_frame, text="Сегодня дежурит:", style='Card.TLabel', font=(FONT_BOLD, 12)).pack(side=tk.LEFT, padx=(0, 10))
        self.shift_info_btn = tk.Button(row1_frame, text="Загрузка...", font=(FONT_BOLD, 10), relief='flat', cursor='hand2', command=self.open_schedule_window)
        self.shift_info_btn.pack(side=tk.LEFT, padx=5, ipady=2)
        self.clock_lbl = ttk.Label(row1_frame, text="00:00:00", style='Card.TLabel', font=(FONT_BOLD, 18), foreground=self.theme_colors['blue'])
        self.clock_lbl.pack(side=tk.RIGHT, padx=15)
        ttk.Label(row1_frame, text=datetime.now().strftime("%d.%m.%Y"), style='Card.TLabel', foreground=self.theme_colors['text_light']).pack(side=tk.RIGHT, padx=5)

        row2_frame = ttk.Frame(header_frame, style='Card.TFrame'); row2_frame.pack(fill=tk.X, pady=8)
        ttk.Label(row2_frame, text=f"Оператор:", style='Card.TLabel', font=(FONT_BOLD, 10)).pack(side=tk.LEFT, padx=(0, 2))
        ttk.Label(row2_frame, text=self.user_name, style='Card.TLabel', foreground=self.theme_colors['green'], font=(FONT_BOLD, 10)).pack(side=tk.LEFT, padx=(0, 20))
        ttk.Label(row2_frame, text="ТП 1:", style='Card.TLabel', font=(FONT_BOLD, 10)).pack(side=tk.LEFT, padx=(0, 2))
        self.lead_label = ttk.Label(row2_frame, text="", style='Card.TLabel', foreground=self.theme_colors['blue'], font=(FONT_BOLD, 10)); self.lead_label.pack(side=tk.LEFT, padx=(0, 20))
        ttk.Label(row2_frame, text="ТП 2:", style='Card.TLabel', font=(FONT_BOLD, 10)).pack(side=tk.LEFT, padx=(0, 2))
        self.eng_label = ttk.Label(row2_frame, text="", style='Card.TLabel', foreground=self.theme_colors['blue'], font=(FONT_BOLD, 10)); self.eng_label.pack(side=tk.LEFT, padx=(0, 20))
        self.start_time_lbl = ttk.Label(row2_frame, text=self.state_checklist.get("start_time", "Не зафиксировано"), style='Card.TLabel', foreground=self.theme_colors['green'], font=(FONT_BOLD, 10)); self.start_time_lbl.pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(row2_frame, text="Начало смены", command=lambda: self.set_time("start")).pack(side=tk.LEFT, padx=(0, 20))
        self.end_time_lbl = ttk.Label(row2_frame, text=self.state_checklist.get("end_time", "Не зафиксировано"), style='Card.TLabel', foreground=self.theme_colors['red'], font=(FONT_BOLD, 10)); self.end_time_lbl.pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(row2_frame, text="Конец смены", command=lambda: self.set_time("end")).pack(side=tk.LEFT, padx=(0, 20))

        row3_frame = ttk.Frame(header_frame, style='Card.TFrame'); row3_frame.pack(fill=tk.X, pady=5)
        ttk.Button(row3_frame, text="👥 Персонал", command=self.open_personnel_window).pack(side=tk.LEFT, padx=5)
        ttk.Button(row3_frame, text="⚙️ Отметить рутину", command=self.quick_routine).pack(side=tk.LEFT, padx=5)
        ttk.Button(row3_frame, text="🖨️ Картриджи", command=self.open_cartridge_window).pack(side=tk.LEFT, padx=5)
        
        self.warehouse_btn = ttk.Button(row3_frame, text="📦 Склад", command=self.show_warehouse_menu)
        self.warehouse_btn.pack(side=tk.LEFT, padx=5)
        
        ttk.Button(row3_frame, text="📅 Календарь", command=self.open_calendar_window).pack(side=tk.LEFT, padx=5)
        ttk.Button(row3_frame, text="📊 Аналитика", command=self.open_analytics_window).pack(side=tk.LEFT, padx=5)
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(row3_frame, variable=self.progress_var, maximum=100, length=180, style="Green.Horizontal.TProgressbar"); self.progress_bar.pack(side=tk.RIGHT, padx=10)
        self.progress_label = ttk.Label(row3_frame, text="0/0 (0%)", style='Card.TLabel', font=(FONT_BOLD, 10), foreground=self.theme_colors['text_light']); self.progress_label.pack(side=tk.RIGHT, padx=5)
        ttk.Label(row3_frame, text="Готовность:", style='Card.TLabel', font=(FONT_BOLD, 10)).pack(side=tk.RIGHT)
        self.update_current_shift_display()
        
        container = ttk.Frame(self.root); container.pack(fill=tk.BOTH, expand=True, padx=15, pady=5)
        self.canvas = tk.Canvas(container, bg=self.theme_colors['bg'], highlightthickness=0)
        scrollbar = ttk.Scrollbar(container, orient="vertical", command=self.canvas.yview)
        self.scrollable_frame = ttk.Frame(self.canvas)
        self.scrollable_frame.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas_window = self.canvas.create_window((0, 0), window=self.scrollable_frame, anchor="nw")
        def _on_canvas_configure(event): self.canvas.itemconfig(self.canvas_window, width=event.width)
        self.canvas.bind("<Configure>", _on_canvas_configure)
        self.canvas.configure(yscrollcommand=scrollbar.set)
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True); scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.root.bind_all("<MouseWheel>", lambda e: self.canvas.yview_scroll(int(-1*(e.delta/120)), "units"))

        self.render_checklist()

        comm_frame = ttk.Frame(self.root, style='Card.TFrame', padding=(15, 10)); comm_frame.pack(fill=tk.X, padx=15, pady=(5, 10))
        ttk.Label(comm_frame, text="📝 Комментарии по смене / Передача проблем следующей смене", style='Card.TLabel', font=(FONT_BOLD, 11)).pack(anchor='w', pady=(0, 5))
        self.comm_text = CopyPasteText(comm_frame, height=3, font=(FONT_MAIN, 10), wrap=tk.WORD, bg=self.theme_colors['card'], fg=self.theme_colors['text'], relief='flat', bd=0, highlightthickness=1, highlightbackground=self.theme_colors['border'], highlightcolor=self.theme_colors['blue'])
        self.comm_text.pack(fill=tk.X, pady=5)
        self.comm_text.insert("1.0", self.state_checklist.get("comments", ""))
        self.comm_text.bind("<FocusOut>", lambda e: self.save_all_states())

        bottom_frame = ttk.Frame(self.root, padding=(15, 0, 15, 15)); bottom_frame.pack(fill=tk.X, side=tk.BOTTOM)
        if self.role == "Admin": ttk.Button(bottom_frame, text="🗑 Сбросить чек-лист", command=self.reset_checklist).pack(side=tk.LEFT, padx=5)
        ttk.Button(bottom_frame, text="ℹ️ О программе", command=self.show_about).pack(side=tk.LEFT, padx=5)
        btn_text = "💾 Сохранить, выгрузить в Excel и закрыть" if EXCEL_AVAILABLE else "🚫 Сохранить и закрыть (Excel не установлен)"
        ttk.Button(bottom_frame, text=btn_text, style='Primary.TButton', command=self.save_and_exit).pack(side=tk.RIGHT, padx=5)
        ttk.Button(bottom_frame, text="💾 Сохранить", style='Primary.TButton', command=self.save_progress).pack(side=tk.RIGHT, padx=5)

    def show_warehouse_menu(self):
        menu = tk.Menu(self.root, tearoff=0)
        menu.add_command(label="📦 Оперативный резерв", command=self.open_reserve_window)
        menu.add_command(label="🧻 Расходники", command=self.open_consumables_window)
        menu.add_separator()
        menu.add_command(label="📊 Выгрузить остатки по складу", command=self.export_warehouse_to_excel)
        try:
            x = self.warehouse_btn.winfo_rootx()
            y = self.warehouse_btn.winfo_rooty() + self.warehouse_btn.winfo_height()
            menu.tk_popup(x, y)
        finally:
            menu.grab_release()

    def open_reserve_window(self):
        win = tk.Toplevel(self.root)
        win.title("Склад: Оперативный резерв")
        win.geometry("900x600")
        win.configure(bg=self.theme_colors['bg'])
        win.transient(self.root); win.grab_set()

        header = ttk.Frame(win, style='Card.TFrame', padding=(15, 10))
        header.pack(fill=tk.X, padx=15, pady=15)
        ttk.Label(header, text="📦 Оперативный резерв", style='Card.TLabel', font=(FONT_BOLD, 12)).pack(anchor='w')

        btn_row = ttk.Frame(win, style='Card.TFrame', padding=(15, 0))
        btn_row.pack(fill=tk.X, padx=15, pady=(0, 10))

        form_container = ttk.Frame(win, style='Card.TFrame', padding=15)
        form_container.pack(fill=tk.BOTH, expand=True, padx=15, pady=(0, 15))
        canvas = tk.Canvas(form_container, bg=self.theme_colors['bg'], highlightthickness=0)
        scrollbar = ttk.Scrollbar(form_container, orient="vertical", command=canvas.yview)
        form_frame = ttk.Frame(canvas, style='Card.TFrame')
        form_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=form_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True); scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        def _on_mousewheel(event): canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        win.bind_all("<MouseWheel>", _on_mousewheel)

        ttk.Label(form_frame, text="Наименование", style='Card.TLabel', font=(FONT_BOLD, 10)).grid(row=0, column=0, padx=5, pady=5, sticky='ew')
        ttk.Label(form_frame, text="Vendor/Model", style='Card.TLabel', font=(FONT_BOLD, 10)).grid(row=0, column=1, padx=5, pady=5, sticky='ew')
        ttk.Label(form_frame, text="Инвентарный номер", style='Card.TLabel', font=(FONT_BOLD, 10)).grid(row=0, column=2, padx=5, pady=5, sticky='ew')

        form_frame.grid_columnconfigure(0, weight=2, minsize=300)
        form_frame.grid_columnconfigure(1, weight=1, minsize=150)
        form_frame.grid_columnconfigure(2, weight=1, minsize=150)

        wh_data = self.state_checklist.get("warehouse", {"reserve": [], "consumables": []})
        reserve_list = wh_data.get("reserve", [])
        row_refs = []

        def redraw_rows():
            for r in row_refs:
                for widget in r['widgets']: widget.destroy()
            row_refs.clear()
            for i, item in enumerate(reserve_list, start=1):
                row_style = 'Card.TFrame' if i % 2 != 0 else 'Alt.TFrame'
                row_frame = ttk.Frame(form_frame, style=row_style)
                row_frame.grid(row=i, column=0, columnspan=3, sticky='ew', padx=2, pady=1)
                row_frame.grid_columnconfigure(0, weight=2, minsize=300)
                row_frame.grid_columnconfigure(1, weight=1, minsize=150)
                row_frame.grid_columnconfigure(2, weight=1, minsize=150)
                
                name_var = tk.StringVar(value=item.get("name", ""))
                vendor_var = tk.StringVar(value=item.get("vendor", ""))
                inv_var = tk.StringVar(value=item.get("inv_num", ""))
                
                e1 = CopyPasteEntry(row_frame, textvariable=name_var)
                e1.grid(row=0, column=0, padx=5, pady=2, sticky='ew')
                e2 = CopyPasteEntry(row_frame, textvariable=vendor_var)
                e2.grid(row=0, column=1, padx=5, pady=2, sticky='ew')
                e3 = CopyPasteEntry(row_frame, textvariable=inv_var)
                e3.grid(row=0, column=2, padx=5, pady=2, sticky='ew')
                
                row_refs.append({"widgets": [row_frame, e1, e2, e3], "vars": {"name": name_var, "vendor": vendor_var, "inv_num": inv_var}})

        while len(reserve_list) < 15:
            reserve_list.append({"name": "", "vendor": "", "inv_num": ""})
            
        redraw_rows()

        def add_row():
            reserve_list.append({"name": "", "vendor": "", "inv_num": ""})
            redraw_rows()

        def del_row():
            if not row_refs: return
            reserve_list.pop()
            redraw_rows()

        def save_data():
            new_data = []
            for r in row_refs:
                v = r["vars"]
                name = v["name"].get().strip()
                if name or v["vendor"].get().strip() or v["inv_num"].get().strip():
                    new_data.append({"name": name, "vendor": v["vendor"].get().strip(), "inv_num": v["inv_num"].get().strip()})
            self.state_checklist["warehouse"]["reserve"] = new_data
            self.save_all_states(immediate=True)

        def check_warehouse():
            save_data()
            task_text = "Проверка оперативного резерва и расходников"
            if task_text in self.check_vars:
                self.check_vars[task_text].set(1)
                self.state_checklist[task_text] = 1
            self.save_all_states(immediate=True)
            self.update_progress()
            win.unbind_all("<MouseWheel>"); win.destroy()
            messagebox.showinfo("Склад", "Резерв проверен! Задача отмечена как выполненная.", parent=self.root)

        def on_close():
            if messagebox.askyesno("Сохранение", "Сохранить изменения перед закрытием?", parent=win):
                save_data()
            win.unbind_all("<MouseWheel>"); win.destroy()

        ttk.Button(btn_row, text="✅ Резерв проверен", style='Primary.TButton', command=check_warehouse).pack(side=tk.LEFT)
        ttk.Button(btn_row, text="💾 Сохранить", command=save_data).pack(side=tk.LEFT, padx=10)
        ttk.Button(btn_row, text="+ Добавить строку", command=add_row).pack(side=tk.LEFT, padx=10)
        ttk.Button(btn_row, text="- Удалить посл. строку", command=del_row).pack(side=tk.LEFT, padx=10)
        
        win.protocol("WM_DELETE_WINDOW", on_close)

    def open_consumables_window(self):
        win = tk.Toplevel(self.root)
        win.title("Склад: Расходники")
        win.geometry("600x600")
        win.configure(bg=self.theme_colors['bg'])
        win.transient(self.root); win.grab_set()

        header = ttk.Frame(win, style='Card.TFrame', padding=(15, 10))
        header.pack(fill=tk.X, padx=15, pady=15)
        ttk.Label(header, text="🧻 Расходники", style='Card.TLabel', font=(FONT_BOLD, 12)).pack(anchor='w')

        btn_row = ttk.Frame(win, style='Card.TFrame', padding=(15, 0))
        btn_row.pack(fill=tk.X, padx=15, pady=(0, 10))

        form_container = ttk.Frame(win, style='Card.TFrame', padding=15)
        form_container.pack(fill=tk.BOTH, expand=True, padx=15, pady=(0, 15))
        canvas = tk.Canvas(form_container, bg=self.theme_colors['bg'], highlightthickness=0)
        scrollbar = ttk.Scrollbar(form_container, orient="vertical", command=canvas.yview)
        form_frame = ttk.Frame(canvas, style='Card.TFrame')
        form_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=form_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True); scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        def _on_mousewheel(event): canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        win.bind_all("<MouseWheel>", _on_mousewheel)

        def validate_qty_3(P): return P == "" or (P.isdigit() and len(P) <= 3)
        vcmd_q3 = (win.register(validate_qty_3), '%P')

        ttk.Label(form_frame, text="Наименование", style='Card.TLabel', font=(FONT_BOLD, 10)).grid(row=0, column=0, padx=5, pady=5, sticky='ew')
        ttk.Label(form_frame, text="Кол-во", style='Card.TLabel', font=(FONT_BOLD, 10)).grid(row=0, column=1, padx=5, pady=5, sticky='w')

        form_frame.grid_columnconfigure(0, weight=1, minsize=300)
        form_frame.grid_columnconfigure(1, weight=0, minsize=80)

        wh_data = self.state_checklist.get("warehouse", {"reserve": [], "consumables": []})
        cons_list = wh_data.get("consumables", [])
        row_refs = []

        def redraw_rows():
            for r in row_refs:
                for widget in r['widgets']: widget.destroy()
            row_refs.clear()
            for i, item in enumerate(cons_list, start=1):
                row_style = 'Card.TFrame' if i % 2 != 0 else 'Alt.TFrame'
                row_frame = ttk.Frame(form_frame, style=row_style)
                row_frame.grid(row=i, column=0, columnspan=2, sticky='ew', padx=2, pady=1)
                row_frame.grid_columnconfigure(0, weight=1, minsize=300)
                row_frame.grid_columnconfigure(1, weight=0, minsize=80)
                
                name_var = tk.StringVar(value=item.get("name", ""))
                qty_var = tk.StringVar(value=item.get("qty", ""))
                
                e1 = CopyPasteEntry(row_frame, textvariable=name_var)
                e1.grid(row=0, column=0, padx=5, pady=2, sticky='ew')
                e2 = CopyPasteEntry(row_frame, textvariable=qty_var, width=6, justify='center', validate="key", validatecommand=vcmd_q3)
                e2.grid(row=0, column=1, padx=5, pady=2, sticky='w')
                
                row_refs.append({"widgets": [row_frame, e1, e2], "vars": {"name": name_var, "qty": qty_var}})

        while len(cons_list) < 15:
            cons_list.append({"name": "", "qty": ""})
            
        redraw_rows()

        def add_row():
            cons_list.append({"name": "", "qty": ""})
            redraw_rows()

        def del_row():
            if not row_refs: return
            cons_list.pop()
            redraw_rows()

        def save_data():
            new_data = []
            for r in row_refs:
                v = r["vars"]
                name = v["name"].get().strip()
                if name or v["qty"].get().strip():
                    new_data.append({"name": name, "qty": v["qty"].get().strip()})
            self.state_checklist["warehouse"]["consumables"] = new_data
            self.save_all_states(immediate=True)

        def check_warehouse():
            save_data()
            task_text = "Проверка оперативного резерва и расходников"
            if task_text in self.check_vars:
                self.check_vars[task_text].set(1)
                self.state_checklist[task_text] = 1
            self.save_all_states(immediate=True)
            self.update_progress()
            win.unbind_all("<MouseWheel>"); win.destroy()
            messagebox.showinfo("Склад", "Расходники проверены! Задача отмечена как выполненная.", parent=self.root)

        def on_close():
            if messagebox.askyesno("Сохранение", "Сохранить изменения перед закрытием?", parent=win):
                save_data()
            win.unbind_all("<MouseWheel>"); win.destroy()

        ttk.Button(btn_row, text="✅ Расходники проверены", style='Primary.TButton', command=check_warehouse).pack(side=tk.LEFT)
        ttk.Button(btn_row, text="💾 Сохранить", command=save_data).pack(side=tk.LEFT, padx=10)
        ttk.Button(btn_row, text="+ Добавить строку", command=add_row).pack(side=tk.LEFT, padx=10)
        ttk.Button(btn_row, text="- Удалить посл. строку", command=del_row).pack(side=tk.LEFT, padx=10)
        
        win.protocol("WM_DELETE_WINDOW", on_close)

    def export_warehouse_to_excel(self):
        if not EXCEL_AVAILABLE:
            messagebox.showwarning("Внимание", "Библиотека openpyxl не установлена. Выгрузка в Excel невозможна.")
            return
        try:
            wh_data = self.state_checklist.get("warehouse", {"reserve": [], "consumables": []})
            reserve_list = wh_data.get("reserve", [])
            cons_list = wh_data.get("consumables", [])
            
            wb = Workbook(); ws = wb.active; ws.title = "Отчет по складу"
            
            header_font = Font(bold=True, color="FFFFFF", size=12, name='Calibri')
            header_fill = PatternFill(start_color="005BFF", end_color="005BFF", fill_type="solid")
            center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
            left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
            thin_border = Border(left=Side(style='thin', color="D9D9D9"), right=Side(style='thin', color="D9D9D9"), top=Side(style='thin', color="D9D9D9"), bottom=Side(style='thin', color="D9D9D9"))
            
            ws.merge_cells('A1:C1')
            ws['A1'] = "Отчет по складу: Оперативный резерв и Расходники"
            ws['A1'].font = Font(bold=True, size=14, name='Calibri', color="001A34")
            ws['A1'].alignment = center_align
            
            ws['A2'] = f"Дата формирования: {datetime.now().strftime('%d.%m.%Y %H:%M')}"
            ws['A2'].font = Font(size=10, name='Calibri', color="707E8C")
            
            ws.merge_cells('A4:C4')
            ws['A4'] = "Оперативный резерв"
            ws['A4'].font = header_font; ws['A4'].fill = header_fill; ws['A4'].alignment = center_align
            
            res_headers = ["Наименование", "Vendor/Model", "Инвентарный номер"]
            for col_num, h in enumerate(res_headers, 1):
                cell = ws.cell(row=5, column=col_num, value=h)
                cell.font = header_font; cell.fill = header_fill; cell.alignment = center_align; cell.border = thin_border
                
            row_num = 6
            for item in reserve_list:
                name = item.get("name", "")
                if not name and not item.get("vendor", "") and not item.get("inv_num", ""): continue
                c1 = ws.cell(row=row_num, column=1, value=name); c1.alignment = left_align; c1.border = thin_border
                c2 = ws.cell(row=row_num, column=2, value=item.get("vendor", "")); c2.alignment = left_align; c2.border = thin_border
                c3 = ws.cell(row=row_num, column=3, value=item.get("inv_num", "")); c3.alignment = left_align; c3.border = thin_border
                row_num += 1
                
            cons_start_row = row_num + 2
            ws.merge_cells(start_row=cons_start_row, start_column=1, end_row=cons_start_row, end_column=3)
            cell = ws.cell(row=cons_start_row, column=1, value="Расходники")
            cell.font = header_font; cell.fill = header_fill; cell.alignment = center_align
            
            cons_headers = ["Наименование", "Кол-во", ""]
            for col_num, h in enumerate(cons_headers, 1):
                cell = ws.cell(row=cons_start_row+1, column=col_num, value=h)
                cell.font = header_font; cell.fill = header_fill; cell.alignment = center_align; cell.border = thin_border
                
            row_num = cons_start_row + 2
            for item in cons_list:
                name = item.get("name", "")
                if not name and not item.get("qty", ""): continue
                c1 = ws.cell(row=row_num, column=1, value=name); c1.alignment = left_align; c1.border = thin_border
                c2 = ws.cell(row=row_num, column=2, value=item.get("qty", "")); c2.alignment = center_align; c2.border = thin_border
                row_num += 1
                
            ws.column_dimensions['A'].width = 50
            ws.column_dimensions['B'].width = 30
            ws.column_dimensions['C'].width = 30
            
            file_name = f"Склад_Отчет_{datetime.now().strftime('%Y-%m-%d_%H-%M')}.xlsx"
            wb.save(os.path.join(APP_DIR, file_name))
            messagebox.showinfo("Успех", f"Отчет по складу успешно выгружен в Excel!\nФайл: {file_name}", parent=self.root)
        except Exception as e:
            logging.error(f"Ошибка экспорта склада в Excel: {e}")
            messagebox.showerror("Ошибка Excel", f"Не удалось создать Excel файл:\n{str(e)}", parent=self.root)

    def get_active_shift_date_str(self):
        now = datetime.now()
        if now.hour < 8:
            active_date = now - timedelta(days=1)
        else:
            active_date = now
        return active_date.strftime("%Y-%m-%d")

    def update_clock(self):
        try:
            now = datetime.now()
            self.clock_lbl.config(text=now.strftime("%H:%M:%S"))
            active_shift_date = self.get_active_shift_date_str()
            if self.last_shift_date != active_shift_date:
                self.last_shift_date = active_shift_date
                self.update_current_shift_display()
            self.root.after(1000, self.update_clock)
        except tk.TclError:
            pass

    def check_alarms(self):
        try:
            now = datetime.now(); remaining_alarms = []; changed = False
            for alarm in self.alarms:
                try: alarm_time = datetime.strptime(alarm["datetime"], "%Y-%m-%d %H:%M")
                except: continue
                if alarm_time <= now:
                    if (now - alarm_time).total_seconds() <= 120:
                        prefix = "⏰ Событие"
                        if alarm.get('monthly'): prefix = "⏰ Ежемесячное событие"
                        elif alarm.get('weekly'): prefix = "⏰ Еженедельное событие"
                        messagebox.showinfo(prefix, f"Событие:\n{alarm['note']}")
                        try: import winsound; winsound.Beep(1000, 500)
                        except: pass
                    if alarm.get('weekly'):
                        alarm_time += timedelta(days=7); alarm["datetime"] = alarm_time.strftime("%Y-%m-%d %H:%M"); remaining_alarms.append(alarm)
                    elif alarm.get('monthly'):
                        year, month, day, hour, minute = alarm_time.year, alarm_time.month + 1, alarm_time.day, alarm_time.hour, alarm_time.minute
                        if month > 12: month = 1; year += 1
                        last_day = calendar.monthrange(year, month)[1]
                        if day > last_day: day = last_day
                        alarm["datetime"] = datetime(year, month, day, hour, minute).strftime("%Y-%m-%d %H:%M"); remaining_alarms.append(alarm)
                    changed = True
                else: remaining_alarms.append(alarm)
            if changed:
                self.alarms = remaining_alarms
                self.alarms.sort(key=lambda x: x["datetime"])
                self.save_all_states(immediate=True)
            self.root.after(15000, self.check_alarms)
        except tk.TclError:
            pass

    def save_progress(self):
        self.save_all_states(immediate=True)
        messagebox.showinfo("Сохранение", "Прогресс успешно сохранен в базу данных.", parent=self.root)
        
    def open_calendar_window(self):
        win = tk.Toplevel(self.root)
        win.title("Календарь событий"); win.geometry("1000x750"); win.minsize(900, 650)
        win.configure(bg=self.theme_colors['bg']); win.transient(self.root); win.grab_set()
        header = ttk.Frame(win, style='Card.TFrame', padding=(15, 10))
        header.pack(fill=tk.X, padx=15, pady=15)
        ttk.Label(header, text="📅 Календарь событий", style='Card.TLabel', font=(FONT_BOLD, 14)).pack(anchor='w')
        main_frame = ttk.Frame(win, style='Card.TFrame', padding=15)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=(0, 15))
        main_frame.grid_columnconfigure(0, weight=1); main_frame.grid_columnconfigure(1, weight=1); main_frame.grid_rowconfigure(0, weight=1)
        left_frame = ttk.Frame(main_frame, style='Card.TFrame')
        left_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 15))
        cal = Calendar(left_frame, selectmode='day', date_pattern='yyyy-mm-dd', background=self.theme_colors['blue'], foreground='white', bordercolor=self.theme_colors['blue'], headersbackground=self.theme_colors['blue'], headersforeground='white', normalbackground='white', weekendbackground='#F2F3F5', othermonthbackground='#E6E9EB', othermonthwebackground='#E6E9EB')
        cal.pack(fill=tk.BOTH, expand=True, pady=(0, 10))
        cal.tag_config("alarm_note", background="#FFEBEE", foreground=self.theme_colors['red'])
        event_info_frame = ttk.Frame(left_frame, style='Card.TFrame')
        event_info_frame.pack(fill=tk.X, pady=(10, 0))
        ttk.Label(event_info_frame, text="События на выбранную дату:", style='Card.TLabel', font=(FONT_BOLD, 10)).pack(anchor='w')
        date_events_text = tk.Text(event_info_frame, height=4, bg=self.theme_colors['entry_bg'], fg=self.theme_colors['text'], relief='flat', bd=0, wrap=tk.WORD, highlightthickness=1, highlightbackground=self.theme_colors['border'])
        date_events_text.pack(fill=tk.X, pady=5)
        right_frame = ttk.Frame(main_frame, style='Card.TFrame')
        right_frame.grid(row=0, column=1, sticky="nsew")
        right_frame.grid_columnconfigure(0, weight=1); right_frame.grid_rowconfigure(1, weight=1)
        btn_frame = ttk.Frame(right_frame, style='Card.TFrame')
        btn_frame.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        def del_alarm():
            sel = alarm_listbox.curselection()
            if sel and self.alarms:
                self.alarms.pop(sel[0])
                self.save_all_states()
                update_listbox(); update_calendar_events(); on_date_select(None) 
        ttk.Button(btn_frame, text="🗑 Удалить выбранный", command=del_alarm).pack(fill=tk.X, ipady=3)
        controls_frame = ttk.Frame(right_frame, style='Card.TFrame')
        controls_frame.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        ttk.Label(controls_frame, text="Время (ЧЧ:ММ):", style='Card.TLabel', font=(FONT_BOLD, 10)).pack(pady=(0, 5), anchor='w')
        def validate_time_input(P):
            if len(P) > 5: return False
            return all(c.isdigit() or c == ':' for c in P)
        vcmd = (win.register(validate_time_input), '%P')
        time_entry = CopyPasteEntry(controls_frame, width=10, font=(FONT_MAIN, 12), validate="key", validatecommand=vcmd)
        time_entry.insert(0, datetime.now().strftime("%H:%M"))
        time_entry.pack(pady=5, anchor='w')
        def auto_format_time(event=None):
            val = time_entry.get(); digits = re.sub(r'\D', '', val)
            if len(digits) > 4: digits = digits[:4]
            new_val = f"{digits[:2]}:{digits[2:]}" if len(digits) >= 3 else digits
            if new_val != val:
                cursor_pos = time_entry.index(tk.INSERT)
                time_entry.delete(0, tk.END); time_entry.insert(0, new_val); time_entry.icursor(cursor_pos)
        time_entry.bind("<KeyRelease>", auto_format_time)
        ttk.Label(controls_frame, text="Заметка:", style='Card.TLabel', font=(FONT_BOLD, 10)).pack(pady=(10, 5), anchor='w')
        note_entry = CopyPasteEntry(controls_frame, width=40, font=(FONT_MAIN, 12))
        note_entry.pack(pady=5, anchor='w')
        freq_frame = ttk.Frame(controls_frame, style='Card.TFrame')
        freq_frame.pack(fill=tk.X, pady=10)
        monthly_var = tk.BooleanVar(); weekly_var = tk.BooleanVar()
        ttk.Checkbutton(freq_frame, text="Ежемесячно", variable=monthly_var, style='TCheckbutton').pack(side=tk.LEFT, padx=(0, 10))
        ttk.Checkbutton(freq_frame, text="Еженедельно", variable=weekly_var, style='TCheckbutton').pack(side=tk.LEFT)
        def add_alarm():
            date_str = cal.get_date(); time_str = time_entry.get().strip(); note = note_entry.get().strip()
            is_monthly = monthly_var.get(); is_weekly = weekly_var.get()
            if not note: messagebox.showwarning("Внимание", "Введите текст заметки.", parent=win); return
            try:
                alarm_dt_str = f"{date_str} {time_str}"; check_dt = datetime.strptime(alarm_dt_str, "%Y-%m-%d %H:%M")
                if check_dt <= datetime.now() and not is_monthly and not is_weekly:
                    messagebox.showwarning("Внимание", "Выберите будущее время.", parent=win); return
            except ValueError:
                messagebox.showerror("Ошибка", "Неверный формат времени. Используйте ЧЧ:ММ", parent=win); return
            self.alarms.append({"datetime": alarm_dt_str, "note": note, "monthly": is_monthly, "weekly": is_weekly})
            self.alarms.sort(key=lambda x: x["datetime"])
            self.save_all_states(); update_listbox(); update_calendar_events(); on_date_select(None)
            note_entry.delete(0, tk.END)
        ttk.Button(controls_frame, text="⏰ Установить", style='Primary.TButton', command=add_alarm).pack(pady=15, fill=tk.X)
        list_container = ttk.Frame(right_frame, style='Card.TFrame')
        list_container.grid(row=1, column=0, sticky="nsew")
        ttk.Label(list_container, text="Активные события:", style='Card.TLabel', font=(FONT_BOLD, 10)).pack(pady=(0, 5), anchor='w')
        alarm_listbox = tk.Listbox(list_container, bg=self.theme_colors['card'], fg=self.theme_colors['text'], selectbackground=self.theme_colors['blue'], selectforeground='white', font=(FONT_MAIN, 10), relief='flat', highlightthickness=1, highlightbackground=self.theme_colors['border'], highlightcolor=self.theme_colors['blue'])
        alarm_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        list_scroll = ttk.Scrollbar(list_container, orient="vertical", command=alarm_listbox.yview)
        list_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        alarm_listbox.config(yscrollcommand=list_scroll.set)
        def update_listbox():
            alarm_listbox.delete(0, tk.END)
            if not self.alarms:
                alarm_listbox.insert(tk.END, "— Нет активных событий 🌙 —")
                alarm_listbox.config(fg=self.theme_colors['text_light'])
            else:
                alarm_listbox.config(fg=self.theme_colors['text'])
                for alarm in self.alarms:
                    prefix = "[Ежемес.] " if alarm.get('monthly') else "[Еженед.] " if alarm.get('weekly') else ""
                    alarm_listbox.insert(tk.END, f"{prefix}{alarm['datetime']} - {alarm['note']}")
        def update_calendar_events():
            events = cal.get_calevents()
            for ev in events: cal.calevent_remove(ev)
            for alarm in self.alarms:
                try:
                    dt = datetime.strptime(alarm["datetime"], "%Y-%m-%d %H:%M")
                    cal.calevent_create(date=dt.date(), text=f"⏰ {alarm['note']}", tags=["alarm_note"])
                except: pass
        def on_date_select(e):
            selected_date_str = cal.get_date()
            date_events_text.config(state=tk.NORMAL); date_events_text.delete("1.0", tk.END)
            found = False
            for alarm in self.alarms:
                try:
                    dt = datetime.strptime(alarm["datetime"], "%Y-%m-%d %H:%M")
                    if dt.strftime("%Y-%m-%d") == selected_date_str:
                        prefix = "[Ежемес.] " if alarm.get('monthly') else "[Еженед.] " if alarm.get('weekly') else ""
                        date_events_text.insert(tk.END, f"⏰ {dt.strftime('%H:%M')} {prefix}- {alarm['note']}\n")
                        found = True
                except: pass
            if not found: date_events_text.insert(tk.END, "На эту дату событий нет.")
            date_events_text.config(state=tk.DISABLED)
        cal.bind("<<CalendarSelected>>", on_date_select)
        update_listbox(); update_calendar_events(); on_date_select(None)

    def open_cartridge_window(self):
        win = tk.Toplevel(self.root); win.title("Отчет по картриджам"); win.geometry("1250x850"); win.configure(bg=self.theme_colors['bg']); win.transient(self.root); win.grab_set()
        header = ttk.Frame(win, style='Card.TFrame', padding=(15, 10)); header.pack(fill=tk.X, padx=15, pady=15)
        ttk.Label(header, text="🖨️ Учет и заказ картриджей", style='Card.TLabel', font=(FONT_BOLD, 14)).pack(anchor='w')
        
        shift_date_str = self.get_active_shift_date_str()
        shifts_today = self.state_checklist.get("schedule", {}).get(shift_date_str, [])
        
        shift_name = ", ".join(shifts_today) if shifts_today else "Смена не назначена"
        shift_personnel = self.state_personnel.get("shifts", {}).get(shifts_today[0] if shifts_today else "Смена А (Alpha)", {})
        spec1_name, spec2_name = shift_personnel.get("spec1_name", "Не указан"), shift_personnel.get("spec2_name", "Не указан")
        
        info_frame = ttk.Frame(win, style='Card.TFrame', padding=(15, 10)); info_frame.pack(fill=tk.X, padx=15, pady=(0, 10))
        cart_info = self.state_cartridges.get("cart_info", {"orderer": "", "obj": "", "addr": ""})
        
        ttk.Label(info_frame, text="Текущая смена:", style='Card.TLabel', font=(FONT_BOLD, 10)).grid(row=0, column=0, padx=5, pady=5, sticky='w')
        ttk.Label(info_frame, text=shift_name, style='Card.TLabel', foreground=self.theme_colors['blue'], font=(FONT_BOLD, 10)).grid(row=0, column=1, padx=5, pady=5, sticky='w')
        ttk.Label(info_frame, text="Сотрудники:", style='Card.TLabel', font=(FONT_BOLD, 10)).grid(row=1, column=0, padx=5, pady=5, sticky='w')
        ttk.Label(info_frame, text=f"ТП 1: {spec1_name}  |  ТП 2: {spec2_name}", style='Card.TLabel', foreground=self.theme_colors['blue'], font=(FONT_BOLD, 10)).grid(row=1, column=1, padx=5, pady=5, sticky='w')
        ttk.Label(info_frame, text="Кто заказывает:", style='Card.TLabel', font=(FONT_BOLD, 10)).grid(row=2, column=0, padx=5, pady=5, sticky='w')
        orderer_entry = CopyPasteEntry(info_frame, width=30); orderer_entry.grid(row=2, column=1, padx=5, pady=5); orderer_entry.insert(0, cart_info.get("orderer", ""))
        ttk.Label(info_frame, text="Объект:", style='Card.TLabel', font=(FONT_BOLD, 10)).grid(row=3, column=0, padx=5, pady=5, sticky='w')
        obj_entry = CopyPasteEntry(info_frame, width=30); obj_entry.grid(row=3, column=1, padx=5, pady=5); obj_entry.insert(0, cart_info.get("obj", ""))
        ttk.Label(info_frame, text="Адрес:", style='Card.TLabel', font=(FONT_BOLD, 10)).grid(row=4, column=0, padx=5, pady=5, sticky='w')
        addr_entry = CopyPasteEntry(info_frame, width=30); addr_entry.grid(row=4, column=1, padx=5, pady=5); addr_entry.insert(0, cart_info.get("addr", ""))
        
        last_actions = self.state_cartridges.get("last_actions", {})
        excel_str = f"{last_actions.get('excel_user', 'Н/Д')} ({last_actions.get('excel_time', 'Н/Д')})"
        outlook_str = f"{last_actions.get('outlook_user', 'Н/Д')} ({last_actions.get('outlook_time', 'Н/Д')})"

        ttk.Label(info_frame, text="Последний выгрузил Excel:", style='Card.TLabel', font=(FONT_BOLD, 10)).grid(row=5, column=0, padx=5, pady=5, sticky='w')
        self.lbl_last_excel = ttk.Label(info_frame, text=excel_str, style='Card.TLabel', foreground=self.theme_colors['green'], font=(FONT_BOLD, 10))
        self.lbl_last_excel.grid(row=5, column=1, padx=5, pady=5, sticky='w')

        ttk.Label(info_frame, text="Последний Outlook заказ:", style='Card.TLabel', font=(FONT_BOLD, 10)).grid(row=6, column=0, padx=5, pady=5, sticky='w')
        self.lbl_last_outlook = ttk.Label(info_frame, text=outlook_str, style='Card.TLabel', foreground=self.theme_colors['blue'], font=(FONT_BOLD, 10))
        self.lbl_last_outlook.grid(row=6, column=1, padx=5, pady=5, sticky='w')
        
        table_container = ttk.Frame(win); table_container.pack(fill=tk.BOTH, expand=True, padx=15, pady=(0, 10))
        canvas = tk.Canvas(table_container, bg=self.theme_colors['bg'], highlightthickness=0)
        scrollbar = ttk.Scrollbar(table_container, orient="vertical", command=canvas.yview)
        table_frame = ttk.Frame(canvas, style='Card.TFrame')
        table_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=table_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True); scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        def _on_mousewheel(event): canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        win.bind_all("<MouseWheel>", _on_mousewheel)
        
        table_frame.grid_columnconfigure(0, weight=3, minsize=350)
        table_frame.grid_columnconfigure(1, weight=1, minsize=130)
        table_frame.grid_columnconfigure(2, weight=1, minsize=130)
        table_frame.grid_columnconfigure(3, weight=1, minsize=130)
        table_frame.grid_columnconfigure(4, weight=1, minsize=130)
        
        header_frame = ttk.Frame(table_frame, style='Card.TFrame')
        header_frame.grid(row=0, column=0, columnspan=5, sticky='ew', padx=2, pady=(0, 5))
        
        header_frame.grid_columnconfigure(0, weight=3, minsize=350)
        header_frame.grid_columnconfigure(1, weight=1, minsize=130)
        header_frame.grid_columnconfigure(2, weight=1, minsize=130)
        header_frame.grid_columnconfigure(3, weight=1, minsize=130)
        header_frame.grid_columnconfigure(4, weight=1, minsize=130)
        
        headers = ["Название картриджа", "Остатки (Производство)", "Остатки (Офис)", "Общие остатки", "Заказать (шт)"]
        for col, h in enumerate(headers): 
            ttk.Label(header_frame, text=h, style='Card.TLabel', font=(FONT_BOLD, 10), anchor='center').grid(row=0, column=col, padx=5, pady=5, sticky='ew')
            
        cart_data = self.state_cartridges.get("cartridge_data", [])
        row_refs = []
        def validate_cart_input(P):
            if P == "": return True
            if P.isdigit() and len(P) <= 2: return True
            return False
        vcmd_cart = (win.register(validate_cart_input), '%P')
        
        def redraw_rows():
            for r in row_refs:
                for widget in r['widgets']: widget.destroy()
            row_refs.clear()
            for i, item in enumerate(cart_data, start=1):
                row_style = 'Card.TFrame' if i % 2 != 0 else 'Alt.TFrame'
                lbl_style = 'Card.TLabel' if i % 2 != 0 else 'Alt.TLabel'
                row_frame = ttk.Frame(table_frame, style=row_style)
                row_frame.grid(row=i, column=0, columnspan=5, sticky='ew', padx=2, pady=1)
                row_frame.grid_columnconfigure(0, weight=3, minsize=350)
                row_frame.grid_columnconfigure(1, weight=1, minsize=130)
                row_frame.grid_columnconfigure(2, weight=1, minsize=130)
                row_frame.grid_columnconfigure(3, weight=1, minsize=130)
                row_frame.grid_columnconfigure(4, weight=1, minsize=130)
                name_var = tk.StringVar(value=item.get("name", "")); prod_var = tk.StringVar(value=str(item.get("prod", 0)))
                office_var = tk.StringVar(value=str(item.get("office", 0))); total_val = int(item.get("prod", 0)) + int(item.get("office", 0))
                total_var = tk.StringVar(value=str(total_val)); order_var = tk.StringVar(value=str(item.get("order", 0)))
                e1 = CopyPasteEntry(row_frame, textvariable=name_var)
                e1.grid(row=0, column=0, padx=5, pady=2, sticky='ew')
                e2 = CopyPasteEntry(row_frame, textvariable=prod_var, justify='center', validate="key", validatecommand=vcmd_cart)
                e2.grid(row=0, column=1, padx=5, pady=2, sticky='ew')
                e3 = CopyPasteEntry(row_frame, textvariable=office_var, justify='center', validate="key", validatecommand=vcmd_cart)
                e3.grid(row=0, column=2, padx=5, pady=2, sticky='ew')
                l4 = ttk.Label(row_frame, textvariable=total_var, style=lbl_style, font=(FONT_BOLD, 10), justify='center', anchor='center')
                l4.grid(row=0, column=3, padx=5, pady=2, sticky='ew')
                e5 = CopyPasteEntry(row_frame, textvariable=order_var, justify='center', validate="key", validatecommand=vcmd_cart)
                e5.grid(row=0, column=4, padx=5, pady=2, sticky='ew')
                def on_stock_change(e=None, p=prod_var, o=office_var, t=total_var, ord_v=order_var):
                    try: val_p = int(p.get() or 0)
                    except: val_p = 0
                    try: val_o = int(o.get() or 0)
                    except: val_o = 0
                    total = val_p + val_o; t.set(str(total))
                    ord_v.set(str(max(0, 5 - total)))
                e2.bind("<KeyRelease>", on_stock_change); e3.bind("<KeyRelease>", on_stock_change)
                row_refs.append({"widgets": [row_frame, e1, e2, e3, l4, e5], "vars": {"name": name_var, "prod": prod_var, "office": office_var, "total": total_var, "order": order_var}})
                
        redraw_rows()
        
        def add_row(): cart_data.append({"name": "Новый картридж", "prod": 0, "office": 0, "order": 0}); redraw_rows()
        def del_row(): 
            if not row_refs: return
            cart_data.pop(); redraw_rows()
            
        def save_cart_data():
            new_cart_data = []
            for r in row_refs:
                v = r["vars"]
                try: p = int(v["prod"].get() or 0)
                except: p = 0
                try: o = int(v["office"].get() or 0)
                except: o = 0
                try: ord_q = int(v["order"].get() or 0)
                except: ord_q = 0
                new_cart_data.append({"name": v["name"].get(), "prod": p, "office": o, "order": ord_q})
            self.state_cartridges["cartridge_data"] = new_cart_data
            self.state_cartridges["cart_info"] = {"orderer": orderer_entry.get(), "obj": obj_entry.get(), "addr": addr_entry.get()}
            self.save_all_states(immediate=True)
            
        def save_and_export():
            save_cart_data()
            try:
                wb = Workbook(); ws = wb.active; ws.title = "Заявка на картриджи"
                header_font = Font(bold=True, color="FFFFFF", size=12, name='Calibri')
                header_fill = PatternFill(start_color="005BFF", end_color="005BFF", fill_type="solid")
                center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
                left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
                thin_border = Border(left=Side(style='thin', color="D9D9D9"), right=Side(style='thin', color="D9D9D9"), top=Side(style='thin', color="D9D9D9"), bottom=Side(style='thin', color="D9D9D9"))
                ws.merge_cells('A1:C1'); ws['A1'] = "Заявка на картриджи"; ws['A1'].font = Font(bold=True, size=14, name='Calibri', color="001A34"); ws['A1'].alignment = center_align
                ws['A2'] = f"Дата: {datetime.now().strftime('%d.%m.%Y %H:%M')}"; ws['A2'].font = Font(size=10, name='Calibri', color="707E8C")
                ws['A3'] = f"Смена: {shift_name}"; ws['A3'].font = Font(bold=True, name='Calibri', color="001A34")
                ws['A4'] = f"Сотрудники: ТП 1 - {spec1_name}, ТП 2 - {spec2_name}"; ws['A4'].font = Font(bold=True, name='Calibri', color="001A34")
                ws['A5'] = f"Заказчик: {self.state_cartridges['cart_info']['orderer'] if self.state_cartridges['cart_info']['orderer'] else 'Не указан'}"; ws['A5'].font = Font(bold=True, name='Calibri', color="001A34")
                ws['A6'] = f"Объект: {self.state_cartridges['cart_info']['obj'] if self.state_cartridges['cart_info']['obj'] else 'Не указан'}"; ws['A6'].font = Font(bold=True, name='Calibri', color="001A34")
                ws['A7'] = f"Адрес: {self.state_cartridges['cart_info']['addr'] if self.state_cartridges['cart_info']['addr'] else 'Не указан'}"; ws['A7'].font = Font(bold=True, name='Calibri', color="001A34")
                headers = ["Название картриджа", "Общие остатки", "Заказать (шт)"]
                for col_num, header in enumerate(headers, 1):
                    cell = ws.cell(row=9, column=col_num, value=header); cell.font = header_font; cell.fill = header_fill; cell.alignment = center_align; cell.border = thin_border
                row_num = 10
                for item in self.state_cartridges.get("cartridge_data", []):
                    if item["order"] > 0:
                        c1 = ws.cell(row=row_num, column=1, value=item["name"]); c2 = ws.cell(row=row_num, column=2, value=item["prod"] + item["office"]); c3 = ws.cell(row=row_num, column=3, value=item["order"])
                        for c in (c1, c2, c3): c.border = thin_border
                        c1.alignment = left_align; c2.alignment = center_align; c3.alignment = center_align
                        row_num += 1
                if row_num == 10: messagebox.showwarning("Внимание", "Не указано количество для заказа ни одного картриджа.", parent=win); return
                ws.column_dimensions['A'].width = 55; ws.column_dimensions['B'].width = 20; ws.column_dimensions['C'].width = 15
                file_name = f"Заявка_картриджи_{datetime.now().strftime('%Y-%m-%d_%H-%M')}.xlsx"
                wb.save(os.path.join(APP_DIR, file_name))
                
                now_str = datetime.now().strftime('%d.%m.%Y %H:%M')
                self.state_cartridges.setdefault("last_actions", {})["excel_user"] = self.user_name
                self.state_cartridges["last_actions"]["excel_time"] = now_str
                if hasattr(self, 'lbl_last_excel'): self.lbl_last_excel.config(text=f"{self.user_name} ({now_str})")
                self.save_all_states(immediate=True)

                messagebox.showinfo("Успех", f"Заявка успешно сохранена!\nФайл: {file_name}", parent=win)
            except Exception as e: logging.error(f"Ошибка экспорта картриджей: {e}"); messagebox.showerror("Ошибка Excel", f"Не удалось создать файл:\n{str(e)}", parent=win)
                
        def send_to_outlook():
            save_cart_data()
            items_to_order = [item for item in self.state_cartridges.get("cartridge_data", []) if item.get("order", 0) > 0]
            if not items_to_order:
                messagebox.showwarning("Внимание", "Нет картриджей для заказа (количество равно 0).", parent=win)
                return
            c_info = self.state_cartridges.get("cart_info", {})
            body_lines = ["Здравствуйте!", "", f"Дата формирования: {datetime.now().strftime('%d.%m.%Y %H:%M')}", f"Смена: {shift_name}", f"Сотрудники: ТП 1 - {spec1_name}, ТП 2 - {spec2_name}", f"Заказчик: {c_info.get('orderer', 'Не указан')}", f"Объект: {c_info.get('obj', 'Не указан')}", f"Адрес: {c_info.get('addr', 'Не указан')}", "", "Прошу заказать следующие картриджи:", "--------------------------------------------------"]
            for item in items_to_order:
                name = item.get("name", ""); total = int(item.get("prod", 0)) + int(item.get("office", 0)); order = int(item.get("order", 0))
                body_lines.append(f"Наименование: {name}"); body_lines.append(f"Остаток: {total} шт. | Заказать: {order} шт."); body_lines.append("--------------------------------------------------")
            body_lines.append(""); body_lines.append("--"); body_lines.append("Данное письмо сформировано автоматически системой контроля смен 24/7.")
            body = "\r\n".join(body_lines) 
            subject = f"Заявка на закупку картриджей от {datetime.now().strftime('%d.%m.%Y')}"
            
            try:
                import win32com.client
                outlook = win32com.client.Dispatch("Outlook.Application")
                mail = outlook.CreateItem(0)
                mail.To = "purchase@company.com"
                mail.Subject = subject
                mail.BodyFormat = 1 # olFormatPlain
                mail.Body = body
                mail.Display(False)
                
                now_str = datetime.now().strftime('%d.%m.%Y %H:%M')
                self.state_cartridges.setdefault("last_actions", {})["outlook_user"] = self.user_name
                self.state_cartridges["last_actions"]["outlook_time"] = now_str
                if hasattr(self, 'lbl_last_outlook'): self.lbl_last_outlook.config(text=f"{self.user_name} ({now_str})")
                self.save_all_states(immediate=True)

                messagebox.showinfo("Успех", "Окно Outlook открыто с готовой заявкой.\nПроверьте данные и нажмите 'Отправить'.", parent=win)
            except Exception:
                self.root.clipboard_clear()
                self.root.clipboard_append(body)
                mailto_url = f"mailto:purchase@company.com?subject={urllib.parse.quote(subject, safe='', encoding='utf-8')}"
                webbrowser.open(mailto_url, new=1)
                
                now_str = datetime.now().strftime('%d.%m.%Y %H:%M')
                self.state_cartridges.setdefault("last_actions", {})["outlook_user"] = self.user_name
                self.state_cartridges["last_actions"]["outlook_time"] = now_str
                if hasattr(self, 'lbl_last_outlook'): self.lbl_last_outlook.config(text=f"{self.user_name} ({now_str})")
                self.save_all_states(immediate=True)

                messagebox.showinfo("Внимание", 
                    "Библиотека прямой интеграции с Outlook не найдена (возможно, ПК без Python).\n"
                    "Текст заявки УСПЕШНО СКОПИРОВАН В БУФЕР ОБМЕНА.\n\n"
                    "В открывшемся окне письма нажмите Ctrl+V, чтобы вставить текст заявки.", parent=win)
                
        def on_close():
            response = messagebox.askyesnocancel("Сохранение", "Сохранить изменения в отчете по картриджам перед закрытием?", parent=win)
            if response is None: return
            if response: save_cart_data()
            win.unbind_all("<MouseWheel>"); win.destroy()
            
        win.protocol("WM_DELETE_WINDOW", on_close)
        btn_frame = ttk.Frame(win, padding=15); btn_frame.pack(pady=10)
        ttk.Button(btn_frame, text="+ Добавить строку", command=add_row).pack(side=tk.LEFT, padx=10)
        ttk.Button(btn_frame, text="- Удалить посл. строку", command=del_row).pack(side=tk.LEFT, padx=10)
        ttk.Button(btn_frame, text="💾 Сохранить", command=save_cart_data).pack(side=tk.LEFT, padx=10)
        ttk.Button(btn_frame, text="📊 Сформировать в Excel", command=save_and_export).pack(side=tk.LEFT, padx=10)
        ttk.Button(btn_frame, text="📧 Заявка в Outlook", style='Primary.TButton', command=send_to_outlook).pack(side=tk.LEFT, padx=10)
        
    def update_current_shift_display(self):
        shift_date_str = self.get_active_shift_date_str()
        shifts = self.state_checklist.get("schedule", {}).get(shift_date_str, [])
        
        if not shifts:
            shift_name = "Смена не назначена"; color = self.theme_colors['text_light']; fg_color = self.theme_colors['text']; primary_shift = None
        else:
            short_names = [SHORT_SHIFT_NAMES.get(s, s) for s in shifts]
            shift_name = " / ".join(short_names)
            primary_shift = None
            for s in SHIFT_ORDER_24_7:
                if s in shifts: primary_shift = s; break
            if not primary_shift:
                for s in SHIFT_ORDER_2_2:
                    if s in shifts: primary_shift = s; break
            if not primary_shift: primary_shift = shifts[0]
            color = SHIFT_COLORS.get(primary_shift, self.theme_colors['blue']); fg_color = "white"
        self.shift_info_btn.config(text=shift_name, bg=color, fg=fg_color)
        self.state_checklist["current_shift"] = primary_shift if shifts else "Смена А (Alpha)"
        self.populate_names_for_current_shift()

    def open_schedule_window(self):
        if not CALENDAR_AVAILABLE: messagebox.showwarning("Внимание", "Библиотека tkcalendar не установлена."); return
        win = tk.Toplevel(self.root); win.title("График смен"); win.geometry("1000x1250"); win.configure(bg=self.theme_colors['bg']); win.transient(self.root); win.grab_set()
        main_frame = ttk.Frame(win, style='Card.TFrame', padding=15); main_frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=15)
        left_frame = ttk.Frame(main_frame, style='Card.TFrame'); left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 15))
        cal = Calendar(left_frame, selectmode='day', date_pattern='yyyy-mm-dd', background=self.theme_colors['blue'], foreground='white', bordercolor=self.theme_colors['blue'], headersbackground=self.theme_colors['blue'], headersforeground='white', normalbackground='white', weekendbackground='#F2F3F5', othermonthbackground='#E6E9EB', othermonthwebackground='#E6E9EB')
        cal.pack(fill=tk.BOTH, expand=True)
        for s_name, color in SHIFT_COLORS.items():
            cal.tag_config(s_name, background=color, foreground="white")
        right_frame = ttk.Frame(main_frame, style='Card.TFrame'); right_frame.pack(side=tk.RIGHT, fill=tk.Y)
        btn_state = tk.NORMAL if self.role == "Admin" else tk.DISABLED
        if self.role != "Admin":
            ttk.Label(right_frame, text="(Только просмотр.\nТребуются права Админа)", style='Card.TLabel', foreground=self.theme_colors['red']).pack(pady=(0, 10))
        def render_calendar_events():
            events = cal.get_calevents()
            for ev in events: cal.calevent_remove(ev)
            for date_str, shifts in self.state_checklist.get("schedule", {}).items():
                try:
                    dt = datetime.strptime(date_str, "%Y-%m-%d").date()
                    if not shifts: continue
                    primary_shift = None
                    for s in SHIFT_ORDER_24_7:
                        if s in shifts: primary_shift = s; break
                    if not primary_shift:
                        for s in SHIFT_ORDER_2_2:
                            if s in shifts: primary_shift = s; break
                    if not primary_shift: primary_shift = shifts[0]
                    short_texts = [SHORT_SHIFT_NAMES.get(s, s) for s in shifts]
                    text = " / ".join(short_texts)
                    cal.calevent_create(date=dt, text=text, tags=[primary_shift])
                except: pass
        def toggle_shift(s_name):
            selected_date = cal.get_date()
            if not selected_date: return
            shifts = self.state_checklist.get("schedule", {}).get(selected_date, [])
            if not isinstance(shifts, list): shifts = []
            if s_name in shifts: shifts.remove(s_name)
            else: shifts.append(s_name)
            if shifts: self.state_checklist["schedule"][selected_date] = shifts
            else:
                if selected_date in self.state_checklist.get("schedule", {}):
                    del self.state_checklist["schedule"][selected_date]
            self.save_all_states(); render_calendar_events(); self.update_current_shift_display()
        ttk.Label(right_frame, text="Блок 1: Назначение смен", style='Card.TLabel', font=(FONT_BOLD, 10)).pack(anchor='w', pady=(0, 5))
        for s_name, color in SHIFT_COLORS.items():
            btn = tk.Button(right_frame, text=s_name, bg=color, fg="white", font=(FONT_BOLD, 9), relief='flat', state=btn_state, command=lambda s=s_name: toggle_shift(s))
            btn.pack(fill=tk.X, pady=2, ipady=4)
        render_calendar_events()
        ttk.Separator(right_frame, orient='horizontal').pack(fill=tk.X, pady=10)
        ttk.Label(right_frame, text="Блок 2: Операции с днем", style='Card.TLabel', font=(FONT_BOLD, 10)).pack(anchor='w', pady=(0, 5))
        def clear_date():
            selected_date = cal.get_date()
            if not selected_date: return
            events = cal.get_calevents(date=datetime.strptime(selected_date, "%Y-%m-%d").date())
            for ev in events: cal.calevent_remove(ev)
            if selected_date in self.state_checklist.get("schedule", {}): del self.state_checklist["schedule"][selected_date]
            self.save_all_states(); self.update_current_shift_display()
        ttk.Button(right_frame, text="Очистить выбранный день", state=btn_state, command=clear_date).pack(fill=tk.X, pady=2, ipady=5)
        ttk.Separator(right_frame, orient='horizontal').pack(fill=tk.X, pady=10)
        ttk.Label(right_frame, text="Блок 3: Глобальные операции", style='Card.TLabel', font=(FONT_BOLD, 10)).pack(anchor='w', pady=(0, 5))
        def reset_all_schedule():
            if not messagebox.askyesno("Сброс графика", "Вы уверены, что хотите ПОЛНОСТЬЮ сбросить весь график смен?", parent=win): return
            schedule_dates = list(self.state_checklist.get("schedule", {}).keys())
            for date_str in schedule_dates:
                try:
                    dt = datetime.strptime(date_str, "%Y-%m-%d").date()
                    events = cal.get_calevents(date=dt)
                    for ev in events: cal.calevent_remove(ev)
                except: pass
            self.state_checklist["schedule"] = {}
            self.save_all_states(); self.update_current_shift_display()
            messagebox.showinfo("Сброс выполнен", "График полностью очищен.", parent=win)
        ttk.Button(right_frame, text="🗑 Сбросить весь график", state=btn_state, command=reset_all_schedule).pack(fill=tk.X, pady=2, ipady=5)
        ttk.Separator(right_frame, orient='horizontal').pack(fill=tk.X, pady=10)
        ttk.Label(right_frame, text="Блок 4: Автозаполнение", style='Card.TLabel', font=(FONT_BOLD, 10)).pack(anchor='w', pady=(0, 5))
        def auto_fill_24_7():
            selected_date_str = cal.get_date()
            if not selected_date_str: return
            start_date = datetime.strptime(selected_date_str, "%Y-%m-%d").date()
            shifts_today = self.state_checklist.get("schedule", {}).get(selected_date_str, [])
            start_shift = next((s for s in shifts_today if s in SHIFT_ORDER_24_7), SHIFT_ORDER_24_7[0])
            shift_idx = SHIFT_ORDER_24_7.index(start_shift)
            current_date = start_date; end_of_year = date(start_date.year, 12, 31)
            while current_date <= end_of_year:
                date_str = current_date.strftime("%Y-%m-%d")
                shifts = self.state_checklist.get("schedule", {}).get(date_str, [])
                if not isinstance(shifts, list): shifts = []
                shifts = [s for s in shifts if s not in SHIFT_ORDER_24_7]
                shifts.append(SHIFT_ORDER_24_7[shift_idx])
                self.state_checklist["schedule"][date_str] = shifts
                shift_idx = (shift_idx + 1) % 4
                current_date += timedelta(days=1)
            self.save_all_states(); render_calendar_events(); self.update_current_shift_display()
            messagebox.showinfo("Успех", "График 24/7 автоматически заполнен до конца года!", parent=win)
        ttk.Button(right_frame, text="Автозаполнение 24/7", style='Primary.TButton', state=btn_state, command=auto_fill_24_7).pack(fill=tk.X, pady=2, ipady=7)
        def auto_fill_2_2():
            selected_date_str = cal.get_date()
            if not selected_date_str: return
            start_date = datetime.strptime(selected_date_str, "%Y-%m-%d").date()
            shifts_today = self.state_checklist.get("schedule", {}).get(selected_date_str, [])
            start_shift = next((s for s in shifts_today if "2/2" in s), SHIFT_ORDER_2_2[0])
            shift_idx = SHIFT_ORDER_2_2.index(start_shift)
            days_in_cycle = 0; current_date = start_date; end_of_year = date(start_date.year, 12, 31)
            while current_date <= end_of_year:
                date_str = current_date.strftime("%Y-%m-%d")
                shifts = self.state_checklist.get("schedule", {}).get(date_str, [])
                if not isinstance(shifts, list): shifts = []
                shifts = [s for s in shifts if "2/2" not in s]
                shifts.append(SHIFT_ORDER_2_2[shift_idx])
                self.state_checklist["schedule"][date_str] = shifts
                days_in_cycle += 1
                if days_in_cycle == 2:
                    days_in_cycle = 0
                    shift_idx = (shift_idx + 1) % 2
                current_date += timedelta(days=1)
            self.save_all_states(); render_calendar_events(); self.update_current_shift_display()
            messagebox.showinfo("Успех", "График 2/2 автоматически заполнен до конца года!", parent=win)
        ttk.Button(right_frame, text="Автозаполнение 2/2", style='Primary.TButton', state=btn_state, command=auto_fill_2_2).pack(fill=tk.X, pady=2, ipady=7)
        def auto_fill_5_2():
            selected_date_str = cal.get_date()
            if not selected_date_str: return
            start_date = datetime.strptime(selected_date_str, "%Y-%m-%d").date()
            current_date = start_date; end_of_year = date(start_date.year, 12, 31)
            s_name = "Смена 5/2 (08:00-17:00)"
            while current_date <= end_of_year:
                if current_date.weekday() < 5:
                    date_str = current_date.strftime("%Y-%m-%d")
                    shifts = self.state_checklist.get("schedule", {}).get(date_str, [])
                    if not isinstance(shifts, list): shifts = []
                    if s_name not in shifts:
                        shifts.append(s_name)
                        self.state_checklist["schedule"][date_str] = shifts
                current_date += timedelta(days=1)
            self.save_all_states(); render_calendar_events(); self.update_current_shift_display()
            messagebox.showinfo("Успех", "График 5/2 автоматически заполнен с Пн по Пт до конца года!", parent=win)
        ttk.Button(right_frame, text="Автозаполнение 5/2", style='Primary.TButton', state=btn_state, command=auto_fill_5_2).pack(fill=tk.X, pady=2, ipady=7)
        ttk.Button(right_frame, text="Закрыть", command=lambda: [self.update_current_shift_display(), win.destroy()]).pack(fill=tk.X, pady=(20, 5), ipady=5, side=tk.BOTTOM)

    def quick_routine(self):
        for task_data_list in CHECKLIST_DATA.values():
            for task_text, role, needs_link in task_data_list:
                if not needs_link and task_text in self.check_vars:
                    self.check_vars[task_text].set(1)
                    self.state_checklist[task_text] = 1
        self.save_all_states()
        self.update_progress()

    def set_time(self, time_type):
        now_str = datetime.now().strftime("%d.%m.%Y %H:%M")
        if time_type == "start": self.state_checklist["start_time"] = now_str; self.start_time_lbl.config(text=now_str)
        else: self.state_checklist["end_time"] = now_str; self.end_time_lbl.config(text=now_str)
        self.save_all_states()

    def update_progress(self):
        total_tasks = len(self.check_vars)
        if total_tasks == 0: self.progress_label.config(text="0/0 (0%)"); return
        done_tasks = sum(1 for var in self.check_vars.values() if var.get() == 1)
        percent = int((done_tasks / total_tasks) * 100)
        self.progress_var.set(percent)
        self.progress_label.config(text=f"{done_tasks}/{total_tasks} ({percent}%)")

    def open_personnel_window(self):
        win = tk.Toplevel(self.root); win.title("Персонал смен"); win.geometry("450x600"); win.configure(bg=self.theme_colors['bg']); win.transient(self.root); win.grab_set()
        header = ttk.Frame(win, style='Card.TFrame', padding=(15, 10)); header.pack(fill=tk.X, padx=15, pady=15)
        ttk.Label(header, text="👥 Введите ФИО сотрудников для каждой смены", style='Card.TLabel', font=(FONT_BOLD, 11)).pack()
        container = ttk.Frame(win); container.pack(fill=tk.BOTH, expand=True, padx=15, pady=(0, 15))
        canvas = tk.Canvas(container, bg=self.theme_colors['bg'], highlightthickness=0)
        scrollbar = ttk.Scrollbar(container, orient="vertical", command=canvas.yview)
        main_frame = ttk.Frame(canvas)
        main_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=main_frame, anchor="nw"); canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True); scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        def _on_mousewheel(event): canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        win.bind_all("<MouseWheel>", _on_mousewheel)
        entries = {}
        for i, shift_name in enumerate(ALL_SHIFTS):
            shift_frame = ttk.Frame(main_frame, style='Card.TFrame', padding=15); shift_frame.pack(fill=tk.X, pady=5)
            ttk.Label(shift_frame, text=shift_name, style='Card.TLabel', font=(FONT_BOLD, 10)).grid(row=0, column=0, columnspan=2, pady=(0, 10), sticky='w')
            ttk.Label(shift_frame, text="Специалист ТП 1:", style='Card.TLabel').grid(row=1, column=0, padx=5, pady=5, sticky='w')
            spec1_var = tk.StringVar(); spec1_entry = CopyPasteEntry(shift_frame, textvariable=spec1_var, width=30); spec1_entry.grid(row=1, column=1, padx=5, pady=5)
            spec1_var.set(self.state_personnel.get("shifts", {}).get(shift_name, {}).get("spec1_name", "")); entries[(shift_name, "spec1")] = spec1_var
            ttk.Label(shift_frame, text="Специалист ТП 2:", style='Card.TLabel').grid(row=2, column=0, padx=5, pady=5, sticky='w')
            spec2_var = tk.StringVar(); spec2_entry = CopyPasteEntry(shift_frame, textvariable=spec2_var, width=30); spec2_entry.grid(row=2, column=1, padx=5, pady=5)
            spec2_var.set(self.state_personnel.get("shifts", {}).get(shift_name, {}).get("spec2_name", "")); entries[(shift_name, "spec2")] = spec2_var
        def on_personnel_close():
            if messagebox.askyesno("Сохранение", "Сохранить изменения в персонале перед закрытием?", parent=win):
                if "shifts" not in self.state_personnel: self.state_personnel["shifts"] = {}
                for shift_name in ALL_SHIFTS: 
                    self.state_personnel["shifts"][shift_name] = {
                        "spec1_name": entries[(shift_name, "spec1")].get(), 
                        "spec2_name": entries[(shift_name, "spec2")].get()
                    }
                self.save_all_states()
                self.populate_names_for_current_shift()
            win.unbind_all("<MouseWheel>"); win.destroy()
        win.protocol("WM_DELETE_WINDOW", on_personnel_close)
        btn_frame = ttk.Frame(win, padding=15); btn_frame.pack(pady=10)
        ttk.Button(btn_frame, text="💾 Сохранить и закрыть", style='Primary.TButton', command=on_personnel_close).pack()

    def populate_names_for_current_shift(self):
        current_shift = self.state_checklist.get("current_shift", "Смена А (Alpha)")
        shift_data = self.state_personnel.get("shifts", {}).get(current_shift, {})
        self.lead_label.config(text=shift_data.get("spec1_name", "Не указан")); self.eng_label.config(text=shift_data.get("spec2_name", "Не указан"))

    def render_checklist(self):
        for widget in self.scrollable_frame.winfo_children(): widget.destroy()
        self.check_vars.clear(); self.link_buttons.clear()
        for block_name, tasks in CHECKLIST_DATA.items():
            block_frame = ttk.Frame(self.scrollable_frame, style='Card.TFrame', padding=15)
            block_frame.pack(fill=tk.X, expand=True, padx=5, pady=8)
            ttk.Label(block_frame, text=block_name, style='Card.TLabel', font=(FONT_BOLD, 11)).pack(anchor='w', pady=(0, 10))
            for idx, task_data in enumerate(tasks):
                task_text, role, needs_link = task_data
                row_style = 'Card.TFrame' if idx % 2 == 0 else 'Alt.TFrame'
                lbl_style = 'Card.TLabel' if idx % 2 == 0 else 'Alt.TLabel'
                cb_style = 'TCheckbutton' if idx % 2 == 0 else 'Alt.TCheckbutton'
                row_frame = ttk.Frame(block_frame, style=row_style); row_frame.pack(fill=tk.X, pady=1, ipadx=2, ipady=2)
                row_frame.grid_columnconfigure(0, weight=0, minsize=150) 
                row_frame.grid_columnconfigure(1, weight=0)              
                row_frame.grid_columnconfigure(2, weight=1)              
                row_frame.grid_columnconfigure(3, weight=0, minsize=130) 
                is_checked = self.state_checklist.get(task_text, 0)
                var = tk.IntVar(value=is_checked)
                self.check_vars[task_text] = var
                role_color = self.theme_colors['blue'] if "Специалист" in role else self.theme_colors['text_light']
                ttk.Label(row_frame, text=f"[{role}]", style=lbl_style, foreground=role_color, font=(FONT_MAIN, 9), width=18, anchor='w').grid(row=0, column=0, padx=10, sticky='w')
                if needs_link == "warehouse":
                    ttk.Label(row_frame, text="", style=lbl_style).grid(row=0, column=1, padx=(0, 10), sticky='w')
                    ttk.Label(row_frame, text=task_text, style=lbl_style, anchor='w').grid(row=0, column=2, padx=5, sticky='ew')
                    ttk.Label(row_frame, text="", style=lbl_style).grid(row=0, column=3, padx=10, sticky='e')
                elif needs_link:
                    cb = ttk.Checkbutton(row_frame, variable=var, style=cb_style, command=lambda t=task_text, v=var: self.on_checkbox_toggle(t, v))
                    cb.grid(row=0, column=1, padx=(0, 10), sticky='w')
                    ttk.Label(row_frame, text=task_text, style=lbl_style, anchor='w').grid(row=0, column=2, padx=5, sticky='ew')
                    links_list = self.state_checklist.get("links", {}).get(task_text, [])
                    if isinstance(links_list, str): links_list = [links_list] if links_list else []
                    count = len(links_list)
                    max_links = 40 if task_text in ["Проверка Jira (Service Desk)", "Финальная проверка очереди Jira", "Выполненные заявки Jira, TSAlert (финальная проверка)"] else 20
                    btn = ttk.Button(row_frame, text=f"🔗 Заявки ({count})", command=lambda t=task_text, m=max_links: self.open_link_window(t, m))
                    btn.grid(row=0, column=3, padx=10, sticky='e'); self.link_buttons[task_text] = btn
                else:
                    cb = ttk.Checkbutton(row_frame, variable=var, style=cb_style, command=lambda t=task_text, v=var: self.on_checkbox_toggle(t, v))
                    cb.grid(row=0, column=1, padx=(0, 10), sticky='w')
                    ttk.Label(row_frame, text=task_text, style=lbl_style, anchor='w').grid(row=0, column=2, padx=5, sticky='ew')
                    ttk.Label(row_frame, text="", style=lbl_style).grid(row=0, column=3, padx=10, sticky='e')
        self.update_progress()

    def on_checkbox_toggle(self, task_text, var):
        self.state_checklist[task_text] = var.get()
        self.save_all_states()
        self.update_progress()

    def open_link_window(self, task_text, max_links=20):
        win = tk.Toplevel(self.root)
        win.title(f"Ссылки и комментарии (до {max_links})")
        win.geometry("1000x750")
        win.configure(bg=self.theme_colors['bg'])
        win.transient(self.root)
        win.grab_set()
        
        header = ttk.Frame(win, style='Card.TFrame', padding=(15, 10))
        header.pack(fill=tk.X, padx=15, pady=15)
        ttk.Label(header, text=f"🔗 Задача: {task_text}", style='Card.TLabel', font=(FONT_BOLD, 11)).pack(anchor='w')
        ttk.Label(header, text=f"Введите до {max_links} ссылок и комментариев. Подсказка: Ctrl+ЛКМ или ПКМ -> Открыть ссылку", style='Card.TLabel', foreground=self.theme_colors['text_light']).pack(anchor='w', pady=(5,0))
        
        form_container = ttk.Frame(win, style='Card.TFrame', padding=15)
        form_container.pack(fill=tk.BOTH, expand=True, padx=15, pady=5)
        canvas = tk.Canvas(form_container, bg=self.theme_colors['bg'], highlightthickness=0)
        scrollbar = ttk.Scrollbar(form_container, orient="vertical", command=canvas.yview)
        form_frame = ttk.Frame(canvas, style='Card.TFrame')
        form_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=form_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        win.bind_all("<MouseWheel>", _on_mousewheel)
        
        current_links = self.state_checklist.get("links", {}).get(task_text, [])
        if not isinstance(current_links, list): current_links = []
        
        entry_vars = []
        entry_list = []
        comment_vars = []
        comment_list = []
        row_statuses = []
        self.last_focused_entry_idx = None
        
        header_grid = ttk.Frame(form_frame, style='Card.TFrame')
        header_grid.pack(fill=tk.X, pady=(0, 10))
        ttk.Label(header_grid, text="№", style='Card.TLabel', width=3).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Label(header_grid, text="Ссылка на заявку", style='Card.TLabel', font=(FONT_BOLD, 10)).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        ttk.Label(header_grid, text="Комментарий", style='Card.TLabel', font=(FONT_BOLD, 10)).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        
        for i in range(max_links):
            cell_frame = ttk.Frame(form_frame, style='Card.TFrame')
            cell_frame.pack(fill=tk.X, pady=2)
            
            ttk.Label(cell_frame, text=f"{i+1}.", style='Card.TLabel', width=3).pack(side=tk.LEFT, padx=(0, 5))
            
            url, status, comment = "", "new", ""
            if i < len(current_links):
                item = current_links[i]
                if isinstance(item, dict):
                    url = item.get("url", "")
                    status = item.get("status", "new")
                    comment = item.get("comment", "")
                elif isinstance(item, str):
                    url = item
                    
            url_var = tk.StringVar(value=url)
            url_entry = CopyPasteEntry(cell_frame, textvariable=url_var, width=50)
            url_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
            entry_vars.append(url_var)
            entry_list.append(url_entry)
            
            comment_var = tk.StringVar(value=comment)
            comment_entry = CopyPasteEntry(cell_frame, textvariable=comment_var, width=50)
            comment_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
            comment_vars.append(comment_var)
            comment_list.append(comment_entry)
            
            row_statuses.append(status)
            
            if status == "done": url_entry.config(style='Done.TEntry')
            elif status in ["in_progress", "postponed"]: url_entry.config(style='Proc.TEntry')
            
            def on_focus(e, idx=i):
                for ent in entry_list:
                    if ent.cget('style') not in ['Done.TEntry', 'Proc.TEntry']: ent.config(style='TEntry')
                if row_statuses[idx] == "new": entry_list[idx].config(style='Sel.TEntry')
                self.last_focused_entry_idx = idx
                
            url_entry.bind("<FocusIn>", on_focus)
            url_entry.bind("<Up>", lambda e, idx=i: entry_list[idx-1].focus_set() if idx > 0 else None)
            url_entry.bind("<Down>", lambda e, idx=i: entry_list[idx+1].focus_set() if idx < len(entry_list)-1 else None)

        def sync_current_links_to_state():
            links_data = []
            for i, v in enumerate(entry_vars):
                url_val = v.get().strip()
                comm_val = comment_vars[i].get().strip()
                if url_val:
                    links_data.append({"url": url_val, "status": row_statuses[i], "comment": comm_val})
            self.state_checklist["links"][task_text] = links_data
            if task_text in self.link_buttons:
                self.link_buttons[task_text].config(text=f"🔗 Заявки ({len(links_data)})")
            self.save_all_states()

        def save_links():
            sync_current_links_to_state()
            self.render_checklist()
            win.unbind_all("<MouseWheel>")
            win.destroy()
            
        def apply_status(target_task, status_name):
            idx = self.last_focused_entry_idx
            if idx is None:
                messagebox.showwarning("Внимание", "Выберите строку с ссылкой (кликните по ней).", parent=win)
                return
                
            link = entry_list[idx].get().strip()
            comment = comment_list[idx].get().strip()
            
            if not link:
                messagebox.showwarning("Внимание", "Выбранная строка пуста.", parent=win)
                return

            sync_current_links_to_state()
                
            current_target_links = self.state_checklist.get("links", {}).get(target_task, [])
            if not isinstance(current_target_links, list): current_target_links = []
            
            link_exists = False
            for item in current_target_links:
                if isinstance(item, dict) and item.get("url") == link:
                    item["status"] = status_name
                    if comment:
                        if item.get("comment"):
                            item["comment"] += f" | {comment}"
                        else:
                            item["comment"] = comment
                    link_exists = True
                    break
                    
            if not link_exists:
                current_target_links.append({"url": link, "status": status_name, "comment": comment})
                
            self.state_checklist["links"][target_task] = current_target_links
            
            if task_text != target_task:
                current_task_links = self.state_checklist.get("links", {}).get(task_text, [])
                if not isinstance(current_task_links, list): current_task_links = []
                self.state_checklist["links"][task_text] = [item for item in current_task_links if not (isinstance(item, dict) and item.get("url") == link)]
                
            try:
                cursor = self.db.conn.cursor()
                current_shift_name = self.state_checklist.get("current_shift", "Н/Д")
                if status_name == "in_progress":
                    display, _ = extract_ticket_id_and_url(link)
                    cursor.execute("INSERT OR REPLACE INTO ticket_stats (url, display_id, start_time, end_time, duration_minutes, shift_name) VALUES (?, ?, ?, NULL, 0, ?)",
                                   (link, display, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), current_shift_name))
                elif status_name == "done":
                    cursor.execute("SELECT start_time FROM ticket_stats WHERE url=?", (link,))
                    row = cursor.fetchone()
                    if row and row["start_time"]:
                        start_dt = datetime.strptime(row["start_time"], "%Y-%m-%d %H:%M:%S")
                        end_dt = datetime.now()
                        duration = int((end_dt - start_dt).total_seconds() / 60)
                        cursor.execute("UPDATE ticket_stats SET end_time=?, duration_minutes=? WHERE url=?",
                                       (end_dt.strftime("%Y-%m-%d %H:%M:%S"), duration, link))
                self.db.conn.commit()
            except Exception as e:
                logging.error(f"Ошибка трекинга времени: {e}")
                
            self.save_all_states()
            
            entry_list[idx].delete(0, tk.END)
            entry_list[idx].config(style='TEntry')
            comment_list[idx].delete(0, tk.END)
            row_statuses[idx] = "new"
            
            if target_task in self.link_buttons:
                self.link_buttons[target_task].config(text=f"🔗 Заявки ({len(self.state_checklist['links'][target_task])})")
            if task_text in self.link_buttons:
                self.link_buttons[task_text].config(text=f"🔗 Заявки ({len(self.state_checklist['links'][task_text])})")
                
            if idx < len(entry_list) - 1:
                entry_list[idx+1].focus_set()

        def on_close_link():
            if messagebox.askyesno("Сохранение", "Сохранить изменения перед закрытием?", parent=win):
                save_links()
            else:
                win.unbind_all("<MouseWheel>")
                win.destroy()
                
        btn_frame = ttk.Frame(win, padding=15)
        btn_frame.pack(pady=10)
        ttk.Label(btn_frame, text="Действия с выбранной строкой:", style='Card.TLabel', font=(FONT_BOLD, 10)).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="⏳ В работе", command=lambda: apply_status(TARGET_IN_PROGRESS, "in_progress")).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="⏸ Отложена", command=lambda: apply_status(TARGET_IN_PROGRESS, "postponed")).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="✅ Выполнено", command=lambda: apply_status(TARGET_DONE, "done")).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="💾 Сохранить и закрыть", style='Primary.TButton', command=save_links).pack(side=tk.LEFT, padx=15)
        
        win.protocol("WM_DELETE_WINDOW", on_close_link)

    def reset_checklist(self):
        if self.role != "Admin":
            messagebox.showwarning("Отказано в доступе", "У вас нет прав для выполнения этой операции.")
            return
        if messagebox.askyesno("Сброс", "Вы уверены, что хотите снять все галочки, очистить ссылки, комментарии и сбросить время?"):
            for task_text, var in self.check_vars.items():
                var.set(0)
                self.state_checklist[task_text] = 0
            self.state_checklist["links"] = {}; self.state_checklist["comments"] = ""; self.state_checklist["start_time"] = ""; self.state_checklist["end_time"] = ""
            self.comm_text.delete("1.0", tk.END)
            self.start_time_lbl.config(text="Не зафиксировано"); self.end_time_lbl.config(text="Не зафиксировано")
            for task_text, btn in self.link_buttons.items(): btn.config(text="🔗 Заявки (0)")
            self.save_all_states(immediate=True); self.update_progress()

    def open_analytics_window(self):
        win = tk.Toplevel(self.root); win.title("Аналитика и эффективность"); win.geometry("1000x750"); win.configure(bg=self.theme_colors['bg']); win.transient(self.root); win.grab_set()
        header = ttk.Frame(win, style='Card.TFrame', padding=(15, 10)); header.pack(fill=tk.X, padx=15, pady=15)
        ttk.Label(header, text="📊 Аналитика смен", style='Card.TLabel', font=(FONT_BOLD, 14)).pack(anchor='w')
        try:
            cursor = self.db.conn.cursor()
            cursor.execute("SELECT substr(date, 1, 10) as day, SUM(closed_tickets) as t FROM shift_stats GROUP BY day ORDER BY day DESC LIMIT 30")
            rows = cursor.fetchall()
            dates = [r["day"] for r in rows][::-1] 
            tickets = [r["t"] or 0 for r in rows][::-1]
            
            cursor.execute("SELECT display_id, duration_minutes FROM ticket_stats WHERE duration_minutes > 0 ORDER BY duration_minutes DESC LIMIT 5")
            rows = cursor.fetchall()
            top_ids = [r["display_id"] or "N/A" for r in rows]
            top_times = [r["duration_minutes"] or 0 for r in rows]
            
            cursor.execute("SELECT shift_name, AVG(readiness) as avg_r FROM shift_stats GROUP BY shift_name")
            rows = cursor.fetchall()
            shifts = [r["shift_name"] or "N/A" for r in rows]
            avg_readiness = [r["avg_r"] or 0 for r in rows]
            
            if self.current_theme == 'dark':
                plt.rcParams.update({
                    "figure.facecolor": "#2B2B2B", "axes.facecolor": "#1E1E1E",
                    "axes.labelcolor": "#FFFFFF", "xtick.color": "#FFFFFF",
                    "ytick.color": "#FFFFFF", "text.color": "#FFFFFF",
                    "axes.edgecolor": "#444444"
                })
            else:
                plt.rcParams.update({
                    "figure.facecolor": "#FFFFFF", "axes.facecolor": "#FFFFFF",
                    "axes.labelcolor": "#000000", "xtick.color": "#000000",
                    "ytick.color": "#000000", "text.color": "#000000",
                    "axes.edgecolor": "#E6E9EB"
                })
            fig, axes = plt.subplots(3, 1, figsize=(10, 8), tight_layout=True)
            if dates:
                axes[0].bar(dates, tickets, color=self.theme_colors['blue'])
                axes[0].set_title('Количество закрытых заявок (за последние 30 дней)', fontsize=11)
                axes[0].set_ylabel('Заявки (шт)'); axes[0].set_xticks(range(len(dates)))
                axes[0].tick_params(axis='x', rotation=45, labelsize=8)
            else:
                axes[0].text(0.5, 0.5, "Нет данных по заявкам", ha='center', va='center')
                axes[0].set_title('Количество закрытых заявок')
            if top_ids:
                axes[1].barh(top_ids, top_times, color=self.theme_colors['red'])
                axes[1].set_title('Топ-5 самых долгих заявок (в минутах)', fontsize=11)
                axes[1].set_xlabel('Время решения (мин)'); axes[1].invert_yaxis()
            else:
                axes[1].text(0.5, 0.5, "Нет данных по времени заявок", ha='center', va='center')
                axes[1].set_title('Топ-5 самых долгих заявок')
            if shifts:
                axes[2].bar(shifts, avg_readiness, color=self.theme_colors['green'])
                axes[2].set_title('Средний процент готовности смены к 08:00', fontsize=11)
                axes[2].set_ylabel('Готовность %'); axes[2].set_ylim(0, 100)
            else:
                axes[2].text(0.5, 0.5, "Нет данных по готовности", ha='center', va='center')
                axes[2].set_title('Средний процент готовности')
            
            canvas = FigureCanvasTkAgg(fig, master=win)
            canvas.draw()
            canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True, padx=15, pady=15)
        except Exception as e:
            logging.error(f"Ошибка открытия аналитики: {e}")
            messagebox.showerror("Ошибка", f"Не удалось построить графики:\n{str(e)}", parent=win)
            
        def on_analytics_close():
            plt.close('all')
            try:
                canvas.get_tk_widget().destroy()
            except:
                pass
            win.destroy()
        win.protocol("WM_DELETE_WINDOW", on_analytics_close)

    def export_to_excel(self, is_draft=False):
        if not EXCEL_AVAILABLE: return True
        try:
            wb = Workbook(); ws = wb.active; ws.title = "Отчет по смене"
            header_font = Font(bold=True, color="FFFFFF", size=12, name='Calibri')
            header_fill = PatternFill(start_color="005BFF", end_color="005BFF", fill_type="solid")
            center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
            left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
            top_left_align = Alignment(horizontal="left", vertical="top", wrap_text=True)
            bottom_center_align = Alignment(horizontal="center", vertical="bottom", wrap_text=True)
            thin_border = Border(left=Side(style='thin', color="D9D9D9"), right=Side(style='thin', color="D9D9D9"), top=Side(style='thin', color="D9D9D9"), bottom=Side(style='thin', color="D9D9D9"))
            link_font = Font(color="005BFF", underline="single", name='Calibri')
            ws.merge_cells('A1:H1'); ws['A1'] = f"Отчет по смене: {self.state_checklist.get('current_shift', 'Н/Д')}"; ws['A1'].font = Font(bold=True, size=14, name='Calibri', color="001A34"); ws['A1'].alignment = center_align
            ws.merge_cells('A2:H2'); ws['A2'] = f"Дата формирования: {datetime.now().strftime('%d.%m.%Y %H:%M')} | Оператор программы: {self.user_name}"; ws['A2'].font = Font(size=10, name='Calibri', color="707E8C"); ws['A2'].alignment = center_align
            ws.merge_cells('A3:B3'); ws['A3'] = f"Начало смены: {self.state_checklist.get('start_time', 'Н/Д')}"; ws['A3'].font = Font(bold=True, name='Calibri', color="001A34")
            ws.merge_cells('C3:D3'); ws['C3'] = f"Конец смены: {self.state_checklist.get('end_time', 'Н/Д')}"; ws['C3'].font = Font(bold=True, name='Calibri', color="001A34")
            ws.merge_cells('E3:H3'); ws['E3'] = f"Готовность: {int(self.progress_var.get() or 0)}%"; ws['E3'].font = Font(bold=True, name='Calibri', color="00A046" if (self.progress_var.get() or 0) == 100 else "FF3D3D")
            headers = ["Блок / Время", "Задача", "Ответственный", "Статус", "Номера заявок", "Статус заявки", "Подпись Специалиста ТП 1", "Подпись Специалиста ТП 2"]
            for col_num, header in enumerate(headers, 1):
                cell = ws.cell(row=5, column=col_num, value=header); cell.font = header_font; cell.fill = header_fill; cell.alignment = center_align; cell.border = thin_border
            row_num = 6; first_data_row = 6; status_map = {"new": "Новая", "in_progress": "В работе", "postponed": "Отложена", "done": "Выполнено"}
            for block_name, tasks in CHECKLIST_DATA.items():
                for task_data in tasks:
                    task_text, role, needs_link = task_data
                    status = "✔ Выполнено" if self.check_vars[task_text].get() == 1 else "✘ Не выполнено"
                    if needs_link is True:
                        raw_links = self.state_checklist.get("links", {}).get(task_text, []); tickets_info = []
                        for item in raw_links:
                            if isinstance(item, dict):
                                url = item.get("url", "").strip()
                                if url:
                                    display, _ = extract_ticket_id_and_url(url); s_code = item.get("status", "new")
                                    comment = item.get("comment", "").strip()
                                    s_text = status_map.get(s_code, "Новая")
                                    if comment:
                                        s_text = f"{s_text} | {comment}"
                                    tickets_info.append((display, url, s_text, s_code))
                        if not tickets_info: tickets_info = [("-", "", "-", "none")]
                    else: tickets_info = [("-", "", "-", "none")]
                    start_row = row_num
                    for i, (display, url, s_text, s_code) in enumerate(tickets_info):
                        c1 = ws.cell(row=row_num, column=1, value=block_name if i == 0 else ""); c2 = ws.cell(row=row_num, column=2, value=task_text if i == 0 else "")
                        c3 = ws.cell(row=row_num, column=3, value=role if i == 0 else ""); c4 = ws.cell(row=row_num, column=4, value=status if i == 0 else "")
                        c5 = ws.cell(row=row_num, column=5, value=display); c6 = ws.cell(row=row_num, column=6, value=s_text)
                        for c in (c1, c2, c3, c4, c5, c6): c.border = thin_border
                        c1.alignment = top_left_align; c2.alignment = top_left_align; c3.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
                        c4.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True); c5.alignment = left_align; c6.alignment = center_align
                        if i == 0:
                            if self.check_vars[task_text].get() == 1: c4.fill = PatternFill(start_color="E6F4EA", end_color="E6F4EA", fill_type="solid"); c4.font = Font(color="00A046", name='Calibri')
                            else: c4.fill = PatternFill(start_color="FFEBEE", end_color="FFEBEE", fill_type="solid"); c4.font = Font(color="FF3D3D", name='Calibri')
                        if display != "-": c5.hyperlink = url; c5.font = link_font
                        else: c5.font = Font(color="707E8C", name='Calibri')
                        if s_code == "done": c6.fill = PatternFill(start_color="E6F4EA", end_color="E6F4EA", fill_type="solid"); c6.font = Font(color="00A046", name='Calibri', bold=True)
                        elif s_code in ["in_progress", "postponed"]: c6.fill = PatternFill(start_color="FFF3E0", end_color="FFF3E0", fill_type="solid"); c6.font = Font(color="E65100", name='Calibri', bold=True)
                        elif s_code == "new": c6.fill = PatternFill(start_color="F2F3F5", end_color="F2F3F5", fill_type="solid"); c6.font = Font(color="001A34", name='Calibri', bold=True)
                        else: c6.font = Font(color="707E8C", name='Calibri')
                        row_num += 1
                    end_row = row_num - 1
                    if end_row > start_row:
                        for col in range(1, 5): ws.merge_cells(start_row=start_row, start_column=col, end_row=end_row, end_column=col)
            last_data_row = row_num - 1; current_shift = self.state_checklist.get("current_shift", "Смена А (Alpha)")
            shift_data = self.state_personnel.get("shifts", {}).get(current_shift, {}); spec1_name, spec2_name = shift_data.get("spec1_name", ""), shift_data.get("spec2_name", "")
            if last_data_row >= first_data_row:
                ws.merge_cells(start_row=first_data_row, start_column=7, end_row=last_data_row, end_column=7)
                lead_cell = ws.cell(row=first_data_row, column=7); lead_cell.value = f"{spec1_name}\n\n____________________" if spec1_name else "____________________"
                lead_cell.alignment = bottom_center_align; lead_cell.border = thin_border
                ws.merge_cells(start_row=first_data_row, start_column=8, end_row=last_data_row, end_column=8)
                eng_cell = ws.cell(row=first_data_row, column=8); eng_cell.value = f"{spec2_name}\n\n____________________" if spec2_name else "____________________"
                eng_cell.alignment = bottom_center_align; eng_cell.border = thin_border
            for row in ws.iter_rows(min_row=first_data_row, max_row=last_data_row, min_col=7, max_col=8):
                for cell in row: cell.border = thin_border
            comm_row = last_data_row + 2
            ws.merge_cells(start_row=comm_row, start_column=1, end_row=comm_row, end_column=8)
            comm_header = ws.cell(row=comm_row, column=1, value="Комментарии по смене / Передача проблем:"); comm_header.fill = header_fill; comm_header.font = header_font; comm_header.alignment = center_align
            ws.merge_cells(start_row=comm_row+1, start_column=1, end_row=comm_row+3, end_column=8)
            comm_cell = ws.cell(row=comm_row+1, column=1, value=self.state_checklist.get("comments", "Нет комментариев")); comm_cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True); comm_cell.border = thin_border
            cart_start_row = comm_row + 5
            ws.merge_cells(start_row=cart_start_row, start_column=1, end_row=cart_start_row, end_column=8)
            cart_header = ws.cell(row=cart_start_row, column=1, value="Отчет по картриджам на смене:"); cart_header.fill = header_fill; cart_header.font = header_font; cart_header.alignment = center_align
            cart_headers = ["Название картриджа", "Остатки (Произв.)", "Остатки (Офис)", "Общие остатки", "Заказать (шт)"]
            for col_num, h in enumerate(cart_headers, 1):
                cell = ws.cell(row=cart_start_row+1, column=col_num, value=h); cell.font = header_font; cell.fill = header_fill; cell.alignment = center_align; cell.border = thin_border
            cart_data = self.state_cartridges.get("cartridge_data", []); r_num = cart_start_row + 2
            for item in cart_data:
                p, o, ord_q = int(item.get("prod", 0)), int(item.get("office", 0)), int(item.get("order", 0)); total = p + o
                c1 = ws.cell(row=r_num, column=1, value=item.get("name", "")); c2 = ws.cell(row=r_num, column=2, value=p); c3 = ws.cell(row=r_num, column=3, value=o)
                c4 = ws.cell(row=r_num, column=4, value=total); c5 = ws.cell(row=r_num, column=5, value=ord_q)
                for c in (c1, c2, c3, c4, c5): c.border = thin_border
                c1.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                c2.alignment = center_align; c3.alignment = center_align; c4.alignment = center_align; c5.alignment = center_align
                r_num += 1
            
            wh_start_row = r_num + 2
            ws.merge_cells(start_row=wh_start_row, start_column=1, end_row=wh_start_row, end_column=8)
            wh_header = ws.cell(row=wh_start_row, column=1, value="Склад: Оперативный резерв и Расходники:")
            wh_header.fill = header_fill; wh_header.font = header_font; wh_header.alignment = center_align
            
            wh_r = wh_start_row + 1
            ws.merge_cells(start_row=wh_r, start_column=1, end_row=wh_r, end_column=8)
            ws.cell(row=wh_r, column=1, value="Оперативный резерв:").font = Font(bold=True, name='Calibri', color="001A34")
            wh_r += 1
            res_headers = ["Наименование", "Vendor/Model", "Инвентарный номер"]
            for col_num, h in enumerate(res_headers, 1):
                cell = ws.cell(row=wh_r, column=col_num, value=h); cell.font = header_font; cell.fill = header_fill; cell.alignment = center_align; cell.border = thin_border
            wh_r += 1
            wh_data = self.state_checklist.get("warehouse", {"reserve": [], "consumables": []})
            for item in wh_data.get("reserve", []):
                name = item.get("name", "")
                if not name and not item.get("vendor", "") and not item.get("inv_num", ""): continue
                c1 = ws.cell(row=wh_r, column=1, value=name); c2 = ws.cell(row=wh_r, column=2, value=item.get("vendor", "")); c3 = ws.cell(row=wh_r, column=3, value=item.get("inv_num", ""))
                for c in (c1, c2, c3): c.border = thin_border
                c1.alignment = left_align; c2.alignment = left_align; c3.alignment = left_align
                wh_r += 1
                
            wh_r += 1
            ws.merge_cells(start_row=wh_r, start_column=1, end_row=wh_r, end_column=8)
            ws.cell(row=wh_r, column=1, value="Расходники:").font = Font(bold=True, name='Calibri', color="001A34")
            wh_r += 1
            cons_headers = ["Наименование", "Кол-во"]
            for col_num, h in enumerate(cons_headers, 1):
                cell = ws.cell(row=wh_r, column=col_num, value=h); cell.font = header_font; cell.fill = header_fill; cell.alignment = center_align; cell.border = thin_border
            wh_r += 1
            for item in wh_data.get("consumables", []):
                name = item.get("name", "")
                if not name and not item.get("qty", ""): continue
                c1 = ws.cell(row=wh_r, column=1, value=name); c2 = ws.cell(row=wh_r, column=2, value=item.get("qty", ""))
                for c in (c1, c2): c.border = thin_border
                c1.alignment = left_align; c2.alignment = center_align
                wh_r += 1

            ws.column_dimensions['A'].width = 30; ws.column_dimensions['B'].width = 45; ws.column_dimensions['C'].width = 20
            ws.column_dimensions['D'].width = 15; ws.column_dimensions['E'].width = 20; ws.column_dimensions['F'].width = 15
            ws.column_dimensions['G'].width = 25; ws.column_dimensions['H'].width = 25
            file_name = f"ЧЕРНОВИК_смена_{datetime.now().strftime('%Y-%m-%d_%H-%M')}.xlsx" if is_draft else f"Отчет_смены_{datetime.now().strftime('%Y-%m-%d_%H-%M')}.xlsx"
            wb.save(os.path.join(APP_DIR, file_name))
            if not is_draft:
                self.append_to_master_log(current_shift, spec1_name, spec2_name)
                messagebox.showinfo("Успех", f"Excel-отчет успешно сохранен!\nФайл: {file_name}\n\nДанные также добавлены в 'Общий_журнал_смен.xlsx'.")
            return True
        except Exception as e:
            logging.error(f"Ошибка экспорта в Excel: {e}")
            if not is_draft: messagebox.showerror("Ошибка Excel", f"Не удалось создать Excel файл:\n{str(e)}")
            return False

    def append_to_master_log(self, shift_name, spec1_name, spec2_name):
        try:
            if os.path.exists(LOG_FILE): wb_log = load_workbook(LOG_FILE); ws_log = wb_log.active
            else:
                wb_log = Workbook(); ws_log = wb_log.active; ws_log.title = "Журнал"
                headers = ["Дата отчета", "Смена", "Специалист ТП 1", "Специалист ТП 2", "Оператор программы", "Начало", "Конец", "Готовность %", "Комментарии"]
                ws_log.append(headers)
                for cell in ws_log[1]: cell.font = Font(bold=True, color="FFFFFF", name='Calibri'); cell.fill = PatternFill(start_color="005BFF", end_color="005BFF", fill_type="solid")
            row_data = [datetime.now().strftime("%Y-%m-%d %H:%M"), shift_name, spec1_name, spec2_name, self.user_name, self.state_checklist.get("start_time", ""), self.state_checklist.get("end_time", ""), f"{int(self.progress_var.get() or 0)}%", self.state_checklist.get("comments", "")]
            ws_log.append(row_data); wb_log.save(LOG_FILE)
        except Exception as e: logging.error(f"Ошибка записи в журнал: {e}")

    def save_and_exit(self):
        self.save_all_states(immediate=True)
        try:
            closed_tickets = 0
            for task, links in self.state_checklist.get("links", {}).items():
                for l in links:
                    if isinstance(l, dict) and l.get("status") == "done":
                        closed_tickets += 1
            cursor = self.db.conn.cursor()
            cursor.execute("INSERT INTO shift_stats (date, shift_name, readiness, closed_tickets) VALUES (?, ?, ?, ?)",
                           (datetime.now().strftime("%Y-%m-%d %H:%M"), self.state_checklist.get("current_shift", "Н/Д"), float(self.progress_var.get() or 0), closed_tickets))
            self.db.conn.commit()
        except Exception as e:
            logging.error(f"Ошибка сохранения статистики: {e}")

        links_for_next_shift = []
        for block_name, tasks in CHECKLIST_DATA.items():
            for task_text, role, needs_link in tasks:
                if needs_link is True:
                    task_links = self.state_checklist.get("links", {}).get(task_text, [])
                    if isinstance(task_links, list):
                        for item in task_links:
                            if isinstance(item, dict):
                                url = item.get("url", "").strip()
                                status = item.get("status", "new")
                                if url and status in ["in_progress", "postponed"]:
                                    if url not in links_for_next_shift:
                                        links_for_next_shift.append(url)

        target_task = "Проверка Jira (Service Desk)"
        block1_links = self.state_checklist.get("links", {}).get(target_task, [])
        if not isinstance(block1_links, list): block1_links = []
        b1_dicts = []
        for item in block1_links:
            if isinstance(item, dict): b1_dicts.append(item)
            elif isinstance(item, str) and item.strip(): b1_dicts.append({"url": item, "status": "new", "comment": ""})
        existing_urls = [item.get("url") for item in b1_dicts]
        for url in links_for_next_shift:
            if url not in existing_urls:
                b1_dicts.append({"url": url, "status": "new", "comment": ""})
                existing_urls.append(url)
        self.state_checklist["links"][target_task] = b1_dicts
        self.save_all_states(immediate=True)
        if target_task in self.link_buttons: 
            self.link_buttons[target_task].config(text=f"🔗 Заявки ({len(b1_dicts)})")
        if (self.progress_var.get() or 0) < 100:
            if not messagebox.askyesno("Внимание!", f"Смена выполнена только на {int(self.progress_var.get() or 0)}%.\nВы уверены, что хотите выгрузить отчет и закрыть программу?"): return
        if self.export_to_excel(is_draft=False):
            self.exit_app_force()

if __name__ == "__main__":
    root = tk.Tk()
    root.withdraw()
    login = LoginWindow(root)
    root.wait_window(login)
    if login.role:
        app = ShiftChecklistApp(root, login.role, login.user_name)
        root.deiconify()
        root.mainloop()
    else:
        root.destroy()