import tkinter as tk
from tkinter import ttk, scrolledtext, messagebox
import json
import os
import subprocess
import threading
from pathlib import Path
import importlib.util
from datetime import datetime, date
import pickle
import logging
from logging.handlers import TimedRotatingFileHandler


class ModernAutomationApp:
    def __init__(self, root):
        self.root = root

        self.root.title("🚀 KMSS_task")
        self.root.geometry("1000x750")

        # Цветовая схема
        self.colors = {
            'bg': '#1a1a2e',
            'surface': '#16213e',
            'surface_light': '#0f3460',
            'accent': '#e94560',
            'accent_light': '#ff6b81',
            'success': '#00b894',
            'warning': '#FF9800',
            'info': '#74b9ff',
            'text': '#dfe6e9',
            'text_secondary': '#b2bec3',
            'border': '#2d3436',
            'executed': '#7CC729',
            'not_today': '#7B001C',
            'available': '#00cec9',
            'override': '#6c5ce7'
        }

        self.root.configure(bg=self.colors['bg'])

        # Конфигурация
        self.config_path = Path("scripts_config.json")
        self.scripts_dir = Path("scripts")
        self.history_path = Path("execution_history.pkl")
        self.overrides_path = Path("overrides.pkl")
        self.pending_path = Path("pending_scripts.pkl")
        self.checklist_path = Path("checklist.txt")

        # Создаем папку scripts если её нет
        self.scripts_dir.mkdir(exist_ok=True)

        # История выполнений и переопределения
        self.execution_history = self.load_history()
        self.overrides = self.load_overrides()
        self.pending_scripts = self.load_pending()

        # Очистка старых данных
        self.cleanup_old_data()

        self.load_config()

        # Настройка файлового логирования
        self.setup_file_logging()

        # Создание интерфейса
        self.create_widgets()
        self.update_buttons_state()

        # Проверка результатов удалённых задач
        self.check_remote_results()
        self.update_buttons_state()

    # ====================================================================
    # ЛОГИРОВАНИЕ
    # ====================================================================

    def setup_file_logging(self):
        """Настройка логирования в файл с ротацией раз в день, хранение 30 дней"""
        log_dir = Path("logs")
        log_dir.mkdir(exist_ok=True)

        log_file = log_dir / "app.log"

        self.file_logger = logging.getLogger("KMSS_App")
        self.file_logger.setLevel(logging.INFO)
        self.file_logger.handlers = []

        handler = TimedRotatingFileHandler(
            log_file,
            when="midnight",
            backupCount=30,
            encoding="utf-8"
        )
        handler.suffix = "%Y-%m-%d.log"
        formatter = logging.Formatter('%(asctime)s  %(message)s', datefmt='%Y-%m-%d %H:%M:%S')
        handler.setFormatter(formatter)

        self.file_logger.addHandler(handler)

    # ====================================================================
    # ЗАГРУЗКА / СОХРАНЕНИЕ ДАННЫХ
    # ====================================================================

    def cleanup_old_data(self):
        """Очистка данных за предыдущие дни"""
        today = date.today().isoformat()

        if self.execution_history:
            for script_id in list(self.execution_history.keys()):
                self.execution_history[script_id] = [
                    d for d in self.execution_history[script_id]
                    if d == today
                ]
                if not self.execution_history[script_id]:
                    del self.execution_history[script_id]
            self.save_history()

        if self.overrides:
            for script_id in list(self.overrides.keys()):
                if self.overrides[script_id] != today:
                    del self.overrides[script_id]
            self.save_overrides()

        if self.pending_scripts:
            for script_id in list(self.pending_scripts.keys()):
                if self.pending_scripts[script_id].get("date") != today:
                    del self.pending_scripts[script_id]
            self.save_pending()

    def load_history(self):
        if self.history_path.exists():
            with open(self.history_path, 'rb') as f:
                return pickle.load(f)
        return {}

    def save_history(self):
        with open(self.history_path, 'wb') as f:
            pickle.dump(self.execution_history, f)

    def load_overrides(self):
        if self.overrides_path.exists():
            with open(self.overrides_path, 'rb') as f:
                return pickle.load(f)
        return {}

    def save_overrides(self):
        with open(self.overrides_path, 'wb') as f:
            pickle.dump(self.overrides, f)

    def load_pending(self):
        if self.pending_path.exists():
            with open(self.pending_path, 'rb') as f:
                return pickle.load(f)
        return {}

    def save_pending(self):
        with open(self.pending_path, 'wb') as f:
            pickle.dump(self.pending_scripts, f)

    def load_config(self):
        if self.config_path.exists():
            try:
                with open(self.config_path, 'r', encoding='utf-8-sig') as f:
                    self.config = json.load(f)
            except json.JSONDecodeError as e:
                self.config = {"scripts": []}
                messagebox.showerror(
                    "⚠️ Ошибка конфигурации",
                    f"Файл scripts_config.json повреждён!\n\n"
                    f"Ошибка: {e}\n\n"
                    f"Проверьте:\n"
                    f"• запятые между элементами\n"
                    f"• закрытые скобки {{ }}\n"
                    f"• кавычки у строк\n\n"
                    f"Задачи не загружены."
                )
            except UnicodeDecodeError:
                self.config = {"scripts": []}
                messagebox.showerror(
                    "⚠️ Ошибка кодировки",
                    "Файл scripts_config.json имеет неверную кодировку.\n\n"
                    "Сохраните файл в кодировке UTF-8 (без BOM).\n"
                    "В Блокноте: Файл → Сохранить как → Кодировка: UTF-8"
                )
            except Exception as e:
                self.config = {"scripts": []}
                messagebox.showerror(
                    "⚠️ Ошибка чтения",
                    f"Не удалось прочитать scripts_config.json\n\n{e}"
                )
        else:
            self.config = {"scripts": []}
            self.save_config()

    def save_config(self):
        with open(self.config_path, 'w', encoding='utf-8') as f:
            json.dump(self.config, f, ensure_ascii=False, indent=4)

    # ====================================================================
    # ПРОВЕРКА РЕЗУЛЬТАТОВ УДАЛЁННЫХ ЗАДАЧ
    # ====================================================================

    def check_remote_results(self):
        """Проверяет .done и .error файлы от агента"""
        for script in self.config.get("scripts", []):
            if not script.get("remote", False):
                continue

            trigger_folder = script.get("trigger_folder")
            if not trigger_folder:
                continue

            trigger_dir = Path(trigger_folder)
            if not trigger_dir.exists():
                continue

            script_id = script.get("module")
            today = date.today().isoformat()

            # Проверяем .done файлы
            for done_file in trigger_dir.glob("*.done"):
                if script_id in done_file.name:
                    if script_id not in self.execution_history:
                        self.execution_history[script_id] = []
                    if today not in self.execution_history[script_id]:
                        self.execution_history[script_id].append(today)
                    self.save_history()

                    if script_id in self.pending_scripts:
                        del self.pending_scripts[script_id]
                        self.save_pending()

                    self.log(f"✅ Агент выполнил: {script.get('name')}")
                    try:
                        done_file.unlink()
                    except:
                        pass

            # Проверяем .error файлы
            for error_file in trigger_dir.glob("*.error"):
                if script_id in error_file.name:
                    if script_id in self.pending_scripts:
                        del self.pending_scripts[script_id]
                        self.save_pending()

                    error_text = ""
                    try:
                        error_text = error_file.read_text(encoding='utf-8')[:300]
                    except:
                        pass

                    self.log(f"❌ Агент вернул ошибку для: {script.get('name')}")
                    if error_text:
                        self.log(f"   {error_text}")

                    messagebox.showwarning(
                        "⚠️ Ошибка выполнения",
                        f"Задача '{script.get('name')}' завершилась с ошибкой.\n\n"
                        f"{error_text}\n\n"
                        f"Проверьте agent.log в сетевой папке."
                    )

                    try:
                        error_file.unlink()
                    except:
                        pass

    def refresh_all(self):
        """Обновить статусы и проверить результаты агента"""
        self.check_remote_results()
        self.update_buttons_state()
        self.log("🔄 Статусы обновлены")

    # ====================================================================
    # ИНТЕРФЕЙС
    # ====================================================================

    def create_widgets(self):
        """Создание современного интерфейса"""
        # Главный контейнер
        main_container = tk.Frame(self.root, bg=self.colors['bg'])
        main_container.pack(fill=tk.BOTH, expand=True, padx=20, pady=15)

        # Header
        header_frame = tk.Frame(main_container, bg=self.colors['bg'])
        header_frame.pack(fill=tk.X, pady=(0, 15))

        # Левая часть header
        left_header = tk.Frame(header_frame, bg=self.colors['bg'])
        left_header.pack(side=tk.LEFT)

        title_label = tk.Label(left_header, text="🚀 Задачи КМСС",
                               font=('Segoe UI', 20, 'bold'),
                               bg=self.colors['bg'], fg=self.colors['text'])
        title_label.pack(anchor='w')

        # Дата на русском
        months = ['января', 'февраля', 'марта', 'апреля', 'мая', 'июня',
                  'июля', 'августа', 'сентября', 'октября', 'ноября', 'декабря']
        days = ['понедельник', 'вторник', 'среда', 'четверг', 'пятница', 'суббота', 'воскресенье']
        now = datetime.now()
        today_str = f"{now.day} {months[now.month - 1]} {now.year}, {days[now.weekday()]}"

        date_label = tk.Label(left_header, text=f"📅 {today_str}",
                              font=('Segoe UI', 12),
                              bg=self.colors['bg'], fg=self.colors['text_secondary'])
        date_label.pack(anchor='w')

        # Правая часть header с кнопками
        right_header = tk.Frame(header_frame, bg=self.colors['bg'])
        right_header.pack(side=tk.RIGHT)

        checklist_btn = tk.Button(right_header, text="📋 Общий список задач",
                                  font=('Segoe UI', 12),
                                  bg=self.colors['surface_light'], fg=self.colors['text'],
                                  activebackground=self.colors['accent'],
                                  activeforeground='white',
                                  relief='flat', padx=2, pady=2,
                                  cursor='hand2', command=self.open_checklist)
        checklist_btn.pack(side=tk.LEFT, padx=5)

        scripts_btn = tk.Button(right_header, text="📂 Скрипты",
                                font=('Segoe UI', 12),
                                bg=self.colors['surface_light'], fg=self.colors['text'],
                                activebackground=self.colors['accent'],
                                activeforeground='white',
                                relief='flat', padx=2, pady=2,
                                cursor='hand2', command=self.open_scripts_folder)
        scripts_btn.pack(side=tk.LEFT, padx=5)

        refresh_btn = tk.Button(right_header, text="🔄 Обновить",
                                font=('Segoe UI', 12),
                                bg=self.colors['surface_light'], fg=self.colors['text'],
                                activebackground=self.colors['accent'],
                                activeforeground='white',
                                relief='flat', padx=2, pady=2,
                                cursor='hand2', command=self.refresh_all)
        refresh_btn.pack(side=tk.LEFT, padx=5)

        # Легенда
        legend_frame = tk.Frame(main_container, bg=self.colors['surface'],
                                relief='flat', bd=0)
        legend_frame.pack(fill=tk.X, pady=(0, 15))

        legend_items = [
            ("✅ Выполнена", self.colors['executed']),
            ("⏳ Ожидание", self.colors['warning']),
            ("⏸ Не сегодня", self.colors['not_today']),
            ("▶ Доступна", self.colors['available']),
            ("🔓 Ограничение снято", self.colors['override'])
        ]

        tk.Label(legend_frame, text="Статусы заданий:",
                 font=('Segoe UI', 11, 'bold'),
                 bg=self.colors['surface'], fg=self.colors['text']).pack(side=tk.LEFT, padx=(15, 10), pady=10)

        for text, color in legend_items:
            item_frame = tk.Frame(legend_frame, bg=self.colors['surface'])
            item_frame.pack(side=tk.LEFT, padx=15, pady=10)

            indicator = tk.Frame(item_frame, width=12, height=12, bg=color)
            indicator.pack(side=tk.LEFT, padx=(0, 5))

            tk.Label(item_frame, text=text,
                     font=('Segoe UI', 9),
                     bg=self.colors['surface'], fg=self.colors['text_secondary']).pack(side=tk.LEFT)

        # Основная область с задачами
        tasks_container = tk.Frame(main_container, bg=self.colors['bg'])
        tasks_container.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        self.tasks_canvas = tk.Canvas(tasks_container, bg=self.colors['bg'],
                                      highlightthickness=0)
        tasks_scrollbar = ttk.Scrollbar(tasks_container, orient="vertical",
                                        command=self.tasks_canvas.yview)

        self.tasks_frame = tk.Frame(self.tasks_canvas, bg=self.colors['bg'])
        self.tasks_frame.bind("<Configure>",
                              lambda e: self.tasks_canvas.configure(
                                  scrollregion=self.tasks_canvas.bbox("all")))

        self.tasks_canvas.create_window((0, 0), window=self.tasks_frame,
                                        anchor="nw", tags="tasks_frame")
        self.tasks_canvas.configure(yscrollcommand=tasks_scrollbar.set)

        def on_canvas_enter(event):
            self.tasks_canvas.bind_all("<MouseWheel>", on_canvas_mousewheel)

        def on_canvas_leave(event):
            self.tasks_canvas.unbind_all("<MouseWheel>")

        def on_canvas_mousewheel(event):
            self.tasks_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        self.tasks_canvas.bind("<Enter>", on_canvas_enter)
        self.tasks_canvas.bind("<Leave>", on_canvas_leave)

        self.tasks_canvas.pack(side="left", fill="both", expand=True)
        tasks_scrollbar.pack(side="right", fill="y")

        # Консоль
        console_frame = tk.LabelFrame(main_container, text=" 👾 Консоль вывода ",
                                      font=('Segoe UI', 10, 'bold'),
                                      bg=self.colors['surface'],
                                      fg=self.colors['text'],
                                      relief='flat',
                                      padx=10, pady=10)
        console_frame.pack(fill=tk.BOTH, pady=(10, 0))

        self.console = scrolledtext.ScrolledText(console_frame,
                                                 height=6,
                                                 font=('Consolas', 9),
                                                 bg='#2d3436',
                                                 fg='#00ff00',
                                                 insertbackground='white',
                                                 relief='flat',
                                                 borderwidth=0)
        self.console.pack(fill=tk.BOTH, expand=True)

        # Контекстное меню для консоли
        self.console_menu = tk.Menu(self.root, tearoff=0,
                                    bg=self.colors['surface'],
                                    fg=self.colors['text'],
                                    activebackground=self.colors['accent'],
                                    activeforeground='white',
                                    font=('Segoe UI', 10))

        self.console_menu.add_command(label="📋 Копировать",
                                      command=self.copy_console_selection)
        self.console_menu.add_command(label="📋 Выделить всё",
                                      command=self.select_all_console)
        self.console_menu.add_separator()
        self.console_menu.add_command(label="🗑 Очистить консоль",
                                      command=self.clear_console)

        self.console.bind("<Button-3>", self.show_console_menu)

        def on_console_enter(event):
            self.tasks_canvas.unbind_all("<MouseWheel>")

        self.console.bind("<Enter>", on_console_enter)

    def show_console_menu(self, event):
        try:
            self.console_menu.tk_popup(event.x_root, event.y_root)
        finally:
            self.console_menu.grab_release()

    def copy_console_selection(self):
        try:
            selected = self.console.get(tk.SEL_FIRST, tk.SEL_LAST)
            self.root.clipboard_clear()
            self.root.clipboard_append(selected)
        except tk.TclError:
            pass

    def select_all_console(self):
        self.console.tag_add(tk.SEL, "1.0", tk.END)
        self.console.mark_set(tk.INSERT, "1.0")
        self.console.see(tk.INSERT)

    # ====================================================================
    # РАСПИСАНИЕ
    # ====================================================================

    def should_run_today(self, schedule):
        if not schedule:
            return True

        today = datetime.now()
        schedule_type = schedule.get("type", "daily")

        if schedule_type == "daily":
            return True
        elif schedule_type == "weekly":
            days = schedule.get("days", [])
            return today.weekday() in days
        elif schedule_type == "monthly":
            dates = schedule.get("dates", [])
            return today.day in dates
        elif schedule_type == "weekdays":
            return today.weekday() < 5
        elif schedule_type == "custom":
            interval_type = schedule.get("interval_type", "days")
            interval_value = schedule.get("interval_value", 1)
            start_date = schedule.get("start_date")

            if start_date:
                start = datetime.strptime(start_date, "%Y-%m-%d")
                delta = today - start

                if interval_type == "days":
                    return delta.days % interval_value == 0
                elif interval_type == "weeks":
                    return delta.days % (interval_value * 7) == 0

        return True

    def get_schedule_text(self, schedule):
        if not schedule:
            return "🔄 Ежедневно"

        schedule_type = schedule.get("type", "daily")

        if schedule_type == "daily":
            return "🔄 Ежедневно"
        elif schedule_type == "weekly":
            days = schedule.get("days", [])
            days_names = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]
            return f"📅 {', '.join([days_names[d] for d in days])}"
        elif schedule_type == "monthly":
            dates = schedule.get("dates", [])
            return f"📅 Числа: {', '.join(map(str, dates))}"
        elif schedule_type == "weekdays":
            return "📅 Будни"
        elif schedule_type == "custom":
            interval_type = schedule.get("interval_type", "days")
            interval_value = schedule.get("interval_value", 1)
            if interval_type == "days":
                return f"⏰ Каждые {interval_value} дн."
            elif interval_type == "weeks":
                return f"⏰ Каждые {interval_value} нед."

        return "🔄 Ежедневно"

    # ====================================================================
    # КАРТОЧКИ ЗАДАЧ
    # ====================================================================

    def update_buttons_state(self):
        """Обновление карточек задач"""
        for widget in self.tasks_frame.winfo_children():
            widget.destroy()

        today = date.today().isoformat()

        if not self.config["scripts"]:
            empty_frame = tk.Frame(self.tasks_frame, bg=self.colors['surface'],
                                   relief='flat')
            empty_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=20)

            tk.Label(empty_frame, text="📋",
                     font=('Segoe UI', 48),
                     bg=self.colors['surface'], fg=self.colors['text_secondary']).pack(pady=(20, 10))

            tk.Label(empty_frame, text="Нет добавленных задач",
                     font=('Segoe UI', 14, 'bold'),
                     bg=self.colors['surface'], fg=self.colors['text']).pack()

            tk.Label(empty_frame,
                     text="Добавьте скрипты в папку scripts/ и пропишите их в scripts_config.json",
                     font=('Segoe UI', 10),
                     bg=self.colors['surface'], fg=self.colors['text_secondary']).pack(pady=(5, 20))
            return

        row_frame = None
        for i, script in enumerate(self.config["scripts"]):
            if i % 2 == 0:
                row_frame = tk.Frame(self.tasks_frame, bg=self.colors['bg'])
                row_frame.pack(fill=tk.X, padx=10, pady=5)

            script_id = script.get("module", f"script_{i}")
            executed_today = today in self.execution_history.get(script_id, [])
            should_run = self.should_run_today(script.get("schedule"))
            override = (script_id in self.overrides and
                        self.overrides[script_id] == today)
            is_pending = (script_id in self.pending_scripts and
                          self.pending_scripts[script_id].get("date") == today)

            if is_pending:
                card_color = self.colors['warning']
                status_text = "⏳ Ожидание"
            elif executed_today:
                card_color = self.colors['executed']
                status_text = "✅ Выполнена"
            elif override:
                card_color = self.colors['override']
                status_text = "🔓 Ограничение снято"
            elif not should_run:
                card_color = self.colors['not_today']
                status_text = "⏸ Не сегодня"
            else:
                card_color = self.colors['available']
                status_text = "▶ Готова"

            card = tk.Frame(row_frame, bg=self.colors['surface'],
                            relief='flat', bd=0)
            card.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5)

            color_strip = tk.Frame(card, height=4, bg=card_color)
            color_strip.pack(fill=tk.X)

            card_content = tk.Frame(card, bg=self.colors['surface'])
            card_content.pack(fill=tk.BOTH, expand=True, padx=15, pady=12)

            header_frame = tk.Frame(card_content, bg=self.colors['surface'])
            header_frame.pack(fill=tk.X)

            icon = script.get("icon", "📄")
            tk.Label(header_frame, text=f"{icon} {script.get('name', 'Без названия')}",
                     font=('Segoe UI', 12, 'bold'),
                     bg=self.colors['surface'], fg=self.colors['text']).pack(side=tk.LEFT)

            tk.Label(header_frame, text=status_text,
                     font=('Segoe UI', 11, 'bold'),
                     bg=self.colors['surface'], fg=card_color).pack(side=tk.RIGHT)

            if script.get("description"):
                tk.Label(card_content, text=script["description"],
                         font=('Segoe UI', 11),
                         bg=self.colors['surface'],
                         fg=self.colors['text_secondary'],
                         wraplength=300).pack(anchor='w', pady=(5, 0))

            schedule_text = self.get_schedule_text(script.get("schedule"))
            tk.Label(card_content, text=schedule_text,
                     font=('Segoe UI', 10),
                     bg=self.colors['surface'],
                     fg=self.colors['info']).pack(anchor='w', pady=(2, 10))

            button_frame = tk.Frame(card_content, bg=self.colors['surface'])
            button_frame.pack(fill=tk.X)

            if is_pending:
                disabled_btn = tk.Button(button_frame, text="⏳ Ожидание агента...",
                                        state=tk.DISABLED, bg=self.colors['warning'],
                                        fg='black', font=('Segoe UI', 13, 'bold'),
                                        relief='flat', padx=15, pady=6)
                disabled_btn.pack(side=tk.LEFT, padx=5)
            elif executed_today:
                self.create_modern_button(button_frame, "🔄 Повторить",
                                          self.colors['warning'],
                                          lambda s=script, sid=script_id: self.repeat_script(s, sid))
            elif not should_run and not override:
                self.create_modern_button(button_frame, "🔓 Снять ограничение",
                                          self.colors['override'],
                                          lambda sid=script_id: self.remove_restriction(sid))
                self.create_modern_button(button_frame, "⚡ Выполнить сейчас",
                                          self.colors['not_today'],
                                          lambda s=script, sid=script_id: self.force_run_script(s, sid))
            elif override:
                self.create_modern_button(button_frame, "▶ Запустить (вне расписания)",
                                          self.colors['warning'],
                                          lambda s=script, sid=script_id: self.run_script(s, sid))
                self.create_modern_button(button_frame, "🔒 Отмена",
                                          self.colors['surface_light'],
                                          lambda sid=script_id: self.restore_restriction(sid))
            else:
                self.create_modern_button(button_frame, "▶ Запустить",
                                          self.colors['available'],
                                          lambda s=script, sid=script_id: self.run_script(s, sid))

            for widget in [card, card_content, header_frame, button_frame]:
                widget.bind("<Button-3>",
                            lambda e, s=script, sid=script_id:
                            self.show_context_menu(e, s, sid))

    def create_modern_button(self, parent, text, color, command):
        btn = tk.Button(parent, text=text,
                        font=('Segoe UI', 13, 'bold'),
                        bg=color, fg='white',
                        activebackground=self.colors['accent_light'],
                        activeforeground='white',
                        relief='flat',
                        padx=15, pady=6,
                        cursor='hand2',
                        command=command)
        btn.pack(side=tk.LEFT, padx=(0, 5))

        def on_enter(e):
            btn.config(bg=self.colors['accent_light'])

        def on_leave(e):
            btn.config(bg=color)

        btn.bind("<Enter>", on_enter)
        btn.bind("<Leave>", on_leave)

        return btn

    # ====================================================================
    # КОНТЕКСТНОЕ МЕНЮ ЗАДАЧИ
    # ====================================================================

    def show_context_menu(self, event, script, script_id):
        context_menu = tk.Menu(self.root, tearoff=0,
                               bg=self.colors['surface'],
                               fg=self.colors['text'],
                               activebackground=self.colors['accent'],
                               activeforeground='white',
                               font=('Segoe UI', 11))

        today = date.today().isoformat()
        executed_today = today in self.execution_history.get(script_id, [])
        should_run = self.should_run_today(script.get("schedule"))
        override = (script_id in self.overrides and
                    self.overrides[script_id] == today)

        context_menu.add_command(label="📝 Редактировать скрипт",
                                 command=lambda: self.edit_script_file(script))
        context_menu.add_command(label="⚙️ Настроить расписание",
                                 command=lambda: self.edit_schedule(script))

        if executed_today:
            context_menu.add_separator()
            context_menu.add_command(label="🔄 Сбросить статус выполнения",
                                     command=lambda: self.reset_execution(script_id))

        if not should_run or executed_today:
            if not override:
                context_menu.add_command(label="🔓 Снять ограничение на сегодня",
                                         command=lambda: self.remove_restriction(script_id))
            else:
                context_menu.add_command(label="🔒 Восстановить ограничение",
                                         command=lambda: self.restore_restriction(script_id))

        context_menu.add_separator()
        advanced_menu = tk.Menu(context_menu, tearoff=0,
                                bg=self.colors['surface'],
                                fg=self.colors['text'])
        advanced_menu.add_command(label="🗑 Удалить задачу",
                                  command=lambda: self.delete_script(script),
                                  foreground='red')
        context_menu.add_cascade(label="⚡ Дополнительно", menu=advanced_menu)

        try:
            context_menu.tk_popup(event.x_root, event.y_root)
        finally:
            context_menu.grab_release()

    # ====================================================================
    # РЕДАКТОР РАСПИСАНИЯ
    # ====================================================================

    def edit_schedule(self, script):
        dialog = tk.Toplevel(self.root)
        dialog.title(f"⚙️ Расписание: {script.get('name', 'Задача')}")
        dialog.geometry("500x600")
        dialog.configure(bg=self.colors['surface'])
        dialog.transient(self.root)
        dialog.grab_set()

        schedule = script.get("schedule", {"type": "daily"})

        tk.Label(dialog, text="⚙️ Настройка расписания",
                 font=('Segoe UI', 14, 'bold'),
                 bg=self.colors['surface'], fg=self.colors['text']).pack(pady=15)

        type_frame = tk.Frame(dialog, bg=self.colors['surface'])
        type_frame.pack(fill=tk.X, padx=20, pady=10)

        tk.Label(type_frame, text="Тип расписания:",
                 font=('Segoe UI', 10, 'bold'),
                 bg=self.colors['surface'], fg=self.colors['text']).pack(anchor='w')

        schedule_type = tk.StringVar(value=schedule.get("type", "daily"))

        types = [
            ("🔄 Ежедневно", "daily"),
            ("📅 По дням недели", "weekly"),
            ("📅 По числам месяца", "monthly"),
            ("💼 По будням", "weekdays"),
            ("⏰ Свой интервал", "custom")
        ]

        for text, value in types:
            rb = tk.Radiobutton(type_frame, text=text, variable=schedule_type,
                                value=value, font=('Segoe UI', 12),
                                bg=self.colors['surface'], fg=self.colors['text'],
                                activebackground=self.colors['surface'],
                                activeforeground=self.colors['accent'],
                                selectcolor=self.colors['surface'],
                                command=lambda: self.update_schedule_options(
                                    schedule_type.get(), days_frame, dates_frame, custom_frame))
            rb.pack(anchor='w', pady=2)

        days_frame = tk.LabelFrame(dialog, text="Дни недели",
                                   font=('Segoe UI', 12, 'bold'),
                                   bg=self.colors['surface'], fg=self.colors['text'],
                                   relief='flat')

        days_vars = {}
        days = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]
        selected_days = schedule.get("days", [])

        days_inner = tk.Frame(days_frame, bg=self.colors['surface'])
        days_inner.pack(padx=10, pady=10)

        for i, day in enumerate(days):
            var = tk.BooleanVar(value=i in selected_days)
            days_vars[i] = var
            cb = tk.Checkbutton(days_inner, text=day, variable=var,
                                font=('Segoe UI', 12),
                                bg=self.colors['surface'], fg=self.colors['text'],
                                activebackground=self.colors['surface'],
                                activeforeground=self.colors['accent'],
                                selectcolor=self.colors['surface'])
            cb.grid(row=i // 4, column=i % 4, padx=15, pady=5)

        dates_frame = tk.LabelFrame(dialog, text="Числа месяца (через запятую)",
                                    font=('Segoe UI', 12, 'bold'),
                                    bg=self.colors['surface'], fg=self.colors['text'],
                                    relief='flat')

        dates_entry = tk.Entry(dates_frame, font=('Segoe UI', 12),
                               bg=self.colors['surface_light'], fg=self.colors['text'],
                               relief='flat')
        dates_entry.insert(0, ", ".join(map(str, schedule.get("dates", []))))
        dates_entry.pack(fill=tk.X, padx=10, pady=10)

        custom_frame = tk.LabelFrame(dialog, text="Пользовательский интервал",
                                     font=('Segoe UI', 12, 'bold'),
                                     bg=self.colors['surface'], fg=self.colors['text'],
                                     relief='flat')

        custom_inner = tk.Frame(custom_frame, bg=self.colors['surface'])
        custom_inner.pack(padx=10, pady=10)

        tk.Label(custom_inner, text="Каждые", font=('Segoe UI', 12),
                 bg=self.colors['surface'], fg=self.colors['text']).pack(side=tk.LEFT)

        interval_value = tk.Spinbox(custom_inner, from_=1, to=365, width=5,
                                    font=('Segoe UI', 12),
                                    bg=self.colors['surface_light'], fg=self.colors['text'])
        interval_value.delete(0, tk.END)
        interval_value.insert(0, str(schedule.get("interval_value", 1)))
        interval_value.pack(side=tk.LEFT, padx=5)

        interval_type = tk.StringVar(value=schedule.get("interval_type", "days"))
        tk.Radiobutton(custom_inner, text="дней", variable=interval_type,
                       value="days", font=('Segoe UI', 12),
                       bg=self.colors['surface'], fg=self.colors['text']).pack(side=tk.LEFT, padx=5)
        tk.Radiobutton(custom_inner, text="недель", variable=interval_type,
                       value="weeks", font=('Segoe UI', 12),
                       bg=self.colors['surface'], fg=self.colors['text']).pack(side=tk.LEFT, padx=5)

        btn_frame = tk.Frame(dialog, bg=self.colors['surface'])
        btn_frame.pack(pady=15)

        def save():
            new_schedule = {"type": schedule_type.get()}

            if schedule_type.get() == "weekly":
                new_schedule["days"] = [i for i, var in days_vars.items() if var.get()]
                if not new_schedule["days"]:
                    messagebox.showwarning("Предупреждение", "Выберите хотя бы один день недели")
                    return
            elif schedule_type.get() == "monthly":
                try:
                    new_schedule["dates"] = [int(d.strip()) for d in dates_entry.get().split(",") if d.strip()]
                except:
                    messagebox.showerror("Ошибка", "Введите числа через запятую")
                    return
            elif schedule_type.get() == "custom":
                new_schedule["interval_value"] = int(interval_value.get())
                new_schedule["interval_type"] = interval_type.get()

            script["schedule"] = new_schedule
            self.save_config()
            self.update_buttons_state()
            dialog.destroy()

        tk.Button(btn_frame, text="💾 Сохранить",
                  font=('Segoe UI', 12, 'bold'),
                  bg=self.colors['success'], fg='white',
                  relief='flat', padx=20, pady=8,
                  command=save).pack(side=tk.LEFT, padx=5)

        tk.Button(btn_frame, text="❌ Отмена",
                  font=('Segoe UI', 12),
                  bg=self.colors['not_today'], fg='white',
                  relief='flat', padx=20, pady=8,
                  command=dialog.destroy).pack(side=tk.LEFT, padx=5)

        self.update_schedule_options(schedule_type.get(), days_frame, dates_frame, custom_frame)

    def update_schedule_options(self, schedule_type, days_frame, dates_frame, custom_frame):
        days_frame.pack_forget()
        dates_frame.pack_forget()
        custom_frame.pack_forget()

        if schedule_type == "weekly":
            days_frame.pack(fill=tk.X, padx=20, pady=5)
        elif schedule_type == "monthly":
            dates_frame.pack(fill=tk.X, padx=20, pady=5)
        elif schedule_type == "custom":
            custom_frame.pack(fill=tk.X, padx=20, pady=5)

    # ====================================================================
    # ДИСПЕТЧЕР ЗАПУСКА
    # ====================================================================

    def run_script(self, script_config, script_id):
        """Диспетчер: локальный или удалённый запуск"""
        if script_config.get("remote", False):
            self.run_remote_script(script_config, script_id)
        else:
            self.run_local_script(script_config, script_id)

    def run_remote_script(self, script_config, script_id):
        """Создаёт файл-триггер в сетевой папке"""
        trigger_folder = script_config.get("trigger_folder")
        if not trigger_folder:
            self.log("❌ Не указана сетевая папка (trigger_folder)")
            messagebox.showerror("⚠️ Ошибка", "Не указана сетевая папка для триггеров")
            return

        trigger_dir = Path(trigger_folder)
        try:
            trigger_dir.mkdir(parents=True, exist_ok=True)
        except Exception as e:
            self.log(f"❌ Нет доступа к сетевой папке: {trigger_folder}")
            messagebox.showerror(
                "⚠️ Ошибка сети",
                f"Нет доступа к сетевой папке:\n{trigger_folder}\n\n"
                f"Проверьте, что диск M: подключен и папка существует."
            )
            return

        trigger_data = {
            "script": script_config["module"],
            "function": script_config.get("function", "run_with_args"),
            "params": script_config.get("params", {})
        }

        timestamp = datetime.now().strftime("%H%M%S")
        trigger_file = trigger_dir / f"run_{script_id}_{timestamp}.trigger"

        try:
            with open(trigger_file, "w", encoding="utf-8") as f:
                json.dump(trigger_data, f, ensure_ascii=False, indent=2)

            self.log(f"📤 Задание отправлено в сетевую папку")
            self.log(f"   Файл: {trigger_file.name}")
            self.log(f"   ⏳ Ожидание выполнения агентом...")

            today = date.today().isoformat()
            self.pending_scripts[script_id] = {
                "date": today,
                "trigger_file": trigger_file.name
            }
            self.save_pending()

        except Exception as e:
            self.log(f"❌ Ошибка создания триггера: {e}")
            messagebox.showerror("⚠️ Ошибка", f"Не удалось создать файл-триггер:\n{e}")

        self.root.after(100, self.update_buttons_state)

    def run_local_script(self, script_config, script_id):
        """Локальный запуск скрипта"""
        def run():
            self.log(f"\n{'=' * 50}")
            self.log(f"🚀 ЛОКАЛЬНЫЙ запуск: {script_config.get('name', 'Без названия')}")
            self.log(f"{'=' * 50}")

            success = False
            try:
                module_name = script_config['module']
                script_path = self.scripts_dir / f"{module_name}.py"

                if not script_path.exists():
                    self.log(f"❌ Файл скрипта не найден: {script_path}")
                    messagebox.showerror(
                        "⚠️ Ошибка",
                        f"Файл скрипта не найден:\n{script_path}\n\n"
                        f"Проверьте, что файл {module_name}.py лежит в папке scripts/"
                    )
                    self.root.after(0, lambda: self.update_buttons_state())
                    return

                spec = importlib.util.spec_from_file_location(module_name, script_path)
                module = importlib.util.module_from_spec(spec)
                spec.loader.exec_module(module)

                func = getattr(module, script_config.get('function', 'run_with_args'))

                params = script_config.get('params', {})
                params['callback'] = self.log

                result = func(params)
                success = result if isinstance(result, bool) else True

                if success:
                    self.log(f"✅ '{script_config.get('name')}' выполнен успешно")
                    today = date.today().isoformat()
                    if script_id not in self.execution_history:
                        self.execution_history[script_id] = []
                    if today not in self.execution_history[script_id]:
                        self.execution_history[script_id].append(today)
                    self.save_history()

                    if script_id in self.overrides:
                        del self.overrides[script_id]
                        self.save_overrides()
                else:
                    self.log(f"⚠️ '{script_config.get('name')}' завершен с ошибками")

            except Exception as e:
                self.log(f"❌ Ошибка выполнения: {e}")
                import traceback
                self.log(traceback.format_exc())

            self.root.after(0, lambda: self.update_buttons_state())

        thread = threading.Thread(target=run, daemon=True)
        thread.start()

    def force_run_script(self, script_config, script_id):
        if not messagebox.askyesno("⚠️ Подтверждение",
                                   f"Задача '{script_config.get('name')}' не должна выполняться сегодня.\n\n"
                                   "Выполнить принудительно?"):
            return
        self.remove_restriction(script_id)
        self.run_script(script_config, script_id)

    def repeat_script(self, script_config, script_id):
        if not messagebox.askyesno("⚠️ Подтверждение",
                                   f"Задача '{script_config.get('name')}' уже выполнена сегодня.\n\n"
                                   "Выполнить повторно?"):
            return
        self.reset_execution(script_id)
        self.run_script(script_config, script_id)

    # ====================================================================
    # УПРАВЛЕНИЕ СТАТУСАМИ
    # ====================================================================

    def reset_execution(self, script_id):
        today = date.today().isoformat()
        if script_id in self.execution_history and today in self.execution_history[script_id]:
            self.execution_history[script_id].remove(today)
            if not self.execution_history[script_id]:
                del self.execution_history[script_id]
            self.save_history()
            self.update_buttons_state()
            self.log(f"🔄 Статус выполнения сброшен")

    def remove_restriction(self, script_id):
        today = date.today().isoformat()
        self.overrides[script_id] = today
        self.save_overrides()
        self.update_buttons_state()
        self.log(f"🔓 Ограничение снято на сегодня")

    def restore_restriction(self, script_id):
        if script_id in self.overrides:
            del self.overrides[script_id]
            self.save_overrides()
        self.update_buttons_state()
        self.log(f"🔒 Ограничение восстановлено")

    # ====================================================================
    # ПРОЧИЕ ДЕЙСТВИЯ
    # ====================================================================

    def edit_script_file(self, script):
        script_path = self.scripts_dir / f"{script['module']}.py"
        if script_path.exists():
            os.startfile(str(script_path))
        else:
            messagebox.showerror("Ошибка", f"Файл не найден:\n{script_path}")

    def delete_script(self, script):
        if not messagebox.askyesno("⚠️ Подтверждение",
                                   f"Удалить задачу из списка?\n\n"
                                   f"'{script.get('name', 'Без названия')}'\n\n"
                                   f"Файл скрипта НЕ будет удален."):
            return

        if not messagebox.askyesno("⚠️ Финальное подтверждение",
                                   "Точно удалить?\n\n"
                                   "Файл скрипта останется в папке scripts/"):
            return

        self.config["scripts"].remove(script)
        self.save_config()
        self.update_buttons_state()
        self.log(f"🗑 Задача '{script.get('name')}' удалена из конфигурации")

    def open_checklist(self):
        if self.checklist_path.exists():
            os.startfile(str(self.checklist_path))
        else:
            with open(self.checklist_path, 'w', encoding='utf-8') as f:
                f.write("Общий список задач\n")
                f.write("=" * 50 + "\n\n")
                f.write("Задачи для ручного выполнения:\n\n")
                f.write("1. \n")
                f.write("2. \n")
                f.write("3. \n")
            os.startfile(str(self.checklist_path))
            self.log("📋 Создан новый файл чек-листа")

    def open_scripts_folder(self):
        self.scripts_dir.mkdir(exist_ok=True)
        os.startfile(str(self.scripts_dir))

    def clear_console(self):
        self.console.delete(1.0, tk.END)

    def log(self, message):
        self.console.insert(tk.END, message + "\n")
        self.console.see(tk.END)
        self.root.update_idletasks()

        if hasattr(self, 'file_logger'):
            self.file_logger.info(message)


if __name__ == "__main__":
    root = tk.Tk()
    app = ModernAutomationApp(root)
    root.mainloop()
