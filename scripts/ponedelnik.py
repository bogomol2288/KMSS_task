# scripts/ponedelnik.py
"""
Автоматическое заполнение недельного отчёта по потоковой обработке КМСС-2.
Запускается по понедельникам. Заполняет шаблон template_Обработка_КМСС.docx.

Период: прошлый понедельник → воскресенье.
Если запуск не в понедельник — определяет последний понедельник.
Ведёт историю сделанных отчётов, предупреждает о дублировании и пропусках.

Поиск ежедневных донесений: папки задаются в JSON (search_folders).
"""
import os
import re
import json
from datetime import datetime, timedelta, date
from pathlib import Path

from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH


# ===== НАСТРОЙКИ ПО УМОЛЧАНИЮ =====
OUTPUT_MODE = "auto"                                  # "auto" или "manual"
OUTPUT_ROOT = r"M:\Kuznetsov\Otchet_test"             # корневая для auto
OUTPUT_FOLDER_MANUAL = r"M:\Kuznetsov\Otchet_test\ponedelnik"  # старт для manual

SCRIPT_DIR = Path(__file__).parent
TEMPLATE_FILE = SCRIPT_DIR / "template_Обработка_КМСС.docx"

HISTORY_DIR = SCRIPT_DIR / "history"
HISTORY_FILE = HISTORY_DIR / "weekly_processing_history.json"

# Папки для поиска по умолчанию (если не переданы в args)
DEFAULT_SEARCH_FOLDERS = [
    r"M:\Kuznetsov\Otchet_test\Archive",
    str(SCRIPT_DIR),
]
# ==================================


def plural_маршрут(n):
    """Склонение слова 'маршрут' по числу."""
    n = abs(int(n))
    if n % 10 == 1 and n % 100 != 11:
        return "маршрут"
    elif n % 10 in (2, 3, 4) and n % 100 not in (12, 13, 14):
        return "маршрута"
    else:
        return "маршрутов"


def ask_yes_no_dialog(message):
    """Показывает диалог Да/Нет через tkinter."""
    import tkinter as tk
    from tkinter import messagebox
    import threading

    result = [False]

    def show():
        try:
            root = tk.Tk()
            root.withdraw()
            root.attributes('-topmost', True)
            result[0] = messagebox.askyesno("⚠️ Подтверждение", message)
            root.destroy()
        except Exception:
            result[0] = False

    t = threading.Thread(target=show)
    t.start()
    t.join(timeout=120)
    return result[0]


def choose_folder_manual(initial_dir=None):
    """Открывает проводник для выбора папки сохранения отчёта."""
    import tkinter as tk
    from tkinter import filedialog
    import threading

    result = [None]

    def show():
        try:
            root = tk.Tk()
            root.withdraw()
            root.attributes('-topmost', True)
            folder = filedialog.askdirectory(
                title="Выберите папку для сохранения отчёта",
                initialdir=initial_dir or "M:\\"
            )
            result[0] = folder if folder else None
            root.destroy()
        except Exception:
            result[0] = None

    t = threading.Thread(target=show)
    t.start()
    t.join(timeout=300)
    return result[0]


def bring_word_to_front(filename_hint=None, max_attempts=5):
    """Выводит окно Word на передний план (если win32gui доступен)."""
    try:
        import win32gui
        import win32con
        import win32process
        import win32api
    except ImportError:
        return False

    import time

    for attempt in range(max_attempts):
        time.sleep(0.5)
        try:
            windows = []

            def enum_callback(hwnd, _):
                if win32gui.IsWindowVisible(hwnd):
                    if win32gui.GetClassName(hwnd) == "OpusApp":
                        title = win32gui.GetWindowText(hwnd)
                        windows.append((hwnd, title))

            win32gui.EnumWindows(enum_callback, None)

            if not windows:
                continue

            target_hwnd = None
            if filename_hint:
                for hwnd, title in windows:
                    if filename_hint in title:
                        target_hwnd = hwnd
                        break

            if target_hwnd is None:
                target_hwnd = windows[0][0]

            foreground = win32gui.GetForegroundWindow()
            fg_thread = win32process.GetWindowThreadProcessId(foreground)[0]
            target_thread = win32process.GetWindowThreadProcessId(target_hwnd)[0]
            current_thread = win32api.GetCurrentThreadId()

            if fg_thread != current_thread:
                win32process.AttachThreadInput(current_thread, fg_thread, True)
            if target_thread != current_thread:
                win32process.AttachThreadInput(current_thread, target_thread, True)

            win32gui.ShowWindow(target_hwnd, win32con.SW_RESTORE)
            win32gui.SetForegroundWindow(target_hwnd)
            win32gui.BringWindowToTop(target_hwnd)

            if fg_thread != current_thread:
                win32process.AttachThreadInput(current_thread, fg_thread, False)
            if target_thread != current_thread:
                win32process.AttachThreadInput(current_thread, target_thread, False)

            return True

        except Exception:
            continue

    return False


def find_auto_folder(root_dir, start_date, end_date, log_func=print):
    """
    Автоматически определяет папку для сохранения отчёта.

    Логика:
    - Год и месяц определяются по большинству дней периода.
    - Номер недели:
      * 01 нед — неделя, где большинство дней уже в этом месяце.
      * Если неделя с 1-м числом в большинстве принадлежит прошлому месяцу — 01 нед сдвигается.
    - Если папки нет — создаётся.
    """
    from datetime import date as date_cls

    # Приводим datetime к date (если пришло datetime)
    if isinstance(start_date, datetime):
        start_d = start_date.date()
    else:
        start_d = start_date

    if isinstance(end_date, datetime):
        end_d = end_date.date()
    else:
        end_d = end_date

    # === 1. Определяем год и месяц по большинству дней ===
    days_by_month = {}
    current = start_d
    while current <= end_d:
        key = (current.year, current.month)
        days_by_month[key] = days_by_month.get(key, 0) + 1
        current += timedelta(days=1)

    (year, month), dominant_days = max(days_by_month.items(), key=lambda x: x[1])
    log_func(f"📊 Месяц-хозяин: {year}-{month:02d} ({dominant_days} дней)")

    # === 2. Определяем понедельник 01-й недели ===
    first_day = date_cls(year, month, 1)
    days_to_monday = first_day.weekday()
    week_with_1st_monday = first_day - timedelta(days=days_to_monday)

    # Проверяем, сколько дней этого месяца в этой неделе
    week_end = week_with_1st_monday + timedelta(days=6)
    days_in_month = 0
    cur = week_with_1st_monday
    while cur <= week_end:
        if cur.month == month and cur.year == year:
            days_in_month += 1
        cur += timedelta(days=1)

    # Если в неделе с 1-м числом большинство дней НЕ в нашем месяце,
    # то 01 нед — следующая неделя
    if days_in_month < 4:
        first_week_monday = week_with_1st_monday + timedelta(days=7)
        log_func(f"📅 Неделя с 1-м числом содержит только {days_in_month} дней месяца — "
                 f"01 нед начинается с {first_week_monday.strftime('%d.%m.%Y')}")
    else:
        first_week_monday = week_with_1st_monday
        log_func(f"📅 Неделя с 1-м числом содержит {days_in_month} дней месяца — "
                 f"01 нед начинается с {first_week_monday.strftime('%d.%m.%Y')}")

    # === 3. Номер недели ===
    our_monday = start_d
    weeks_passed = (our_monday - first_week_monday).days // 7
    week_number = weeks_passed + 1

    log_func(f"📅 Номер недели: {week_number}")

    if week_number < 1:
        week_number = 1
    if week_number > 5:
        log_func(f"⚠️ Номер недели {week_number} > 5 — использую 'За месяц'")
        week_folder = "За месяц"
    else:
        week_folder = f"{week_number:02d} нед"

    # === 4. Формируем пути ===
    month_names = {
        1: "янв", 2: "фев", 3: "мар", 4: "апр",
        5: "май", 6: "июн", 7: "июл", 8: "авг",
        9: "сен", 10: "окт", 11: "ноя", 12: "дек"
    }

    year_folder = f"{year}-КМСС"
    month_folder = f"{month:02d} {month_names[month]} {year}"

    full_path = Path(root_dir) / year_folder / month_folder / week_folder

    log_func(f"📁 Папка назначения: {full_path}")

    # === 5. Создаём если нет ===
    try:
        full_path.mkdir(parents=True, exist_ok=True)
    except Exception as e:
        log_func(f"❌ Не удалось создать папку: {e}")
        return None

    return full_path


def get_report_period(today):
    """
    Определяет период отчёта: прошлый понедельник → воскресенье.
    Возвращает (start_date, end_date, monday).
    """
    days_back = today.weekday()
    monday = today - timedelta(days=days_back)

    if days_back == 0:
        end_date = monday - timedelta(days=1)
        start_date = end_date - timedelta(days=6)
    else:
        start_date = monday
        end_date = monday + timedelta(days=6)

    return start_date, end_date, monday


# ===== ИСТОРИЯ =====

def load_history():
    if HISTORY_FILE.exists():
        try:
            with open(HISTORY_FILE, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            return {"reports": []}
    return {"reports": []}


def save_history(history):
    HISTORY_DIR.mkdir(parents=True, exist_ok=True)
    with open(HISTORY_FILE, 'w', encoding='utf-8') as f:
        json.dump(history, f, ensure_ascii=False, indent=4)


def find_report_in_history(history, start_date, end_date):
    start_str = start_date.strftime("%Y-%m-%d")
    end_str = end_date.strftime("%Y-%m-%d")

    for report in history.get("reports", []):
        if report["period_start"] == start_str and report["period_end"] == end_str:
            return report
    return None


def add_to_history(history, start_date, end_date, target_file):
    start_str = start_date.strftime("%Y-%m-%d")
    end_str = end_date.strftime("%Y-%m-%d")

    for report in history.get("reports", []):
        if report["period_start"] == start_str and report["period_end"] == end_str:
            report["created"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            report["target_file"] = os.path.basename(target_file)
            save_history(history)
            return

    history["reports"].append({
        "period_start": start_str,
        "period_end": end_str,
        "created": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "target_file": os.path.basename(target_file)
    })
    save_history(history)


def show_history_and_check_gaps(history, log_func=print):
    reports = history.get("reports", [])
    missed_total = 0

    log_func("")
    log_func("=" * 50)
    log_func("ИСТОРИЯ ОТЧЁТОВ")
    log_func("=" * 50)

    if not reports:
        log_func("   (история пуста — это первый отчёт)")
        return 0

    reports_sorted = sorted(reports, key=lambda r: r["period_start"])

    for report in reports_sorted:
        try:
            start_dt = datetime.strptime(report["period_start"], "%Y-%m-%d")
            end_dt = datetime.strptime(report["period_end"], "%Y-%m-%d")
            start_fmt = start_dt.strftime("%d.%m.%Y")
            end_fmt = end_dt.strftime("%d.%m.%Y")
        except:
            start_fmt = report["period_start"]
            end_fmt = report["period_end"]

        log_func(f"   ✅ {start_fmt} – {end_fmt}  (создан {report['created']})")

    for i in range(1, len(reports_sorted)):
        prev_end = datetime.strptime(reports_sorted[i - 1]["period_end"], "%Y-%m-%d")
        curr_start = datetime.strptime(reports_sorted[i]["period_start"], "%Y-%m-%d")

        gap_days = (curr_start - prev_end).days
        if gap_days > 1:
            missed_weeks = (gap_days - 1) // 7
            missed_total += missed_weeks
            log_func(f"   ⚠️ ПРОПУЩЕНО недель: {missed_weeks} "
                     f"(между {reports_sorted[i - 1]['period_end']} "
                     f"и {reports_sorted[i]['period_start']})")

    return missed_total


# ===== ПОИСК И ИЗВЛЕЧЕНИЕ =====

def find_daily_report(target_date, search_folders, log_func=print):
    """Ищет файл Донесение_Метеор-М_КМСС_ДДММГГГГ.docx за нужную дату
    в списке папок (в порядке приоритета)."""
    date_str = target_date.strftime("%d%m%Y")
    expected_name = f"Донесение_Метеор-М_КМСС_{date_str}.docx"

    for folder_str in search_folders:
        folder = Path(folder_str)
        if not folder.exists():
            continue

        full_path = folder / expected_name
        if full_path.exists() and full_path.is_file():
            log_func(f"   ✅ Найдено в: {folder}")
            return str(full_path)

    log_func(f"   ❌ Донесение за {target_date.strftime('%d.%m.%Y')} не найдено")
    return None


def extract_daily_values(docx_path, log_func=print):
    """Извлекает из донесения: обработано, в архив, баллистика."""
    try:
        doc = Document(docx_path)

        result = {
            'processed': None,
            'archived': None,
            'ballistic': None,
        }

        for table in doc.tables:
            for row in table.rows:
                row_text = ' '.join([c.text for c in row.cells])
                if 'КМСС' not in row_text:
                    continue

                cells = row.cells

                numbers = []
                for cell in cells:
                    text = cell.text.strip()
                    if 'КМСС' in text:
                        continue
                    if text.isdigit():
                        numbers.append(int(text))

                if len(numbers) >= 2:
                    result['processed'] = numbers[0]
                    result['archived'] = numbers[1]

                ballistic = 0
                for cell in cells:
                    text = cell.text
                    match = re.search(r'ВИД по баллистике:\s*(\d+)', text)
                    if match:
                        ballistic += int(match.group(1))
                    match = re.search(r'НП по баллистике:\s*(\d+)', text)
                    if match:
                        ballistic += int(match.group(1))
                result['ballistic'] = ballistic

                if result['processed'] is not None:
                    return result

        return None

    except Exception as e:
        log_func(f"❌ Ошибка чтения {os.path.basename(docx_path)}: {e}")
        return None


def collect_week_data(start_date, end_date, search_folders, log_func=print):
    """Собирает данные за все 7 дней периода."""
    total_processed = 0
    total_archived = 0
    total_ballistic = 0

    log_func("")
    log_func("=" * 50)
    log_func("СБОР ДАННЫХ ПО ДНЯМ")
    log_func("=" * 50)

    current = start_date
    while current <= end_date:
        date_str = current.strftime("%d.%m.%Y")
        log_func(f"\n📅 {date_str}:")

        report_path = find_daily_report(current, search_folders, log_func)
        if not report_path:
            return None

        values = extract_daily_values(report_path, log_func)
        if not values:
            log_func(f"   ❌ Не удалось извлечь данные")
            return None

        log_func(f"   📊 Обработано: {values['processed']}, "
                 f"в архив: {values['archived']}, "
                 f"баллистика: {values['ballistic']}")

        total_processed += values['processed']
        total_archived += values['archived']
        total_ballistic += values['ballistic']

        current += timedelta(days=1)

    log_func("")
    log_func("=" * 50)
    log_func("ИТОГО ЗА ПЕРИОД")
    log_func("=" * 50)
    log_func(f"   Всего обработано:    {total_processed}")
    log_func(f"   Всего внесено:       {total_archived}")
    log_func(f"   Всего по баллистике: {total_ballistic}")
    log_func(f"   БСКВУ:               {total_processed - total_ballistic}")

    return {
        'processed': total_processed,
        'archived': total_archived,
        'ballistic': total_ballistic,
        'bskvu': total_processed - total_ballistic,
    }


# ===== ЗАПОЛНЕНИЕ ШАБЛОНА =====

def set_cell_text(cell, value):
    """Устанавливает текст в ячейку, сохраняя форматирование первого run."""
    for p in cell.paragraphs[1:]:
        p._element.getparent().remove(p._element)

    first_p = cell.paragraphs[0]
    if first_p.runs:
        for r in first_p.runs[1:]:
            r._element.getparent().remove(r._element)
        first_p.runs[0].text = str(value)
    else:
        first_p.add_run(str(value))


def fill_template(template_path, output_path, start_date, end_date, data, log_func=print):
    """Заполняет шаблон данными и сохраняет."""
    doc = Document(template_path)

    start_str = start_date.strftime("%d.%m.%Y")
    end_str = end_date.strftime("%d.%m.%Y")
    period_table = f"{start_str}-{end_str}"

    total = data['processed']
    bskvu = data['bskvu']
    ballistic = data['ballistic']
    archived = data['archived']

    percent_bskvu = round(bskvu / total * 100) if total else 0
    percent_ballistic = round(ballistic / total * 100) if total else 0

    # === 1. ЗАГОЛОВОК ===
    for paragraph in doc.paragraphs:
        text = paragraph.text
        if 'за период с' in text and 'по' in text:
            new_text = re.sub(
                r'с \d{2}\.\d{2}\.\d{4}\s+по\s+\d{2}\.\d{2}\.\d{4}',
                f'с {start_str} по {end_str}',
                text
            )

            if paragraph.runs:
                first_run = paragraph.runs[0]
                for r in paragraph.runs[1:]:
                    r._element.getparent().remove(r._element)
                first_run.text = new_text

            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.line_spacing = 1.0

            log_func(f"   ✅ Заголовок: с {start_str} по {end_str}")

    # === 2. ТАБЛИЦА ===
    if doc.tables:
        table = doc.tables[0]

        if len(table.rows) >= 2:
            row = table.rows[1]
            cells = row.cells

            if len(cells) >= 5:
                set_cell_text(cells[0], period_table)
                set_cell_text(cells[1], total)
                set_cell_text(cells[2], bskvu)
                set_cell_text(cells[3], ballistic)
                set_cell_text(cells[4], archived)

                log_func(f"   ✅ Таблица: период={period_table}, "
                         f"всего={total}, БСКВУ={bskvu}, "
                         f"баллистика={ballistic}, в архив={archived}")

    # === 3. ТЕКСТ "ВЫВОД" ===
    for paragraph in doc.paragraphs:
        text = paragraph.text
        if 'по результатам стандартной обработки' not in text:
            continue

        runs = paragraph.runs

        if len(runs) >= 28:
            total_str = str(total)
            runs[2].text = total_str[0]
            runs[3].text = total_str[1:] if len(total_str) > 1 else ''

            runs[9].text = str(percent_bskvu)
            runs[18].text = str(ballistic)
            runs[24].text = str(percent_ballistic)

            # Склонение «маршрут» для общего числа
            total_plural = plural_маршрут(total)
            if total_plural == "маршрут":
                runs[6].text = ''
            elif total_plural == "маршрута":
                runs[6].text = 'а'
            else:
                runs[6].text = 'ов'

            # Склонение «маршрут» для баллистики
            ballistic_plural = plural_маршрут(ballistic)
            if ballistic_plural == "маршрут":
                runs[21].text = ''
            elif ballistic_plural == "маршрута":
                runs[21].text = 'а'
            else:
                runs[21].text = 'ов'

            # === Склонение глагола «обработаны» → «обработан» ===
            # Run #14 — окончание «ы» после «обработан»
            # Run #26 — окончание «ы» после «обработан»
            if total == 1:
                runs[14].text = ''  # «обработан»
            else:
                runs[14].text = 'ы'  # «обработаны»

            if ballistic == 1:
                runs[26].text = ''  # «обработан»
            else:
                runs[26].text = 'ы'  # «обработаны»

            log_func(f"   ✅ Вывод обновлён: "
                     f"{total} ({percent_bskvu}%), {ballistic} ({percent_ballistic}%)")
        else:
            log_func(f"   ⚠️ Структура runs не совпадает: {len(runs)} вместо 28")

            plural_total = plural_маршрут(total)
            plural_ball = plural_маршрут(ballistic)

            new_text = (
                f"Вывод: по результатам стандартной обработки {total} {plural_total} "
                f"({percent_bskvu}%) съемки КМСС-2 обработаны с использованием данных БСКВУ, "
                f"{ballistic} {plural_ball} ({percent_ballistic}%) обработаны с использованием "
                f"данных баллистического прогноза. "
            )

            if runs:
                first_run = runs[0]
                for r in runs[1:]:
                    r._element.getparent().remove(r._element)
                first_run.text = new_text

            paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            paragraph.paragraph_format.first_line_indent = Cm(1.0)
            paragraph.paragraph_format.line_spacing = 1.0
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)

    # === СОХРАНЕНИЕ ===
    doc.save(output_path)
    log_func(f"💾 Файл сохранён: {output_path}")


# ===== ОСНОВНАЯ ФУНКЦИЯ =====

def run_with_args(args=None):
    output_mode = OUTPUT_MODE
    output_root = OUTPUT_ROOT
    output_folder_manual = OUTPUT_FOLDER_MANUAL
    search_folders = DEFAULT_SEARCH_FOLDERS
    force_date = None
    test_mode = False
    callback = print
    confirm_func = None

    if args:
        output_mode = args.get('output_mode', output_mode)
        output_root = args.get('output_root', output_root)
        output_folder_manual = args.get('output_folder_manual', output_folder_manual)
        search_folders = args.get('search_folders', search_folders)
        force_date = args.get('force_date', force_date)
        test_mode = args.get('test_mode', test_mode)
        callback = args.get('callback', callback)
        confirm_func = args.get('confirm_func', confirm_func)

    def log(msg):
        print(msg)
        if callback:
            callback(msg)

    try:
        # === ДАТА ===
        if force_date:
            today = datetime.strptime(force_date, "%Y-%m-%d")
            log(f"🧪 ЭМУЛЯЦИЯ ДАТЫ: {today.strftime('%d.%m.%Y, %A')}")
        else:
            today = datetime.now()
            log(f"📅 Дата запуска: {today.strftime('%d.%m.%Y, %A')}")

        if test_mode:
            log("🧪 ТЕСТОВЫЙ РЕЖИМ: файл НЕ будет создан")

        # === ПЕРИОД ===
        start_date, end_date, monday = get_report_period(today)
        log(f"📅 Ближайший понедельник: {monday.strftime('%d.%m.%Y')}")
        log(f"📅 Период отчёта: {start_date.strftime('%d.%m.%Y')} – {end_date.strftime('%d.%m.%Y')}")

        # === ИСТОРИЯ ===
        history = load_history()
        missed = show_history_and_check_gaps(history, log)

        if missed > 0:
            warn = (f"⚠️ Обнаружены пропуски в истории!\n\n"
                    f"Пропущено недель: {missed}\n\n"
                    f"Продолжить?")
            answer = confirm_func(warn) if confirm_func else ask_yes_no_dialog(warn)
            if not answer:
                log("❌ Отменено")
                return False

        existing = find_report_in_history(history, start_date, end_date)
        if existing:
            log(f"⚠️ Отчёт за этот период уже был создан: {existing['created']}")
            question = (f"Отчёт за период {start_date.strftime('%d.%m.%Y')} – "
                        f"{end_date.strftime('%d.%m.%Y')} уже создан "
                        f"({existing['created']}).\n\nСоздать повторно?")
            answer = confirm_func(question) if confirm_func else ask_yes_no_dialog(question)
            if not answer:
                log("❌ Отменено")
                return False

        # === ПРОВЕРКА ШАБЛОНА ===
        if not TEMPLATE_FILE.exists():
            log(f"❌ Шаблон не найден: {TEMPLATE_FILE}")
            return False

        # === СБОР ДАННЫХ ===
        log("")
        log("=" * 50)
        log("ПОИСК ДОНЕСЕНИЙ")
        log("=" * 50)
        log(f"📂 Папки поиска донесений:")
        for f in search_folders:
            log(f"   - {f}")

        data = collect_week_data(start_date, end_date, search_folders, log)
        if not data:
            log("❌ Не удалось собрать данные")
            return False

        # === ИМЯ ФАЙЛА ===
        start_str = start_date.strftime("%d%m%Y")
        end_str = end_date.strftime("%d%m%Y")
        filename = f"Обработка КМСС{start_str}-{end_str}.docx"

        # === ОПРЕДЕЛЕНИЕ ПАПКИ НАЗНАЧЕНИЯ ===
        log("")
        log("=" * 50)
        log(f"РЕЖИМ СОХРАНЕНИЯ: {output_mode}")
        log("=" * 50)

        if output_mode == "auto":
            log(f"📂 Корневая папка: {output_root}")
            output_folder_path = find_auto_folder(
                output_root, start_date, end_date, log
            )
            if not output_folder_path:
                log("❌ Не удалось определить папку назначения")
                return False
        else:  # manual
            log("📂 Открываю проводник для выбора папки...")
            selected = choose_folder_manual(output_folder_manual)
            if not selected:
                log("❌ Пользователь отменил выбор папки")
                return False
            output_folder_path = Path(selected)
            log(f"   ✅ Выбрана папка: {output_folder_path}")

        output_path = output_folder_path / filename

        # === СОХРАНЕНИЕ ===
        if test_mode:
            log("")
            log("🧪 ТЕСТ: файл не создан")
            log(f"   Был бы создан: {output_path}")
        else:
            log("")
            log("=" * 50)
            log("ЗАПОЛНЕНИЕ ШАБЛОНА")
            log("=" * 50)

            fill_template(TEMPLATE_FILE, output_path, start_date, end_date, data, log)

            add_to_history(history, start_date, end_date, output_path)
            log("📋 Добавлено в историю")

            try:
                os.startfile(str(output_path))
                bring_word_to_front(filename_hint=filename)
            except Exception as e:
                log(f"⚠️ Не удалось открыть файл: {e}")

        log("")
        log("🎯 Скрипт успешно завершён!")
        return True

    except Exception as e:
        log(f"❌ Критическая ошибка: {e}")
        import traceback
        log(traceback.format_exc())
        return False


if __name__ == "__main__":
    test_args = {
        'output_mode': "auto",
        'output_root': r"M:\Kuznetsov\Otchet_test",
        'search_folders': [
            r"M:\Kuznetsov\Otchet_test\Archive",
            r"G:\KMSS_task\scripts",
        ],
        'force_date': "2026-09-21",
        'test_mode': True,
    }
    run_with_args(test_args)