# scripts/KMSS_data_login.py
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import Select
from selenium.common.exceptions import TimeoutException
import time
import os
import re
from datetime import datetime
from docx import Document


def get_number_from_docx(folder_path, log_func=print, confirm_func=None):
    """
    Находит .docx файл в папке, проверяет дату, извлекает число из таблицы.
    Если confirm_func не передан — показывает диалог через tkinter напрямую.
    """
    all_items = os.listdir(folder_path)
    docx_files = [
        f for f in all_items
        if f.endswith('.docx')
           and not f.startswith('~$')
           and os.path.isfile(os.path.join(folder_path, f))
    ]

    if len(docx_files) == 0:
        raise FileNotFoundError(f"В папке '{folder_path}' нет .docx файлов!")
    elif len(docx_files) > 1:
        raise Exception(f"В папке '{folder_path}' больше одного .docx файла: {docx_files}")

    file_path = os.path.join(folder_path, docx_files[0])
    file_name = docx_files[0]
    log_func(f"📄 Найден файл: {file_name}")

    # === ПРОВЕРКА ДАТЫ ФАЙЛА ===
    today = datetime.now().strftime("%d%m%Y")
    if today not in file_name:
        log_func(f"⚠️ Файл НЕ за сегодня! Ожидалась дата: {today}")

        # Если confirm_func передан — используем его
        # Иначе показываем диалог через tkinter сами
        if confirm_func:
            answer = confirm_func(
                f"Файл не за сегодняшнее число!\n\n"
                f"Файл: {file_name}\n"
                f"Ожидается дата: {today}\n\n"
                f"Вы уверены, что хотите продолжить?"
            )
        else:
            answer = _ask_yes_no_dialog(
                f"Файл не за сегодняшнее число!\n\n"
                f"Файл: {file_name}\n"
                f"Ожидается дата: {today}\n\n"
                f"Вы уверены, что хотите продолжить?"
            )

        if not answer:
            log_func("❌ Операция отменена пользователем")
            return None
    else:
        log_func(f"✅ Файл за сегодня: {file_name}")
    # === КОНЕЦ ПРОВЕРКИ ===

    doc = Document(file_path)
    table = doc.tables[0]

    cell_text = table.cell(3, 2).text.strip()
    log_func(f"📝 Текст в ячейке [4][3]: '{cell_text}'")

    match = re.search(r'[\d]+[.,\d]*', cell_text)
    if not match:
        raise ValueError(f"Не удалось найти число в тексте: '{cell_text}'")

    number_str = match.group().replace(',', '.')
    number = float(number_str)
    result = number * 1000
    log_func(f"✅ Извлечено: {number} тыс. км² → {result} км²")

    return result


def _ask_yes_no_dialog(message):
    """Показывает диалог Да/Нет через tkinter (создаёт своё окно)"""
    import tkinter as tk
    from tkinter import messagebox

    result = [False]

    def show():
        root = tk.Tk()
        root.withdraw()  # скрываем главное окно
        root.attributes('-topmost', True)  # поверх всех окон
        result[0] = messagebox.askyesno("⚠️ Подтверждение", message)
        root.destroy()

    # tkinter должен выполняться в главном потоке, но у нас скрипт в отдельном
    # Поэтому создаём отдельный поток для tkinter
    import threading
    t = threading.Thread(target=show)
    t.start()
    t.join(timeout=120)

    return result[0]


def find_chromedriver(log_func=print):
    """
    Ищет chromedriver.exe в нескольких местах:
    1. Рядом с exe (родительская папка scripts/)
    2. В папке scripts/
    3. В текущей директории
    """
    script_dir = os.path.dirname(os.path.abspath(__file__))
    exe_dir = os.path.dirname(script_dir)
    cwd = os.getcwd()

    search_paths = [
        os.path.join(exe_dir, 'chromedriver.exe'),
        os.path.join(script_dir, 'chromedriver.exe'),
        os.path.join(cwd, 'chromedriver.exe'),
    ]

    for path in search_paths:
        if os.path.exists(path):
            return path

    return None


def run_with_args(args=None):
    """
    Стандартная точка входа для GUI.

    Параметры в args:
    - url: адрес сайта
    - username: логин
    - password: пароль
    - folder_path: путь к папке с .docx
    - headless: запуск без показа браузера
    - callback: функция для логирования в GUI
    - confirm_func: функция для подтверждения (Да/Нет)
    """
    # Значения по умолчанию
    url = "http://1c-web/space_territories/user"
    username = "operator_mt"
    password = "111"
    folder_path = r"M:\КМСС\Донесение_по_обр_КМСС"
    headless = False
    callback = print
    confirm_func = None

    if args:
        url = args.get('url', url)
        username = args.get('username', username)
        password = args.get('password', password)
        folder_path = args.get('folder_path', folder_path)
        headless = args.get('headless', headless)
        callback = args.get('callback', callback)
        confirm_func = args.get('confirm_func', confirm_func)

    def log(msg):
        print(msg)
        if callback:
            callback(msg)

    driver = None

    try:
        log("🚀 Запуск заполнения территории...")

        # Настройка Chrome
        options = Options()
        options.add_argument("--start-maximized")
        if headless:
            options.add_argument("--headless")
        options.add_experimental_option("detach", True)

        # Поиск ChromeDriver
        driver_path = find_chromedriver(log)

        if driver_path:
            service = Service(driver_path)
            driver = webdriver.Chrome(service=service, options=options)
            log(f"🔧 Использую ChromeDriver: {driver_path}")
        else:
            log("🔧 ChromeDriver не найден рядом, пробую автоматический поиск...")
            driver = webdriver.Chrome(options=options)

        wait = WebDriverWait(driver, 15)

        log("🌐 Открываю страницу...")
        driver.get(url)

        # ШАГ 1: Проверка входа
        login_needed = False
        try:
            username_field = WebDriverWait(driver, 5).until(
                EC.presence_of_element_located(
                    (By.XPATH, "//input[@placeholder='Имя пользователя' or @placeholder='имя пользователя']"))
            )
            login_needed = True
            log("🔐 Обнаружена форма входа.")
        except TimeoutException:
            try:
                username_field = WebDriverWait(driver, 2).until(
                    EC.presence_of_element_located(
                        (By.XPATH, "//input[contains(@id, 'user') or contains(@name, 'user')]"))
                )
                login_needed = True
                log("🔐 Обнаружено поле пользователя (альтернативный поиск).")
            except TimeoutException:
                log("✅ Вход не требуется.")

        # ШАГ 2: Вход
        if login_needed:
            password_field = driver.find_element(By.XPATH,
                                                 "//input[@type='password' or @placeholder='Пароль' or @placeholder='пароль']")

            username_field.clear()
            username_field.send_keys(username)
            log("📝 Логин введён.")

            password_field.clear()
            password_field.send_keys(password)
            log("🔑 Пароль введён.")

            login_button = driver.find_element(By.XPATH,
                                               "//button[contains(., 'Войти') or contains(., 'ОК')] | "
                                               "//input[@type='submit' or @value='Войти' or @value='ОК'] | "
                                               "//div[@role='button' and contains(., 'Войти')]"
                                               )
            login_button.click()
            log("🚪 Кнопка входа нажата.")

            WebDriverWait(driver, 30).until(EC.staleness_of(username_field))
            log("⌛ Интерфейс загружается...")
            time.sleep(2)

        # ШАГ 3: Кнопка "Внести/изменить данные"
        log("🔍 Ищу кнопку 'Внести/изменить данные'...")
        btn_vnesti = WebDriverWait(driver, 15).until(
            EC.element_to_be_clickable((By.XPATH, "//*[contains(text(), 'Внести/изменить данные')]"))
        )
        btn_vnesti.click()
        log("✅ Кнопка нажата.")

        # ШАГ 4: Кнопка "Сегодня"
        log("🔍 Ищу кнопку 'Сегодня'...")
        btn_today = WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable((By.XPATH, "//button[normalize-space()='Сегодня']"))
        )
        btn_today.click()
        log("✅ Кнопка нажата.")
        time.sleep(1)

        # ШАГ 5: Выбор спутника
        log("🔍 Выбираю спутник...")
        select_element = WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.ID, "sputnik_name"))
        )
        select = Select(select_element)
        select.select_by_visible_text("«Метеор-М» №2-4 КМСС*")
        log("✅ Спутник выбран.")

        # ШАГ 6: Заполнение площадей
        log("🔍 Заполняю поля площади...")
        total_value = get_number_from_docx(folder_path, log, confirm_func)

        if total_value is None:
            log("❌ Отменено: файл не за сегодня")
            return False

        field_all = WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.ID, "all_adjusted"))
        )
        field_rf = driver.find_element(By.ID, "russia_adjusted")

        total_int = int(total_value)
        field_all.clear()
        field_all.send_keys(str(total_int))
        log(f"📝 Поле 'Общая': {total_int}")

        rf_value = round(total_int * 0.7)
        field_rf.clear()
        field_rf.send_keys(str(rf_value))
        log(f"📝 Поле 'РФ': {rf_value}")

        # ШАГ 7: Отправить данные
        log("🔍 Отправляю данные...")
        btn_submit = WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable((By.XPATH, "//button[normalize-space()='Отправить данные']"))
        )
        btn_submit.click()
        log("✅ Данные отправлены.")

        log("🎯 Скрипт успешно завершён!")
        return True

    except Exception as e:
        log(f"❌ Критическая ошибка: {e}")
        import traceback
        traceback.print_exc()
        return False

    finally:
        if driver:
            log("🔒 Браузер остаётся открытым для проверки.")


if __name__ == "__main__":
    test_args = {
        'url': "http://1c-web/space_territories/user",
        'username': "operator_mt",
        'password': "111",
        'folder_path': r"M:\КМСС\Донесение_по_обр_КМСС",
        'headless': False
    }
    run_with_args(test_args)