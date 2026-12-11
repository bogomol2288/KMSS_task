
import win32com.client
from datetime import datetime
import os
import subprocess
import time
import pythoncom  # <-- ДОБАВИТЬ ИМПОРТ


def run_with_args(args=None):
    """
    Стандартная точка входа для GUI.

    Параметры в args:
    - folder_path: путь к папке с .docx
    - to_email: адрес получателя
    - debug_mode: True/False
    - callback: функция для логирования в GUI
    """
    # Инициализация COM для этого потока
    pythoncom.CoInitialize()  # <-- ДОБАВИТЬ

    # Значения по умолчанию
    folder_path = r"M:\КМСС\Донесение_по_обр_КМСС"
    to_email = "meteor@ntsomz.ru"
    debug_mode = True
    callback = print

    # Переопределяем из args если переданы
    if args:
        folder_path = args.get('folder_path', folder_path)
        to_email = args.get('to_email', to_email)
        debug_mode = args.get('debug_mode', debug_mode)
        callback = args.get('callback', callback)

    def log(msg):
        """Вывод в консоль и в GUI"""
        print(msg)
        if callback:
            callback(msg)

    try:
        # Подключаемся к Outlook
        outlook = None

        try:
            outlook = win32com.client.GetActiveObject("Outlook.Application")
            log("📧 Подключились к запущенному Outlook")
        except:
            log("🚀 Outlook не запущен, запускаем...")
            subprocess.Popen(["start", "outlook"], shell=True)
            log("⏳ Ожидание загрузки Outlook...")
            time.sleep(10)

            for attempt in range(5):
                try:
                    outlook = win32com.client.GetActiveObject("Outlook.Application")
                    log(f"✅ Подключились с попытки {attempt + 1}")
                    break
                except:
                    if attempt < 4:
                        log(f"Попытка {attempt + 1}/5, ждем еще 3 секунды...")
                        time.sleep(3)
                    else:
                        outlook = win32com.client.Dispatch("Outlook.Application")
                        log("✅ Создан новый экземпляр Outlook")

        # Ищем .docx файл
        files = [f for f in os.listdir(folder_path) if f.endswith('.docx')]
        if not files:
            log(f"❌ Не найдено .docx файлов в папке: {folder_path}")
            return False

        file_path = os.path.join(folder_path, files[0])
        file_name = files[0]
        log(f"📎 Найден файл: {file_name}")

        # Создаем письмо
        mail = outlook.CreateItem(0)

        # Формируем тему
        today = datetime.now()
        months = ['января', 'февраля', 'марта', 'апреля', 'мая', 'июня',
                  'июля', 'августа', 'сентября', 'октября', 'ноября', 'декабря']
        date_str = f"{today.day} {months[today.month - 1]} {today.year}"
        subject = f"Донесение по обработке КМСС за {date_str}"

        mail.Subject = subject
        mail.Body = """С уважением,
Отдел целевого применения низкоорбитальных космических аппаратов гидрометеорологического назначения НЦ ОМЗ
АО "Российские космические системы" """
        mail.To = to_email
        mail.Attachments.Add(file_path)

        log(f"📧 Получатель: {to_email}")
        log(f"📎 Прикреплен файл: {file_name}")

        # Выбор режима работы
        if debug_mode:
            mail.Display(True)
            log(f"✅ Письмо открыто для проверки!")
            log(f"📋 Тема: {subject}")
            log(f"📧 Кому: {to_email}")
            log(f"📎 Вложение: {file_name}")
            log("💡 Проверьте письмо и нажмите 'Отправить'")
        else:
            mail.Send()
            log(f"✅ Письмо отправлено автоматически!")
            log(f"📋 Тема: {subject}")
            log(f"📧 Кому: {to_email}")
            log(f"📎 Вложение: {file_name}")

        return True

    except Exception as e:
        log(f"❌ Ошибка: {e}")
        import traceback
        traceback.print_exc()
        return False

    finally:
        # Освобождаем COM
        pythoncom.CoUninitialize()  # <-- ДОБАВИТЬ


if __name__ == "__main__":
    # Для тестового запуска напрямую
    test_args = {
        'folder_path': r"M:\КМСС\Донесение_по_обр_КМСС",
        'to_email': "meteor@ntsomz.ru",
        'debug_mode': True
    }
    run_with_args(test_args)