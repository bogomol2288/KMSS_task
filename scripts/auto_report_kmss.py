# scripts/auto_report_kmss.py
import os
import glob
import re
import shutil
from datetime import datetime
import pythoncom

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
import pdfplumber


class AutoReportKMSS:
    """Класс для автоматического формирования донесения КМСС"""

    def __init__(self, pdf_source_dir, docx_target_dir, log_func=print):
        self.log_func = log_func
        self.pdf_source_dir = pdf_source_dir
        self.docx_target_dir = docx_target_dir

    def log(self, message):
        self.log_func(message)

    def run(self):
        """Основной метод запуска"""
        pdf_path = self.find_pdf_in_directory()
        if not pdf_path:
            self.log("❌ PDF за сегодня не найден")
            return False

        result = self.extract_data_from_pdf(pdf_path)
        if result[0] is None:
            self.log("❌ Не удалось извлечь данные из PDF")
            return False

        total_episodes, total_area, cell8_vid_ball, cell8_vid_bskvu, cell8_np_ball, cell8_np_bskvu = result

        existing_docx = self.find_existing_docx()
        if not existing_docx:
            self.log("❌ Предыдущий DOCX не найден")
            return False

        cell3_base = self.extract_cell_value(2, 3, existing_docx)
        cell4_base = self.extract_cell_value(2, 4, existing_docx)
        cell7_base = self.extract_cell_float(3, 3, existing_docx)

        cell3_value = cell3_base + int(total_episodes)
        cell4_value = cell4_base + int(total_episodes)
        cell7_value = cell7_base + float(total_area)

        filename = self.create_document(
            total_episodes, total_area,
            cell8_vid_ball, cell8_vid_bskvu,
            cell8_np_ball, cell8_np_bskvu,
            cell3_value, cell4_value, cell7_value
        )

        self.log(f"✅ Донесение сформировано: {filename}")

        self.manage_docx_in_target_dir(filename)
        self.move_to_archive(pdf_path, existing_docx)

        return True

    def find_pdf_in_directory(self):
        if not os.path.exists(self.pdf_source_dir):
            os.makedirs(self.pdf_source_dir)
            return None
        today = datetime.now().strftime("%d%m%Y")
        search_pattern = os.path.join(self.pdf_source_dir, f'KMSS_Report_*_{today}_*.pdf')
        pdf_files = glob.glob(search_pattern)
        if pdf_files:
            self.log(f"📄 PDF: {os.path.basename(pdf_files[0])}")
            return pdf_files[0]
        return None

    def find_existing_docx(self):
        docx_files = glob.glob('Донесение_Метеор-М_КМСС_*.docx')
        docx_files = [f for f in docx_files if 'расшифровка' not in f.lower()]
        today = datetime.now().strftime("%d%m%Y")
        docx_filtered = [f for f in docx_files if today not in f]
        if docx_filtered:
            docx_filtered.sort(reverse=True)
            return docx_filtered[0]
        return None

    def extract_data_from_pdf(self, pdf_path):
        try:
            with pdfplumber.open(pdf_path) as pdf:
                for page in pdf.pages:
                    tables = page.extract_tables()
                    for table in tables:
                        for row in table:
                            row_text = ' '.join([str(cell) for cell in row if cell])
                            if 'Метеор-М' in row_text and '№2-4' in row_text:
                                values = [str(cell).strip() for cell in row if cell and str(cell).strip()]
                                numbers = []
                                for val in values:
                                    try:
                                        if '.' in val:
                                            numbers.append(float(val))
                                        else:
                                            numbers.append(int(val))
                                    except ValueError:
                                        pass
                                if len(numbers) >= 2:
                                    return (
                                        str(int(numbers[0])),
                                        str(numbers[1]),
                                        str(int(numbers[7])) if len(numbers) > 7 else '0',
                                        str(int(numbers[8])) if len(numbers) > 8 else '0',
                                        str(int(numbers[10])) if len(numbers) > 10 else '0',
                                        str(int(numbers[11])) if len(numbers) > 11 else '0'
                                    )
            return None, None, None, None, None, None
        except:
            return None, None, None, None, None, None

    def extract_cell_value(self, row_idx, col_idx, docx_path):
        try:
            doc = Document(docx_path)
            if doc.tables and len(doc.tables[0].rows) > row_idx:
                row = doc.tables[0].rows[row_idx]
                if len(row.cells) > col_idx:
                    text = row.cells[col_idx].text.strip()
                    numbers = re.findall(r'\d+', text)
                    if numbers:
                        return int(numbers[0])
        except:
            pass
        return 0

    def extract_cell_float(self, row_idx, col_idx, docx_path):
        try:
            doc = Document(docx_path)
            if doc.tables and len(doc.tables[0].rows) > row_idx:
                row = doc.tables[0].rows[row_idx]
                if len(row.cells) > col_idx:
                    text = row.cells[col_idx].text.strip()
                    numbers = re.findall(r'\d+\.?\d*', text)
                    if numbers:
                        return float(numbers[0])
        except:
            pass
        return 0

    def manage_docx_in_target_dir(self, new_docx_filename):
        """
        Копирует новый DOCX в целевую папку (перезаписывает, если уже есть за сегодня).
        Все старые файлы донесений перемещает в папку 'Отправленные'.
        """
        if not os.path.exists(self.docx_target_dir):
            os.makedirs(self.docx_target_dir)
            self.log(f"📁 Создана папка: {self.docx_target_dir}")

        today_str = datetime.now().strftime("%d%m%Y")
        sent_folder = os.path.join(self.docx_target_dir, 'Отправленные')

        # 1. Перемещаем ВСЕ старые донесения (кроме сегодняшнего) в "Отправленные"
        pattern = os.path.join(self.docx_target_dir, 'Донесение_Метеор-М_КМСС_*.docx')
        all_docx = glob.glob(pattern)

        for filepath in all_docx:
            filename = os.path.basename(filepath)
            # Пропускаем сегодняшний файл (он будет перезаписан новым)
            if today_str in filename:
                continue

            if not os.path.exists(sent_folder):
                os.makedirs(sent_folder)
                self.log(f"📁 Создана папка: Отправленные/")

            dest = os.path.join(sent_folder, filename)
            # Если в "Отправленных" уже есть такой файл — добавляем метку времени
            if os.path.exists(dest):
                name, ext = os.path.splitext(filename)
                dest = os.path.join(sent_folder, f'{name}_{datetime.now().strftime("%H%M%S")}{ext}')

            shutil.move(filepath, dest)
            self.log(f"📦 {filename} → Отправленные/")

        # 2. Копируем новый файл (перезаписывает, если уже есть за сегодня)
        if os.path.exists(new_docx_filename):
            dest_path = os.path.join(self.docx_target_dir, os.path.basename(new_docx_filename))
            shutil.copy2(new_docx_filename, dest_path)
            self.log(f"📁 Новый DOCX скопирован: {os.path.basename(new_docx_filename)} → {self.docx_target_dir}")
    def move_to_archive(self, pdf_path, docx_path):
        archive_folder = 'Archive'
        if not os.path.exists(archive_folder):
            os.makedirs(archive_folder)
        for file_path in [pdf_path, docx_path]:
            if file_path and os.path.exists(file_path):
                filename = os.path.basename(file_path)
                dest = os.path.join(archive_folder, filename)
                if os.path.exists(dest):
                    name, ext = os.path.splitext(filename)
                    dest = os.path.join(archive_folder, f'{name}_{datetime.now().strftime("%H%M%S")}{ext}')
                shutil.move(file_path, dest)
                self.log(f"📦 {filename} → Archive/")

    def format_number(self, value, decimals=0):
        if decimals == 0:
            return f'{int(value)}'
        return f'{value:.{decimals}f}'

    def create_document(self, total_episodes, total_area, cell8_vid_ball, cell8_vid_bskvu,
                        cell8_np_ball, cell8_np_bskvu, cell3_value, cell4_value, cell7_value):
        doc = Document()

        for section in doc.sections:
            section.top_margin = Cm(1)
            section.bottom_margin = Cm(2)
            section.left_margin = Cm(2)
            section.right_margin = Cm(1.5)

        current_date = datetime.now()
        months = {1: 'января', 2: 'февраля', 3: 'марта', 4: 'апреля', 5: 'мая', 6: 'июня',
                  7: 'июля', 8: 'августа', 9: 'сентября', 10: 'октября', 11: 'ноября', 12: 'декабря'}

        # Заголовок
        title = doc.add_paragraph()
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        title.paragraph_format.space_before = Pt(0)
        title.paragraph_format.space_after = Pt(0)
        title.paragraph_format.line_spacing = 1.0
        run_title = title.add_run('Донесение о работе с КА «Метеор-М» №2-4')
        run_title.bold = True
        run_title.underline = True
        run_title.font.size = Pt(14)
        run_title.font.name = 'Times New Roman'

        date_para = doc.add_paragraph()
        date_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        date_para.paragraph_format.space_before = Pt(0)
        date_para.paragraph_format.space_after = Pt(0)
        date_para.paragraph_format.line_spacing = 1.0
        run_date = date_para.add_run(f'за {current_date.day} {months[current_date.month]} {current_date.year} г.')
        run_date.bold = True
        run_date.underline = True
        run_date.font.size = Pt(14)
        run_date.font.name = 'Times New Roman'

        doc.add_paragraph()

        # Подзаголовок
        subtitle = doc.add_paragraph()
        subtitle.alignment = WD_ALIGN_PARAGRAPH.LEFT
        subtitle.paragraph_format.space_before = Pt(0)
        subtitle.paragraph_format.space_after = Pt(0)
        subtitle.paragraph_format.left_indent = Cm(0.3)
        subtitle.paragraph_format.line_spacing = 1.0
        sub_run = subtitle.add_run('Результаты обработки данных КА «Метеор-М» № 2-4')
        sub_run.bold = True
        sub_run.font.size = Pt(11)
        sub_run.font.name = 'Times New Roman'

        # Таблица
        table = doc.add_table(rows=7, cols=6)
        table.style = 'Table Grid'

        widths = [Cm(5.5), Cm(2.5), Cm(2.5), Cm(2.5), Cm(2.5), Cm(5.0)]
        for row in table.rows:
            for i, cell in enumerate(row.cells):
                cell.width = widths[i]

        # Строка 1
        cell_1_1 = table.rows[0].cells[0]
        cell_1_1.text = 'Вид цифровой\nинформации'
        cell_1_1.paragraphs[0].runs[0].font.size = Pt(12)
        cell_1_1.paragraphs[0].runs[0].font.name = 'Times New Roman'
        cell_1_1.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        cell_1_1.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        cell_1_2 = table.rows[0].cells[1]
        cell_1_2.text = 'Обработано\nмаршрутов'
        cell_1_2.paragraphs[0].runs[0].font.size = Pt(9)
        cell_1_2.paragraphs[0].runs[0].font.name = 'Times New Roman'
        cell_1_2.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        cell_1_2.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        cell_1_3 = table.rows[0].cells[2]
        cell_1_3.text = 'Внесено в\nархив\nмаршрутов'
        cell_1_3.paragraphs[0].runs[0].font.size = Pt(9)
        cell_1_3.paragraphs[0].runs[0].font.name = 'Times New Roman'
        cell_1_3.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        cell_1_3.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        cell_1_4 = table.rows[0].cells[3]
        cell_1_4.merge(table.rows[0].cells[4])
        cell_1_4.text = 'Всего маршрутов\nсъемки с 05.03.2024 г.'
        cell_1_4.paragraphs[0].runs[0].font.size = Pt(12)
        cell_1_4.paragraphs[0].runs[0].font.name = 'Times New Roman'
        cell_1_4.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        cell_1_4.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        cell_1_6 = table.rows[0].cells[5]
        cell_1_6.text = 'Примечание'
        cell_1_6.paragraphs[0].runs[0].font.size = Pt(12)
        cell_1_6.paragraphs[0].runs[0].font.name = 'Times New Roman'
        cell_1_6.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        cell_1_6.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        # Строка 2
        table.rows[0].cells[0].merge(table.rows[1].cells[0])
        table.rows[0].cells[1].merge(table.rows[1].cells[1])
        table.rows[0].cells[2].merge(table.rows[1].cells[2])
        table.rows[0].cells[5].merge(table.rows[1].cells[5])

        cell_2_4 = table.rows[1].cells[3]
        cell_2_4.text = 'Обработано'
        cell_2_4.paragraphs[0].runs[0].font.size = Pt(12)
        cell_2_4.paragraphs[0].runs[0].font.name = 'Times New Roman'
        cell_2_4.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        cell_2_4.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        cell_2_5 = table.rows[1].cells[4]
        cell_2_5.text = 'Внесено в\nархив'
        cell_2_5.paragraphs[0].runs[0].font.size = Pt(12)
        cell_2_5.paragraphs[0].runs[0].font.name = 'Times New Roman'
        cell_2_5.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        cell_2_5.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        # Строка 3
        cell_3_1 = table.rows[2].cells[0]
        cell_3_1.text = 'КМСС\n(потоковая обработка)\nНЦ ОМЗ'
        cell_3_1.paragraphs[0].runs[0].font.size = Pt(12)
        cell_3_1.paragraphs[0].runs[0].font.name = 'Times New Roman'
        cell_3_1.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        cell_3_1.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        cell_3_2 = table.rows[2].cells[1]
        cell_3_2.text = self.format_number(int(total_episodes))
        cell_3_2.paragraphs[0].runs[0].font.size = Pt(12)
        cell_3_2.paragraphs[0].runs[0].font.name = 'Times New Roman'
        cell_3_2.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        cell_3_2.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        cell_3_3 = table.rows[2].cells[2]
        cell_3_3.text = self.format_number(int(total_episodes))
        cell_3_3.paragraphs[0].runs[0].font.size = Pt(12)
        cell_3_3.paragraphs[0].runs[0].font.name = 'Times New Roman'
        cell_3_3.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        cell_3_3.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        cell_3_4 = table.rows[2].cells[3]
        cell_3_4.text = self.format_number(cell3_value)
        cell_3_4.paragraphs[0].runs[0].font.size = Pt(12)
        cell_3_4.paragraphs[0].runs[0].font.name = 'Times New Roman'
        cell_3_4.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        cell_3_4.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        cell_3_5 = table.rows[2].cells[4]
        cell_3_5.text = self.format_number(cell4_value)
        cell_3_5.paragraphs[0].runs[0].font.size = Pt(12)
        cell_3_5.paragraphs[0].runs[0].font.name = 'Times New Roman'
        cell_3_5.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        cell_3_5.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        # Строка 4
        table.rows[2].cells[0].merge(table.rows[3].cells[0])
        table.rows[2].cells[5].merge(table.rows[3].cells[5])

        cell_4_2 = table.rows[3].cells[1]
        cell_4_2.merge(table.rows[3].cells[2])
        cell_4_2.text = f'{self.format_number(float(total_area), 2)} тыс. км²'
        cell_4_2.paragraphs[0].runs[0].font.size = Pt(12)
        cell_4_2.paragraphs[0].runs[0].font.name = 'Times New Roman'
        cell_4_2.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        cell_4_2.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        cell_4_4 = table.rows[3].cells[3]
        cell_4_4.merge(table.rows[3].cells[4])
        cell_4_4.text = f'{self.format_number(cell7_value, 2)} тыс. км²'
        cell_4_4.paragraphs[0].runs[0].font.size = Pt(12)
        cell_4_4.paragraphs[0].runs[0].font.name = 'Times New Roman'
        cell_4_4.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        cell_4_4.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        # Ячейка Примечание
        cell_3_6 = table.rows[2].cells[5]
        cell_3_6.text = 'Обработано маршрутов'
        cell_3_6.paragraphs[0].runs[0].font.size = Pt(10)
        cell_3_6.paragraphs[0].runs[0].font.name = 'Times New Roman'
        cell_3_6.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT
        cell_3_6.paragraphs[0].paragraph_format.line_spacing = 1.0

        para2 = cell_3_6.add_paragraph()
        para2.paragraph_format.space_before = Pt(12)
        para2.paragraph_format.line_spacing = 1.0
        run2 = para2.add_run(f'ВИД по баллистике: {cell8_vid_ball}\nВИД по БСКВУ: {cell8_vid_bskvu}')
        run2.font.size = Pt(10)
        run2.font.name = 'Times New Roman'

        para3 = cell_3_6.add_paragraph()
        para3.paragraph_format.space_before = Pt(12)
        para3.paragraph_format.line_spacing = 1.0
        run3 = para3.add_run(f'НП по баллистике: {cell8_np_ball}\nНП по БСКВУ: {cell8_np_bskvu}')
        run3.font.size = Pt(10)
        run3.font.name = 'Times New Roman'

        cell_3_6.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        # Строка 5 — Постобработка
        cell_5 = table.rows[4].cells[0]
        cell_5.text = 'Постобработка'
        cell_5.paragraphs[0].runs[0].font.size = Pt(12)
        cell_5.paragraphs[0].runs[0].font.name = 'Times New Roman'
        cell_5.paragraphs[0].runs[0].bold = True
        cell_5.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT
        cell_5.paragraphs[0].paragraph_format.left_indent = Cm(0.3)
        cell_5.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        for col in range(1, 6):
            cell_5.merge(table.rows[4].cells[col])

        # Строка 6 — Кадры КМСС
        cell_6_1 = table.rows[5].cells[0]
        p = cell_6_1.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run_text = p.add_run('Кадры КМСС (обработка по заказ-\nнарядам, для НИОКР)')
        run_text.font.size = Pt(12)
        run_text.font.name = 'Times New Roman'
        run_footnote = p.add_run('1')
        run_footnote.font.superscript = True
        run_footnote.font.size = Pt(10)
        run_footnote.font.name = 'Times New Roman'
        cell_6_1.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        for col in range(1, 5):
            cell = table.rows[5].cells[col]
            cell.text = ''
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        cell_6_6 = table.rows[5].cells[5]
        cell_6_6.text = ''
        cell_6_6.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        # Строка 7
        table.rows[5].cells[0].merge(table.rows[6].cells[0])
        table.rows[5].cells[5].merge(table.rows[6].cells[5])

        cell_7_2 = table.rows[6].cells[1]
        cell_7_2.merge(table.rows[6].cells[2])
        cell_7_2.text = ''
        cell_7_2.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        cell_7_4 = table.rows[6].cells[3]
        cell_7_4.merge(table.rows[6].cells[4])
        cell_7_4.text = ''
        cell_7_4.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        cell_7_6 = table.rows[6].cells[5]
        cell_7_6.text = ''
        cell_7_6.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        # Примечание под таблицей
        note = doc.add_paragraph()
        note.paragraph_format.space_before = Pt(0)
        note.paragraph_format.space_after = Pt(0)
        note.paragraph_format.line_spacing = 1.0
        note.paragraph_format.left_indent = Cm(0.3)
        note_label = note.add_run('Примечание: ')
        note_label.font.size = Pt(12)
        note_label.font.name = 'Times New Roman'

        note_superscript = note.add_run('1')
        note_superscript.font.superscript = True
        note_superscript.font.size = Pt(10)
        note_superscript.font.name = 'Times New Roman'
        note.add_run(' ')

        note_text = note.add_run('Подсчет суммарной площади, полученной по обработке высокого уровня по')
        note_text.font.size = Pt(12)
        note_text.font.name = 'Times New Roman'

        note_line2 = doc.add_paragraph()
        note_line2.paragraph_format.space_before = Pt(0)
        note_line2.paragraph_format.space_after = Pt(0)
        note_line2.paragraph_format.line_spacing = 1.0
        note_line2.paragraph_format.left_indent = Cm(3.0)
        note_text_2 = note_line2.add_run(
            'заказ-нарядам и для НИОКР, в соответствии с принятой технологией выполняется 1 раз в месяц.')
        note_text_2.font.size = Pt(12)
        note_text_2.font.name = 'Times New Roman'

        filename = f'Донесение_Метеор-М_КМСС_{current_date.strftime("%d%m%Y")}.docx'
        doc.save(filename)
        return filename


def run_with_args(args=None):
    """Точка входа для GUI."""
    pythoncom.CoInitialize()

    # Сохраняем текущую директорию и переходим в папку скрипта
    original_dir = os.getcwd()
    os.chdir(os.path.dirname(os.path.abspath(__file__)))

    pdf_source_dir = r'M:\Kuznetsov\kmss_pdf'
    docx_target_dir = r'M:\Kuznetsov\doc_test'
    callback = print

    if args:
        pdf_source_dir = args.get('pdf_source_dir', pdf_source_dir)
        docx_target_dir = args.get('docx_target_dir', docx_target_dir)
        callback = args.get('callback', callback)

    try:
        callback("🚀 Запуск формирования донесения КМСС...")

        report = AutoReportKMSS(
            pdf_source_dir=pdf_source_dir,
            docx_target_dir=docx_target_dir,
            log_func=callback
        )

        result = report.run()

        if result:
            callback("✅ Донесение КМСС сформировано успешно!")
        else:
            callback("⚠️ Формирование завершено с ошибками")

        return result

    except Exception as e:
        callback(f"❌ Критическая ошибка: {e}")
        import traceback
        traceback.print_exc()
        return False

    finally:
        # Восстанавливаем исходную директорию
        os.chdir(original_dir)
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    test_args = {
        'pdf_source_dir': r'M:\Kuznetsov\kmss_pdf',
        'docx_target_dir': r'M:\Kuznetsov\doc_test'
    }
    run_with_args(test_args)