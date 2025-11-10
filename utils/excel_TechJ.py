import openpyxl
from openpyxl import Workbook
import os
from config import ANSWERS_DIR, TEMPLATES_DIR


def generate_tech_journal():
    """
    Генерирует общий Excel-файл с техническим журналом (все записи)
    """
    # Путь к итоговому файлу
    output_path = os.path.join(TEMPLATES_DIR, "tech_journal.xlsx")

    # Создаём новую книгу
    wb = Workbook()
    ws = wb.active
    ws.title = "Журнал учёта"

    # Заголовки (берём из шаблона вопросов)
    from config import EXCEL_QUESTIONS_PATH
    template_wb = openpyxl.load_workbook(EXCEL_QUESTIONS_PATH)
    template_ws = template_wb.active

    # Копируем заголовки из строки 1
    for col_num in range(1, template_ws.max_column + 1):
        header = template_ws.cell(row=1, column=col_num).value
        ws.cell(row=1, column=col_num, value=header)

    # Счётчик строк для итогового файла
    output_row = 2

    # Перебираем все файлы с ответами
    for filename in os.listdir(ANSWERS_DIR):
        if filename.startswith("answers_") and filename.endswith(".xlsx"):
            answers_path = os.path.join(ANSWERS_DIR, filename)
            answers_wb = openpyxl.load_workbook(answers_path)
            answers_ws = answers_wb.active

            # Перебираем строки с ответами (начиная с 2)
            for row_num in range(2, answers_ws.max_row + 1):
                # Проверяем, есть ли хоть один ответ в строке
                has_data = False
                for col_num in range(1, answers_ws.max_column + 1):
                    if answers_ws.cell(row=row_num, column=col_num).value is not None:
                        has_data = True
                        break
                
                if has_data:
                    # Копируем строку в итоговый файл
                    for col_num in range(1, answers_ws.max_column + 1):
                        value = answers_ws.cell(row=row_num, column=col_num).value
                        ws.cell(row=output_row, column=col_num, value=value)
                    output_row += 1

    # Сохраняем итоговый файл
    wb.save(output_path)
    return output_path
def find_rows_by_criteria(file_path, criteria):
    """
    Находит строки, где любая ячейка содержит criteria
    Возвращает список номеров строк
    """
    wb = openpyxl.load_workbook(file_path)
    ws = wb.active

    matching_rows = []
    for row_num in range(2, ws.max_row + 1):  # Начинаем с 2, т.к. 1 - заголовки
        for col_num in range(1, ws.max_column + 1):
            cell_value = ws.cell(row=row_num, column=col_num).value
            if cell_value and str(criteria).lower() in str(cell_value).lower():
                matching_rows.append(row_num)
                break  # Не проверяем другие столбцы в этой строке

    return matching_rows

def edit_cell_in_tech_journal(col_num, new_value, criteria):
    """
    Редактирует ячейку в техническом журнале
    Ищет строку по criteria (любое поле)
    """
    file_path = os.path.join(TEMPLATES_DIR, "tech_journal.xlsx")
    if not os.path.exists(file_path):
        raise FileNotFoundError("Технический журнал не найден. Сначала выполните /export.")

    # Находим строки по критерию
    matching_rows = find_rows_by_criteria(file_path, criteria)

    if not matching_rows:
        raise ValueError(f"Строка с критерием '{criteria}' не найдена.")
    elif len(matching_rows) > 1:
        raise ValueError(f"Найдено несколько строк с критерием '{criteria}'. Уточните критерий.")

    # Редактируем ячейку в найденной строке
    wb = openpyxl.load_workbook(file_path)
    ws = wb.active

    row_num = matching_rows[0]
    ws.cell(row=row_num, column=col_num, value=new_value)
    wb.save(file_path)

    return file_path

def add_row_to_tech_journal(data_dict):
    """
    Добавляет новую строку в технический журнал
    data_dict: словарь {столбец: значение}
    """
    file_path = os.path.join(TEMPLATES_DIR, "tech_journal.xlsx")
    if not os.path.exists(file_path):
        raise FileNotFoundError("Технический журнал не найден. Сначала выполните /export.")

    wb = openpyxl.load_workbook(file_path)
    ws = wb.active

    # Находим первую свободную строку
    row_num = 2
    while ws.cell(row=row_num, column=1).value is not None:
        row_num += 1

    # Записываем данные
    for col_num, value in data_dict.items():
        ws.cell(row=row_num, column=col_num, value=value)

    # Автоматически проставляем номер по порядку (столбец A)
    ws.cell(row=row_num, column=1, value=row_num - 1)

    wb.save(file_path)
    return file_path