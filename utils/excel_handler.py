import openpyxl
from openpyxl import Workbook
import os
from config import EXCEL_QUESTIONS_PATH, ANSWERS_DIR

def read_questions_from_excel():
    """
    Читает вопросы из первой строки Excel файла (заголовки)
    Возвращает список словарей: [{'question': '...', 'col': N}, ...]
    """
    wb = openpyxl.load_workbook(EXCEL_QUESTIONS_PATH)
    ws = wb.active

    questions = []
    for col_num in range(1, ws.max_column + 1):  # Перебираем столбцы
        question = ws.cell(row=1, column=col_num).value
        if question:  # Если вопрос не пустой
            questions.append({'question': question.strip(), 'col': col_num})
    return questions

def save_answer_to_excel(user_id, question_col, answer):
    """
    Сохраняет ответ пользователя в копию Excel файла
    Ответ записывается в первую свободную строку (начиная со строки 2)
    """
    # Создаём папку для ответов, если её нет
    os.makedirs(ANSWERS_DIR, exist_ok=True)

    answers_file_path = os.path.join(ANSWERS_DIR, f"answers_{user_id}.xlsx")

    # Если файла нет - создаём его из шаблона
    if not os.path.exists(answers_file_path):
        wb_template = openpyxl.load_workbook(EXCEL_QUESTIONS_PATH)
        wb_template.save(answers_file_path)

    # Открываем файл с ответами
    try:
        wb = openpyxl.load_workbook(answers_file_path)
    except PermissionError:
        raise PermissionError(f"Файл {answers_file_path} занят другой программой. Закройте Excel и попробуйте снова.")

    ws = wb.active

    # Находим последнюю заполненную строку
    row_num = 2
    last_row = 2
    while True:
        has_data = False
        for col in range(1, ws.max_column + 1):
            if ws.cell(row=row_num, column=col).value is not None:
                has_data = True
                break
        if not has_data:
            break
        last_row = row_num
        row_num += 1

    # Если последняя строка пустая — используем её
    if last_row == 2 and ws.cell(row=2, column=1).value is None:
        target_row = 2
    else:
        # Если есть данные — используем следующую строку
        target_row = last_row + 1

    # Записываем ответ в ячейку (строка target_row, столбец question_col)
    ws.cell(row=target_row, column=question_col, value=answer)
    
    # Обновляем столбец A (номер по порядку) для всех заполненных строк
    for r in range(2, target_row + 1):
        # Проверяем, есть ли хотя бы один ответ в строке
        has_any_answer = False
        for col in range(2, ws.max_column + 1):  # Начинаем с B, т.к. A — номер
            if ws.cell(row=r, column=col).value is not None:
                has_any_answer = True
                break
        if has_any_answer and ws.cell(row=r, column=1).value is None:
            ws.cell(row=r, column=1, value=r - 1)  # Номер = строка - 1
    
    wb.save(answers_file_path)

def get_existing_answer(user_id, question_col):
    """
    Возвращает последний сохранённый ответ для данного вопроса
    """
    answers_file_path = os.path.join(ANSWERS_DIR, f"answers_{user_id}.xlsx")
    if not os.path.exists(answers_file_path):
        return None

    wb = openpyxl.load_workbook(answers_file_path)
    ws = wb.active

    # Ищем последнюю заполненную строку (где есть хоть один ответ)
    row_num = 2
    last_row = 2
    while ws.cell(row=row_num, column=1).value is not None:
        last_row = row_num
        row_num += 1

    # Возвращаем значение из последней строки и нужного столбца
    answer = ws.cell(row=last_row, column=question_col).value
    return answer