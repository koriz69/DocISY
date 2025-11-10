from docxtpl import DocxTemplate
from config import TEMPLATES_DIR, ANSWERS_DIR
import os
import logging
import zipfile

def generate_document(user_id, template_name):
    """
    Генерирует Word-документ из шаблона, подставляя данные из Excel
    """
    # Путь к шаблону
    template_path = os.path.join(TEMPLATES_DIR, template_name)
    if not os.path.exists(template_path):
        raise FileNotFoundError(f"Шаблон не найден: {template_path}")

    # Загружаем шаблон
    doc = DocxTemplate(template_path)

    # Читаем данные из Excel
    from utils.excel_handler import get_existing_answer

    # Пример: подставляем данные из последней строки
    # (нужно адаптировать под структуру ваших вопросов)
    context = {
        'date': get_existing_answer(user_id, 2) or "Не указано",
        'fio': get_existing_answer(user_id, 3) or "Не указано",
        'skzi_type_serial': get_existing_answer(user_id, 4) or "Не указано",
        'doc_type': get_existing_answer(user_id, 5) or "Не указано",
        'key_serial': get_existing_answer(user_id, 6) or "Не указано",
        'key_zone': get_existing_answer(user_id, 7) or "Не указано",
        'destruction_date': get_existing_answer(user_id, 8) or "Не указано",
        'user_signature': get_existing_answer(user_id, 9) or "Не указано",
        'note': get_existing_answer(user_id, 10) or "Не указано",
    }

    # Рендерим документ
    doc.render(context)

    # Сохраняем документ
    output_path = os.path.join(ANSWERS_DIR, f"document_{user_id}_{template_name.replace('.docx', '')}.docx")
    doc.save(output_path)

    # Проверяем размер файла
    file_size = os.path.getsize(output_path)  # Размер в байтах
    max_size = 45 * 1024 * 1024  # 45 МБ в байтах

    if file_size > max_size:
        # Архивируем файл
        zip_path = output_path.replace('.docx', '.zip')
        with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
            zipf.write(output_path, os.path.basename(output_path))
        return zip_path  # Возвращаем путь к архиву
    else:
        return output_path  # Возвращаем путь к документу