import logging
from aiogram import Bot, Dispatcher, types
from aiogram.filters import Command
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import StatesGroup, State
from config import BOT_TOKEN
from utils.excel_handler import read_questions_from_excel, get_existing_answer, save_answer_to_excel
from utils.doc_generator import generate_document
from utils.excel_TechJ import generate_tech_journal
from aiogram.types import FSInputFile  # Импортируем для отправки файлов

logging.basicConfig(level=logging.INFO)

# Инициализация бота и диспетчера
bot = Bot(token=BOT_TOKEN)
dp = Dispatcher()

class AddRowForm(StatesGroup):
    waiting_for_data = State()  # Ожидание данных для новой строки

# FSM: машина состояний
class Form(StatesGroup):
    waiting_for_document_type = State()  # Ожидание выбора типа документа
    waiting_for_consent = State()        # Ожидание согласия на обработку ПДн
    waiting_for_answer = State()         # Ожидание ответа на вопрос

# Обработчик команды /start
@dp.message(Command("start"))
async def send_welcome(message: types.Message, state: FSMContext):
    await message.answer(
        "Привет! Я бот для формирования документов учета СКЗИ.\n"
        "Выбери тип документа:"
    )
    # Здесь можно добавить кнопки или просто написать варианты
    await message.answer("1. Технический (аппаратный) журнал\n2. Журнал поэкземплярного учета")
    await state.set_state(Form.waiting_for_document_type)

# Обработчик выбора типа документа
@dp.message(Form.waiting_for_document_type)
async def process_document_type(message: types.Message, state: FSMContext):
    user_choice = message.text.strip()
    if user_choice not in ["1", "2"]:
        await message.answer("Пожалуйста, выбери 1 или 2.")
        return

    # Сохраняем выбор в состоянии
    await state.update_data(document_type=user_choice)

    # Запрашиваем согласие
    await message.answer(
        "Для формирования документа необходимо согласие на обработку персональных данных.\n"
        "Согласен? (да/нет)"
    )
    await state.set_state(Form.waiting_for_consent)

# Обработчик согласия
@dp.message(Form.waiting_for_consent)
async def process_consent(message: types.Message, state: FSMContext):
    user_consent = message.text.strip().lower()
    if user_consent not in ["да", "нет"]:
        await message.answer("Пожалуйста, ответь 'да' или 'нет'.")
        return

    if user_consent == "нет":
        await message.answer("Без согласия невозможно продолжить.")
        await state.clear()
        return

    # Сохраняем согласие
    await state.update_data(consent=True)

    # Начинаем задавать вопросы
    questions = read_questions_from_excel()
    if not questions:
        await message.answer("Нет вопросов для заполнения.")
        await state.clear()
        return

    # Сохраняем текущий индекс вопроса
    await state.update_data(current_question_index=0, questions=questions)
    await ask_next_question(message, state)

# Функция для задания следующего вопроса
async def ask_next_question(message: types.Message, state: FSMContext):
    data = await state.get_data()
    questions = data["questions"]
    current_index = data["current_question_index"]

    # Пропускаем уже отвеченные вопросы
    while current_index < len(questions):
        question_info = questions[current_index]
        answer = get_existing_answer(message.from_user.id, question_info["col"])
        if answer is None:  # Вопрос не отвечен
            break
        current_index += 1

    if current_index >= len(questions):
        # Все вопросы заполнены — генерируем документ
        await message.answer("Все вопросы заполнены! Генерируем документ...")
        try:
            doc_type = data["document_type"]
            template_name = "example_template.docx" if doc_type == "1" else "consent_template.docx"
            
            output_path = generate_document(message.from_user.id, template_name)
        
            # Отправляем файл (документ или архив)
            if output_path.endswith('.zip'):
                await message.answer_document(FSInputFile(output_path), caption="Документ архивирован (превышает 45 МБ)")
            else:
                await message.answer_document(FSInputFile(output_path))
            
            await message.answer("Документ готов!")
        except Exception as e:
            logging.error(f"Ошибка при генерации документа (запись в лог): {e}")
            await message.answer(f"Ошибка при генерации документа (ответ пользователью): {e}")
        await state.clear()
        return

    # Задаём вопрос
    question_text = question_info["question"]
    await message.answer(f"Вопрос {current_index + 1}: {question_text}")
    await state.update_data(current_question_index=current_index)
    await state.set_state(Form.waiting_for_answer)

# Обработчик ответа на вопрос
@dp.message(Form.waiting_for_answer)
async def process_answer(message: types.Message, state: FSMContext):
    data = await state.get_data()
    questions = data["questions"]
    current_index = data["current_question_index"]
    question_info = questions[current_index]

    # Сохраняем ответ
    save_answer_to_excel(message.from_user.id, question_info["col"], message.text)

    # Переходим к следующему вопросу
    await state.update_data(current_question_index=current_index + 1)
    await ask_next_question(message, state)


@dp.message(Command("export"))
async def export_tech_journal(message: types.Message):
    await message.answer("Генерируем технический журнал...")
    try:
        file_path = generate_tech_journal()
        await message.answer_document(FSInputFile(file_path))
        await message.answer("Технический журнал готов!")
    except Exception as e:
        logging.error(f"Ошибка при экспорте журнала: {e}")
        await message.answer(f"Ошибка при экспорте журнала: {e}")


# Обработчик команды /edit
@dp.message(Command("edit"))
async def edit_tech_journal(message: types.Message):
    # Формат: /edit <критерий> <столбец> <новое_значение>
    args = message.text.split()[1:]
    if len(args) != 3:
        await message.answer("Используйте: /edit <критерий> <столбец> <новое_значение>")
        return

    criteria, col_num, new_value = args

    try:
        col_num = int(col_num)

        # Редактируем ячейку
        from utils.excel_TechJ import edit_cell_in_tech_journal
        file_path = edit_cell_in_tech_journal(col_num, new_value, criteria)

        await message.answer(f"Ячейка обновлена! Новый файл:")
        await message.answer_document(FSInputFile(file_path))
    except ValueError as e:
        await message.answer(f"Ошибка: {e}")
    except Exception as e:
        logging.error(f"Ошибка при редактировании: {e}")
        await message.answer(f"Ошибка при редактировании: {e}")


# Обработчик команды /add
@dp.message(Command("add"))
async def start_add_row(message: types.Message, state: FSMContext):
    await message.answer(
        "Начинаем добавление новой записи.\n"
        "Пожалуйста, введите данные в формате:\n"
        "<столбец1> <значение1>, <столбец2> <значение2>, ...\n"
        "Пример: 2 2025-01-01, 3 Иванов И.И., 4 ТипСКЗИ-001"
    )
    await state.set_state(AddRowForm.waiting_for_data)

# Обработчик данных для новой строки
@dp.message(AddRowForm.waiting_for_data)
async def process_add_row_data(message: types.Message, state: FSMContext):
    text = message.text.strip()
    try:
        # Парсим данные
        data_dict = {}
        pairs = text.split(',')
        for pair in pairs:
            parts = pair.strip().split(' ', 1)  # Разделяем по первому пробелу
            if len(parts) != 2:
                raise ValueError(f"Неверный формат: {pair}")
            col_num = int(parts[0])
            value = parts[1]
            data_dict[col_num] = value

        # Добавляем строку
        from utils.excel_TechJ import add_row_to_tech_journal
        file_path = add_row_to_tech_journal(data_dict)

        await message.answer("Новая запись добавлена!")
        await message.answer_document(FSInputFile(file_path))
    except Exception as e:
        await message.answer(f"Ошибка при добавлении записи: {e}")
    finally:
        await state.clear()

# Запуск бота
if __name__ == '__main__':
    dp.run_polling(bot)