from utils.excel_handler import read_questions_from_excel, save_answer_to_excel, get_existing_answer

# Прочитаем вопросы
questions = read_questions_from_excel()
print("Найденные вопросы:")
for q in questions:
    print(f"- {q['question']} (столбец {q['col']})")

# Сохраним тестовый ответ
user_id = 123456789
save_answer_to_excel(user_id, 1, "Тестовая организация")  # Столбец A
save_answer_to_excel(user_id, 2, "1234567890")           # Столбец B
print("Ответы сохранены!")

# Проверим, что ответы можно получить
answer1 = get_existing_answer(user_id, 1)
answer2 = get_existing_answer(user_id, 2)
print(f"Полученный ответ 1: {answer1}")
print(f"Полученный ответ 2: {answer2}")