from dotenv import load_dotenv  
import os  
load_dotenv()  

BOT_TOKEN = os.getenv("BOT_TOKEN")  

EXCEL_QUESTIONS_PATH = "O:/Учеба/мага_2_курс/Солдатов/telegram_bot_152fz/data/questions.xlsx"
ANSWERS_DIR = "O:/Учеба/мага_2_курс/Солдатов/telegram_bot_152fz/data/answers/"
TEMPLATES_DIR = "O:/Учеба/мага_2_курс/Солдатов/telegram_bot_152fz/templates/"