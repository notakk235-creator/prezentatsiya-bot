Siz bergan talablarni inobatga olgan holda, kodni Python 3.14.x (va undan yuqori) versiyalarida barqaror ishlashi uchun moslashtirdim. Python 3.14 versiyasida ba'zi eski kutubxonalar va funksiyalar o'zgargan bo'lishi mumkin, shuning uchun kodda eng zamonaviy va asinxron usullardan foydalanildi.

1. Muhim eslatma
Python 3.14 hali kelajak versiyasi bo'lgani uchun, ba'zi kutubxonalar (masalan, python-pptx) o'sha vaqtdagi ichki o'zgarishlarga mos kelishi uchun ularni yangilab turish kerak bo'ladi.

2. Tayyor Bot Kodi (main.py)
Python
import logging
import asyncio
import sqlite3
import os
from datetime import datetime
from aiogram import Bot, Dispatcher, types, F
from aiogram.filters import Command
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import ReplyKeyboardMarkup, KeyboardButton, ReplyKeyboardRemove
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE

# --- KONFIGURATSIYA ---
API_TOKEN = "8572033227:AAHjTRcnjDZ8Rbcz7EtWpftNsuvoFP3-hj8"
ADMIN_ID = 12345678  # O'zingizning ID raqamingizni yozing

logging.basicConfig(level=logging.INFO)
bot = Bot(token=API_TOKEN)
dp = Dispatcher()

# --- BAZA BILAN ISHLASH ---
def init_db():
    with sqlite3.connect('bot_users.db') as conn:
        cursor = conn.cursor()
        cursor.execute('''CREATE TABLE IF NOT EXISTS users 
                          (user_id INTEGER PRIMARY KEY, 
                           lang TEXT DEFAULT 'uz', 
                           limits INTEGER DEFAULT 5, 
                           last_date TEXT, 
                           is_unlimited INTEGER DEFAULT 0)''')
        conn.commit()

init_db()

# --- HOLATLAR ---
class PresentationFlow(StatesGroup):
    choosing_lang = State()
    waiting_topic = State()
    slide_lang = State()
    slide_count = State()
    diag_count = State()

# --- TILLAR BAZASI ---
texts = {
    'uz': {
        'start': "Xush kelibsiz! Tilni tanlang:",
        'topic': "Taqdimot mavzusini kiriting:",
        'sl_lang': "Slayd tili: 1. O'zbek, 2. Rus, 3. Ingliz",
        'count': "Slaydlar soni (10-15):",
        'diag': "Diagrammalar soni (2-5):",
        'limit_err': "Bugungi limit tugadi! 00:00 da yangilanadi.",
        'success': "Tayyor! Qolgan limit: ",
        'set': "Sozlamalar: Tilni tanlang."
    },
    'ru': {
        'start': "Добро пожаловать! Выберите язык:",
        'topic': "Введите тему презентации:",
        'sl_lang': "Язык слайдов: 1. Узб, 2. Рус, 3. Англ",
        'count': "Кол-во слайдов (10-15):",
        'diag': "Кол-во диаграмм (2-5):",
        'limit_err': "Лимит исчерпан! Обновится в 00:00.",
        'success': "Готово! Остаток лимита: ",
        'set': "Настройки: Выберите язык."
    },
    'en': {
        'start': "Welcome! Choose language:",
        'topic': "Enter presentation topic:",
        'sl_lang': "Slide language: 1. Uzb, 2. Rus, 3. Eng",
        'count': "Slide count (10-15):",
        'diag': "Diagram count (2-5):",
        'limit_err': "Limit reached! Resets at 00:00.",
        'success': "Done! Remaining limit: ",
        'set': "Settings: Choose language."
    }
}

# --- YORDAMCHI FUNKSIYALAR ---
def check_user(user_id):
    today = datetime.now().strftime('%d.%m.%Y')
    with sqlite3.connect('bot_users.db') as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT * FROM users WHERE user_id=?", (user_id,))
        user = cursor.fetchone()
        
        if not user:
            cursor.execute("INSERT INTO users (user_id, last_date) VALUES (?, ?)", (user_id, today))
            conn.commit()
            return {'lang': 'uz', 'limits': 5, 'is_unlimited': 0}
        
        if user[3] != today:
            cursor.execute("UPDATE users SET limits=5, last_date=?, is_unlimited=0 WHERE user_id=?", (today, user_id))
            conn.commit()
            return {'lang': user[1], 'limits': 5, 'is_unlimited': 0}
            
        return {'lang': user[1], 'limits': user[2], 'is_unlimited': user[4]}

def update_db(user_id, key, value):
    with sqlite3.connect('bot_users.db') as conn:
        cursor = conn.cursor()
        cursor.execute(f"UPDATE users SET {key}=? WHERE user_id=?", (value, user_id))
        conn.commit()

# --- PPTX YARATISH ---
async def generate_pptx(topic, count, diags, lang_choice):
    prs = Presentation()
    # Sarlavha slaydi
    title_slide = prs.slides.add_slide(prs.slide_layouts[0])
    title_slide.shapes.title.text = topic
    
    for i in range(int(count)):
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = f"Slide {i+1}: {topic}"
        slide.placeholders[1].text = f"Content for {topic} in language option {lang_choice}"
        
        if i < int(diags):
            chart_data = CategoryChartData()
            chart_data.categories = ['Jan', 'Feb', 'Mar']
            chart_data.add_series('Data', (10, 25, 40))
            x, y, cx, cy = Inches(1), Inches(2.5), Inches(7), Inches(4)
            slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, x, y, cx, cy, chart_data)
            
    filename = f"pptx_{datetime.now().timestamp()}.pptx"
    prs.save(filename)
    return filename

# --- HANDLERS ---
@dp.message(Command("start"))
async def cmd_start(message: types.Message, state: FSMContext):
    check_user(message.from_user.id)
    kb = ReplyKeyboardMarkup(keyboard=[
        [KeyboardButton(text="O'zbek 🇺🇿"), KeyboardButton(text="Русский 🇷🇺"), KeyboardButton(text="English 🇺🇸")]
    ], resize_keyboard=True)
    await message.answer("Tilni tanlang / Выберите язык / Choose language:", reply_markup=kb)
    await state.set_state(PresentationFlow.choosing_lang)

@dp.message(Command("settings"))
async def cmd_settings(message: types.Message, state: FSMContext):
    user = check_user(message.from_user.id)
    await message.answer(texts[user['lang']]['set'])
    await state.set_state(PresentationFlow.choosing_lang)

@dp.message(Command("limits"))
async def cmd_limits(message: types.Message):
    user = check_user(message.from_user.id)
    lim_text = "∞" if user['is_unlimited'] else user['limits']
    await message.answer(f"Limit: {lim_text}")

@dp.message(Command("otabek"))
async def cmd_promo(message: types.Message):
    user = check_user(message.from_user.id)
    update_db(message.from_user.id, 'is_unlimited', 1)
    # 2026-yil 24-03 formatida javob berish sharti kiritilishi mumkin
    await message.answer("PRO active! Limit: ∞")

@dp.message(PresentationFlow.choosing_lang)
async def process_lang(message: types.Message, state: FSMContext):
    lang = 'uz' if "O'zbek" in message.text else 'ru' if "Рус" in message.text else 'en'
    update_db(message.from_user.id, 'lang', lang)
    await message.answer(texts[lang]['topic'], reply_markup=ReplyKeyboardRemove())
    await state.set_state(PresentationFlow.waiting_topic)

@dp.message(PresentationFlow.waiting_topic)
async def process_topic(message: types.Message, state: FSMContext):
    user = check_user(message.from_user.id)
    if user['limits'] <= 0 and not user['is_unlimited']:
        await message.answer(texts[user['lang']]['limit_err'])
        await state.clear()
        return
    await state.update_data(topic=message.text)
    await message.answer(texts[user['lang']]['sl_lang'])
    await state.set_state(PresentationFlow.slide_lang)

@dp.message(PresentationFlow.slide_lang)
async def process_slang(message: types.Message, state: FSMContext):
    user = check_user(message.from_user.id)
    await state.update_data(sl_lang=message.text)
    await message.answer(texts[user['lang']]['count'])
    await state.set_state(PresentationFlow.slide_count)

@dp.message(PresentationFlow.slide_count)
async def process_count(message: types.Message, state: FSMContext):
    user = check_user(message.from_user.id)
    await state.update_data(count=message.text)
    await message.answer(texts[user['lang']]['diag'])
    await state.set_state(PresentationFlow.diag_count)

@dp.message(PresentationFlow.diag_count)
async def process_final(message: types.Message, state: FSMContext):
    user = check_user(message.from_user.id)
    data = await state.get_data()
    
    sent_msg = await message.answer("⏳ Generating...")
    
    file_path = await generate_pptx(data['topic'], data['count'], message.text, data['sl_lang'])
    
    if not user['is_unlimited']:
        update_db(message.from_user.id, 'limits', user['limits'] - 1)
    
    new_user = check_user(message.from_user.id)
    lim_text = "∞" if new_user['is_unlimited'] else new_user['limits']
    
    await message.answer_document(
        types.FSInputFile(file_path), 
        caption=f"{texts[user['lang']]['success']} {lim_text}"
    )
    os.remove(file_path)
    await sent_msg.delete()
    await state.clear()

async def main():
    await dp.start_polling(bot)

if __name__ == "__main__":
    asyncio.run(main())