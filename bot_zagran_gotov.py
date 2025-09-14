# -*- coding: utf-8 -*-
import os
import asyncio
import logging
import shutil
from datetime import datetime, timedelta
from aiogram import Bot, Dispatcher, F, Router
from aiogram.enums import ParseMode
from aiogram.client.default import DefaultBotProperties
from aiogram.exceptions import TelegramBadRequest, TelegramForbiddenError
from aiogram.types import CallbackQuery, InlineKeyboardMarkup, InlineKeyboardButton
from aiogram import F
from aiogram.types import (
    Message,
    CallbackQuery,
    InlineKeyboardMarkup,
    InlineKeyboardButton,
    FSInputFile,
)
from aiogram.filters import Command
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import StatesGroup, State
from openpyxl import Workbook, load_workbook
from PIL import Image, ImageDraw, ImageFont
from dotenv import load_dotenv

# --- CONFIG FILE ---
ENV_FILE = ".env"

if not os.path.exists(ENV_FILE):
    with open(ENV_FILE, "w", encoding="utf-8") as f:
        f.write(
            "USER_BOT_TOKEN=your_user_bot_token_here\n"
            "ADMIN_BOT_TOKEN=your_admin_bot_token_here\n"
            "ADMIN_PASSWORD=your_admin_password_here\n"
        )
    print("⚠️ Файл .env создан! Заполни его своими токенами и паролем.")

load_dotenv()
USER_BOT_TOKEN = os.getenv("USER_BOT_TOKEN")
ADMIN_BOT_TOKEN = os.getenv("ADMIN_BOT_TOKEN")
ADMIN_PASSWORD = os.getenv("ADMIN_PASSWORD")

BASE1_FOLDER = "base1"             # папка с фото
BASE2_FILE = "base2.xlsx"          # покупки
BASE3_FILE = "base3.xlsx"          # пользователи/баланс (UserID, Balance, LastPhotoName)
PHOTO_USAGE_FILE = "photo_usage.xlsx"  # счётчики фото (PhotoName, Usage)
PHOTO_LIMIT = 10                   # лимит продаж на 1 фото
PRICE = 800                        # цена

# --- LOGGING ---
if not os.path.exists("logs"):
    os.makedirs("logs")
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler("logs/bot.log", encoding="utf-8"),
        logging.StreamHandler()
    ]
)

user_router = Router()
admin_router = Router()

# FSM states
class OrderFSM(StatesGroup):
    wait_data = State()
    wait_key = State()

class AdminFSM(StatesGroup):
    wait_password = State()
    wait_deposit = State()
    wait_photo_name = State()
    wait_photo_file = State()

# ⚡ Новая FSM для изменения лимита
class PhotoLimitFSM(StatesGroup):
    waiting_code = State()
    action = State()  # "+" или "-"

# --- HELPERS / EXCEL INIT ---
def init_excel_files():
    """Создание Excel-файлов с правильными заголовками при первом запуске"""
    if not os.path.exists(BASE2_FILE):
        wb = Workbook()
        ws = wb.active
        ws.append(["UserID", "PhotoName", "Key", "ExtraData", "Datetime"])
        wb.save(BASE2_FILE)

    if not os.path.exists(BASE3_FILE):
        wb = Workbook()
        ws = wb.active
        ws.append(["UserID", "Balance", "LastPhotoName"])
        wb.save(BASE3_FILE)

    if not os.path.exists(PHOTO_USAGE_FILE):
        wb = Workbook()
        ws = wb.active
        ws.append(["PhotoName", "Usage"])
        wb.save(PHOTO_USAGE_FILE)

def get_balance(user_id: int) -> int:
    wb = load_workbook(BASE3_FILE)
    ws = wb.active
    for r in range(2, ws.max_row + 1):
        uid = ws.cell(row=r, column=1).value
        if uid == user_id:
            bal = ws.cell(row=r, column=2).value
            try:
                return int(bal)
            except Exception:
                return 0
    return 0

def update_balance(user_id: int, amount: int, photo_name: str = None):
    """
    Изменяет баланс пользователя (прибавляет amount, amount может быть отрицательным).
    Если указан photo_name — обновляет LastPhotoName.
    """
    wb = load_workbook(BASE3_FILE)
    ws = wb.active
    found = False
    for r in range(2, ws.max_row + 1):
        uid = ws.cell(row=r, column=1).value
        if uid == user_id:
            cur_bal = ws.cell(row=r, column=2).value
            try:
                cur_bal = int(cur_bal)
            except Exception:
                cur_bal = 0
            ws.cell(row=r, column=2, value=cur_bal + amount)
            if photo_name is not None:
                ws.cell(row=r, column=3, value=photo_name)
            found = True
            break
    if not found:
        ws.append([user_id, amount, photo_name if photo_name else ""])
    wb.save(BASE3_FILE)
    logging.info(f"Баланс обновлён: User {user_id}, Δ {amount}, Photo {photo_name}")

def add_purchase(user_id: int, photo_name: str, key: str, extra: str):
    wb = load_workbook(BASE2_FILE)
    ws = wb.active
    ws.append([user_id, photo_name, key, extra, datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    wb.save(BASE2_FILE)
    logging.info(f"Покупка: User {user_id}, Photo {photo_name}, Key {key}")

def get_photo_usage(photo_name: str) -> int:
    wb = load_workbook(PHOTO_USAGE_FILE)
    ws = wb.active
    for r in range(2, ws.max_row + 1):
        name = ws.cell(row=r, column=1).value
        if name == photo_name:
            try:
                return int(ws.cell(row=r, column=2).value)
            except Exception:
                return 0
    return 0

def ensure_photo_usage_entry(photo_name: str):
    """Добавляет строку photo_name в photo_usage.xlsx с usage=0 если её нет"""
    wb = load_workbook(PHOTO_USAGE_FILE)
    ws = wb.active
    for r in range(2, ws.max_row + 1):
        if ws.cell(row=r, column=1).value == photo_name:
            wb.save(PHOTO_USAGE_FILE)
            return
    ws.append([photo_name, 0])
    wb.save(PHOTO_USAGE_FILE)

def increment_photo_usage(photo_name: str):
    wb = load_workbook(PHOTO_USAGE_FILE)
    ws = wb.active
    found = False
    for r in range(2, ws.max_row + 1):
        if ws.cell(row=r, column=1).value == photo_name:
            cur = ws.cell(row=r, column=2).value
            try:
                cur = int(cur)
            except Exception:
                cur = 0
            ws.cell(row=r, column=2, value=cur + 1)
            found = True
            break
    if not found:
        ws.append([photo_name, 1])
    wb.save(PHOTO_USAGE_FILE)

# --- ROTATION PHOTO SYSTEM ---
current_index = 0  # глобальный индекс текущего фото

def get_next_photo(user_id: int):
    """
    Возвращает следующее фото по кругу.
    Для каждого фото действует лимит продаж (PHOTO_LIMIT).
    Если все фото исчерпаны -> None, None
    """
    global current_index

    if not os.path.exists(BASE1_FOLDER):
        os.makedirs(BASE1_FOLDER)

    # список файлов
    files = sorted([f for f in os.listdir(BASE1_FOLDER) if f.lower().endswith((".jpg", ".jpeg", ".png"))])
    if not files:
        return None, None

    total_files = len(files)
    checked = 0

    while checked < total_files:
        filename = files[current_index % total_files]
        usage = get_photo_usage(filename)

        current_index += 1
        checked += 1

        if usage < PHOTO_LIMIT:
            return filename, os.path.join(BASE1_FOLDER, filename)

    # если все фото достигли лимита
    return None, None

from PIL import Image, ImageDraw, ImageFont

def add_text_to_image(
    image_path: str,
    text: str,
    font_size: int = 42,
    color: tuple = (0, 0, 0, 255),  # чёрный текст
    x: int = 475,  # центр X
    y: int = 600  # центр Y
):
    img = Image.open(image_path).convert("RGBA")
    txt_layer = Image.new("RGBA", img.size, (255, 255, 255, 0))
    draw = ImageDraw.Draw(txt_layer)

    # Загружаем шрифт из папки text
    try:
        font = ImageFont.truetype("bot_zagran_work/print.ttf", font_size)
    except Exception:
        try:
            font = ImageFont.truetype("print.ttf", font_size)
        except Exception:
            font = ImageFont.load_default()

    # Получаем размер текста
    bbox = draw.textbbox((0, 0), text, font=font)  # (x0, y0, x1, y1)
    text_width = bbox[2] - bbox[0]
    text_height = bbox[3] - bbox[1]

    # Центрируем относительно точки (x, y)
    text_x = x - text_width // 2
    text_y = y - text_height // 2

    # Рисуем текст
    draw.text((text_x, text_y), text, font=font, fill=color)

    # Накладываем
    result = Image.alpha_composite(img, txt_layer)
    output_path = "temp.png"
    result.save(output_path)
    return output_path


# --- USER BOT ---
@user_router.message(Command("start"))
async def user_start(message: Message):
    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="📦 Оформить", callback_data="order")],
            [InlineKeyboardButton(text="👤 Профиль", callback_data="profile")],
        ]
    )
    await message.answer("Добро пожаловать! Выберите действие:", reply_markup=kb)

@user_router.callback_query(F.data == "profile")

# Профиль пользователя
async def user_profile(callback: CallbackQuery):
    balance = get_balance(callback.from_user.id)
    kb = InlineKeyboardMarkup(
        inline_keyboard=[[InlineKeyboardButton(text="🔙 Назад", callback_data="back")]]
    )
    text = (
        f"ID: {callback.from_user.id}\n"
        f"Баланс: {balance}\n\n"
        "Чтобы пополнить бота писать https://t.me/drag_pass\n"
        "Так же по вопросам и тех поддержка"
    )

    try:
        await callback.message.edit_text(text, reply_markup=kb)
    except MessageNotModified:
        # Если текст тот же — игнорируем
        pass
    except MessageToEditNotFound:
        # Если сообщение удалить нельзя — отправляем новое
        await callback.message.answer(text, reply_markup=kb)
    except TelegramBadRequest as e:
        # Логируем и отправляем новое сообщение
        print(f"Telegram API error in user_profile: {e}")
        await callback.message.answer(text, reply_markup=kb)


# Кнопка "Назад"
@user_router.callback_query(F.data == "back")
async def user_back(callback: CallbackQuery):
    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="📦 Оформить", callback_data="order")],
            [InlineKeyboardButton(text="👤 Профиль", callback_data="profile")],
        ]
    )
    text = "Добро пожаловать! Выберите действие:"

    try:
        await callback.message.edit_text(text, reply_markup=kb)
    except MessageNotModified:
        pass
    except MessageToEditNotFound:
        await callback.message.answer(text, reply_markup=kb)
    except TelegramBadRequest as e:
        print(f"Telegram API error in user_back: {e}")
        await callback.message.answer(text, reply_markup=kb)

@user_router.callback_query(F.data == "order")
async def user_order(callback: CallbackQuery, state: FSMContext):
    balance = get_balance(callback.from_user.id)
    if balance < PRICE:
        await callback.message.answer("❌ недостаточно средств \n пополнить здесь: https://t.me/drag_pass")
        return
    await callback.message.answer("Стоимость: 800р \n гарантия прохода 6ч \n Введите фамилию и имя на английском(ivan ivanov) \n В случае не правильного ввода деньги не возврощаются")
    await state.set_state(OrderFSM.wait_data)

@user_router.message(OrderFSM.wait_data)
async def order_step1(message: Message, state: FSMContext):
    # сохраняем ввод пользователя (extra)
    await state.update_data(extra_data=message.text)
    await message.answer("введите название аэропорта(3 буквы на англ(IST и т.д))")
    await state.set_state(OrderFSM.wait_key)

@user_router.message(OrderFSM.wait_key)
async def order_step2(message: Message, state: FSMContext):
    user_data = await state.get_data()
    extra_data = user_data.get("extra_data")
    key = message.text.strip()

    # проверка ключа (минимум 3 буквы на латинице) — можно расширить валидацию
    if len(key)  > 3:
        await message.answer("Ключ должен быть минимум 3 символа (латиница). Попробуйте снова.")
        return

    balance = get_balance(message.from_user.id)
    if balance < PRICE:
        await message.answer("❌ нет додепа(")
        await state.clear()
        return

    # выбираем фото до списания и сохраняем имя
    filename, photo_path = get_next_photo(message.from_user.id)
    if not photo_path:
        await message.answer("❌ Ждем пополнения базы")
        await state.clear()
        return

    # списываем деньги (тут списание происходит после ввода ключа)
    update_balance(message.from_user.id, -PRICE, filename)

    # генерируем результат с добавлением текста
    result_img = add_text_to_image(photo_path, f"{extra_data}")
    photo = FSInputFile(result_img)

    await message.answer_photo(photo)
    await message.answer("спасибо за покупку,будем рады видеть снова!!!")

    add_purchase(message.from_user.id, filename, key, extra_data)
    increment_photo_usage(filename)

    await state.clear()

# --- ADMIN BOT ---
admin_sessions = {}

@admin_router.message(Command("start"))
async def admin_start(message: Message, state: FSMContext):
    await state.set_state(AdminFSM.wait_password)
    await message.answer("Введите пароль:")

@admin_router.message(AdminFSM.wait_password)
async def check_password(message: Message, state: FSMContext):
    if message.text == ADMIN_PASSWORD:
        admin_sessions[message.from_user.id] = datetime.now()
        kb = InlineKeyboardMarkup(
            inline_keyboard=[
                [InlineKeyboardButton(text="💰 Пополнить баланс", callback_data="deposit")],
                [InlineKeyboardButton(text="🖼 Загрузить фото", callback_data="upload_photo")],
                [InlineKeyboardButton(text="📊 Статистика фото", callback_data="stats")],
                [InlineKeyboardButton(text="➕ Увеличить лимит", callback_data="increase_limit"),
                 InlineKeyboardButton(text="➖ Уменьшить лимит", callback_data="decrease_limit")],
                [InlineKeyboardButton(text="📥 Скачать базы", callback_data="download_db")],
            ]
        )
        await state.clear()
        await message.answer("✅ Добро пожаловать в админ-панель", reply_markup=kb)
        logging.info(f"Админ {message.from_user.id} вошёл в систему")
    else:
        await message.answer("❌ Неверный пароль!")
        logging.warning(f"Неверный пароль от {message.from_user.id}")
    try:
        await message.delete()
    except Exception:
        pass

def is_session_valid(admin_id: int) -> bool:
    if admin_id not in admin_sessions:
        return False
    return datetime.now() - admin_sessions[admin_id] < timedelta(minutes=30)

# --- Пополнение баланса (добавлен) ---
@admin_router.callback_query(F.data == "deposit")
async def deposit_start(callback: CallbackQuery, state: FSMContext):
    if not is_session_valid(callback.from_user.id):
        await callback.message.answer("❌ Сессия истекла, введите пароль снова.")
        await state.set_state(AdminFSM.wait_password)
        return
    await state.set_state(AdminFSM.wait_deposit)
    await callback.message.answer("Введите ID и сумму (формат: user_id сумма) или user_id/сумма:")

@admin_router.message(AdminFSM.wait_deposit)
async def deposit_process(message: Message, state: FSMContext):
    try:
        text = message.text.strip()
        if "/" in text:
            user_id_str, amount_str = text.split("/", 1)
        else:
            parts = text.split()
            if len(parts) >= 2:
                user_id_str, amount_str = parts[0], parts[1]
            else:
                raise ValueError("Неверный формат")

        user_id = int(user_id_str.strip())
        amount = int(amount_str.strip())

        update_balance(user_id, amount)
        new_bal = get_balance(user_id)
        await message.answer(f"✅ Баланс пользователя {user_id} пополнен на {amount} ₽.\nНовый баланс: {new_bal} ₽ (text 5)")
        logging.info(f"Админ {message.from_user.id} пополнил {user_id} на {amount}")
    except Exception as e:
        await message.answer(f"❌ Ошибка формата (ожидается 'id сумма' или 'id/сумма').\nПодробно: {e}")
    finally:
        await state.clear()

# --- Загрузка фото: сначала имя, затем файл ---
@admin_router.callback_query(F.data == "upload_photo")
async def ask_photo_name(callback: CallbackQuery, state: FSMContext):
    if not is_session_valid(callback.from_user.id):
        await callback.message.answer("❌ Сессия истекла, введите пароль снова.")
        await state.set_state(AdminFSM.wait_password)
        return
    await state.set_state(AdminFSM.wait_photo_name)
    await callback.message.answer("Введите название (код) фото (только латиница/цифры):")

@admin_router.message(AdminFSM.wait_photo_name)
async def get_photo_name(message: Message, state: FSMContext):
    name = message.text.strip()
    # безопасное имя: убираем пробелы
    name = name.replace(" ", "_")
    await state.update_data(photo_name=name)
    await state.set_state(AdminFSM.wait_photo_file)
    await message.answer("Теперь отправьте само фото (jpg/png):")

@admin_router.message(AdminFSM.wait_photo_file, F.photo)
async def save_uploaded_photo(message: Message, state: FSMContext):
    data = await state.get_data()
    photo_name = data.get("photo_name")
    if not photo_name:
        await message.answer("Ошибка: имя фото не было задано. Повторите процесс.")
        await state.clear()
        return

    os.makedirs(BASE1_FOLDER, exist_ok=True)
    file_path = os.path.join(BASE1_FOLDER, f"{photo_name}.jpg")

    # скачиваем на сервер
    try:
        await message.photo[-1].download(destination=file_path)
    except Exception:
        # fallback: через get_file/download_file
        file = await message.bot.get_file(message.photo[-1].file_id)
        await message.bot.download_file(file.file_path, destination=file_path)

    # добавляем запись usage=0, если ещё нет
    ensure_photo_usage_entry(f"{photo_name}.jpg")

    await message.answer(f"✅ Фото сохранено как {photo_name}.jpg")
    logging.info(f"Админ {message.from_user.id} загрузил фото {photo_name}.jpg")
    await state.clear()

# --- Статистика фото ---
@admin_router.callback_query(F.data == "stats")
async def photo_stats(callback: CallbackQuery):
    if not is_session_valid(callback.from_user.id):
        await callback.message.answer("❌ Сессия истекла, введите пароль снова.")
        return
    if not os.path.exists(PHOTO_USAGE_FILE):
        await callback.message.answer("⚠️ Ещё нет статистики.")
        return
    wb = load_workbook(PHOTO_USAGE_FILE)
    ws = wb.active
    msg = "📊 Статистика по фото:\n\n"
    for r in range(2, ws.max_row + 1):
        name = ws.cell(row=r, column=1).value
        usage = ws.cell(row=r, column=2).value
        try:
            usage = int(usage)
        except Exception:
            usage = 0
        if usage >= PHOTO_LIMIT:
            status = "❌ (лимит исчерпан)"
        else:
            status = f"✅ ({usage}/{PHOTO_LIMIT})"
        msg += f"• {name} — {status}\n"
    await callback.message.answer(msg)

# --- Новые хэндлеры изменения лимита ---
@admin_router.callback_query(F.data == "increase_limit")
async def increase_limit_start(callback: CallbackQuery, state: FSMContext):
    if not is_session_valid(callback.from_user.id):
        await callback.message.answer("❌ Сессия истекла, введите пароль снова.")
        await state.set_state(AdminFSM.wait_password)
        return
    await state.set_state(PhotoLimitFSM.waiting_code)
    await state.update_data(action="+")
    await callback.message.answer("Введите код фото для увеличения лимита:")


@admin_router.callback_query(F.data == "decrease_limit")
async def decrease_limit_start(callback: CallbackQuery, state: FSMContext):
    if not is_session_valid(callback.from_user.id):
        await callback.message.answer("❌ Сессия истекла, введите пароль снова.")
        await state.set_state(AdminFSM.wait_password)
        return
    await state.set_state(PhotoLimitFSM.waiting_code)
    await state.update_data(action="-")
    await callback.message.answer("Введите код фото для уменьшения лимита:")


@admin_router.message(PhotoLimitFSM.waiting_code)
async def process_limit_change(message: Message, state: FSMContext):
    data = await state.get_data()
    action = data.get("action")
    code = message.text.strip()

    filename = f"{code}.jpg"
    if not os.path.exists(os.path.join(BASE1_FOLDER, filename)):
        await message.answer("❌ Фото с таким кодом не найдено в базе.")
        await state.clear()
        return

    wb = load_workbook(PHOTO_USAGE_FILE)
    ws = wb.active
    found = False
    for r in range(2, ws.max_row + 1):
        if ws.cell(row=r, column=1).value == filename:
            usage = ws.cell(row=r, column=2).value
            try:
                usage = int(usage)
            except:
                usage = 0
            if action == "+":
                usage = max(0, usage - 1)
                result = f"✅ Лимит для {filename} увеличен (текущее использование: {usage}/{PHOTO_LIMIT})"
            else:
                usage = usage + 1
                result = f"✅ Лимит для {filename} уменьшен (текущее использование: {usage}/{PHOTO_LIMIT})"
            ws.cell(row=r, column=2, value=usage)
            found = True
            break
    if not found:
        await message.answer("⚠️ Фото найдено, но нет записи в статистике.")
    else:
        wb.save(PHOTO_USAGE_FILE)
        await message.answer(result)

    await state.clear()

# --- Скачать базы (Excel) ---
@admin_router.callback_query(F.data == "download_db")
async def download_db(callback: CallbackQuery):
    if not is_session_valid(callback.from_user.id):
        await callback.message.answer("❌ Сессия истекла, введите пароль снова.")
        return
    sent_any = False
    for file in [BASE2_FILE, BASE3_FILE, PHOTO_USAGE_FILE]:
        if os.path.exists(file):
            await callback.message.answer_document(FSInputFile(file))
            sent_any = True
    if not sent_any:
        await callback.message.answer("⚠️ Нет файлов для скачивания.")

# --- BACKUP TASK ---
async def backup_task():
    while True:
        try:
            today = datetime.now().strftime("%Y-%m-%d")
            backup_dir = os.path.join("backups", today)
            os.makedirs(backup_dir, exist_ok=True)
            for file in [BASE2_FILE, BASE3_FILE, PHOTO_USAGE_FILE]:
                if os.path.exists(file):
                    shutil.copy(file, os.path.join(backup_dir, file))
            logging.info("📦 Бэкап Excel сохранён")
        except Exception as e:
            logging.error(f"Ошибка при бэкапе: {e}")
        await asyncio.sleep(24 * 60 * 60)  # раз в сутки

# --- MAIN ---
async def main():
    init_excel_files()
    # создаём папку для фото
    os.makedirs(BASE1_FOLDER, exist_ok=True)

    user_bot = Bot(USER_BOT_TOKEN, default=DefaultBotProperties(parse_mode=ParseMode.HTML))
    admin_bot = Bot(ADMIN_BOT_TOKEN, default=DefaultBotProperties(parse_mode=ParseMode.HTML))

    dp_user = Dispatcher()
    dp_user.include_router(user_router)

    dp_admin = Dispatcher()
    dp_admin.include_router(admin_router)

    # Запускаем polling и таск бэкапа
    await asyncio.gather(
        dp_user.start_polling(user_bot),
        dp_admin.start_polling(admin_bot),
        backup_task()
    )

if __name__ == "__main__":
    asyncio.run(main())
