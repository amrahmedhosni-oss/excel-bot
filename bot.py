import logging
import os
import re
import asyncio
from tempfile import NamedTemporaryFile
from aiogram import Bot, Dispatcher, F
from aiogram.enums import ParseMode
from aiogram.types import (
    Message,
    FSInputFile,
    Document,
    InlineKeyboardMarkup,
    InlineKeyboardButton,
    CallbackQuery
)
from aiogram.client.default import DefaultBotProperties
from aiogram.client.session.aiohttp import AiohttpSession
from aiogram.fsm.storage.memory import MemoryStorage
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from openpyxl import load_workbook
from collections import Counter

# ================= CONFIG =================
API_TOKEN = os.getenv("BOT_TOKEN", "8329200977:AAFrXv65tCeBGHJlm1AF6LimeiqOAlWxWQg")
PASSWORD = os.getenv("BOT_PASSWORD", "SecurePass123!")  # Change this password!

logging.basicConfig(level=logging.INFO)

bot = Bot(
    token=API_TOKEN,
    session=AiohttpSession(),
    default=DefaultBotProperties(parse_mode=ParseMode.HTML)
)
dp = Dispatcher(storage=MemoryStorage())

# Session storage
user_sessions = {}
authenticated_users = set()

# ================= FSM STATES =================
class AuthState(StatesGroup):
    waiting_for_password = State()

# ================= PASSWORD CHECK =================
def is_authenticated(user_id: int) -> bool:
    return user_id in authenticated_users

# ================= START =================
@dp.message(F.text == "/start")
async def start(message: Message, state: FSMContext):
    user_id = message.from_user.id
    
    if not is_authenticated(user_id):
        await message.reply(
            "🔐 <b>Authentication Required</b>\n\n"
            "Please enter the password to access the bot:"
        )
        await state.set_state(AuthState.waiting_for_password)
        return
    
    keyboard = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="Vodafone", callback_data="select_vodafone")],
        [InlineKeyboardButton(text="Etisalat", callback_data="select_etisalat")],
        [InlineKeyboardButton(text="Orange", callback_data="select_orange")]
    ])
    await message.reply("👋 Please choose an option:", reply_markup=keyboard)

# ================= PASSWORD HANDLER =================
@dp.message(AuthState.waiting_for_password)
async def check_password(message: Message, state: FSMContext):
    if message.text == PASSWORD:
        authenticated_users.add(message.from_user.id)
        await state.clear()
        await message.reply("✅ <b>Authentication successful!</b>")
        
        keyboard = InlineKeyboardMarkup(inline_keyboard=[
            [InlineKeyboardButton(text="Vodafone", callback_data="select_vodafone")],
            [InlineKeyboardButton(text="Etisalat", callback_data="select_etisalat")],
            [InlineKeyboardButton(text="Orange", callback_data="select_orange")]
        ])
        await message.reply("👋 Please choose an option:", reply_markup=keyboard)
    else:
        await message.reply(
            "❌ <b>Incorrect password!</b>\n\n"
            "Please try again or contact the administrator."
        )

# ================= AUTHENTICATION DECORATOR =================
def require_auth(func):
    async def wrapper(callback: CallbackQuery, *args, **kwargs):
        if not is_authenticated(callback.from_user.id):
            await callback.answer("⚠️ Please authenticate first using /start", show_alert=True)
            return
        return await func(callback, *args, **kwargs)
    return wrapper

# ================= SELECTION HANDLERS =================
@dp.callback_query(F.data == "select_vodafone")
@require_auth
async def vodafone(callback: CallbackQuery):
    user_sessions[callback.from_user.id] = "vodafone"
    await callback.message.answer("✅ Vodafone selected. Send the Excel file.")
    await callback.answer()

@dp.callback_query(F.data == "select_etisalat")
@require_auth
async def etisalat(callback: CallbackQuery):
    user_sessions[callback.from_user.id] = "etisalat"
    await callback.message.answer("✅ Etisalat selected. Send the Excel file.")
    await callback.answer()

@dp.callback_query(F.data == "select_orange")
@require_auth
async def orange(callback: CallbackQuery):
    user_sessions[callback.from_user.id] = "orange"
    await callback.message.answer("✅ Orange selected. Send the Excel file.")
    await callback.answer()

# ====================================================== 
# ============ BLOCKING EXCEL WORKER =================== 
# ====================================================== 
def process_excel(input_path: str, output_path: str, file_name: str, choice: str):
    wb = load_workbook(input_path)
    wsSource = wb.active
    last_row = wsSource.max_row

    # ================= VODAFONE ================= 
    if choice == "vodafone":
        wsNew = wb.create_sheet(title="CountSheet")
        columns_to_copy = {
            'G': 'A', 'R': 'B', 'S': 'C', 'T': 'D', 'U': 'E', 'V': 'F', 'W': 'G'
        }
        for col_src, col_dest in columns_to_copy.items():
            for i in range(1, last_row + 1):
                wsNew[f"{col_dest}{i}"] = wsSource[f"{col_src}{i}"].value

        wsNew["H1"] = "Number of Appearance"
        appearance_counter = {}
        for i in range(2, last_row + 1):
            key = wsNew[f"A{i}"].value
            if key is not None:
                appearance_counter[key] = appearance_counter.get(key, 0) + 1

        for i in range(2, last_row + 1):
            key = wsNew[f"A{i}"].value
            wsNew[f"H{i}"] = appearance_counter.get(key, 0)

        # Remove duplicates
        seen = set()
        unique_rows = []
        for i in range(1, last_row + 1):
            row_val = wsNew[f"A{i}"].value
            if row_val is not None and row_val not in seen:
                row = [wsNew[f"{col}{i}"].value for col in "ABCDEFGH"]
                unique_rows.append(row)
                seen.add(row_val)

        wsNew.delete_rows(1, wsNew.max_row)
        for row in unique_rows:
            wsNew.append(row)

        # Sort by column H
        header = wsNew[1]
        data_rows = list(wsNew.iter_rows(min_row=2, values_only=True))
        data_rows.sort(key=lambda x: x[7] if x[7] is not None else 0, reverse=True)

        wsNew.delete_rows(1, wsNew.max_row)
        wsNew.append([cell.value for cell in header])
        for row in data_rows:
            wsNew.append(row)

    # ================= ETISALAT ================= 
    elif choice == "etisalat":
        nums = re.findall(r"\d+", file_name)
        if not nums:
            raise Exception("No number found in file name")
        file_number = nums[0]
        if not file_number.startswith("20"):
            file_number = "20" + file_number

        for i in range(2, last_row + 1):
            if wsSource[f"C{i}"].value == file_number:
                wsSource[f"C{i}"].value = ""
            if wsSource[f"D{i}"].value == file_number:
                wsSource[f"D{i}"].value = ""

        header_map = {
            wsSource.cell(row=1, column=c).value.strip(): c
            for c in range(1, wsSource.max_column + 1)
            if wsSource.cell(row=1, column=c).value
        }

        target_headers = [
            "B_Number_Full_Name", "B_Number_Address",
            "B_Number_MU_GIS_Governorate", "B_Number_MU_GIS_Region",
            "B_Number_MU_GIS_Site_Name", "B_Number_MU_Site_Address",
            "B_Number_MU_Latitude", "B_Number_MU_Longitude"
        ]

        missing = [h for h in target_headers if h not in header_map]
        if missing:
            raise Exception(f"Missing headers: {missing}")

        rows = []
        for i in range(2, last_row + 1):
            c = wsSource[f"C{i}"].value or ""
            d = wsSource[f"D{i}"].value or ""
            b_number = f"{c}{d}".strip()
            if not b_number:
                continue

            row = [b_number]
            for h in target_headers:
                row.append(wsSource.cell(row=i, column=header_map[h]).value)
            rows.append(row)

        counts = Counter(r[0] for r in rows)
        unique_rows = {}
        for r in rows:
            b = r[0]
            if b not in unique_rows:
                unique_rows[b] = r + [counts[b]]

        final_rows = list(unique_rows.values())
        final_rows.sort(key=lambda x: x[-1], reverse=True)

        wsNew = wb.create_sheet("Etisalat_Concat")
        wsNew.append(["B_Number"] + target_headers + ["Count_B_Number"])
        for r in final_rows:
            wsNew.append(r)

        for i in range(2, wsNew.max_row + 1):
            wsNew.cell(row=i, column=1).number_format = "@"

    # ================= ORANGE ================= 
    elif choice == "orange":
        wsSource = wb.worksheets[0]
        last_row = wsSource.max_row
        wsNew = wb.create_sheet(title="Orange_Count", index=1)

        columns_to_copy = {
            'I': 'A', 'J': 'B', 'K': 'C', 'L': 'D', 'M': 'E'
        }
        for col_src, col_dest in columns_to_copy.items():
            for i in range(1, last_row + 1):
                wsNew[f"{col_dest}{i}"] = wsSource[f"{col_src}{i}"].value

        wsNew["F1"] = "Count"

        # Remove first 4 rows
        for _ in range(4):
            wsNew.delete_rows(1)

        # Count occurrences
        appearance_counter = {}
        for i in range(1, wsNew.max_row + 1):
            key = wsNew[f"A{i}"].value
            if key:
                appearance_counter[key] = appearance_counter.get(key, 0) + 1

        for i in range(1, wsNew.max_row + 1):
            key = wsNew[f"A{i}"].value
            wsNew[f"F{i}"] = appearance_counter.get(key, 0)

        # Remove duplicates
        seen = set()
        unique_rows = []
        for i in range(1, wsNew.max_row + 1):
            row_val = wsNew[f"A{i}"].value
            if row_val and row_val not in seen:
                row = [wsNew[f"{col}{i}"].value for col in "ABCDEF"]
                unique_rows.append(row)
                seen.add(row_val)

        wsNew.delete_rows(1, wsNew.max_row)
        for row in unique_rows:
            wsNew.append(row)

        # Sort by Count
        header = wsNew[1]
        data_rows = list(wsNew.iter_rows(min_row=2, values_only=True))
        data_rows.sort(key=lambda x: x[5] if x[5] is not None else 0, reverse=True)

        wsNew.delete_rows(1, wsNew.max_row)
        wsNew.append([cell.value for cell in header])
        for row in data_rows:
            wsNew.append(row)

    # ================= SAVE ================= 
    wb.save(output_path)

# ================= FILE HANDLER ================= 
@dp.message(F.document)
async def handle_file(message: Message):
    if not is_authenticated(message.from_user.id):
        await message.reply("🔐 Please authenticate first using /start")
        return
    
    choice = user_sessions.get(message.from_user.id)
    if choice not in ("vodafone", "etisalat", "orange"):
        await message.reply("❗ Please select Vodafone, Etisalat, or Orange first.")
        return

    file = message.document
    file_name = file.file_name
    if not file_name.endswith((".xls", ".xlsx")):
        await message.reply("❌ Please upload a valid Excel file.")
        return

    input_path = f"./{file_name}"
    await bot.download(file, destination=input_path)
    await message.answer("⏳ Processing file, please wait...")

    try:
        with NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
            output_path = tmp.name

        await asyncio.to_thread(
            process_excel,
            input_path,
            output_path,
            file_name,
            choice
        )

        await message.reply_document(
            FSInputFile(output_path, filename="modified_" + file_name),
            caption="✅ File processed successfully."
        )

        keyboard = InlineKeyboardMarkup(inline_keyboard=[
            [InlineKeyboardButton(text="🔁 Try again", callback_data="start_again")],
            [InlineKeyboardButton(text="🔚 End", callback_data="end_session")]
        ])
        await message.answer("What would you like to do next?", reply_markup=keyboard)

    except Exception as e:
        await message.reply(f"⚠️ Error:\n<code>{e}</code>")
    finally:
        if os.path.exists(input_path):
            os.remove(input_path)
        if os.path.exists(output_path):
            os.remove(output_path)

# ================= CALLBACKS ================= 
@dp.callback_query(F.data == "start_again")
@require_auth
async def start_again(callback: CallbackQuery):
    keyboard = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="Vodafone", callback_data="select_vodafone")],
        [InlineKeyboardButton(text="Etisalat", callback_data="select_etisalat")],
        [InlineKeyboardButton(text="Orange", callback_data="select_orange")]
    ])
    await callback.message.answer("🔁 Please choose an option:", reply_markup=keyboard)
    await callback.answer()

@dp.callback_query(F.data == "end_session")
@require_auth
async def end_session(callback: CallbackQuery):
    user_sessions.pop(callback.from_user.id, None)
    await callback.message.answer("✅ Session ended. Use /start anytime.")
    await callback.answer()

# ================= RUN BOT ================= 
if __name__ == "__main__":
    asyncio.run(dp.start_polling(bot))