import socket
# ================= ПАТЧ ДЛЯ ОБХОДА БЛОКИРОВКИ DNS =================
_orig_getaddrinfo = socket.getaddrinfo
def patched_getaddrinfo(host, port, family=0, type=0, proto=0, flags=0):
    if host == 'api.telegram.org':
        host = '149.154.167.220' # Официальный IP Telegram
        family = socket.AF_INET
    return _orig_getaddrinfo(host, port, family, type, proto, flags)
socket.getaddrinfo = patched_getaddrinfo
# =================================================================

import os
import asyncio
import io
from datetime import datetime
from aiogram import Bot, Dispatcher, types, F
from aiogram.filters import Command
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import ReplyKeyboardMarkup, KeyboardButton, ReplyKeyboardRemove, BufferedInputFile
from supabase import create_client, Client
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from dotenv import load_dotenv
from http.server import HTTPServer, BaseHTTPRequestHandler
import threading

# ================= ЗАГРУЗКА НАСТРОЕК =================
load_dotenv() # Загружаем переменные из файла .env

BOT_TOKEN = os.getenv("BOT_TOKEN")
SUPABASE_URL = os.getenv("SUPABASE_URL")
SUPABASE_KEY = os.getenv("SUPABASE_KEY")
ADMIN_ID = int(os.getenv("ADMIN_ID", "123456789"))
# =====================================================

supabase: Client = create_client(SUPABASE_URL, SUPABASE_KEY)
bot = Bot(token=BOT_TOKEN)
dp = Dispatcher()

class ReceiptForm(StatesGroup):
    full_name = State()
    phone = State()
    target = State()
    comment = State()
    amount = State()
    file = State()

@dp.message(Command("start"))
async def cmd_start(message: types.Message, state: FSMContext):
    await state.clear()
    await message.answer(
        "Здравствуйте! Это бот для сбора средств «Панжрудак».\n\n"
        "Пожалуйста, напишите ваши **Имя и Фамилию**:",
        parse_mode="Markdown"
    )
    await state.set_state(ReceiptForm.full_name)

@dp.message(ReceiptForm.full_name)
async def process_name(message: types.Message, state: FSMContext):
    await state.update_data(full_name=message.text)
    kb = ReplyKeyboardMarkup(
        keyboard=[[KeyboardButton(text="Отправить мой номер", request_contact=True)]],
        resize_keyboard=True, one_time_keyboard=True
    )
    await message.answer("Отправьте ваш номер телефона (нажмите кнопку внизу):", reply_markup=kb)
    await state.set_state(ReceiptForm.phone)

@dp.message(ReceiptForm.phone, F.contact | F.text)
async def process_phone(message: types.Message, state: FSMContext):
    phone = message.contact.phone_number if message.contact else message.text
    await state.update_data(phone=phone)
    await message.answer("Укажите **цель сбора** (например: Помощь, Похороны, Ремонт):", reply_markup=ReplyKeyboardRemove(), parse_mode="Markdown")
    await state.set_state(ReceiptForm.target)

@dp.message(ReceiptForm.target)
async def process_target(message: types.Message, state: FSMContext):
    await state.update_data(target=message.text)
    await message.answer("Напишите **комментарий** (например, ваш ник в WhatsApp или просто «нет»):", parse_mode="Markdown")
    await state.set_state(ReceiptForm.comment)

@dp.message(ReceiptForm.comment)
async def process_comment(message: types.Message, state: FSMContext):
    await state.update_data(comment=message.text)
    await message.answer("Напишите **сумму**, которую вы отправили (в рублях):", parse_mode="Markdown")
    await state.set_state(ReceiptForm.amount)

@dp.message(ReceiptForm.amount)
async def process_amount(message: types.Message, state: FSMContext):
    await state.update_data(amount=message.text)
    await message.answer("Пришлите **фото или PDF чека** об оплате:")
    await state.set_state(ReceiptForm.file)

@dp.message(ReceiptForm.file, F.photo | F.document)
async def process_file(message: types.Message, state: FSMContext):
    data = await state.get_data()
    if message.photo:
        file_id = message.photo[-1].file_id
        file_ext = ".jpg"
    else:
        file_id = message.document.file_id
        file_ext = os.path.splitext(message.document.file_name)[1] or ".pdf"
    
    file = await bot.get_file(file_id)
    file_path = f"receipts/{message.from_user.id}_{datetime.now().strftime('%Y%m%d%H%M%S')}{file_ext}"
    
    file_bytes = await bot.download_file(file.file_path)
    supabase.storage.from_('panjrudak_receipts').upload(file_path, file_bytes.getvalue())
    public_url = supabase.storage.from_('panjrudak_receipts').get_public_url(file_path)
    
    supabase.table('panjrudak_receipts').insert({
        "telegram_id": message.from_user.id,
        "full_name": data['full_name'],
        "phone": data['phone'],
        "target": data['target'],
        "comment": data['comment'],
        "amount": data['amount'],
        "receipt_url": public_url
    }).execute()
    
    await message.answer("✅ Спасибо! Чек получен и сохранен.")
    await state.clear()

@dp.message(Command("excel"), F.from_user.id == ADMIN_ID)
async def cmd_excel(message: types.Message):
    await message.answer("Собираю данные и формирую профессиональный Excel-файл...")
    
    try:
        response = supabase.table('panjrudak_receipts').select('*').order('created_at', desc=True).execute()
        data = response.data
        
        if not data:
            await message.answer("Пока нет ни одной записи.")
            return
        
        def create_professional_excel():
            rows = []
            for i, item in enumerate(data, start=1):
                rows.append({
                    "№": i,
                    "ФИО": item.get('full_name', ''),
                    "ДАТА И ВРЕМЯ": pd.to_datetime(item['created_at']).strftime('%d.%m.%Y %H:%M'),
                    "КОНТАКТ": item.get('phone', ''),
                    "ЦЕЛЬ": item.get('target', ''),
                    "КОММЕНТАРИЙ": item.get('comment', ''),
                    "СУММА": item.get('amount', '')
                })
            
            df = pd.DataFrame(rows)
            excel_buffer = io.BytesIO()
            with pd.ExcelWriter(excel_buffer, engine='openpyxl') as writer:
                df.to_excel(writer, index=False, sheet_name='Сборы')
                worksheet = writer.sheets['Сборы']
                
                header_fill = PatternFill(start_color="ED7D31", end_color="ED7D31", fill_type="solid")
                header_font = Font(color="FFFFFF", bold=True, size=12)
                fill_even = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
                fill_odd = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
                center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
                thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
                
                column_widths = {'A': 5, 'B': 25, 'C': 18, 'D': 20, 'E': 20, 'F': 25, 'G': 15}
                for col, width in column_widths.items():
                    worksheet.column_dimensions[col].width = width
                
                for col_num, _ in enumerate(df.columns, 1):
                    cell = worksheet.cell(row=1, column=col_num)
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = center_align
                    cell.border = thin_border
                
                for row_idx in range(2, len(df) + 2):
                    current_fill = fill_even if row_idx % 2 == 0 else fill_odd
                    worksheet.row_dimensions[row_idx].height = 25
                    for col_idx in range(1, len(df.columns) + 1):
                        cell = worksheet.cell(row=row_idx, column=col_idx)
                        cell.fill = current_fill
                        cell.alignment = center_align
                        cell.border = thin_border
                        if col_idx == 7:
                            cell.font = Font(bold=True, size=11)
                            
            excel_buffer.seek(0)
            return excel_buffer
        
        excel_buffer = await asyncio.to_thread(create_professional_excel)
        file_to_send = BufferedInputFile(
            excel_buffer.getvalue(), 
            filename=f"Отчет_Панжрудак_{datetime.now().strftime('%d_%m_%Y')}.xlsx"
        )
        await message.answer_document(file_to_send, caption="📊 Ваш профессиональный отчет готов!")
        
    except Exception as e:
        await message.answer(f"Ошибка при создании файла: {e}")
        print(f"Ошибка Excel: {e}")

def run_web_server():
    class Handler(BaseHTTPRequestHandler):
        def do_GET(self):
            self.send_response(200)
            self.end_headers()
            self.wfile.write(b"Bot is running")
    port = int(os.environ.get("PORT", 8080))
    server = HTTPServer(("0.0.0.0", port), Handler)
    server.serve_forever()

async def main():
    print("Бот запущен и готов к работе!")
    threading.Thread(target=run_web_server, daemon=True).start()
    await dp.start_polling(bot)

if __name__ == "__main__":
    asyncio.run(main())
