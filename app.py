from flask import Flask, render_template, request, jsonify, send_from_directory, send_file
import telebot
from telebot.types import InlineKeyboardMarkup, InlineKeyboardButton, ReplyKeyboardMarkup, KeyboardButton, ReplyKeyboardRemove
import json
import os
import threading
import time
import fitz  # PyMuPDF
import zipfile
import io
from datetime import datetime

# Библиотеки для автогенерации
from pptx import Presentation
from PIL import Image, ImageDraw, ImageFont

app = Flask(__name__)

# ================= ТВОИ НАСТРОЙКИ =================
BOT_TOKEN = '8753562401:AAFSbpS1UyyE5R_GByBVJqcGaH8u3u8VEc0'
ADMIN_CHAT_ID = '7595651099'
MBANK_NUMBER = '+996 500 013 173'
# ==================================================

bot = telebot.TeleBot(BOT_TOKEN)

# Системные папки
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOADS_DIR = os.path.join(BASE_DIR, 'uploads')
for folder in ['pdf', 'pptx', 'previews', 'avatars']:
    os.makedirs(os.path.join(UPLOADS_DIR, folder), exist_ok=True)

DB_FILE = os.path.join(BASE_DIR, 'database.json')
ORDERS_FILE = os.path.join(BASE_DIR, 'orders.json')
USERS_FILE = os.path.join(BASE_DIR, 'users.json')
PROMOS_FILE = os.path.join(BASE_DIR, 'promos.json')

def load_db(file):
    if not os.path.exists(file): return []
    try:
        with open(file, 'r', encoding='utf-8') as f:
            content = f.read()
            return json.loads(content) if content else []
    except Exception as e:
        print(f"Ошибка загрузки БД {file}: {e}")
        return []

def save_db(file, data):
    with open(file, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=4)

# --- WEB РОУТЫ ---
@app.route('/')
def welcome(): return render_template('welcome.html')

@app.route('/market')
def market(): return render_template('market.html')

@app.route('/admin')
def admin(): return render_template('admin.html')

@app.route('/details/<int:pres_id>')
def details_page(pres_id): return render_template('details.html', pres_id=pres_id)

@app.route('/order/<int:pres_id>')
def order_page(pres_id): return render_template('order.html', pres_id=pres_id, mbank=MBANK_NUMBER)

@app.route('/previews/<filename>')
def serve_preview(filename): return send_from_directory(os.path.join(UPLOADS_DIR, 'previews'), filename)

# --- API ---
@app.route('/api/presentations', methods=['GET'])
def get_presentations(): return jsonify(load_db(DB_FILE))

@app.route('/api/presentations/<int:pres_id>', methods=['GET'])
def get_single_presentation(pres_id):
    db = load_db(DB_FILE)
    pres = next((p for p in db if p['id'] == pres_id), None)
    if not pres: return jsonify({"error": "Not found"}), 404
    return jsonify(pres)

@app.route('/api/order', methods=['POST'])
def create_order():
    data = request.json
    orders = load_db(ORDERS_FILE)
    order_id = str(int(time.time()))
    
    order_entry = {
        "id": order_id, 
        "user_id": data.get('user_id', 'guest'),
        "pres_id": data['pres_id'], 
        "pres_title": data['pres_title'],
        "name": data['name'], 
        "surname": data['surname'], 
        "price": data['price'],
        "status": "pending", 
        "created_time": time.time(), 
        "granted_time": 0
    }
    orders.append(order_entry)
    save_db(ORDERS_FILE, orders)

    # Уведомление в Telegram
    msg = f"🔔 *НОВАЯ ЗАЯВКА #{order_id}*\n\n" \
          f"👤 Клиент: {data['name']} {data['surname']}\n" \
          f"📂 Товар: {data['pres_title']}\n" \
          f"💰 К оплате: {data['price']}"
    
    markup = InlineKeyboardMarkup()
    markup.add(InlineKeyboardButton("✅ Одобрить", callback_data=f"approve_{order_id}"),
               InlineKeyboardButton("❌ Отклонить", callback_data=f"reject_{order_id}"))
    
    bot.send_message(ADMIN_CHAT_ID, msg, parse_mode='Markdown', reply_markup=markup)
    return jsonify({"order_id": order_id})

@app.route('/api/order/<order_id>/status', methods=['GET'])
def check_order_status(order_id):
    orders = load_db(ORDERS_FILE)
    order = next((o for o in orders if o['id'] == order_id), None)
    if not order: return jsonify({"status": "error"}), 404
    return jsonify(order)

@app.route('/download/<order_id>')
def download_zip(order_id):
    orders = load_db(ORDERS_FILE)
    order = next((o for o in orders if o['id'] == order_id), None)
    
    if not order or order['status'] != 'granted': 
        return "Доступ еще не выдан куратором", 403
    
    if time.time() - order['granted_time'] > 86400:
        return "Срок действия ссылки (24 часа) истек", 403

    db = load_db(DB_FILE)
    pres = next((p for p in db if p['id'] == int(order['pres_id'])), None)
    
    if not pres: return "Презентация не найдена в базе", 404

    pptx_path = os.path.join(UPLOADS_DIR, 'pptx', pres['pptx'])
    pdf_path = os.path.join(UPLOADS_DIR, 'pdf', f"{pres['id']}.pdf")

    memory_file = io.BytesIO()
    with zipfile.ZipFile(memory_file, 'w', zipfile.ZIP_DEFLATED) as zf:
        if os.path.exists(pptx_path):
            zf.write(pptx_path, arcname=f"SlideDeck_{pres['id']}.pptx")
        if os.path.exists(pdf_path):
            zf.write(pdf_path, arcname=f"SlideDeck_{pres['id']}.pdf")
        
        receipt = f"ЧЕК SLIDEDECK\nID Заказа: {order_id}\nПрезентация: {pres['title']}\nЦена: {order['price']}\nДата: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
        zf.writestr('Check_Receipt.txt', receipt)
    
    memory_file.seek(0)
    return send_file(memory_file, download_name=f"SlideDeck_Order_{order_id}.zip", as_attachment=True)

# --- АДМИН API ---
@app.route('/api/upload', methods=['POST'])
def upload_presentation():
    try:
        db = load_db(DB_FILE)
        new_id = int(time.time())
        
        pdf_file = request.files.get('pdf_file')
        pptx_file = request.files.get('pptx_file')
        
        pdf_filename = f"{new_id}.pdf"
        pptx_filename = f"{new_id}.pptx"
        
        pdf_file.save(os.path.join(UPLOADS_DIR, 'pdf', pdf_filename))
        pptx_file.save(os.path.join(UPLOADS_DIR, 'pptx', pptx_filename))

        # Генерация превью
        doc = fitz.open(os.path.join(UPLOADS_DIR, 'pdf', pdf_filename))
        previews = []
        for i in range(min(5, len(doc))):
            pix = doc.load_page(i).get_pixmap(dpi=100)
            img_name = f"prev_{new_id}_{i}.png"
            pix.save(os.path.join(UPLOADS_DIR, 'previews', img_name))
            previews.append(img_name)

        db.append({
            "id": new_id, "title": request.form.get('title'),
            "desc": request.form.get('desc'), "subject": request.form.get('subject'),
            "quality": request.form.get('quality'), "price": request.form.get('price') + " сом",
            "previews": previews, "pptx": pptx_filename
        })
        save_db(DB_FILE, db)
        return jsonify({"status": "ok"})
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

@app.route('/api/auth/register', methods=['POST'])
def register_user():
    data = request.json
    users = load_db(USERS_FILE)
    user_id = str(int(time.time()))
    avatar = f"https://ui-avatars.com/api/?name={data['name']}&background=random&color=fff"
    user = {"id": user_id, "name": data['name'], "surname": data['surname'], "grade": data['grade'], "avatar": avatar}
    users.append(user)
    save_db(USERS_FILE, users)
    return jsonify({"status": "ok", "user": user})

# ====================================================================
#                     TELEGRAM БОТ (LOGIC FIX)
# ====================================================================

@bot.callback_query_handler(func=lambda call: True)
def handle_query(call):
    try:
        print(f"Нажата кнопка: {call.data}") # Лог для отладки
        action, order_id = call.data.split('_')
        orders = load_db(ORDERS_FILE)
        
        # Находим нужный заказ
        order = next((o for o in orders if o['id'] == order_id), None)
        if not order:
            bot.answer_callback_query(call.id, "Заказ не найден в базе!")
            return

        if action == "approve":
            order['status'] = 'approved'
            markup = InlineKeyboardMarkup()
            markup.add(InlineKeyboardButton("💳 Оплачено (Дать доступ)", callback_data=f"grant_{order_id}"),
                       InlineKeyboardButton("❌ Отказать", callback_data=f"reject_{order_id}"))
            
            bot.edit_message_text(f"{call.message.text}\n\n⏳ *СТАТУС: ОДОБРЕНО. ЖДЕМ ОПЛАТУ*", 
                                  call.message.chat.id, call.message.message_id, 
                                  reply_markup=markup, parse_mode='Markdown')
            bot.answer_callback_query(call.id, "Заявка одобрена!")

        elif action == "reject":
            order['status'] = 'rejected'
            bot.edit_message_text(f"{call.message.text}\n\n❌ *СТАТУС: ОТКЛОНЕНО*", 
                                  call.message.chat.id, call.message.message_id)
            bot.answer_callback_query(call.id, "Заявка отклонена.")

        elif action == "grant":
            order['status'] = 'granted'
            order['granted_time'] = time.time()
            bot.edit_message_text(f"{call.message.text}\n\n✅ *СТАТУС: ДОСТУП ВЫДАН*", 
                                  call.message.chat.id, call.message.message_id)
            bot.answer_callback_query(call.id, "Доступ открыт для клиента!")

        # Сохраняем обновленный статус в базу
        save_db(ORDERS_FILE, orders)

    except Exception as e:
        print(f"Ошибка в боте: {e}")
        bot.answer_callback_query(call.id, "Произошла ошибка системы.")

# Запуск бота в отдельном потоке
def start_bot():
    print("Бот запущен...")
    bot.remove_webhook()
    bot.polling(none_stop=True, interval=0)

if __name__ == '__main__':
    threading.Thread(target=start_bot, daemon=True).start()
    # Порт для Render берем из окружения
    port = int(os.environ.get("PORT", 5000))
    app.run(host='0.0.0.0', port=port)