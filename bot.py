import os
import re
import math
import sqlite3
import threading
import requests
from http.server import HTTPServer, BaseHTTPRequestHandler
import pandas as pd
import telebot
from telebot.types import InlineKeyboardMarkup, InlineKeyboardButton
from apscheduler.schedulers.background import BackgroundScheduler
from datetime import datetime
import pytz

# ================= CẤU HÌNH HỆ THỐNG QNC =================
BOT_TOKEN = "9016484143:AAGNjZRss_6V4yK1J6ah4Q99Fsya4X5Qe1U"
GROUP_CHAT_ID = -1001929860295
GAS_URL = "https://script.google.com/macros/s/AKfycbwkZNPSiOJsEGjhcRR2i7P2e5u0CzXSrk7-9U9zXaKEsU7ajVgF8a2EmtoMkf66BVex/exec"
TIMEZONE = pytz.timezone('Asia/Ho_Chi_Minh')
INVENTORY_FILE = 'kho_hang.xlsx'

bot = telebot.TeleBot(BOT_TOKEN, parse_mode="HTML")

# ================= ĐỒNG BỘ & ĐỌC KHO TỪ GOOGLE SHEETS =================
def init_inventory_excel():
    if not os.path.exists(INVENTORY_FILE):
        sample_data = [
            {"MaSP": "CAMERA", "TenSP": "Camera Dahua IP 2MP ngoài trời", "TonKho": 2, "GiaBan": 850000, "DonVi": "Cái", "GhiChu": "Kệ A1 - Bảo hành 24T"},
            {"MaSP": "SSD", "TenSP": "Ổ cứng SSD 512GB NVMe", "TonKho": 1, "GiaBan": 950000, "DonVi": "Cái", "GhiChu": "Tủ kính 2 - Bảo hành 36T"}
        ]
        pd.DataFrame(sample_data).to_excel(INVENTORY_FILE, index=False)

init_inventory_excel()

def sync_inventory_from_sheets():
    try:
        res = requests.get(f"{GAS_URL}?action=getKho", timeout=8)
        data = res.json()
        if data.get("status") == "ok" and isinstance(data.get("inventory"), list) and len(data["inventory"]) > 0:
            df = pd.DataFrame(data["inventory"])
            df.to_excel(INVENTORY_FILE, index=False)
            return True
    except Exception as e:
        print("Lỗi đồng bộ Google Sheets:", e)
    return False

def load_inventory_df(force_sync=True):
    if force_sync:
        sync_inventory_from_sheets()
    df = pd.read_excel(INVENTORY_FILE)
    df.columns = [str(col).strip() for col in df.columns]
    df['TonKho'] = pd.to_numeric(df['TonKho'], errors='coerce').fillna(0).astype(int)
    df['GiaBan'] = (
        df['GiaBan'].astype(str)
        .str.replace(r'[^\d]', '', regex=True)
        .replace('', '0')
        .astype(int)
    )
    df['MaSP'] = df['MaSP'].fillna('NO_CODE').astype(str).str.strip().str.upper()
    df['TenSP'] = df['TenSP'].fillna('Chưa đặt tên').astype(str).str.strip()
    df['DonVi'] = df['DonVi'].fillna('Cái').astype(str).str.strip()
    if 'GhiChu' not in df.columns:
        df['GhiChu'] = ''
    return df

# ================= DATABASE (SQLite: Công việc + Bảo hành) =================
def init_db():
    conn = sqlite3.connect('tasks.db', check_same_thread=False)
    c = conn.cursor()
    c.execute('''
        CREATE TABLE IF NOT EXISTS tasks (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            assignee TEXT,
            content TEXT,
            customer_info TEXT,
            status TEXT DEFAULT 'Chờ nhận việc',
            contacted INTEGER DEFAULT 0,
            created_at TEXT,
            message_id INTEGER,
            has_photo INTEGER DEFAULT 0,
            location_url TEXT DEFAULT ''
        )
    ''')
    for col_sql in [
        "ALTER TABLE tasks ADD COLUMN has_photo INTEGER DEFAULT 0",
        "ALTER TABLE tasks ADD COLUMN location_url TEXT DEFAULT ''"
    ]:
        try:
            c.execute(col_sql)
        except sqlite3.OperationalError:
            pass

    c.execute('''
        CREATE TABLE IF NOT EXISTS warranties (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            customer_info TEXT,
            device_info TEXT,
            issue_desc TEXT,
            status TEXT DEFAULT 'Mới tiếp nhận',
            receiver TEXT,
            created_at TEXT,
            updated_at TEXT,
            message_id INTEGER
        )
    ''')
    conn.commit()
    return conn

db = init_db()

# ================= GIAO DIỆN CHỌN MÃ KHO (INLINE KEYBOARD) =================
def build_inventory_menu(page=0, per_page=10, force_sync=False):
    df = load_inventory_df(force_sync=force_sync)
    df = df[df['MaSP'] != 'NO_CODE'].reset_index(drop=True)
    total_items = len(df)
    if total_items == 0:
        return "📦 Kho hàng hiện đang trống!", None

    total_pages = math.ceil(total_items / per_page)
    page = max(0, min(page, total_pages - 1))
    start = page * per_page
    end = min(start + per_page, total_items)

    markup = InlineKeyboardMarkup(row_width=2)
    buttons = []
    for idx in range(start, end):
        row = df.iloc[idx]
        ma = row['MaSP']
        ten = row['TenSP']
        ton = row['TonKho']
        dot = "🟢" if ton > 0 else "🔴"
        short_ten = (ten[:18] + "..") if len(ten) > 18 else ten
        buttons.append(InlineKeyboardButton(f"{dot} {ma} - {short_ten}", callback_data=f"inv_view_{idx}_{page}"))

    markup.add(*buttons)

    nav_buttons = []
    if page > 0:
        nav_buttons.append(InlineKeyboardButton("◀️ Trang trước", callback_data=f"inv_page_{page - 1}"))
    if page < total_pages - 1:
        nav_buttons.append(InlineKeyboardButton("Trang sau ▶️", callback_data=f"inv_page_{page + 1}"))
    if nav_buttons:
        markup.row(*nav_buttons)

    text = f"📦 <b>DANH MỤC KHO HÀNG QNC (ĐỒNG BỘ GOOGLE SHEETS)</b>\nTrang {page + 1}/{total_pages} — <i>Bấm chọn mã sản phẩm để xem tồn kho & giá:</i>"
    return text, markup

# ================= GIAO DIỆN THẺ GIAO VIỆC =================
def build_task_text(task_id):
    c = db.cursor()
    c.execute(
        "SELECT id, assignee, content, customer_info, status, contacted, created_at, has_photo, location_url FROM tasks WHERE id=?",
        (task_id,)
    )
    row = c.fetchone()
    if not row:
        return ""
    
    t_id, assignee, content, customer, status, contacted, created_at, has_photo, location_url = row
    contact_str = "✅ Đã liên hệ khách" if contacted == 1 else "⏳ Chưa liên hệ khách"
    
    status_icon = "🔴"
    if status == "Đang xử lý":
        status_icon = "🟡"
    elif status == "Chờ ảnh & vị trí":
        status_icon = "📸"
    elif status == "Hoàn thành":
        status_icon = "🟢"

    evidence_lines = ""
    if status in ["Chờ ảnh & vị trí", "Hoàn thành"] or has_photo == 1 or location_url:
        photo_str = "✅ Đã gửi" if has_photo == 1 else "⏳ Chưa gửi"
        loc_str = f"<a href='{location_url}'>Xem bản đồ GPS</a>" if location_url else "⏳ Chưa gửi"
        evidence_lines = (
            f"\n📷 <b>Ảnh nghiệm thu:</b> {photo_str}"
            f"\n📍 <b>Vị trí thực tế:</b> {loc_str}"
        )

    return (
        f"📋 <b>PHIẾU GIAO VIỆC #{t_id}</b>\n"
        f"━━━━━━━━━━━━━━━━━━━━\n"
        f"👤 <b>Phụ trách:</b> {assignee}\n"
        f"🛠 <b>Nội dung:</b> {content}\n"
        f"🏢 <b>Khách hàng:</b> {customer}\n"
        f"🕒 <b>Thời gian giao:</b> {created_at}\n"
        f"━━━━━━━━━━━━━━━━━━━━\n"
        f"📞 <b>Tình trạng LH:</b> {contact_str}"
        f"{evidence_lines}\n"
        f"{status_icon} <b>Trạng thái:</b> <b>{status}</b>"
    )

def build_task_keyboard(task_id):
    c = db.cursor()
    c.execute("SELECT status, contacted FROM tasks WHERE id=?", (task_id,))
    row = c.fetchone()
    if not row:
        return None
    status, contacted = row

    markup = InlineKeyboardMarkup(row_width=2)
    buttons = []
    
    if status == "Chờ nhận việc":
        buttons.append(InlineKeyboardButton("✅ Nhận việc", callback_data=f"task_accept_{task_id}"))
    if contacted == 0 and status != "Hoàn thành":
        buttons.append(InlineKeyboardButton("📞 Đã LH khách", callback_data=f"task_contact_{task_id}"))
    if status != "Hoàn thành":
        buttons.append(InlineKeyboardButton("🎉 Hoàn thành", callback_data=f"task_done_{task_id}"))
        
    if buttons:
        markup.add(*buttons)
    return markup

# ================= GIAO DIỆN THẺ BẢO HÀNH =================
def build_warranty_text(bh_id):
    c = db.cursor()
    c.execute("SELECT id, customer_info, device_info, issue_desc, status, receiver, created_at, updated_at FROM warranties WHERE id=?", (bh_id,))
    row = c.fetchone()
    if not row:
        return ""
        
    w_id, customer, device, issue, status, receiver, created_at, updated_at = row
    
    icon = "🆕"
    if status == "Đang kiểm tra":
        icon = "🔍"
    elif status == "Gửi hãng / Chờ linh kiện":
        icon = "🚚"
    elif status == "Đã sửa xong":
        icon = "✅"
    elif status == "Đã trả khách":
        icon = "🤝"

    return (
        f"🛡 <b>PHIẾU BẢO HÀNH #BH-{w_id}</b>\n"
        f"━━━━━━━━━━━━━━━━━━━━\n"
        f"👤 <b>Khách hàng:</b> {customer}\n"
        f"💻 <b>Thiết bị / SN:</b> {device}\n"
        f"⚠️ <b>Tình trạng lỗi:</b> {issue}\n"
        f"📥 <b>Người nhận:</b> {receiver} ({created_at})\n"
        f"🔄 <b>Cập nhật cuối:</b> {updated_at}\n"
        f"━━━━━━━━━━━━━━━━━━━━\n"
        f"{icon} <b>Trạng thái:</b> <b>{status}</b>"
    )

def build_warranty_keyboard(bh_id):
    c = db.cursor()
    c.execute("SELECT status FROM warranties WHERE id=?", (bh_id,))
    row = c.fetchone()
    if not row:
        return None
    status = row[0]

    if status == "Đã trả khách":
        return None

    markup = InlineKeyboardMarkup(row_width=2)
    buttons = []
    
    if status == "Mới tiếp nhận":
        buttons.append(InlineKeyboardButton("🔍 Đang kiểm tra", callback_data=f"bh_check_{bh_id}"))
    if status in ["Mới tiếp nhận", "Đang kiểm tra"]:
        buttons.append(InlineKeyboardButton("🚚 Gửi hãng/Chờ LK", callback_data=f"bh_hang_{bh_id}"))
    if status != "Đã sửa xong":
        buttons.append(InlineKeyboardButton("✅ Đã sửa xong", callback_data=f"bh_fixed_{bh_id}"))
    
    buttons.append(InlineKeyboardButton("🤝 Đã trả khách", callback_data=f"bh_returned_{bh_id}"))
    
    markup.add(*buttons)
    return markup

# ================= HÀM HỖ TRỢ XÁC ĐỊNH PHIẾU NGHIỆM THU =================
def resolve_task_for_evidence(message):
    c = db.cursor()
    search_sources = []
    if message.caption:
        search_sources.append(message.caption)
    if message.reply_to_message:
        if message.reply_to_message.text:
            search_sources.append(message.reply_to_message.text)
        if message.reply_to_message.caption:
            search_sources.append(message.reply_to_message.caption)

    for text in search_
