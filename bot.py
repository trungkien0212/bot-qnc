import os
import re
import math
import base64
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

# Cấu hình Gemini API kèm danh sách model dự phòng tự động chuyển khi quá tải
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY", "").strip()
GEMINI_MODEL = os.environ.get("GEMINI_MODEL", "gemini-3.8-flash").strip()
FALLBACK_MODELS = [
    GEMINI_MODEL,
    "gemini-3.8-flash",
    "gemini-3.8-flash-lite",
    "gemini-2.5-flash"
]

TIMEZONE = pytz.timezone('Asia/Ho_Chi_Minh')
INVENTORY_FILE = 'kho_hang.xlsx'

bot = telebot.TeleBot(BOT_TOKEN, parse_mode="HTML")

# Bộ nhớ đệm theo dõi biến động mặt hàng (khóa theo MaSP + TenSP)
inventory_snapshot = {}
snapshot_lock = threading.Lock()

# ================= ĐỒNG BỘ & ĐỌC KHO TỪ GOOGLE SHEETS =================
def init_inventory_excel():
    if not os.path.exists(INVENTORY_FILE):
        sample_data = [
            {"MaSP": "CAMERA", "TenSP": "Camera Dahua IP 2MP ngoài trời", "TonKho": 2, "GiaBan": 850000, "DonVi": "Cái", "GhiChu": "Kệ A1 - Bảo hành 24T"},
            {"MaSP": "SSD", "TenSP": "Ổ cứng SSD 512GB NVMe", "TonKho": 1, "GiaBan": 950000, "DonVi": "Cái", "GhiChu": "Tủ kính 2 - Bảo hành 36T"}
        ]
        pd.DataFrame(sample_data).to_excel(INVENTORY_FILE, index=False)

init_inventory_excel()

def normalize_inventory_list(items):
    cleaned = []
    for item in items:
        ma = str(item.get("MaSP", "NO_CODE") or "NO_CODE").strip().upper()
        ten = str(item.get("TenSP", "Chưa đặt tên") or "Chưa đặt tên").strip()
        try:
            ton = int(float(item.get("TonKho", 0) or 0))
        except Exception:
            ton = 0
        raw_gia = re.sub(r'[^\d]', '', str(item.get("GiaBan", 0) or 0))
        gia = int(raw_gia) if raw_gia else 0
        don_vi = str(item.get("DonVi", "Cái") or "Cái").strip()
        ghi_chu = str(item.get("GhiChu", "") or "").strip()
        cleaned.append({
            "MaSP": ma,
            "TenSP": ten,
            "TonKho": ton,
            "GiaBan": gia,
            "DonVi": don_vi,
            "GhiChu": ghi_chu
        })
    return cleaned

def build_snapshot_map(items):
    snap = {}
    for item in items:
        key = (item["MaSP"], item["TenSP"])
        snap[key] = item
    return snap

def fetch_inventory_from_sheets():
    try:
        res = requests.get(f"{GAS_URL}?action=getKho", timeout=10)
        data = res.json()
        if data.get("status") == "ok" and isinstance(data.get("inventory"), list) and len(data["inventory"]) > 0:
            return normalize_inventory_list(data["inventory"])
    except Exception as e:
        print("Lỗi đồng bộ Google Sheets:", e)
    return None

def sync_inventory_from_sheets():
    items = fetch_inventory_from_sheets()
    if items:
        df = pd.DataFrame(items)
        df.to_excel(INVENTORY_FILE, index=False)
        return True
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

def init_inventory_snapshot():
    global inventory_snapshot
    items = fetch_inventory_from_sheets()
    if items:
        pd.DataFrame(items).to_excel(INVENTORY_FILE, index=False)
        with snapshot_lock:
            inventory_snapshot = build_snapshot_map(items)
    else:
        df = load_inventory_df(force_sync=False)
        with snapshot_lock:
            inventory_snapshot = build_snapshot_map(normalize_inventory_list(df.to_dict(orient='records')))

init_inventory_snapshot()

# ================= DATABASE (SQLite: Công việc + Bảo hành + Trạng thái Bot) =================
def init_db():
    conn = sqlite3.connect('tasks.db', check_same_thread=False)
    c = conn.cursor()
    c.execute("""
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
            location_url TEXT DEFAULT '',
            temp_msg_ids TEXT DEFAULT ''
        )
    """)
    for col_sql in [
        "ALTER TABLE tasks ADD COLUMN has_photo INTEGER DEFAULT 0",
        "ALTER TABLE tasks ADD COLUMN location_url TEXT DEFAULT ''",
        "ALTER TABLE tasks ADD COLUMN temp_msg_ids TEXT DEFAULT ''"
    ]:
        try:
            c.execute(col_sql)
        except sqlite3.OperationalError:
            pass

    c.execute("""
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
    """)

    c.execute("""
        CREATE TABLE IF NOT EXISTS bot_state (
            key TEXT PRIMARY KEY,
            value TEXT
        )
    """)
    conn.commit()
    return conn

db = init_db()

# ================= HÀM DỌN DẸP TIN NHẮN PHỤ & TIN NHẮC CŨ =================
def get_state(key, default=""):
    c = db.cursor()
    c.execute("SELECT value FROM bot_state WHERE key=?", (key,))
    row = c.fetchone()
    return row[0] if row else default

def set_state(key, value):
    c = db.cursor()
    c.execute("INSERT OR REPLACE INTO bot_state (key, value) VALUES (?, ?)", (key, str(value)))
    db.commit()

def send_and_replace_reminder(state_key, text):
    """Xóa tin nhắn nhắc cũ trước khi gửi tin nhắn nhắc mới để nhóm luôn gọn."""
    old_msg_id = get_state(state_key)
    if old_msg_id and old_msg_id.isdigit():
        try:
            bot.delete_message(GROUP_CHAT_ID, int(old_msg_id))
        except Exception:
            pass
    try:
        sent = bot.send_message(GROUP_CHAT_ID, text)
        set_state(state_key, sent.message_id)
    except Exception as e:
        print(f"Lỗi gửi tin nhắc ({state_key}):", e)

def add_temp_msg_id(task_id, msg_id):
    c = db.cursor()
    c.execute("SELECT temp_msg_ids FROM tasks WHERE id=?", (task_id,))
    row = c.fetchone()
    existing = row[0] if row and row[0] else ""
    ids = [x for x in existing.split(",") if x.strip().isdigit()]
    if str(msg_id) not in ids:
        ids.append(str(msg_id))
    c.execute("UPDATE tasks SET temp_msg_ids=? WHERE id=?", (",".join(ids), task_id))
    db.commit()

def cleanup_temp_msgs(chat_id, task_id):
    """Tự động xóa toàn bộ tin nhắn trung gian (yêu cầu nghiệm thu, nhắc thiếu ảnh/GPS) của phiếu."""
    c = db.cursor()
    c.execute("SELECT temp_msg_ids FROM tasks WHERE id=?", (task_id,))
    row = c.fetchone()
    if row and row[0]:
        for mid in row[0].split(","):
            if mid.strip().isdigit():
                try:
                    bot.delete_message(chat_id, int(mid.strip()))
                except Exception:
                    pass
        c.execute("UPDATE tasks SET temp_msg_ids='' WHERE id=?", (task_id,))
        db.commit()

# ================= TRỢ LÝ KỸ THUẬT GEMINI CÓ TỰ ĐỘNG DỰ PHÒNG (/hoi) =================
def format_gemini_reply(raw_text):
    """Chuyển markdown cơ bản sang HTML an toàn cho Telegram."""
    safe = (
        raw_text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )
    safe = re.sub(r'\*\*(.+?)\*\*', r'<b>\1</b>', safe)
    safe = re.sub(r'`([^`]+)`', r'<code>\1</code>', safe)
    return safe

def get_ordered_models():
    seen = set()
    ordered = []
    for m in FALLBACK_MODELS:
        m_clean = (m or "").strip()
        if m_clean and m_clean not in seen:
            seen.add(m_clean)
            ordered.append(m_clean)
    return ordered

def ask_gemini_with_fallback(prompt_text, image_bytes=None, mime_type="image/jpeg"):
    if not GEMINI_API_KEY:
        return (
            "⚠️ <b>Chưa cấu hình GEMINI_API_KEY trên Render!</b>\n"
            "Admin vào <b>Render → Environment → Add Environment Variable</b>, thêm biến <code>GEMINI_API_KEY</code> (lấy tại aistudio.google.com) để kích hoạt trợ lý kỹ thuật."
        )

    system_prompt = (
        "Bạn là kỹ sư trưởng hỗ trợ kỹ thuật IT của Công ty TNHH MTV Công Nghệ QNC (chuyên máy tính, laptop, máy in, mạng LAN/Wifi, camera giám sát Dahua/IMOU/Hikvision). "
        "Hãy trả lời ngắn gọn, thực chiến, gạch đầu dòng rõ ràng các bước kiểm tra và khắc phục để kỹ thuật viên thao tác nhanh tại hiện trường."
    )

    parts = [{"text": f"{system_prompt}\n\nCâu hỏi / Mô tả lỗi từ kỹ thuật viên:\n{prompt_text}"}]
    if image_bytes:
        b64_img = base64.b64encode(image_bytes).decode("utf-8")
        parts.append({
            "inline_data": {
                "mime_type": mime_type,
                "data": b64_img
            }
        })

    payload = {
        "contents": [{"parts": parts}],
        "generationConfig": {
            "temperature": 0.4,
            "maxOutputTokens": 1500
        }
    }

    models_to_try = get_ordered_models()
    last_error = "Không rõ nguyên nhân"

    for idx, model_name in enumerate(models_to_try):
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{model_name}:generateContent?key={GEMINI_API_KEY}"
        # Model đầu tiên chờ tối đa 16s; nếu quá tải/chậm sẽ nhảy ngay sang model dự phòng nhanh hơn
        timeout_sec = 16 if idx == 0 else 25
        try:
            res = requests.post(url, json=payload, timeout=timeout_sec)
            data = res.json()

            if res.status_code != 200:
                err_msg = data.get("error", {}).get("message", f"HTTP {res.status_code}")
                last_error = f"{model_name}: {err_msg}"
                # Nếu quá tải (503/429), hết hỗ trợ (404/400) -> tự động thử model tiếp theo
                if res.status_code in (400, 404, 429, 500, 503):
                    print(f"[Gemini Fallback] {model_name} lỗi ({res.status_code}), chuyển sang model dự phòng...")
                    continue
                return f"❌ Lỗi từ Gemini API ({model_name}): <code>{err_msg}</code>"

            candidates = data.get("candidates", [])
            if not candidates:
                last_error = f"{model_name}: Không có phản hồi"
                continue

            answer_parts = candidates[0].get("content", {}).get("parts", [])
            full_answer = "".join(p.get("text", "") for p in answer_parts).strip()
            if not full_answer:
                last_error = f"{model_name}: Nội dung rỗng"
                continue

            formatted = format_gemini_reply(full_answer)
            if len(formatted) > 3800:
                formatted = formatted[:3800] + "\n\n<i>...(Đã rút gọn do quá dài)</i>"

            return (
                f"🤖 <b>TRỢ LÝ KỸ THUẬT QNC</b> <i>({model_name})</i>\n"
                f"━━━━━━━━━━━━━━━━━━━━\n{formatted}"
            )
        except requests.exceptions.Timeout:
            last_error = f"{model_name}: Timeout"
            print(f"[Gemini Fallback] {model_name} phản hồi quá {timeout_sec}s, chuyển sang model dự phòng...")
            continue
        except Exception as e:
            last_error = f"{model_name}: {e}"
            continue

    return (
        f"⚠️ <b>Hệ thống AI của Google đang quá tải tạm thời.</b>\n"
        f"Chi tiết cuối: <code>{last_error}</code>\n"
        f"<i>Anh em thử gõ lại lệnh /hoi sau 10 giây nhé!</i>"
    )

def download_telegram_photo_bytes(photo_list):
    best_photo = photo_list[-1]
    file_info = bot.get_file(best_photo.file_id)
    img_bytes = bot.download_file(file_info.file_path)
    mime = "image/png" if file_info.file_path.lower().endswith(".png") else "image/jpeg"
    return img_bytes, mime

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

    if status == "Hoàn thành":
        return None

    markup = InlineKeyboardMarkup(row_width=2)
    buttons = []
    
    if status == "Chờ nhận việc":
        buttons.append(InlineKeyboardButton("✅ Nhận việc", callback_data=f"task_accept_{task_id}"))
    if contacted == 0:
        buttons.append(InlineKeyboardButton("📞 Đã LH khách", callback_data=f"task_contact_{task_id}"))
    if status != "Chờ ảnh & vị trí":
        buttons.append(InlineKeyboardButton("🎉 Hoàn thành", callback_data=f"task_done_{task_id}"))
    else:
        buttons.append(InlineKeyboardButton("📸 Đang chờ Ảnh + GPS", callback_data=f"task_done_{task_id}"))
        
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

    for text in search_sources:
        match = re.search(r'#(\d+)', text)
        if match:
            t_id = int(match.group(1))
            c.execute("SELECT id FROM tasks WHERE id=? AND status != 'Hoàn thành'", (t_id,))
            if c.fetchone():
                return t_id

    username = f"@{message.from_user.username}" if message.from_user.username else ""
    if username:
        c.execute("SELECT id FROM tasks WHERE status='Chờ ảnh & vị trí' AND assignee LIKE ? ORDER BY id DESC LIMIT 1", (f"%{username}%",))
        row = c.fetchone()
        if row:
            return row[0]

    c.execute("SELECT id FROM tasks WHERE status='Chờ ảnh & vị trí' ORDER BY id DESC LIMIT 1")
    row = c.fetchone()
    return row[0] if row else None

def check_and_finalize_task(chat_id, task_id, sender_name):
    c = db.cursor()
    c.execute("SELECT has_photo, location_url, message_id, content FROM tasks WHERE id=?", (task_id,))
    row = c.fetchone()
    if not row:
        return
    has_photo, location_url, card_msg_id, content = row

    if has_photo == 1 and location_url:
        c.execute("UPDATE tasks SET status='Hoàn thành', contacted=1 WHERE id=?", (task_id,))
        db.commit()
        cleanup_temp_msgs(chat_id, task_id)
        bot.send_message(
            chat_id,
            f"🎉 <b>HOÀN THÀNH PHIẾU #{task_id}</b> ({content}) — <b>{sender_name}</b> đã nghiệm thu đủ Ảnh & GPS!"
        )
    else:
        db.commit()
        missing = "📍 <b>Vị trí GPS</b>" if has_photo == 1 else "📷 <b>Ảnh chụp nghiệm thu</b>"
        sent = bot.send_message(
            chat_id,
            f"⏳ Đã ghi nhận bằng chứng cho phiếu <b>#{task_id}</b>. Vui lòng gửi nốt {missing} (kèm chú thích <code>#{task_id}</code>) để hoàn tất!"
        )
        add_temp_msg_id(task_id, sent.message_id)

    if card_msg_id:
        try:
            bot.edit_message_text(
                chat_id=chat_id,
                message_id=card_msg_id,
                text=build_task_text(task_id),
                reply_markup=build_task_keyboard(task_id)
            )
        except Exception:
            pass

# ================= CÁC LỆNH CỦA BOT =================

@bot.message_handler(commands=['id'])
def get_chat_id(message):
    bot.reply_to(message, f"Chat ID của nhóm này là: <code>{message.chat.id}</code>")

@bot.message_handler(commands=['start', 'help'])
def send_help(message):
    help_text = (
        "🤖 <b>TRỢ LÝ ĐIỀU HÀNH CÔNG TY QNC</b>\n\n"
        "1️⃣ <b>Trợ lý kỹ thuật AI (Tự động dự phòng chống nghẽn):</b>\n"
        "• Hỏi xử lý lỗi: <code>/hoi Máy in Canon 2900 kẹt giấy ảo kiểm tra gì?</code>\n"
        "• Hỏi kèm ảnh lỗi: Gửi ảnh màn hình lỗi / bo mạch kèm chú thích <code>/hoi lỗi gì đây?</code> (hoặc Reply ảnh gõ <code>/hoi</code>)\n\n"
        "2️⃣ <b>Giao việc & Nghiệm thu:</b>\n"
        "• Giao việc: <code>/giaoviec @username / Nội dung / Khách hàng</code>\n"
        "• Hoàn thành: Bấm <b>🎉 Hoàn thành</b> -> gửi <b>Ảnh + Vị trí GPS</b> kèm <code>#mã_việc</code>\n"
        "• Đóng nhanh / Sửa / Xóa: <code>/xongnhanh mã</code> | <code>/suaviec mã / Nội dung</code> | <code>/xoaviec mã</code>\n"
        "• Xem việc chưa xong: <code>/viec</code> hoặc <code>/danhsach</code>\n\n"
        "3️⃣ <b>Bảo hành & Kho hàng (Google Sheets):</b>\n"
        "• Bảo hành: <code>/baohanh Khách / Máy (SN) / Lỗi</code> | <code>/checkbh</code> | <code>/trabh mã</code> | <code>/xoabh mã</code>\n"
        "• Kho & Báo giá: <code>/kho</code> | <code>/dongbokho</code> | <code>/baogia Khách / Mã:SL</code>"
    )
    bot.reply_to(message, help_text)

# --- 0. LỆNH HỎI TRỢ LÝ KỸ THUẬT AI (/hoi) ---
@bot.message_handler(commands=['hoi'])
def ask_ai_command(message):
    prompt = message.text.replace('/hoi', '', 1).strip()
    img_bytes = None
    mime_type = "image/jpeg"

    if message.reply_to_message:
        if message.reply_to_message.photo:
            try:
                img_bytes, mime_type = download_telegram_photo_bytes(message.reply_to_message.photo)
            except Exception as e:
                bot.reply_to(message, f"⚠️ Không tải được ảnh đính kèm: <code>{e}</code>")
                return
        if not prompt:
            prompt = (message.reply_to_message.caption or message.reply_to_message.text or "").strip()

    if not prompt and not img_bytes:
        bot.reply_to(
            message,
            "💡 <b>Cách dùng trợ lý kỹ thuật AI:</b>\n"
            "• Gõ câu hỏi: <code>/hoi Cách reset mực máy in Brother HL-L2321D</code>\n"
            "• Gửi ảnh chụp lỗi kèm chú thích: <code>/hoi Lỗi màn hình xanh này xử lý sao?</code>"
        )
        return

    if not prompt and img_bytes:
        prompt = "Hãy đọc kỹ hình ảnh lỗi kỹ thuật này, chẩn đoán nguyên nhân và hướng dẫn các bước khắc phục chi tiết."

    wait_msg = bot.reply_to(message, "🧠 <i>Đang phân tích lỗi kỹ thuật...</i>")
    answer_html = ask_gemini_with_fallback(prompt, image_bytes=img_bytes, mime_type=mime_type)
    try:
        bot.edit_message_text(
            chat_id=message.chat.id,
            message_id=wait_msg.message_id,
            text=answer_html
        )
    except Exception:
        bot.reply_to(message, answer_html)

# --- 1. LỆNH GIAO VIỆC, SỬA, XÓA, ĐÓNG NHANH & DANH SÁCH ---
@bot.message_handler(commands=['giaoviec'])
def assign_task(message):
    try:
        raw_text = message.text.replace('/giaoviec', '', 1).strip()
        parts = [p.strip() for p in raw_text.split('/', 2)]
        
        if len(parts) < 2:
            bot.reply_to(message, "⚠️ Sai cú pháp! Nhập:\n<code>/giaoviec @nhanvien / Nội dung việc / Tên-SĐT khách</code>")
            return
            
        assignee = parts[0]
        content = parts[1]
        customer_info = parts[2] if len(parts) > 2 else "Nội bộ / Không có"
        now_str = datetime.now(TIMEZONE).strftime("%H:%M %d/%m/%Y")
        
        c = db.cursor()
        c.execute(
            "INSERT INTO tasks (assignee, content, customer_info, created_at) VALUES (?, ?, ?, ?)",
            (assignee, content, customer_info, now_str)
        )
        task_id = c.lastrowid
        db.commit()
        
        sent_msg = bot.send_message(
            message.chat.id,
            build_task_text(task_id),
            reply_markup=build_task_keyboard(task_id)
        )
        
        c.execute("UPDATE tasks SET message_id=? WHERE id=?", (sent_msg.message_id, task_id))
        db.commit()
    except Exception as e:
        bot.reply_to(message, f"Có lỗi xảy ra: {e}")

@bot.message_handler(commands=['xongnhanh'])
def quick_complete_task_cmd(message):
    raw = message.text.replace('/xongnhanh', '', 1).strip().replace('#', '')
    if not raw.isdigit():
        bot.reply_to(message, "⚠️ Nhập đúng cú pháp: <code>/xongnhanh mã_số</code> (VD: <code>/xongnhanh 2</code>)")
        return

    task_id = int(raw)
    c = db.cursor()
    c.execute("SELECT message_id, content, status FROM tasks WHERE id=?", (task_id,))
    row = c.fetchone()
    if not row:
        bot.reply_to(message, f"❌ Không tìm thấy phiếu việc <b>#{task_id}</b>!")
        return

    msg_id, content, status = row
    if status == "Hoàn thành":
        bot.reply_to(message, f"ℹ️ Phiếu <b>#{task_id}</b> đã hoàn thành trước đó rồi.")
        return

    c.execute("UPDATE tasks SET status='Hoàn thành', contacted=1 WHERE id=?", (task_id,))
    db.commit()
    cleanup_temp_msgs(message.chat.id, task_id)

    if msg_id:
        try:
            bot.edit_message_text(
                chat_id=message.chat.id,
                message_id=msg_id,
                text=build_task_text(task_id),
                reply_markup=None
            )
        except Exception:
            pass

    bot.reply_to(message, f"✅ Đã đóng nhanh phiếu việc <b>#{task_id}</b> (<i>{content}</i>).")

@bot.message_handler(commands=['xoaviec'])
def delete_task_cmd(message):
    raw = message.text.replace('/xoaviec', '', 1).strip().replace('#', '')
    if not raw.isdigit():
        bot.reply_to(message, "⚠️ Nhập đúng cú pháp: <code>/xoaviec mã_số</code> (VD: <code>/xoaviec 1</code>)")
        return

    task_id = int(raw)
    c = db.cursor()
    c.execute("SELECT message_id, content FROM tasks WHERE id=?", (task_id,))
    row = c.fetchone()
    if not row:
        bot.reply_to(message, f"❌ Không tìm thấy phiếu việc <b>#{task_id}</b>!")
        return

    msg_id, content = row
    cleanup_temp_msgs(message.chat.id, task_id)
    c.execute("DELETE FROM tasks WHERE id=?", (task_id,))
    db.commit()

    if msg_id:
        try:
            bot.delete_message(message.chat.id, msg_id)
        except Exception:
            pass

    bot.reply_to(message, f"🗑️ Đã xóa phiếu giao việc <b>#{task_id}</b> (<i>{content}</i>) khỏi hệ thống.")

@bot.message_handler(commands=['suaviec'])
def edit_task_cmd(message):
    raw = message.text.replace('/suaviec', '', 1).strip()
    parts = [p.strip() for p in raw.split('/', 1)]
    if len(parts) < 2 or not parts[0].replace('#', '').isdigit():
        bot.reply_to(message, "⚠️ Nhập đúng cú pháp: <code>/suaviec mã_số / Nội dung mới</code>\n<i>VD:</i> <code>/suaviec 1 / Sạc mực máy in phòng kế toán</code>")
        return

    task_id = int(parts[0].replace('#', ''))
    new_content = parts[1]
    c = db.cursor()
    c.execute("SELECT message_id FROM tasks WHERE id=?", (task_id,))
    row = c.fetchone()
    if not row:
        bot.reply_to(message, f"❌ Không tìm thấy phiếu việc <b>#{task_id}</b>!")
        return

    msg_id = row[0]
    c.execute("UPDATE tasks SET content=? WHERE id=?", (new_content, task_id))
    db.commit()

    if msg_id:
        try:
            bot.edit_message_text(
                chat_id=message.chat.id,
                message_id=msg_id,
                text=build_task_text(task_id),
                reply_markup=build_task_keyboard(task_id)
            )
        except Exception:
            pass

    bot.reply_to(message, f"✏️ Đã cập nhật lại nội dung phiếu <b>#{task_id}</b> thành: <b>{new_content}</b>")

@bot.message_handler(commands=['danhsach', 'viec'])
def list_pending_tasks(message):
    c = db.cursor()
    c.execute("SELECT id, assignee, content, status, contacted, created_at FROM tasks WHERE status != 'Hoàn thành'")
    rows = c.fetchall()
    
    if not rows:
        bot.reply_to(message, "🎉 Tuyệt vời! Hiện tại không còn công việc nào tồn đọng.")
        return
        
    today_str = datetime.now(TIMEZONE).strftime("%d/%m/%Y")
    msg = "📊 <b>DANH SÁCH CÔNG VIỆC CHƯA HOÀN THÀNH:</b>\n\n"
    for r in rows:
        t_id, assignee, content, status, contacted, created_at = r
        lh = "Đã LH" if contacted == 1 else "Chưa LH"
        old_tag = " 🚨 <b>[TỒN HÔM TRƯỚC]</b>" if today_str not in str(created_at) else ""
        msg += f"• <b>#{t_id}</b> ({assignee}): {content}{old_tag}\n   └ <i>[{status} | {lh} | Giao: {created_at}]</i>\n"
        
    bot.reply_to(message, msg)

# --- NHẬN ẢNH: HỎI AI (/hoi) HOẶC NGHIỆM THU CÔNG VIỆC ---
@bot.message_handler(content_types=['photo'])
def handle_photo_message(message):
    caption = (message.caption or "").strip()

    if caption.lower().startswith('/hoi'):
        prompt = caption[4:].strip() or "Hãy chẩn đoán lỗi kỹ thuật trong hình ảnh này và hướng dẫn cách xử lý chi tiết."
        wait_msg = bot.reply_to(message, "🧠 <i>Đang xem ảnh và phân tích lỗi...</i>")
        try:
            img_bytes, mime_type = download_telegram_photo_bytes(message.photo)
            answer_html = ask_gemini_with_fallback(prompt, image_bytes=img_bytes, mime_type=mime_type)
            bot.edit_message_text(
                chat_id=message.chat.id,
                message_id=wait_msg.message_id,
                text=answer_html
            )
        except Exception as e:
            bot.edit_message_text(
                chat_id=message.chat.id,
                message_id=wait_msg.message_id,
                text=f"❌ Lỗi xử lý ảnh: <code>{e}</code>"
            )
        return

    task_id = resolve_task_for_evidence(message)
    if not task_id:
        return
    c = db.cursor()
    c.execute("UPDATE tasks SET has_photo=1 WHERE id=?", (task_id,))
    sender = f"@{message.from_user.username}" if message.from_user.username else message.from_user.first_name
    check_and_finalize_task(message.chat.id, task_id, sender)

@bot.message_handler(content_types=['location'])
def handle_completion_location(message):
    task_id = resolve_task_for_evidence(message)
    if not task_id:
        return
    lat = message.location.latitude
    lon = message.location.longitude
    maps_url = f"https://www.google.com/maps?q={lat},{lon}"
    
    c = db.cursor()
    c.execute("UPDATE tasks SET location_url=? WHERE id=?", (maps_url, task_id))
    sender = f"@{message.from_user.username}" if message.from_user.username else message.from_user.first_name
    check_and_finalize_task(message.chat.id, task_id, sender)

# --- 2. LỆNH BẢO HÀNH (/baohanh, /checkbh, /trabh, /xoabh) ---
@bot.message_handler(commands=['baohanh'])
def create_warranty(message):
    try:
        raw_text = message.text.replace('/baohanh', '', 1).strip()
        parts = [p.strip() for p in raw_text.split('/', 2)]
        
        if len(parts) < 3:
            bot.reply_to(
                message,
                "⚠️ Sai cú pháp bảo hành! Hãy nhập đủ 3 phần:\n"
                "<code>/baohanh Tên-SĐT khách / Tên thiết bị (SN) / Tình trạng lỗi</code>\n"
                "<i>Ví dụ:</i> <code>/baohanh Anh Minh 0905112233 / Laptop Dell 3510 / Không lên nguồn</code>"
            )
            return
            
        customer_info, device_info, issue_desc = parts[0], parts[1], parts[2]
        receiver = f"@{message.from_user.username}" if message.from_user.username else message.from_user.first_name
        now_str = datetime.now(TIMEZONE).strftime("%H:%M %d/%m/%Y")
        
        c = db.cursor()
        c.execute(
            "INSERT INTO warranties (customer_info, device_info, issue_desc, receiver, created_at, updated_at) VALUES (?, ?, ?, ?, ?, ?)",
            (customer_info, device_info, issue_desc, receiver, now_str, now_str)
        )
        bh_id = c.lastrowid
        db.commit()
        
        sent_msg = bot.send_message(
            message.chat.id,
            build_warranty_text(bh_id),
            reply_markup=build_warranty_keyboard(bh_id)
        )
        
        c.execute("UPDATE warranties SET message_id=? WHERE id=?", (sent_msg.message_id, bh_id))
        db.commit()
    except Exception as e:
        bot.reply_to(message, f"Có lỗi xảy ra: {e}")

@bot.message_handler(commands=['checkbh'])
def check_warranty(message):
    keyword = message.text.replace('/checkbh', '', 1).strip()
    c = db.cursor()
    
    if not keyword:
        c.execute("SELECT id, customer_info, device_info, status, created_at FROM warranties WHERE status != 'Đã trả khách'")
        rows = c.fetchall()
        if not rows:
            bot.reply_to(message, "🎉 Hiện không có máy bảo hành nào tồn đọng tại công ty.")
            return
        msg = "🛡 <b>DANH SÁCH MÁY BẢO HÀNH CHƯA TRẢ KHÁCH:</b>\n\n"
        for r in rows:
            msg += f"• <b>#BH-{r[0]}</b> | {r[1]} | {r[2]}\n   └ <i>[{r[3]}]</i> (Nhận: {r[4]})\n"
        bot.reply_to(message, msg)
    else:
        like_kw = f"%{keyword}%"
        c.execute(
            "SELECT id, customer_info, device_info, issue_desc, status, created_at FROM warranties WHERE customer_info LIKE ? OR device_info LIKE ? OR id LIKE ?",
            (like_kw, like_kw, like_kw)
        )
        rows = c.fetchall()
        if not rows:
            bot.reply_to(message, f"❌ Không tìm thấy lịch sử bảo hành nào khớp với: <b>{keyword}</b>")
            return
        msg = f"🔎 <b>KẾT QUẢ TRA CỨU BẢO HÀNH ('{keyword}'):</b>\n\n"
        for r in rows[-10:]:
            msg += f"• <b>#BH-{r[0]}</b> | {r[1]} | <b>{r[2]}</b>\n   └ Lỗi: {r[3]} — <b>[{r[4]}]</b> ({r[5]})\n"
        bot.reply_to(message, msg)

@bot.message_handler(commands=['trabh'])
def return_warranty_cmd(message):
    raw = message.text.replace('/trabh', '', 1).strip().upper().replace('#', '').replace('BH-', '')
    c = db.cursor()

    if not raw:
        c.execute("SELECT id, customer_info, device_info, updated_at FROM warranties WHERE status='Đã sửa xong'")
        rows = c.fetchall()
        if not rows:
            c.execute("SELECT id, customer_info, device_info, status FROM warranties WHERE status != 'Đã trả khách'")
            all_open = c.fetchall()
            if not all_open:
                bot.reply_to(message, "🎉 Hiện không có phiếu bảo hành nào chưa trả khách.")
                return
            msg = "📋 <b>CÁC PHIẾU BẢO HÀNH CHƯA TRẢ KHÁCH:</b>\n\n"
            for r in all_open:
                msg += f"• <b>#BH-{r[0]}</b> | {r[1]} | {r[2]} — <i>[{r[3]}]</i>\n"
            msg += "\n👉 <i>Gõ <code>/trabh mã_số</code> (VD: <code>/trabh 1</code>) để xác nhận đã trả khách.</i>"
            bot.reply_to(message, msg)
            return

        msg = "✅ <b>DANH SÁCH MÁY ĐÃ SỬA XONG CHỜ TRẢ KHÁCH:</b>\n\n"
        for r in rows:
            msg += f"• <b>#BH-{r[0]}</b> | {r[1]} | {r[2]} (Xong lúc: {r[3]})\n"
        msg += "\n👉 <i>Gõ <code>/trabh mã_số</code> (VD: <code>/trabh 1</code>) để xác nhận đã bàn giao cho khách.</i>"
        bot.reply_to(message, msg)
        return

    if not raw.isdigit():
        bot.reply_to(message, "⚠️ Mã phiếu bảo hành không hợp lệ! Ví dụ đúng: <code>/trabh 1</code>")
        return

    bh_id = int(raw)
    c.execute("SELECT customer_info, device_info, status, message_id FROM warranties WHERE id=?", (bh_id,))
    row = c.fetchone()
    if not row:
        bot.reply_to(message, f"❌ Không tìm thấy phiếu bảo hành <b>#BH-{bh_id}</b>!")
        return

    customer_info, device_info, status, msg_id = row
    if status == "Đã trả khách":
        bot.reply_to(message, f"ℹ️ Phiếu <b>#BH-{bh_id}</b> đã được xác nhận trả khách trước đó rồi.")
        return

    now_str = datetime.now(TIMEZONE).strftime("%H:%M %d/%m/%Y")
    sender = f"@{message.from_user.username}" if message.from_user.username else message.from_user.first_name
    c.execute("UPDATE warranties SET status='Đã trả khách', updated_at=? WHERE id=?", (now_str, bh_id))
    db.commit()

    if msg_id:
        try:
            bot.edit_message_text(
                chat_id=message.chat.id,
                message_id=msg_id,
                text=build_warranty_text(bh_id),
                reply_markup=None
            )
        except Exception:
            pass

    bot.reply_to(
        message,
        f"🤝 <b>ĐÃ TRẢ KHÁCH THÀNH CÔNG!</b>\n"
        f"Phiếu <b>#BH-{bh_id}</b> ({device_info} - Khách: <b>{customer_info}</b>) đã được <b>{sender}</b> bàn giao lúc {now_str}."
    )

@bot.message_handler(commands=['xoabh'])
def delete_warranty_cmd(message):
    raw = message.text.replace('/xoabh', '', 1).strip().upper().replace('#', '').replace('BH-', '')
    if not raw.isdigit():
        bot.reply_to(message, "⚠️ Nhập đúng cú pháp: <code>/xoabh mã_số</code> (VD: <code>/xoabh 1</code>)")
        return

    bh_id = int(raw)
    c = db.cursor()
    c.execute("SELECT message_id, device_info FROM warranties WHERE id=?", (bh_id,))
    row = c.fetchone()
    if not row:
        bot.reply_to(message, f"❌ Không tìm thấy phiếu bảo hành <b>#BH-{bh_id}</b>!")
        return

    msg_id, device_info = row
    c.execute("DELETE FROM warranties WHERE id=?", (bh_id,))
    db.commit()

    if msg_id:
        try:
            bot.delete_message(message.chat.id, msg_id)
        except Exception:
            pass

    bot.reply_to(message, f"🗑️ Đã xóa phiếu bảo hành <b>#BH-{bh_id}</b> (<i>{device_info}</i>) khỏi hệ thống.")

# --- 3. LỆNH KHO HÀNG & ĐỒNG BỘ GOOGLE SHEETS (/kho, /dongbokho) ---
@bot.message_handler(commands=['dongbokho'])
def force_sync_kho_cmd(message):
    wait_msg = bot.reply_to(message, "🔄 Đang đồng bộ dữ liệu kho từ Google Sheets...")
    ok = sync_inventory_from_sheets()
    if ok:
        df = load_inventory_df(force_sync=False)
        bot.edit_message_text(
            chat_id=message.chat.id,
            message_id=wait_msg.message_id,
            text=f"✅ <b>ĐỒNG BỘ KHO THÀNH CÔNG!</b>\nĐã cập nhật <b>{len(df)}</b> mã sản phẩm mới nhất từ Google Sheets QNC."
        )
    else:
        bot.edit_message_text(
            chat_id=message.chat.id,
            message_id=wait_msg.message_id,
            text="⚠️ Không kết nối được Google Sheets lúc này. Bot đang dùng dữ liệu kho dự phòng gần nhất."
        )

@bot.message_handler(commands=['kho'])
def check_inventory(message):
    raw = message.text.split(' ', 1)
    keyword = raw[1].strip().lower() if len(raw) > 1 else ""
    
    try:
        if not keyword:
            text, markup = build_inventory_menu(page=0, force_sync=True)
            bot.reply_to(message, text, reply_markup=markup)
            return

        df = load_inventory_df(force_sync=True)
        df['MaSP_str'] = df['MaSP'].str.lower()
        df['TenSP_str'] = df['TenSP'].str.lower()
        
        results = df[df['MaSP_str'].str.contains(keyword, na=False) | df['TenSP_str'].str.contains(keyword, na=False)]
        
        if results.empty:
            bot.reply_to(message, f"❌ Không tìm thấy sản phẩm khớp với: <b>{keyword}</b>\nGõ <code>/kho</code> để chọn từ danh sách mã.")
            return
            
        msg = f"📦 <b>KẾT QUẢ TÌM KHO ('{keyword}'):</b>\n━━━━━━━━━━━━━━━━━━━━\n"
        for _, row in results.head(10).iterrows():
            ton = row['TonKho']
            gia = f"{row['GiaBan']:,}".replace(",", ".")
            status_kho = f"🟢 <b>Còn hàng ({ton} {row['DonVi']})</b>" if ton > 0 else "🔴 <b>HẾT HÀNG</b>"
            ghi_chu = f" | <i>{row['GhiChu']}</i>" if pd.notna(row['GhiChu']) and str(row['GhiChu']).strip() != '' else ""
            
            msg += (
                f"🔹 <b>[{row['MaSP']}] {row['TenSP']}</b>\n"
                f"   • Kho: {status_kho}\n"
                f"   • Giá bán: <b>{gia} đ</b>{ghi_chu}\n\n"
            )
        bot.reply_to(message, msg)
    except Exception as e:
        bot.reply_to(message, f"⚠️ Lỗi đọc dữ liệu kho: <code>{e}</code>")

# --- 4. LỆNH TẠO BÁO GIÁ NHANH (/baogia) ---
@bot.message_handler(commands=['baogia'])
def create_quote(message):
    try:
        raw_text = message.text.replace('/baogia', '', 1).strip()
        parts = [p.strip() for p in raw_text.split('/', 1)]
        
        if len(parts) < 2:
            bot.reply_to(
                message,
                "⚠️ Sai cú pháp báo giá! Hãy nhập:\n"
                "<code>/baogia Tên khách / MãSP1:SốLượng, MãSP2:SốLượng</code>\n"
                "<i>Ví dụ:</i> <code>/baogia Anh Nam / CAMERA:2, SSD:1</code>"
            )
            return
            
        customer_name = parts[0]
        items_raw = [i.strip() for i in parts[1].split(',') if i.strip()]
        
        df = load_inventory_df(force_sync=True)
        df['MaSP_upper'] = df['MaSP'].str.upper()
        
        quote_lines = []
        stock_warnings = []
        total_amount = 0
        stt = 1
        
        for item in items_raw:
            if ':' in item:
                code, qty_str = item.split(':', 1)
                qty = int(qty_str.strip())
            else:
                code = item
                qty = 1
                
            code_upper = code.strip().upper()
            match = df[df['MaSP_upper'] == code_upper]
            
            if match.empty:
                stock_warnings.append(f"❓ Không tìm thấy mã <b>{code_upper}</b> trong kho.")
                continue
                
            row = match.iloc[0]
            ten_sp = row['TenSP']
            don_gia = row['GiaBan']
            ton_kho = row['TonKho']
            don_vi = row['DonVi']
            thanh_tien = don_gia * qty
            total_amount += thanh_tien
            
            gia_fmt = f"{don_gia:,}".replace(",", ".")
            tt_fmt = f"{thanh_tien:,}".replace(",", ".")
            
            quote_lines.append(
                f"{stt}. <b>{ten_sp}</b>\n"
                f"   SL: {qty} {don_vi} x {gia_fmt}đ = <b>{tt_fmt}đ</b>"
            )
            stt += 1
            
            if ton_kho < qty:
                stock_warnings.append(f"⚠️ <b>{code_upper}</b> khách cần {qty} nhưng kho chỉ còn <b>{ton_kho}</b>!")

        if not quote_lines:
            bot.reply_to(message, "❌ Không tạo được báo giá do không có mã sản phẩm hợp lệ.\n" + "\n".join(stock_warnings))
            return

        total_fmt = f"{total_amount:,}".replace(",", ".")
        now_date = datetime.now(TIMEZONE).strftime("%d/%m/%Y")
        
        reply_msg = ""
        if stock_warnings:
            reply_msg += "🚨 <b>CẢNH BÁO TỒN KHO NỘI BỘ:</b>\n" + "\n".join(stock_warnings) + "\n━━━━━━━━━━━━━━━━━━━━\n\n"
            
        reply_msg += (
            f"📄 <b>BẢNG BÁO GIÁ SẢN PHẨM / DỊCH VỤ</b>\n"
            f"📅 Ngày: {now_date}\n"
            f"👤 Kính gửi: <b>{customer_name}</b>\n"
            f"━━━━━━━━━━━━━━━━━━━━\n"
            + "\n".join(quote_lines) +
            f"\n━━━━━━━━━━━━━━━━━━━━\n"
            f"💰 <b>TỔNG CỘNG: {total_fmt} VNĐ</b>\n\n"
            f"<i>Trân trọng cảm ơn Quý khách đã tin tưởng sử dụng dịch vụ của Công ty QNC (Phường Nghĩa Lộ, tỉnh Quảng Ngãi)!</i>\n"
            f"📞 Hotline/Zalo hỗ trợ: 0904455609"
        )
        
        bot.reply_to(message, reply_msg)
    except Exception as e:
        bot.reply_to(message, f"⚠️ Lỗi tạo báo giá: {e}")

# --- CẬP NHẬT FILE EXCEL KHO THỦ CÔNG ---
@bot.message_handler(content_types=['document'])
def handle_excel_upload(message):
    if message.document.file_name == INVENTORY_FILE:
        try:
            file_info = bot.get_file(message.document.file_id)
            downloaded_file = bot.download_file(file_info.file_path)
            with open(INVENTORY_FILE, 'wb') as new_file:
                new_file.write(downloaded_file)
            bot.reply_to(message, f"✅ Đã lưu file <b>{INVENTORY_FILE}</b> dự phòng thành công!")
        except Exception as e:
            bot.reply_to(message, f"❌ Lỗi khi lưu file kho: {e}")

# ================= XỬ LÝ NÚT BẤM (CHẶN BẤM ĐÚP + DỌN TIN PHỤ) =================
@bot.callback_query_handler(func=lambda call: True)
def handle_callbacks(call):
    parts = call.data.split('_')
    module = parts[0]
    action = parts[1]
    user_click = f"@{call.from_user.username}" if call.from_user.username else call.from_user.first_name
    now_str = datetime.now(TIMEZONE).strftime("%H:%M %d/%m/%Y")

    # --- Xử lý nút Chọn mã Kho ---
    if module == "inv":
        if action == "page":
            page = int(parts[2])
            text, markup = build_inventory_menu(page=page, force_sync=False)
            bot.edit_message_text(
                chat_id=call.message.chat.id,
                message_id=call.message.message_id,
                text=text,
                reply_markup=markup
            )
            bot.answer_callback_query(call.id)
            return

        elif action == "view":
            idx = int(parts[2])
            page = int(parts[3])
            df = load_inventory_df(force_sync=False)
            df = df[df['MaSP'] != 'NO_CODE'].reset_index(drop=True)
            
            if idx >= len(df):
                bot.answer_callback_query(call.id, "Dữ liệu kho vừa thay đổi, vui lòng bấm /kho lại!")
                return
                
            row = df.iloc[idx]
            ton = row['TonKho']
            gia = f"{row['GiaBan']:,}".replace(",", ".")
            status_kho = f"🟢 <b>Còn hàng ({ton} {row['DonVi']})</b>" if ton > 0 else "🔴 <b>HẾT HÀNG</b>"
            ghi_chu = str(row['GhiChu']) if pd.notna(row['GhiChu']) and str(row['GhiChu']).strip() != '' else "Không có"

            detail_text = (
                f"📦 <b>CHI TIẾT SẢN PHẨM TRONG KHO</b>\n"
                f"━━━━━━━━━━━━━━━━━━━━\n"
                f"🏷 <b>Mã SP:</b> <code>{row['MaSP']}</code>\n"
                f"🖥 <b>Tên hàng:</b> {row['TenSP']}\n"
                f"📊 <b>Tình trạng:</b> {status_kho}\n"
                f"💰 <b>Giá bán lẻ:</b> <b>{gia} VNĐ</b>\n"
                f"📝 <b>Ghi chú / Vị trí:</b> {ghi_chu}\n"
                f"━━━━━━━━━━━━━━━━━━━━\n"
                f"<i>Lệnh báo giá nhanh:</i> <code>/baogia Tên khách / {row['MaSP']}:1</code>"
            )
            markup = InlineKeyboardMarkup()
            markup.add(InlineKeyboardButton("⬅️ Quay lại danh sách mã", callback_data=f"inv_page_{page}"))

            bot.edit_message_text(
                chat_id=call.message.chat.id,
                message_id=call.message.message_id,
                text=detail_text,
                reply_markup=markup
            )
            bot.answer_callback_query(call.id)
            return

    c = db.cursor()
    item_id = int(parts[2])

    # --- Xử lý nút Công việc (Chặn bấm đúp) ---
    if module == "task":
        c.execute("SELECT status, contacted FROM tasks WHERE id=?", (item_id,))
        row = c.fetchone()
        if not row:
            bot.answer_callback_query(call.id, "Không tìm thấy công việc này!")
            return
        cur_status, cur_contacted = row

        if cur_status == "Hoàn thành":
            bot.answer_callback_query(call.id, "Phiếu việc này đã hoàn thành rồi!")
            return

        if action == "accept":
            if cur_status != "Chờ nhận việc":
                bot.answer_callback_query(call.id, "Phiếu này đã được nhận việc rồi!")
                return
            c.execute("UPDATE tasks SET status='Đang xử lý' WHERE id=?", (item_id,))
            bot.answer_callback_query(call.id, "Bạn đã xác nhận nhận việc!")

        elif action == "contact":
            if cur_contacted == 1:
                bot.answer_callback_query(call.id, "Đã xác nhận liên hệ khách trước đó!")
                return
            c.execute("UPDATE tasks SET contacted=1 WHERE id=?", (item_id,))
            bot.answer_callback_query(call.id, "Đã cập nhật: Đã liên hệ khách!")

        elif action == "done":
            if cur_status == "Chờ ảnh & vị trí":
                bot.answer_callback_query(
                    call.id,
                    f"Đang chờ Ảnh & Vị trí GPS cho phiếu #{item_id}. Hãy gửi trực tiếp lên nhóm!",
                    show_alert=True
                )
                return

            c.execute("UPDATE tasks SET status='Chờ ảnh & vị trí' WHERE id=?", (item_id,))
            db.commit()
            bot.answer_callback_query(call.id, "Vui lòng gửi ảnh & vị trí GPS để hoàn tất!")
            sent = bot.send_message(
                call.message.chat.id,
                f"📸 <b>YÊU CẦU NGHIỆM THU PHIẾU #{item_id}:</b>\n"
                f"{user_click} vui lòng gửi lên nhóm:\n"
                f"1️⃣ <b>Ảnh chụp nghiệm thu</b> (kèm chú thích <code>#{item_id}</code>)\n"
                f"2️⃣ <b>Vị trí thực tế (Location)</b> để hoàn thành!"
            )
            add_temp_msg_id(item_id, sent.message_id)

        db.commit()
        try:
            bot.edit_message_text(
                chat_id=call.message.chat.id,
                message_id=call.message.message_id,
                text=build_task_text(item_id),
                reply_markup=build_task_keyboard(item_id)
            )
        except Exception:
            pass

    # --- Xử lý nút Bảo hành ---
    elif module == "bh":
        c.execute("SELECT customer_info, device_info, status FROM warranties WHERE id=?", (item_id,))
        row = c.fetchone()
        if not row:
            bot.answer_callback_query(call.id, "Không tìm thấy phiếu bảo hành này!")
            return
        customer_info, device_info, cur_status = row
        if cur_status == "Đã trả khách":
            bot.answer_callback_query(call.id, "Phiếu bảo hành này đã trả khách rồi!")
            return

        if action == "check":
            c.execute("UPDATE warranties SET status='Đang kiểm tra', updated_at=? WHERE id=?", (now_str, item_id))
            bot.answer_callback_query(call.id, "Đã chuyển sang: Đang kiểm tra")
        elif action == "hang":
            c.execute("UPDATE warranties SET status='Gửi hãng / Chờ linh kiện', updated_at=? WHERE id=?", (now_str, item_id))
            bot.answer_callback_query(call.id, "Đã chuyển sang: Gửi hãng / Chờ linh kiện")
        elif action == "fixed":
            c.execute("UPDATE warranties SET status='Đã sửa xong', updated_at=? WHERE id=?", (now_str, item_id))
            bot.answer_callback_query(call.id, "Đã cập nhật: Đã sửa xong!")
            bot.send_message(
                call.message.chat.id,
                f"🔔 <b>BÁO KHÁCH NHẬN MÁY:</b> Phiếu <b>#BH-{item_id}</b> ({device_info} - Khách: <b>{customer_info}</b>) đã được <b>{user_click}</b> xử lý xong. Sale/Kỹ thuật gọi báo khách đến nhận nhé!"
            )
        elif action == "returned":
            c.execute("UPDATE warranties SET status='Đã trả khách', updated_at=? WHERE id=?", (now_str, item_id))
            bot.answer_callback_query(call.id, "Hoàn tất trả máy cho khách!")
            bot.send_message(call.message.chat.id, f"🤝 Phiếu bảo hành <b>#BH-{item_id}</b> ({customer_info}) đã bàn giao trả khách thành công!")

        db.commit()
        try:
            bot.edit_message_text(
                chat_id=call.message.chat.id,
                message_id=call.message.message_id,
                text=build_warranty_text(item_id),
                reply_markup=build_warranty_keyboard(item_id)
            )
        except Exception:
            pass

# ================= TỰ ĐỘNG GIÁM SÁT BIẾN ĐỘNG KHO & NHẮC LỊCH 1 TIẾNG/LẦN =================
scheduler = BackgroundScheduler(timezone=TIMEZONE)

@scheduler.scheduled_job('interval', minutes=1, max_instances=1, coalesce=True)
def monitor_inventory_changes():
    global inventory_snapshot
    new_items = fetch_inventory_from_sheets()
    if not new_items:
        return

    new_map = build_snapshot_map(new_items)
    changes = []

    with snapshot_lock:
        if not inventory_snapshot:
            inventory_snapshot = new_map
            return
        old_map = inventory_snapshot

        for key, new_item in new_map.items():
            ma, ten = key
            if key not in old_map:
                gia_fmt = f"{new_item['GiaBan']:,}".replace(",", ".")
                changes.append(
                    f"🆕 <b>Thêm mới:</b> [{ma}] {ten}\n"
                    f"   └ Tồn: <b>{new_item['TonKho']} {new_item['DonVi']}</b> | Giá: <b>{gia_fmt} đ</b>"
                )
            else:
                old_item = old_map[key]
                old_qty, new_qty = old_item["TonKho"], new_item["TonKho"]
                old_price, new_price = old_item["GiaBan"], new_item["GiaBan"]

                if new_qty != old_qty:
                    diff = new_qty - old_qty
                    icon_qty = f"📥 <b>Nhập/Tăng (+{diff})</b>" if diff > 0 else f"📤 <b>Xuất/Giảm ({diff})</b>"
                    alert_str = ""
                    if new_qty == 0:
                        alert_str = " — 🔴 <b>HẾT HÀNG!</b>"
                    elif new_qty == 1 and old_qty > 1:
                        alert_str = " — ⚠️ <b>Sắp hết (còn 1)</b>"

                    changes.append(
                        f"{icon_qty}: [{ma}] {ten}\n"
                        f"   └ Tồn kho: <b>{old_qty} ➔ {new_qty} {new_item['DonVi']}</b>{alert_str}"
                    )

                if new_price != old_price:
                    old_p = f"{old_price:,}".replace(",", ".")
                    new_p = f"{new_price:,}".replace(",", ".")
                    changes.append(
                        f"💲 <b>Đổi giá bán:</b> [{ma}] {ten}\n"
                        f"   └ Giá: <b>{old_p} đ ➔ {new_p} đ</b>"
                    )

        for key, old_item in old_map.items():
            if key not in new_map:
                ma, ten = key
                changes.append(f"🗑️ <b>Đã xóa mã:</b> [{ma}] {ten}")

        if changes:
            inventory_snapshot = new_map
            try:
                pd.DataFrame(new_items).to_excel(INVENTORY_FILE, index=False)
            except Exception:
                pass

    if changes:
        now_str = datetime.now(TIMEZONE).strftime("%H:%M %d/%m/%Y")
        max_show = 20
        body = "\n".join(changes[:max_show])
        if len(changes) > max_show:
            body += f"\n<i>...và {len(changes) - max_show} biến động khác.</i>"

        msg = (
            f"🔔 <b>BIẾN ĐỘNG MẶT HÀNG TRONG KHO QNC</b>\n"
            f"🕒 <i>{now_str}</i>\n"
            f"━━━━━━━━━━━━━━━━━━━━\n"
            f"{body}"
        )
        try:
            bot.send_message(GROUP_CHAT_ID, msg)
        except Exception as e:
            print("Lỗi gửi thông báo biến động kho:", e)

@scheduler.scheduled_job('cron', day_of_week='mon-sat', hour=7, minute=0)
def morning_reminder():
    today_str = datetime.now(TIMEZONE).strftime("%d/%m/%Y")
    c = db.cursor()
    c.execute("SELECT id, assignee, content, status, created_at FROM tasks WHERE status != 'Hoàn thành'")
    rows = c.fetchall()

    yesterday_tasks = []
    for r in rows:
        t_id, assignee, content, status, created_at = r
        if today_str not in str(created_at):
            yesterday_tasks.append(f"• <b>#{t_id}</b> ({assignee}): {content} — <i>[{status} | Giao: {created_at}]</i>")

    msg = (
        "☀️ <b>CHÀO BUỔI SÁNG TEAM QNCOMPUTER!</b>\n"
        "Chúc anh chị em một ngày làm việc thật nhiều năng lượng, suôn sẻ và đạt nhiều kết quả tốt đẹp.\n\n"
        "⏰ <b>Khung giờ làm việc:</b> Sáng 07:15 – 11:30 | Chiều 13:15 – 17:00\n"
    )

    if yesterday_tasks:
        msg += (
            "\n🚨 <b>CÔNG VIỆC TỪ HÔM TRƯỚC CHƯA HOÀN THÀNH:</b>\n"
            + "\n".join(yesterday_tasks)
        )
    else:
        msg += "\n✅ Không có công việc tồn đọng từ hôm trước."

    send_and_replace_reminder("last_morning_msg_id", msg)

@scheduler.scheduled_job('cron', day_of_week='mon-sat', hour=8, minute=30)
def check_overdue_warranties():
    c = db.cursor()
    c.execute("SELECT id, customer_info, device_info, status, created_at, updated_at FROM warranties WHERE status != 'Đã trả khách'")
    rows = c.fetchall()
    if not rows:
        return

    now = datetime.now(TIMEZONE)
    alerts = []
    for r in rows:
        w_id, customer, device, status, created_str, updated_str = r
        try:
            created_dt = TIMEZONE.localize(datetime.strptime(created_str, "%H:%M %d/%m/%Y"))
            updated_dt = TIMEZONE.localize(datetime.strptime(updated_str, "%H:%M %d/%m/%Y"))
            
            if status == "Đã sửa xong" and (now - updated_dt).days >= 2:
                alerts.append(f"📞 <b>#BH-{w_id}</b> ({device} - {customer}): Đã sửa xong quá 2 ngày, <b>chưa trả khách!</b>")
            elif status != "Đã sửa xong" and (now - created_dt).days >= 3:
                alerts.append(f"⚠️ <b>#BH-{w_id}</b> ({device} - {customer}): Đã nhận quá 3 ngày (<i>{status}</i>), cần đẩy nhanh tiến độ!")
        except Exception:
            continue

    if alerts:
        send_and_replace_reminder("last_warranty_msg_id", "🛡 <b>NHẮC NHỞ PHIẾU BẢO HÀNH TỒN ĐỌNG:</b>\n\n" + "\n".join(alerts))

@scheduler.scheduled_job('cron', day_of_week='mon-sat', hour=13, minute=5)
def afternoon_reminder():
    msg = (
        "🌤 <b>SẮP ĐẾN GIỜ LÀM VIỆC BUỔI CHIỀU (13:15 – 17:00)!</b>\n"
        "Mọi người chuẩn bị vào ca đúng giờ và cập nhật tiến độ liên hệ khách hàng lên nhóm nhé!"
    )
    send_and_replace_reminder("last_afternoon_msg_id", msg)

@scheduler.scheduled_job('cron', day_of_week='mon-sat', hour='8-11,14-16', minute=0)
def check_overdue_tasks():
    c = db.cursor()
    c.execute("SELECT id, assignee, content, status, contacted, created_at FROM tasks WHERE status != 'Hoàn thành'")
    rows = c.fetchall()
    if not rows:
        old_msg_id = get_state("last_task_remind_msg_id")
        if old_msg_id and old_msg_id.isdigit():
            try:
                bot.delete_message(GROUP_CHAT_ID, int(old_msg_id))
            except Exception:
                pass
            set_state("last_task_remind_msg_id", "")
        return
        
    today_str = datetime.now(TIMEZONE).strftime("%d/%m/%Y")
    alert_lines = []
    for r in rows:
        t_id, assignee, content, status, contacted, created_at = r
        overdue_tag = " [TỒN HÔM TRƯỚC]" if today_str not in str(created_at) else ""
        if status == "Chờ nhận việc":
            alert_lines.append(f"⚠️ <b>#{t_id}</b>{overdue_tag} ({content}): {assignee} <b>chưa bấm Nhận việc</b>")
        elif status == "Chờ ảnh & vị trí":
            alert_lines.append(f"📸 <b>#{t_id}</b>{overdue_tag} ({content}): {assignee} <b>chưa gửi đủ Ảnh & GPS</b>")
        elif contacted == 0:
            alert_lines.append(f"📞 <b>#{t_id}</b>{overdue_tag} ({content}): {assignee} <b>chưa xác nhận LH khách</b>")
            
    if alert_lines:
        now_hm = datetime.now(TIMEZONE).strftime("%H:%M")
        msg = f"⏰ <b>NHẮC TIẾN ĐỘ CÔNG VIỆC ({now_hm}):</b>\n\n" + "\n".join(alert_lines)
        send_and_replace_reminder("last_task_remind_msg_id", msg)

@scheduler.scheduled_job('cron', day_of_week='mon-sat', hour=17, minute=0)
def end_of_day_report():
    c = db.cursor()
    c.execute("SELECT COUNT(*) FROM tasks WHERE status != 'Hoàn thành'")
    pending_tasks = c.fetchone()[0]
    
    c.execute("SELECT COUNT(*) FROM warranties WHERE status != 'Đã trả khách'")
    pending_bh = c.fetchone()[0]
    
    msg = (
        f"🌇 <b>TỔNG KẾT CUỐI NGÀY (17:00):</b>\n"
        f"• Việc tồn đọng: <b>{pending_tasks}</b> (gõ <code>/viec</code> để xem)\n"
        f"• Máy bảo hành chưa trả: <b>{pending_bh}</b> (gõ <code>/checkbh</code> để xem)\n"
        f"Anh em kiểm tra và bàn giao lại trước khi nghỉ nhé!"
    )
    send_and_replace_reminder("last_eod_msg_id", msg)

scheduler.start()

# ================= WEB GIẢ LẬP GIỮ RENDER 24/24 =================
class KeepAliveHandler(BaseHTTPRequestHandler):
    def do_GET(self):
        self.send_response(200)
        self.end_headers()
        self.wfile.write(b'OK')
    def do_HEAD(self):
        self.send_response(200)
        self.end_headers()

def keep_alive():
    HTTPServer(('0.0.0.0', int(os.environ.get('PORT', 8080))), KeepAliveHandler).serve_forever()

threading.Thread(target=keep_alive, daemon=True).start()

print("Bot điều hành công ty QNC (AI Fallback chống nghẽn + Nhắc 1 tiếng/lần + Tự xóa tin nhắc cũ) đang chạy...")
bot.infinity_polling()
