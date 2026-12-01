import os
import time
import threading
import sqlite3
from datetime import datetime
import pytz
import requests
import pandas as pd
from flask import Flask
import telebot
from telebot import types
from apscheduler.schedulers.background import BackgroundScheduler

# ==============================================================================
# 1. CẤU HÌNH HỆ THỐNG QNC (ĐIỀN THÔNG TIN CỦA BẠN VÀO ĐÂY HOẶC BIẾN MÔI TRƯỜNG RENDER)
# ==============================================================================
BOT_TOKEN = os.environ.get("BOT_TOKEN", "9016484143:AAGNjZRss_6V4yK1J6ah4Q99Fsya4X5Qe1U")
GAS_URL = os.environ.get("GAS_URL", "https://script.google.com/macros/s/AKfycbwkZNPSiOJsEGjhcRR2i7P2e5u0CzXSrk7-9U9zXaKEsU7ajVgF8a2EmtoMkf66BVex/exec")
GROUP_CHAT_ID = os.environ.get("GROUP_CHAT_ID", "")  # VD: "-1001929860295" (để gửi nhắc giờ làm việc)

TZ = pytz.timezone("Asia/Ho_Chi_Minh")
DB_FILE = "qnc_bot.db"
LOCAL_EXCEL_FILES = ["kho_hang.xlsx", "danh sách.xlsx"]

bot = telebot.TeleBot(BOT_TOKEN, parse_mode="HTML")

# ==============================================================================
# 2. WEB SERVER GIỮ KẾT NỐI 24/7 TRÊN RENDER (TRÁNH LỖI 501/503 UPTIMEROBOT)
# ==============================================================================
app = Flask(__name__)

@app.route("/", methods=["GET", "HEAD"])
def health_check():
    return "QNC Telegram Bot is running 24/7!", 200

def run_web_server():
    port = int(os.environ.get("PORT", 10000))
    app.run(host="0.0.0.0", port=port)

# ==============================================================================
# 3. CƠ SỞ DỮ LIỆU SQLITE (CÔNG VIỆC & BẢO HÀNH)
# ==============================================================================
def init_db():
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("""
        CREATE TABLE IF NOT EXISTS tasks (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            assignee TEXT,
            content TEXT,
            deadline TEXT,
            status TEXT DEFAULT 'Chờ nhận',
            customer_status TEXT DEFAULT 'Chưa liên hệ',
            created_by TEXT,
            created_at TEXT,
            photo_id TEXT,
            gps_location TEXT
        )
    """)
    c.execute("""
        CREATE TABLE IF NOT EXISTS warranties (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            customer_name TEXT,
            phone TEXT,
            product_name TEXT,
            serial_no TEXT,
            months INTEGER,
            start_date TEXT,
            note TEXT
        )
    """)
    conn.commit()
    conn.close()

init_db()

# ==============================================================================
# 4. ĐỒNG BỘ DỮ LIỆU KHO TỪ GOOGLE SHEETS (CLOUD) -> EXCEL CỤC BỘ
# ==============================================================================
def lay_du_lieu_kho():
    """Đọc dữ liệu kho mới nhất từ Google Apps Script; tự lưu dự phòng ra file Excel."""
    if GAS_URL and GAS_URL.startswith("https://script.google.com/"):
        try:
            res = requests.get(f"{GAS_URL}?action=getKho&t={int(time.time())}", timeout=12)
            data = res.json()
            if data.get("status") == "ok" and isinstance(data.get("inventory"), list) and len(data["inventory"]) > 0:
                df = pd.DataFrame(data["inventory"])
                for col in ["MaSP", "TenSP", "TonKho", "GiaBan", "DonVi", "GhiChu"]:
                    if col not in df.columns:
                        df[col] = ""
                df["MaSP"] = df["MaSP"].fillna("").astype(str).str.strip().str.upper()
                df["TenSP"] = df["TenSP"].fillna("").astype(str).str.strip()
                df["TonKho"] = pd.to_numeric(df["TonKho"], errors="coerce").fillna(0).astype(int)
                df["GiaBan"] = pd.to_numeric(df["GiaBan"], errors="coerce").fillna(0).astype(int)
                df["DonVi"] = df["DonVi"].fillna("Cái").astype(str).str.strip()
                df["GhiChu"] = df["GhiChu"].fillna("").astype(str).str.strip()
                df = df[(df["MaSP"] != "") | (df["TenSP"] != "")]

                # Ghi đồng bộ ra cả kho_hang.xlsx và danh sách.xlsx
                for fname in LOCAL_EXCEL_FILES:
                    try:
                        df.to_excel(fname, index=False)
                    except Exception:
                        pass
                return df
        except Exception as e:
            print(f"[WARN] Không lấy được dữ liệu từ Google Sheets, dùng file cục bộ: {e}")

    # Dự phòng đọc từ file Excel cục bộ nếu chưa gắn GAS_URL hoặc mất kết nối
    for fname in LOCAL_EXCEL_FILES:
        if os.path.exists(fname):
            df = pd.read_excel(fname)
            df.columns = [str(c).strip() for c in df.columns]
            for col in ["MaSP", "TenSP", "TonKho", "GiaBan", "DonVi", "GhiChu"]:
                if col not in df.columns:
                    df[col] = ""
            df["MaSP"] = df["MaSP"].fillna("").astype(str).str.strip().str.upper()
            df["TenSP"] = df["TenSP"].fillna("").astype(str).str.strip()
            df["TonKho"] = pd.to_numeric(df["TonKho"], errors="coerce").fillna(0).astype(int)
            df["GiaBan"] = pd.to_numeric(df["GiaBan"], errors="coerce").fillna(0).astype(int)
            df["DonVi"] = df["DonVi"].fillna("Cái").astype(str).str.strip()
            df["GhiChu"] = df["GhiChu"].fillna("").astype(str).str.strip()
            df = df[(df["MaSP"] != "") | (df["TenSP"] != "")]
            return df

    return pd.DataFrame(columns=["MaSP", "TenSP", "TonKho", "GiaBan", "DonVi", "GhiChu"])

# ==============================================================================
# 5. LỆNH /HELP & THÔNG TIN CÔNG TY QNC
# ==============================================================================
@bot.message_handler(commands=["start", "help"])
def cmd_help(message):
    text = (
        "🏢 <b>CÔNG TY TNHH MTV CÔNG NGHỆ QNC</b>\n"
        "📍 Phường Nghĩa Lộ, tỉnh Quảng Ngãi • Tel/Zalo: 0904455609\n"
        "━━━━━━━━━━━━━━━━━━━━\n"
        "📦 <b>QUẢN LÝ KHO (ĐỒNG BỘ GOOGLE SHEETS):</b>\n"
        "• <code>/kho</code> — Chọn nhóm MaSP để xem tồn kho & giá bán\n"
        "• <code>/kho [từ khóa]</code> — Tìm nhanh (VD: <code>/kho dahua</code>, <code>/kho ssd</code>)\n"
        "• <code>/dongbokho</code> — Ép đồng bộ ngay từ Google Sheets\n\n"
        "📋 <b>GIAO VIỆC & KỸ THUẬT:</b>\n"
        "• <code>/giaoviec Người nhận / Nội dung / Hạn chót</code>\n"
        "• <code>/viec</code> — Xem danh sách công việc đang xử lý\n"
        "• <code>/hoanthanh [ID]</code> — Hoàn thành việc (bắt buộc gửi Ảnh + Vị trí GPS)\n\n"
        "🛡️ <b>BẢO HÀNH & BÁO GIÁ:</b>\n"
        "• <code>/baohanh Tên khách / SĐT / Thiết bị / Serial / Số tháng</code>\n"
        "• <code>/trabh [SĐT hoặc Serial]</code> — Tra cứu bảo hành\n"
        "• <code>/baogia [Tên thiết bị]</code> — Tạo báo giá nhanh cho khách"
    )
    bot.reply_to(message, text)

# ==============================================================================
# 6. LỆNH /KHO & /DONGBOKHO (TỰ ĐỘNG LIỆT KÊ MASP + ĐỌC GOOGLE SHEETS)
# ==============================================================================
@bot.message_handler(commands=["dongbokho"])
def cmd_sync_kho(message):
    msg = bot.reply_to(message, "🔄 Đang đồng bộ dữ liệu kho từ Google Sheets QNC...")
    df = lay_du_lieu_kho()
    bot.edit_message_text(
        f"✅ <b>Đồng bộ kho thành công!</b>\nTổng cộng: <b>{len(df)}</b> mặt hàng ({df['MaSP'].nunique()} nhóm MaSP).",
        chat_id=message.chat.id,
        message_id=msg.message_id
    )

@bot.message_handler(commands=["kho"])
def cmd_kho(message):
    df = lay_du_lieu_kho()
    if df.empty:
        bot.reply_to(message, "⚠️ Chưa có dữ liệu kho hàng. Hãy kiểm tra lại kết nối Google Sheets hoặc file kho_hang.xlsx!")
        return

    parts = message.text.split(maxsplit=1)
    # Nếu người dùng gõ từ khóa tìm kiếm: /kho ssd hoặc /kho CAMERA
    if len(parts) > 1 and parts[1].strip():
        kw = parts[1].strip().upper()
        matched = df[
            df["MaSP"].str.contains(kw, case=False, na=False) |
            df["TenSP"].str.contains(kw, case=False, na=False)
        ]
        if matched.empty:
            bot.reply_to(message, f"❌ Không tìm thấy linh kiện nào khớp với: <b>{parts[1].strip()}</b>")
            return
        send_kho_list(message.chat.id, f"🔍 Kết quả tìm kiếm: {parts[1].strip()}", matched)
        return

    # Nếu chỉ gõ /kho -> hiển thị danh sách nút bấm chọn MaSP tự động
    masp_list = sorted([m for m in df["MaSP"].unique() if m])
    markup = types.InlineKeyboardMarkup(row_width=3)
    buttons = []
    for m in masp_list:
        count_m = len(df[df["MaSP"] == m])
        buttons.append(types.InlineKeyboardButton(text=f"{m} ({count_m})", callback_data=f"KHO_GRP|{m}"))
    markup.add(*buttons)
    markup.add(types.InlineKeyboardButton(text="⚠️ Xem hàng sắp hết (Tồn ≤ 1)", callback_data="KHO_LOW"))

    bot.reply_to(
        message,
        f"📦 <b>KHO HÀNG QNC (CẬP NHẬT REAL-TIME)</b>\nTổng: <b>{len(df)}</b> mã hàng. Chọn nhóm <b>MaSP</b> bên dưới:",
        reply_markup=markup
    )

@bot.callback_query_handler(func=lambda call: call.data.startswith("KHO_"))
def callback_kho_group(call):
    df = lay_du_lieu_kho()
    if call.data == "KHO_LOW":
        sub = df[df["TonKho"] <= 1]
        bot.answer_callback_query(call.id, "Đang tải hàng sắp hết...")
        send_kho_list(call.message.chat.id, "⚠️ DANH SÁCH HÀNG TỒN THẤP (≤ 1)", sub)
        return

    masp = call.data.split("|", 1)[1]
    sub = df[df["MaSP"] == masp]
    bot.answer_callback_query(call.id, f"Nhóm {masp}")
    send_kho_list(call.message.chat.id, f"📦 NHÓM HÀNG: {masp}", sub)

def send_kho_list(chat_id, title, sub_df):
    if sub_df.empty:
        bot.send_message(chat_id, f"{title}: Không có mặt hàng nào.")
        return

    lines = [f"<b>{title}</b>", "━━━━━━━━━━━━━━━━━━━━"]
    for idx, row in enumerate(sub_df.itertuples(), 1):
        gia_str = f"{int(row.GiaBan):,}".replace(",", ".")
        status_icon = "🟢" if row.TonKho > 1 else ("🟡" if row.TonKho == 1 else "🔴")
        note_str = f" | 📝 <i>{row.GhiChu}</i>" if row.GhiChu and str(row.GhiChu) != "0" else ""
        lines.append(
            f"{idx}. <b>[{row.MaSP}] {row.TenSP}</b>\n"
            f"   {status_icon} Tồn: <b>{row.TonKho} {row.DonVi}</b> | 💰 Giá: <b>{gia_str}đ</b>{note_str}"
        )

    # Chia nhỏ tin nhắn nếu danh sách dài quá 3800 ký tự
    msg_chunk = ""
    for line in lines:
        if len(msg_chunk) + len(line) + 2 > 3800:
            bot.send_message(chat_id, msg_chunk)
            msg_chunk = line + "\n"
        else:
            msg_chunk += line + "\n"
    if msg_chunk:
        bot.send_message(chat_id, msg_chunk)

# ==============================================================================
# 7. NHẬN FILE EXCEL TẢI LÊN TELEGRAM (TÙY CHỌN DỰ PHÒNG)
# ==============================================================================
@bot.message_handler(content_types=["document"])
def handle_excel_upload(message):
    fname = message.document.file_name or ""
    if fname in LOCAL_EXCEL_FILES:
        file_info = bot.get_file(message.document.file_id)
        downloaded = bot.download_file(file_info.file_path)
        for target in LOCAL_EXCEL_FILES:
            with open(target, "wb") as f:
                f.write(downloaded)
        bot.reply_to(message, f"✅ Đã cập nhật file <b>{fname}</b> cục bộ thành công!")

# ==============================================================================
# 8. LỆNH BÁO GIÁ NHANH /BAOGIA
# ==============================================================================
@bot.message_handler(commands=["baogia"])
def cmd_baogia(message):
    parts = message.text.split(maxsplit=1)
    if len(parts) < 2:
        bot.reply_to(message, "💡 Cú pháp: <code>/baogia [tên sản phẩm hoặc MaSP]</code>")
        return
    kw = parts[1].strip()
    df = lay_du_lieu_kho()
    matched = df[
        df["MaSP"].str.contains(kw, case=False, na=False) |
        df["TenSP"].str.contains(kw, case=False, na=False)
    ]
    if matched.empty:
        bot.reply_to(message, f"❌ Không tìm thấy sản phẩm <b>{kw}</b> trong kho.")
        return

    lines = [
        "🏢 <b>BÁO GIÁ — CÔNG TY TNHH MTV CÔNG NGHỆ QNC</b>",
        "📍 Phường Nghĩa Lộ, tỉnh Quảng Ngãi • Tel/Zalo: 0904455609",
        "💳 VietinBank CN Quảng Ngãi: <code>110002954797</code>",
        "━━━━━━━━━━━━━━━━━━━━"
    ]
    for i, r in enumerate(matched.itertuples(), 1):
        gia = f"{int(r.GiaBan):,}".replace(",", ".")
        lines.append(f"{i}. <b>{r.TenSP}</b> ({r.DonVi}): <b>{gia} VNĐ</b>")
    bot.reply_to(message, "\n".join(lines))

# ==============================================================================
# 9. GIAO VIỆC (/GIAOVIEC), THEO DÕI (/VIEC) & HOÀN THÀNH (ẢNH + GPS)
# ==============================================================================
pending_completions = {}  # user_id -> {"task_id": int, "photo_id": str, "gps": str}

@bot.message_handler(commands=["giaoviec"])
def cmd_giaoviec(message):
    raw = message.text.replace("/giaoviec", "", 1).strip()
    parts = [p.strip() for p in raw.split("/")]
    if len(parts) < 2:
        bot.reply_to(message, "💡 Cú pháp: <code>/giaoviec Người nhận / Nội dung công việc / Hạn chót</code>")
        return
    assignee = parts[0]
    content = parts[1]
    deadline = parts[2] if len(parts) >= 3 else "Trong ngày"
    creator = message.from_user.full_name
    now_str = datetime.now(TZ).strftime("%d/%m/%Y %H:%M")

    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute(
        "INSERT INTO tasks (assignee, content, deadline, created_by, created_at) VALUES (?, ?, ?, ?, ?)",
        (assignee, content, deadline, creator, now_str)
    )
    task_id = c.lastrowid
    conn.commit()
    conn.close()

    markup = types.InlineKeyboardMarkup()
    markup.add(
        types.InlineKeyboardButton("✅ Nhận việc", callback_data=f"TASK_ACCEPT|{task_id}"),
        types.InlineKeyboardButton("📞 Đã liên hệ KH", callback_data=f"TASK_CONTACT|{task_id}")
    )
    bot.reply_to(
        message,
        f"📌 <b>PHIẾU GIAO VIỆC #{task_id}</b>\n"
        f"👤 Người nhận: <b>{assignee}</b>\n"
        f"📝 Nội dung: {content}\n"
        f"⏰ Hạn: <b>{deadline}</b>\n"
        f"🧑‍💼 Giao bởi: {creator}",
        reply_markup=markup
    )

@bot.callback_query_handler(func=lambda call: call.data.startswith("TASK_"))
def callback_task_action(call):
    action, tid = call.data.split("|", 1)
    user_name = call.from_user.full_name
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    if action == "TASK_ACCEPT":
        c.execute("UPDATE tasks SET status = ? WHERE id = ?", (f"Đã nhận ({user_name})", tid))
        conn.commit()
        bot.answer_callback_query(call.id, "Đã xác nhận nhận việc!")
        bot.send_message(call.message.chat.id, f"✅ <b>{user_name}</b> đã nhận việc <b>#{tid}</b>.")
    elif action == "TASK_CONTACT":
        c.execute("UPDATE tasks SET customer_status = ? WHERE id = ?", (f"Đã liên hệ ({user_name})", tid))
        conn.commit()
        bot.answer_callback_query(call.id, "Đã cập nhật trạng thái liên hệ KH!")
        bot.send_message(call.message.chat.id, f"📞 <b>{user_name}</b> đã liên hệ khách hàng cho việc <b>#{tid}</b>.")
    conn.close()

@bot.message_handler(commands=["viec"])
def cmd_list_tasks(message):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("SELECT id, assignee, content, deadline, status, customer_status FROM tasks WHERE status NOT LIKE 'Hoàn thành%' ORDER BY id DESC LIMIT 20")
    rows = c.fetchall()
    conn.close()
    if not rows:
        bot.reply_to(message, "🎉 Hiện không còn công việc tồn đọng nào!")
        return
    lines = ["📋 <b>DANH SÁCH CÔNG VIỆC ĐANG XỬ LÝ:</b>", "━━━━━━━━━━━━━━━━━━━━"]
    for r in rows:
        lines.append(f"• <b>#{r[0]}</b> [{r[1]}] {r[2]} (Hạn: {r[3]})\n  Trạng thái: <i>{r[4]}</i> | KH: <i>{r[5]}</i>")
    bot.reply_to(message, "\n".join(lines))

@bot.message_handler(commands=["hoanthanh"])
def cmd_complete_task(message):
    parts = message.text.split()
    if len(parts) < 2 or not parts[1].isdigit():
        bot.reply_to(message, "💡 Cú pháp: <code>/hoanthanh [Mã số việc]</code> (VD: <code>/hoanthanh 1</code>)")
        return
    tid = int(parts[1])
    pending_completions[message.from_user.id] = {"task_id": tid, "photo_id": None, "gps": None}
    bot.reply_to(
        message,
        f"📸 Để hoàn thành việc <b>#{tid}</b>, vui lòng gửi lần lượt:\n"
        f"1️⃣ <b>Ảnh nghiệm thu thực tế</b>\n"
        f"2️⃣ <b>Vị trí GPS hiện tại</b> (bấm nút kẹp ghim 📎 $\rightarrow$ Vị trí / Location)"
    )

@bot.message_handler(content_types=["photo"])
def handle_completion_photo(message):
    uid = message.from_user.id
    if uid in pending_completions:
        pending_completions[uid]["photo_id"] = message.photo[-1].file_id
        check_and_finalize_task(message)

@bot.message_handler(content_types=["location"])
def handle_completion_location(message):
    uid = message.from_user.id
    if uid in pending_completions:
        lat = message.location.latitude
        lon = message.location.longitude
        pending_completions[uid]["gps"] = f"{lat},{lon}"
        check_and_finalize_task(message)

def check_and_finalize_task(message):
    uid = message.from_user.id
    info = pending_completions.get(uid)
    if not info:
        return
    if not info["photo_id"]:
        bot.reply_to(message, "✅ Đã nhận vị trí GPS. Vui lòng gửi thêm <b>Ảnh nghiệm thu</b>!")
        return
    if not info["gps"]:
        bot.reply_to(message, "✅ Đã nhận Ảnh nghiệm thu. Vui lòng gửi thêm <b>Vị trí GPS</b>!")
        return

    tid = info["task_id"]
    user_name = message.from_user.full_name
    now_str = datetime.now(TZ).strftime("%d/%m/%Y %H:%M")

    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute(
        "UPDATE tasks SET status = ?, photo_id = ?, gps_location = ? WHERE id = ?",
        (f"Hoàn thành ({user_name} - {now_str})", info["photo_id"], info["gps"], tid)
    )
    conn.commit()
    conn.close()
    del pending_completions[uid]

    bot.reply_to(
        message,
        f"🎉 <b>ĐÃ HOÀN THÀNH CÔNG VIỆC #{tid}!</b>\n"
        f"👤 Kỹ thuật: <b>{user_name}</b>\n"
        f"⏰ Thời gian: {now_str}\n"
        f"📍 GPS: https://maps.google.com/?q={info['gps']}"
    )

# ==============================================================================
# 10. QUẢN LÝ BẢO HÀNH (/BAOHANH & /TRABH)
# ==============================================================================
@bot.message_handler(commands=["baohanh"])
def cmd_add_warranty(message):
    raw = message.text.replace("/baohanh", "", 1).strip()
    parts = [p.strip() for p in raw.split("/")]
    if len(parts) < 5:
        bot.reply_to(message, "💡 Cú pháp: <code>/baohanh Tên khách / SĐT / Tên thiết bị / Serial / Số tháng</code>")
        return
    cust, phone, prod, serial, months_str = parts[:5]
    months = int(months_str) if months_str.isdigit() else 12
    start_date = datetime.now(TZ).strftime("%d/%m/%Y")

    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute(
        "INSERT INTO warranties (customer_name, phone, product_name, serial_no, months, start_date) VALUES (?, ?, ?, ?, ?, ?)",
        (cust, phone, prod, serial, months, start_date)
    )
    conn.commit()
    conn.close()
    bot.reply_to(message, f"🛡️ Đã lưu bảo hành cho <b>{cust}</b> ({phone}) — {prod} (SN: <code>{serial}</code>, {months} tháng từ {start_date}).")

@bot.message_handler(commands=["trabh"])
def cmd_search_warranty(message):
    parts = message.text.split(maxsplit=1)
    if len(parts) < 2:
        bot.reply_to(message, "💡 Cú pháp: <code>/trabh [SĐT hoặc Serial]</code>")
        return
    kw = f"%{parts[1].strip()}%"
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("SELECT customer_name, phone, product_name, serial_no, months, start_date FROM warranties WHERE phone LIKE ? OR serial_no LIKE ?", (kw, kw))
    rows = c.fetchall()
    conn.close()
    if not rows:
        bot.reply_to(message, "❌ Không tìm thấy thông tin bảo hành.")
        return
    lines = ["🛡️ <b>KẾT QUẢ TRA CỨU BẢO HÀNH QNC:</b>"]
    for r in rows:
        lines.append(f"• KH: <b>{r[0]}</b> ({r[1]}) | SP: {r[2]} | SN: <code>{r[3]}</code> | BH: {r[4]}T từ {r[5]}")
    bot.reply_to(message, "\n".join(lines))

# ==============================================================================
# 11. LỊCH NHẮC GIỜ LÀM VIỆC TỰ ĐỘNG QNC
# ==============================================================================
def send_group_reminder(text):
    if GROUP_CHAT_ID:
        try:
            bot.send_message(GROUP_CHAT_ID, text)
        except Exception as e:
            print("Lỗi gửi nhắc giờ:", e)

scheduler = BackgroundScheduler(timezone=TZ)
scheduler.add_job(send_group_reminder, "cron", hour=7, minute=0, args=["☀️ Chào buổi sáng tập thể QNC! Chúc cả nhà một ngày làm việc năng lượng và hiệu quả!"])
scheduler.add_job(send_group_reminder, "cron", hour=7, minute=15, args=["⏰ 07:15 — Bắt đầu ca làm việc buổi sáng (07:15 - 11:30). Anh em kiểm tra lịch công việc nhé!"])
scheduler.add_job(send_group_reminder, "cron", hour=11, minute=30, args=["🍱 11:30 — Hết ca sáng. Mời anh em nghỉ trưa!"])
scheduler.add_job(send_group_reminder, "cron", hour=13, minute=15, args=["⏰ 13:15 — Bắt đầu ca làm việc buổi chiều (13:15 - 17:00)."])
scheduler.add_job(send_group_reminder, "cron", hour=17, minute=0, args=["🏁 17:00 — Hết giờ làm việc chiều. Anh em nhớ báo cáo tiến độ công việc trong ngày!"])
scheduler.start()

# ==============================================================================
# 12. KHỞI CHẠY SONG SONG WEB SERVER & TELEGRAM BOT POLLING
# ==============================================================================
if __name__ == "__main__":
    # Đồng bộ dữ liệu kho từ Google Sheets ngay khi khởi động
    lay_du_lieu_kho()
    threading.Thread(target=run_web_server, daemon=True).start()
    print("🚀 QNC Bot đang chạy & đồng bộ với Google Sheets...")
    bot.infinity_polling(timeout=30, long_polling_timeout=25)
