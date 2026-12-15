import streamlit as st
from docx import Document
import pdfplumber
import pandas as pd
from PIL import Image
from google import genai
from google.genai import types
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload
from datetime import datetime, timedelta
from gtts import gTTS
import requests
import io
import os
import re
import time

st.set_page_config(page_title="Trợ Lý Tra Cứu & Nhắc Việc", page_icon="📅", layout="wide")

DAY_ALIASES = {
    "Thứ 2": ["Thứ 2", "Thứ Hai", "thứ 2", "thứ hai", "T2"],
    "Thứ 3": ["Thứ 3", "Thứ Ba", "thứ 3", "thứ ba", "T3"],
    "Thứ 4": ["Thứ 4", "Thứ Tư", "thứ 4", "thứ tư", "T4"],
    "Thứ 5": ["Thứ 5", "Thứ Năm", "thứ 5", "thứ năm", "T5"],
    "Thứ 6": ["Thứ 6", "Thứ Sáu", "thứ 6", "thứ sáu", "T6"],
    "Thứ 7": ["Thứ 7", "Thứ Bảy", "thứ 7", "thứ bảy", "T7"],
}

def normalize_day_label(col_name):
    for standard_day, aliases in DAY_ALIASES.items():
        if any(a.lower() == col_name.strip().lower() for a in aliases):
            return standard_day
    return col_name.strip()

# ================= 1. KẾT NỐI GOOGLE DRIVE =================
def get_drive_service():
    scopes = ['https://www.googleapis.com/auth/drive.readonly']
    try:
        if "gcp_service_account" in st.secrets:
            creds = service_account.Credentials.from_service_account_info(
                st.secrets["gcp_service_account"], scopes=scopes
            )
            return build('drive', 'v3', credentials=creds)
    except Exception:
        pass
        
    if os.path.exists("credentials.json"):
        creds = service_account.Credentials.from_service_account_file(
            "credentials.json", scopes=scopes
        )
        return build('drive', 'v3', credentials=creds)
    return None

def fetch_files_from_drive(folder_id):
    service = get_drive_service()
    if not service or not folder_id:
        return []
    
    query = f"'{folder_id}' in parents and trashed = false"
    results = service.files().list(
        q=query,
        fields="files(id, name, mimeType, modifiedTime)"
    ).execute()
    items = results.get('files', [])
    
    downloaded_files = []
    for item in items:
        file_id = item['id']
        file_name = item['name']
        mime_type = item['mimeType']
        
        if mime_type == 'application/vnd.google-apps.folder':
            continue
            
        if mime_type == 'application/vnd.google-apps.document':
            request = service.files().export_media(
                fileId=file_id,
                mimeType='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
            )
            file_name = file_name if file_name.endswith(".docx") else f"{file_name}.docx"
        elif mime_type == 'application/vnd.google-apps.spreadsheet':
            request = service.files().export_media(
                fileId=file_id,
                mimeType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
            )
            file_name = file_name if file_name.endswith(".xlsx") else f"{file_name}.xlsx"
        else:
            request = service.files().get_media(fileId=file_id)
            
        fh = io.BytesIO()
        downloader = MediaIoBaseDownload(fh, request)
        done = False
        while not done:
            _, done = downloader.next_chunk()
        fh.seek(0)
        fh.name = file_name
        downloaded_files.append(fh)
        
    return downloaded_files

# ================= 2. XỬ LÝ DỮ LIỆU ĐA TỆP =================
def format_table_grid(table_rows):
    if not table_rows or len(table_rows) < 2:
        return ""
    
    header_idx = 0
    for idx, row in enumerate(table_rows):
        row_str = " ".join([str(c or "") for c in row])
        if "Thứ 2" in row_str or "Thứ Hai" in row_str or "Bài học" in row_str:
            header_idx = idx
            break
            
    headers = [normalize_day_label(str(c or f"Cột_{i}").replace('\n', ' ')) for i, c in enumerate(table_rows[header_idx])]
    lines = ["--- BẢNG DỮ LIỆU ---"]
    last_valid_vals = [""] * len(headers)
    
    for row in table_rows[header_idx + 1:]:
        row_items = []
        for col_idx, cell in enumerate(row):
            if col_idx >= len(headers):
                continue
            val = str(cell or "").strip().replace('\n', ' ')
            if col_idx in [0, 1] and val == "" and last_valid_vals[col_idx] != "":
                val = last_valid_vals[col_idx]
            elif val != "":
                last_valid_vals[col_idx] = val
                
            col_name = headers[col_idx]
            row_items.append(f"[{col_name}: {val if val else 'TRỐNG'}]")
        lines.append(" | ".join(row_items))
        
    return "\n".join(lines)

def extract_schedule_for_single_file(file_text, standard_day_key, target_person):
    results = []
    for line in file_text.splitlines():
        if f"[{standard_day_key}:" in line:
            if "[Giáo Viên:" in line and target_person.lower() not in line.lower():
                continue
            buoi_match = re.search(r'\[Buổi:\s*([^\]]+)\]', line)
            tiet_match = re.search(r'\[Tiết:\s*([^\]]+)\]', line)
            mon_match = re.search(rf'\[{standard_day_key}:\s*([^\]]+)\]', line)
            
            if mon_match:
                mon_val = mon_match.group(1).strip()
                if mon_val != "TRỐNG" and mon_val != "":
                    buoi = buoi_match.group(1).strip() if buoi_match else ""
                    buoi_full = "Buổi Sáng" if buoi == "S" else ("Buổi Chiều" if buoi == "C" else buoi)
                    tiet = tiet_match.group(1).strip() if tiet_match else ""
                    results.append(f"  + {buoi_full}, Tiết {tiet}: {mon_val}")
    return results

def extract_text_from_docx(file):
    doc = Document(file)
    full_text = []
    for para in doc.paragraphs:
        if para.text.strip():
            full_text.append(para.text.strip())
    for table in doc.tables:
        raw_rows = [[cell.text for cell in row.cells] for row in table.rows]
        full_text.append(format_table_grid(raw_rows))
    return "\n".join(full_text)

def extract_text_from_pdf_grid(file):
    full_text = []
    with pdfplumber.open(file) as pdf:
        for i, page in enumerate(pdf.pages):
            full_text.append(f"--- Trang {i+1} ---")
            raw_text = page.extract_text()
            if raw_text:
                header_lines = [l for l in raw_text.splitlines()[:4] if l.strip()]
                full_text.append("Tiêu đề trang: " + " | ".join(header_lines))
            tables = page.extract_tables()
            if tables:
                for t in tables:
                    full_text.append(format_table_grid(t))
            elif raw_text:
                full_text.append(raw_text)
    return "\n".join(full_text)

def extract_text_from_excel(file):
    excel_data = pd.read_excel(file, sheet_name=None)
    full_text = []
    for sheet_name, df in excel_data.items():
        full_text.append(f"--- Sheet: {sheet_name} ---")
        df_clean = df.fillna("TRỐNG")
        full_text.append(df_clean.to_string(index=False))
    return "\n".join(full_text)

def process_file_list(file_objects):
    files_data = []
    media_parts = []
    for file in file_objects:
        file_ext = file.name.split(".")[-1].lower()
        if file_ext == "docx":
            text = extract_text_from_docx(file)
            files_data.append({"name": file.name, "type": "Word", "content": text})
        elif file_ext == "pdf":
            text = extract_text_from_pdf_grid(file)
            files_data.append({"name": file.name, "type": "PDF", "content": text})
        elif file_ext in ["xlsx", "xls"]:
            text = extract_text_from_excel(file)
            files_data.append({"name": file.name, "type": "Excel", "content": text})
        elif file_ext in ["png", "jpg", "jpeg"]:
            img = Image.open(file)
            media_parts.append((f"[Hình ảnh độc lập: {file.name}]", img))
    return files_data, media_parts

# ================= 3. THỜI GIAN, GIỌNG NÓI & TELEGRAM =================
def calculate_current_week(start_date, target_date):
    delta_days = (target_date - start_date).days
    if delta_days < 0:
        return 0
    return (delta_days // 7) + 1

def get_standard_day_from_date(date_obj):
    mapping = ["Thứ 2", "Thứ 3", "Thứ 4", "Thứ 5", "Thứ 6", "Thứ 7", "Chủ Nhật"]
    return mapping[date_obj.weekday()]

def get_vietnamese_weekday(date_obj):
    days = ["Thứ Hai", "Thứ Ba", "Thứ Tư", "Thứ Năm", "Thứ Sáu", "Thứ Bảy", "Chủ Nhật"]
    return days[date_obj.weekday()]

def build_calendar_reference(start_date, today):
    lines = []
    for i in range(-1, 14):
        d = today + timedelta(days=i)
        w = calculate_current_week(start_date, d)
        wd = get_vietnamese_weekday(d)
        std = get_standard_day_from_date(d)
        tag = " <--- HÔM NAY" if i == 0 else (" <--- NGÀY MAI" if i == 1 else "")
        lines.append(f"- {wd} ({std}), ngày {d.strftime('%d/%m/%Y')} thuộc Tuần {w}{tag}")
    return "\n".join(lines)

def text_to_speech_bytes(text):
    clean_text = re.sub(r'[*#_`~>|]', ' ', text)
    clean_text = re.sub(r'\s+', ' ', clean_text).strip()
    if not clean_text:
        return None
    tts = gTTS(text=clean_text, lang='vi')
    audio_fp = io.BytesIO()
    tts.write_to_fp(audio_fp)
    audio_fp.seek(0)
    return audio_fp.read()

def send_telegram_message(bot_token, chat_id, message):
    if not bot_token or not chat_id:
        return False
    url = f"https://api.telegram.org/bot{bot_token}/sendMessage"
    payload = {"chat_id": chat_id, "text": message}
    try:
        res = requests.post(url, json=payload, timeout=10)
        return res.status_code == 200
    except Exception:
        return False

def call_gemini_safe(client, payload, prefer_pro=True):
    models_to_try = (
        ["gemini-2.5-pro", "gemini-3.5-flash-lite", "gemini-2.0-flash"]
        if prefer_pro else
        ["gemini-3.5-flash-lite", "gemini-2.5-pro", "gemini-2.0-flash"]
    )
    config = types.GenerateContentConfig(temperature=0.0)
    for model_name in models_to_try:
        for attempt in range(2):
            try:
                response = client.models.generate_content(
                    model=model_name,
                    contents=payload,
                    config=config
                )
                return response.text
            except Exception as e:
                error_msg = str(e)
                if "503" in error_msg or "UNAVAILABLE" in error_msg or "429" in error_msg:
                    time.sleep(2)
                    continue
                elif "404" in error_msg:
                    break
                else:
                    raise e
    return "⚠️ Máy chủ AI hiện đang quá tải. Bạn vui lòng đợi vài giây rồi thử lại nhé!"

def transcribe_audio(client, audio_bytes):
    audio_part = types.Part.from_bytes(data=audio_bytes, mime_type="audio/wav")
    prompt = (
        "Hãy nghe thật kỹ đoạn ghi âm tiếng Việt này và chép lại chính xác từng chữ câu nói của người dùng. "
        "Ngữ cảnh: thời khóa biểu, phân phối chương trình, tiết, bài, tuần, phòng tin học, thứ hai, thứ ba, thứ tư, thứ năm, thứ sáu, thứ bảy. "
        "Chỉ trả về đúng nguyên văn câu nói có dấu chuẩn xác, không trả lời câu hỏi."
    )
    return call_gemini_safe(client, [prompt, audio_part], prefer_pro=True).strip()

# ================= GIAO DIỆN SIDEBAR =================
with st.sidebar:
    st.header("⚙️ Cấu hình hệ thống")
    # Ưu tiên lấy API Key từ Streamlit Secrets nếu đã cấu hình trên Cloud
    default_api_key = st.secrets.get("GEMINI_API_KEY", "") if hasattr(st, "secrets") else ""
    api_key = st.text_input("Gemini API Key:", value=default_api_key, type="password")
    target_person = st.text_input("Tên của bạn trong TKB:", value="Trần Trọng Sang")
    enable_voice_reply = st.toggle("🔊 Tự động đọc câu trả lời", value=True)
    
    st.divider()
    st.header("☁️ Nguồn dữ liệu Google Drive")
    default_folder_id = st.secrets.get("DRIVE_FOLDER_ID", "") if hasattr(st, "secrets") else ""
    drive_folder_id = st.text_input("Google Drive Folder ID:", value=default_folder_id)
    
    sync_drive_btn = st.button("🔄 Đồng bộ dữ liệu từ Drive", use_container_width=True)
    
    # Tùy chọn tải file phụ từ máy/điện thoại nếu cần tra cứu nhanh
    extra_files = st.file_uploader(
        "Hoặc tải thêm tệp trực tiếp (tùy chọn):",
        type=["docx", "pdf", "xlsx", "xls", "png", "jpg", "jpeg"],
        accept_multiple_files=True
    )
    
    start_date = st.date_input(
        "Ngày bắt đầu Tuần 1 (Khai giảng):",
        value=datetime(2026, 9, 7)
    )

    st.divider()
    with st.expander("📲 Cấu hình gửi nhắc việc Telegram"):
        default_tg_token = st.secrets.get("TELEGRAM_TOKEN", "") if hasattr(st, "secrets") else ""
        default_tg_chat = st.secrets.get("TELEGRAM_CHAT_ID", "") if hasattr(st, "secrets") else ""
        tg_token = st.text_input("Telegram Bot Token:", value=default_tg_token, type="password")
        tg_chat_id = st.text_input("Telegram Chat ID:", value=default_tg_chat)

    # Tự động đồng bộ từ Google Drive khi mở app lần đầu hoặc khi bấm nút Đồng bộ
    if drive_folder_id and ("files_data" not in st.session_state or sync_drive_btn):
        with st.spinner("Đang tải và đồng bộ tệp từ Google Drive..."):
            try:
                drive_files = fetch_files_from_drive(drive_folder_id)
                if drive_files:
                    f_data, m_parts = process_file_list(drive_files)
                    st.session_state.files_data = f_data
                    st.session_state.media_parts = m_parts
                    st.session_state.synced_names = [f.name for f in drive_files]
                    if "daily_reminder" in st.session_state:
                        del st.session_state["daily_reminder"]
                    st.success(f"Đã đồng bộ {len(drive_files)} tệp từ Drive!")
                else:
                    st.warning("Thư mục Drive trống hoặc chưa chia sẻ quyền cho Service Account.")
            except Exception as e:
                st.error(f"Lỗi kết nối Drive: {e}")

    # Nếu người dùng tải thêm file trực tiếp từ điện thoại/máy tính
    if extra_files:
        extra_names = [f.name for f in extra_files]
        if st.session_state.get("processed_extra") != extra_names:
            f_data, m_parts = process_file_list(extra_files)
            st.session_state.files_data = st.session_state.get("files_data", []) + f_data
            st.session_state.media_parts = st.session_state.get("media_parts", []) + m_parts
            st.session_state.processed_extra = extra_names
            if "daily_reminder" in st.session_state:
                del st.session_state["daily_reminder"]
            st.success(f"Đã nạp thêm {len(extra_files)} tệp!")

    if st.session_state.get("synced_names"):
        st.caption("📄 **Các tệp đang đồng bộ:** " + ", ".join(st.session_state.synced_names))

# ================= GIAO DIỆN CHÍNH =================
st.title("📅 Trợ Lý Lịch Trình & Tra Cứu Đa Tài Liệu")

if not api_key:
    st.warning("👈 Vui lòng nhập **Gemini API Key** ở thanh bên trái để bắt đầu.")
    st.stop()

if not st.session_state.get("files_data") and not st.session_state.get("media_parts"):
    st.info("👈 Vui lòng nhập **Google Drive Folder ID** (hoặc tải tệp lên) ở thanh bên trái để bắt đầu.")
    st.stop()

client = genai.Client(api_key=api_key)

today = datetime.now().date()
tomorrow = today + timedelta(days=1)
week_today = calculate_current_week(start_date, today)
week_tomorrow = calculate_current_week(start_date, tomorrow)
calendar_ref = build_calendar_reference(start_date, today)

# Tạo dữ liệu tách bạch theo TỪNG TỆP
isolated_files_context = []
isolated_tkb_by_file = []

for idx, f_item in enumerate(st.session_state.get("files_data", [])):
    fname = f_item["name"]
    fcontent = f_item["content"]
    first_lines = " | ".join([l.strip() for l in fcontent.splitlines()[:4] if l.strip()])
    
    isolated_files_context.append(
        f"==================== TỆP SỐ {idx+1}: {fname} ====================\n"
        f"Thông tin định danh đầu tệp: {first_lines}\n"
        f"{fcontent}\n"
        f"==================== HẾT TỆP {fname} ====================\n"
    )
    
    if "[Thứ 2:" in fcontent or "[Thứ 4:" in fcontent:
        file_tkb_lines = [f"📌 Nguồn TKB từ tệp: '{fname}' (Ghi chú đầu tệp: {first_lines})"]
        for std_d in ["Thứ 2", "Thứ 3", "Thứ 4", "Thứ 5", "Thứ 6", "Thứ 7"]:
            day_items = extract_schedule_for_single_file(fcontent, std_d, target_person)
            if day_items:
                file_tkb_lines.append(f"  * {std_d} ({DAY_ALIASES[std_d][1]}):\n" + "\n".join(day_items))
            else:
                file_tkb_lines.append(f"  * {std_d} ({DAY_ALIASES[std_d][1]}): Không có tiết dạy")
        isolated_tkb_by_file.append("\n".join(file_tkb_lines))

full_isolated_docs = "\n\n".join(isolated_files_context)
full_isolated_tkb = "\n\n----------------------------------------\n".join(isolated_tkb_by_file)

with st.expander("🔍 Kiểm tra dữ liệu đã đồng bộ theo từng tệp"):
    st.code(full_isolated_tkb if full_isolated_tkb else "Không có bảng TKB dạng lưới.", language="text")
    st.text_area("Dữ liệu chi tiết từng tệp:", value=full_isolated_docs, height=200)

def build_payload(prompt_text):
    payload = [prompt_text]
    for label, part_obj in st.session_state.get("media_parts", []):
        payload.append(f"\n{label}")
        payload.append(part_obj)
    return payload

# ================= PHẦN 1: TỰ ĐỘNG NHẮC VIỆC NGÀY MAI =================
st.subheader("🔔 Nhắc việc tự động")
st.write(f"**Hôm nay:** {get_vietnamese_weekday(today)}, {today.strftime('%d/%m/%Y')} (Tuần {week_today}) | **Ngày mai:** {get_vietnamese_weekday(tomorrow)}, {tomorrow.strftime('%d/%m/%Y')} (Tuần {week_tomorrow})")

col1, col2, col3 = st.columns(3)
with col1:
    read_reminder_btn = st.button("🔊 Đọc nhắc việc", use_container_width=True)
with col2:
    send_tg_btn = st.button("📲 Gửi về Telegram", use_container_width=True)
with col3:
    refresh_reminder = st.button("🔄 Cập nhật", use_container_width=True)

if "daily_reminder" not in st.session_state or refresh_reminder:
    with st.spinner("Đang đối chiếu lịch trình ngày mai..."):
        tomorrow_std_day = get_standard_day_from_date(tomorrow)
        prompt_reminder = f"""
        BẢNG THAM CHIẾU THỜI GIAN CHÍNH XÁC:
        {calendar_ref}
        
        DỮ LIỆU THỜI KHÓA BIỂU ĐÃ TÁCH RIÊNG THEO TỪNG TỆP TIN:
        {full_isolated_tkb}
        
        TOÀN BỘ NỘI DUNG CÁC TỆP TÀI LIỆU:
        {full_isolated_docs}
        
        QUY TẮC BẮT BUỘC KHI TỔNG HỢP LỊCH NGÀY MAI ({get_vietnamese_weekday(tomorrow)} - {tomorrow_std_day}, ngày {tomorrow.strftime('%d/%m/%Y')}, Tuần {week_tomorrow}):
        1. Kiểm tra kỹ ngày áp dụng của từng tệp TKB. Chỉ lấy dữ liệu từ tệp có hiệu lực cho Tuần {week_tomorrow} (ngày {tomorrow.strftime('%d/%m/%Y')}).
        2. Chỉ lấy các tiết dạy của giáo viên **{target_person}** đúng vào **{tomorrow_std_day} ({get_vietnamese_weekday(tomorrow)})**.
        3. Đối chiếu các lớp/môn tìm được với tệp Kế hoạch dạy học tại đúng **Tuần {week_tomorrow}** để nêu tên bài dạy, tiết PPCT, phòng học và thiết bị cần chuẩn bị.
        4. Ghi rõ nguồn trích xuất và trình bày ngắn gọn bằng gạch đầu dòng.
        """
        st.session_state.daily_reminder = call_gemini_safe(client, build_payload(prompt_reminder), prefer_pro=True)

st.info(st.session_state.daily_reminder)

if read_reminder_btn:
    with st.spinner("Đang tạo giọng đọc..."):
        reminder_audio = text_to_speech_bytes(st.session_state.daily_reminder)
        if reminder_audio:
            st.audio(reminder_audio, format="audio/mp3", autoplay=True)

if send_tg_btn:
    msg_header = f"📅 NHẮC VIỆC NGÀY MAI ({get_vietnamese_weekday(tomorrow)}, {tomorrow.strftime('%d/%m/%Y')} - Tuần {week_tomorrow}):\n\n"
    if send_telegram_message(tg_token, tg_chat_id, msg_header + st.session_state.daily_reminder):
        st.success("✅ Đã gửi thông báo nhắc việc về Telegram trên điện thoại!")
    else:
        st.error("⚠️ Chưa gửi được. Vui lòng kiểm tra lại Telegram Bot Token và Chat ID ở thanh bên trái.")

st.divider()

# ================= PHẦN 2: CHATBOX & GIỌNG NÓI TRA CỨU =================
st.subheader("💬 Hỏi đáp & Tra cứu (Văn bản hoặc Giọng nói)")

if "messages" not in st.session_state:
    st.session_state.messages = [
        {"role": "assistant", "content": "Tôi đã đồng bộ xong dữ liệu từ Google Drive. Bạn có thể gõ câu hỏi hoặc bấm Micro bên dưới để hỏi bằng giọng nói!"}
    ]

for msg in st.session_state.messages:
    with st.chat_message(msg["role"]):
        st.markdown(msg["content"])
        if msg.get("audio"):
            st.audio(msg["audio"], format="audio/mp3")

audio_prompt = st.audio_input("🎙️ Nhấn vào Micro để đặt câu hỏi bằng giọng nói:")
text_prompt = st.chat_input("Hoặc nhập câu hỏi bằng văn bản tại đây...")

user_query = None

if audio_prompt is not None:
    st.caption("🔊 Nghe lại đoạn ghi âm vừa thu của bạn:")
    st.audio(audio_prompt)
    audio_bytes = audio_prompt.getvalue()
    if st.session_state.get("last_audio_bytes") != audio_bytes:
        st.session_state.last_audio_bytes = audio_bytes
        with st.spinner("🎧 Đang phân tích giọng nói tiếng Việt..."):
            transcribed_text = transcribe_audio(client, audio_bytes)
            user_query = f"🎙️ {transcribed_text}"

if text_prompt:
    user_query = text_prompt

if user_query:
    st.session_state.messages.append({"role": "user", "content": user_query})
    with st.chat_message("user"):
        st.markdown(user_query)

    with st.chat_message("assistant"):
        with st.spinner("Đang đối chiếu dữ liệu..."):
            clean_question = user_query.replace("🎙️ ", "")
            system_prompt = f"""
            Bạn là trợ lý tra cứu tài liệu cá nhân của {target_person}.
            
            BẢNG THAM CHIẾU THỜI GIAN CHÍNH XÁC:
            {calendar_ref}
            
            DỮ LIỆU THỜI KHÓA BIỂU ĐÃ TÁCH RIÊNG THEO TỪNG TỆP TIN:
            {full_isolated_tkb}
            
            TOÀN BỘ NỘI DUNG CÁC TỆP TÀI LIỆU:
            {full_isolated_docs}
            
            Câu hỏi của người dùng: {clean_question}
            
            QUY TẮC BẮT BUỘC:
            - Tuyệt đối KHÔNG trộn lẫn lịch của tệp này sang tệp khác. Xác định đúng tệp có hiệu lực tại thời điểm được hỏi trước khi trích xuất.
            - Luôn ghi rõ thông tin được lấy từ tệp nào để người dùng kiểm chứng.
            """
            answer = call_gemini_safe(client, build_payload(system_prompt), prefer_pro=True)
            st.markdown(answer)
            
            reply_audio_bytes = None
            if enable_voice_reply:
                reply_audio_bytes = text_to_speech_bytes(answer)
                if reply_audio_bytes:
                    st.audio(reply_audio_bytes, format="audio/mp3", autoplay=True)
            
            st.session_state.messages.append({
                "role": "assistant",
                "content": answer,
                "audio": reply_audio_bytes
            })
