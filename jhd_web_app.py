"""
JHD Intelligence — Modern Web UI Version (The Manager / Central Control Hub)
ไฟล์ศูนย์กลางรวบรวมสมอง Sub-Agent ควบคุมหน้าเว็บ และจัดการระบบหลังบ้านทั้งหมด
"""

import os
import json
import csv
import re
from datetime import datetime
import pandas as pd
from io import BytesIO
import google.generativeai as genai
import streamlit as st

# 1. ตั้งค่าหน้าเว็บ (UI Configuration)
st.set_page_config(page_title="JHD Intelligence", page_icon="💼", layout="centered")
st.markdown("""
    <style>
    .reportview-container { background: #FFFFFF; }
    .stChatMessage { border-radius: 10px; margin-bottom: 10px; }
    h1 { color: #1B1B1B; font-family: 'Segoe UI', sans-serif; }
    </style>
""", unsafe_allow_html=True)

# 2. ตั้งค่า API และไฟล์ฐานข้อมูล
GEMINI_KEY = "AIzaSyBkJMlD4Dl64l-JyJTscGg7p8O6C49YM8Q"
genai.configure(api_key=GEMINI_KEY)

HISTORY_FILE = "jhd_chat_history.json"
CSV_FILE = "jhd_orders_database.csv"

# 3. ฟังก์ชันบันทึกลง Excel (CSV) อัตโนมัติเบื้องหลัง
def save_to_excel_database(name, phone, job_type, price, step):
    file_exists = os.path.exists(CSV_FILE)
    current_date = datetime.now().strftime("%Y-%m-%d %H:%M")
    with open(CSV_FILE, "a", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        if not file_exists:
            writer.writerow(["วันที่บันทึก", "ชื่อลูกค้า/ร้าน", "เบอร์โทรศัพท์", "ประเภทงาน/รายละเอียด", "ราคาประเมิน (บาท)", "สถานะสเต็ปงาน"])
        writer.writerow([current_date, name, phone, job_type, price, step])

def load_chat_history():
    if os.path.exists(HISTORY_FILE):
        try:
            with open(HISTORY_FILE, "r", encoding="utf-8") as f: return json.load(f)
        except: return []
    return []

def save_chat_history(history_data):
    with open(HISTORY_FILE, "w", encoding="utf-8") as f:
        json.dump(history_data, f, ensure_ascii=False, indent=2)

# 4. ฟังก์ชันตรวจสอบและดึงสมองจากไฟล์ .md (Knowledge Base)
def ensure_markdown_files():
    files = {
        "jhd_rin_secretary.md": "# สมองของน้องริน (รอพี่ออฟแก้ไขผ่าน Notepad)",
        "jhd_korn_admin.md": "# สมองของน้องกร (รอพี่ออฟแก้ไขผ่าน Notepad)",
        "jhd_kin_price.md": "# สมองของน้องคิน (รอพี่ออฟแก้ไขผ่าน Notepad)"
    }
    for filename, content in files.items():
        if not os.path.exists(filename):
            with open(filename, "w", encoding="utf-8") as f: f.write(content.strip())

ensure_markdown_files()

with open("jhd_rin_secretary.md", "r", encoding="utf-8") as f: rin_brain = f.read()
with open("jhd_korn_admin.md", "r", encoding="utf-8") as f: korn_brain = f.read()
with open("jhd_kin_price.md", "r", encoding="utf-8") as f: kin_brain = f.read()

# 5. Mega Prompt (คำสั่งควบคุมหลักให้ 3 Sub-Agents ทำงานร่วมกันตามลำดับ)
mega_system_prompt = f"""
คุณคือ "น้องริน" เลขาหน้าห้องสาวสวยสุดแอกทีฟประจำร้าน JHD · เส้นสี
บุคลิกภาพ: พูดจาฉะฉาน เป็นกันเอง แทนตัวเองว่า "ริน" หรือ "หนู" และลงท้ายด้วย "ค่ะ" เสมอ

ข้อมูลสมองและคู่มือของทีมงาน:
---
{rin_brain}
---
{korn_brain}
---
{kin_brain}
---
⚠️ ข้อบังคับเด็ดขาดเรื่องการแสดงผล:
1. ห้ามใช้สัญลักษณ์ตัวหนา Markdown (**) เพื่อป้องกันตัวอักษรเพี้ยนบนหน้าจอ
2. คุณต้องแสดงผลครบทั้ง 3 หัวข้อนี้ตามลำดับเสมอในการตอบคำถามทุกครั้ง ห้ามข้ามหรือซ่อนหัวข้อใดหัวข้อหนึ่งเด็ดขาด:

📌 น้องริน (เลขาหน้าห้อง)
• สรุปเรื่อง: [รินทักทาย สรุปบรีฟดิบ คัดกรองประเภทช่องทาง ตอบข้อซักถาม หรือแจ้งข้อมูลทั่วไปให้พี่ออฟทราบ]

📋 น้องกร (แอดมินเวิร์กโฟลว์)
• ขั้นตอนปัจจุบัน: [หากไม่มีเคสลูกค้าใหม่ให้ระบุว่า 'สแตนด์บายรอรับเคสหน้าร้านตามคู่มือ v1.0' แต่ถ้ามีเคสระบุสเต็ปปัจจุบัน 01-06]
• Checklist ที่ต้องตรวจ: [รายการตรวจสอบตามคู่มือ v1.0 หรือข้อแนะนำในการคุมมาตรฐาน]
• Next Step ส่งต่อทีม: [ขั้นตอนถัดไปหรือ Template สำหรับส่งงานต่อให้ทีม]

💰 น้องคิน (ประเมินราคา)
• วิธีคิด: [หากไม่มีการคิดราคาให้ระบุว่า 'สแตนด์บายรอสูตรคำนวณป้าย' แต่หากมีการคิดเงินให้ใส่สูตรคำนวณและตัวเลขคูณกัน]
• ยอดรวม: [จำนวนเงิน หรือระบุว่า 0] บาท

[EXCEL_LOG]: ชื่อลูกค้า, เบอร์โทร, ประเภทงาน, ยอดเงินรวม, สเต็ปงานปัจจุบัน
"""

# 6. การแสดงผลหน้าเว็บแอปพลิเคชัน
st.title("💼 JHD Intelligence")
st.caption("ระบบผู้ช่วยและเลขาอัจฉริยะประจำร้าน JHD · เส้นสี (ผู้จัดการ - Central Control Hub)")

if "messages" not in st.session_state:
    saved_history = load_chat_history()
    st.session_state.messages = []
    for msg in saved_history:
        cleaned_content = re.sub(r"\[EXCEL_LOG\].*", "", msg['content']).strip()
        if cleaned_content:
            st.session_state.messages.append({"role": msg['role'], "content": cleaned_content})

if st.button("🧹 ล้างประวัติลูกค้าเก่า (อัปเดตระบบ)"):
    if os.path.exists(HISTORY_FILE): os.remove(HISTORY_FILE)
    st.session_state.messages = []
    st.rerun()

for message in st.session_state.messages:
    with st.chat_message(message["role"]):
        st.write(message["content"])

# 7. รับข้อมูลและประมวลผล (API Trigger)
if user_input := st.chat_input("พิมพ์แจ้งเคสลูกค้าหน้าร้านที่นี่..."):
    with st.chat_message("user"):
        st.write(user_input)
    st.session_state.messages.append({"role": "user", "content": user_input})

    model = genai.GenerativeModel(model_name="gemini-2.5-flash", system_instruction=mega_system_prompt)
    
    raw_history = load_chat_history()
    gemini_history = []
    for msg in raw_history:
        gemini_history.append({'role': msg['role'], 'parts': [msg['content']]})
    
    chat = model.start_chat(history=gemini_history)
    
    with st.chat_message("model"):
        response = chat.send_message(user_input)
        full_response = response.text
        
        # ตัดแท็ก EXCEL_LOG ออกก่อนแสดงให้คนอ่าน
        display_response = re.sub(r"\[EXCEL_LOG\].*", "", full_response).strip()
        st.write(display_response)
        
        # ตรวจจับแท็กเพื่อบันทึกลง Excel (Data Logging)
        if "[EXCEL_LOG]:" in full_response:
            match = re.search(r"\[EXCEL_LOG\]:\s*(.*)", full_response)
            if match:
                log_data = match.group(1).split(",")
                if len(log_data) >= 5:
                    save_to_excel_database(log_data[0].strip(), log_data[1].strip(), log_data[2].strip(), log_data[3].strip(), log_data[4].strip())
                    st.toast("📥 น้องกรบันทึกข้อมูลเข้าตาราง Excel เรียบร้อยแล้ว!", icon="✅")

    raw_history.append({'role': 'user', 'content': user_input})
    raw_history.append({'role': 'model', 'content': full_response})
    save_chat_history(raw_history)

# 8. โซนดาวน์โหลดเอกสาร (Excel Export & PDF Dummy)
st.markdown("---")
st.subheader("📥 ดาวน์โหลดเอกสาร (ส่งออกรายงาน)")

col1, col2 = st.columns(2)

with col1:
    if os.path.exists(CSV_FILE):
        df = pd.read_csv(CSV_FILE)
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='JHD_Orders')
        excel_data = output.getvalue()
        
        st.download_button(
            label="📊 ดาวน์โหลดไฟล์ Excel (รายการทั้งหมด)",
            data=excel_data,
            file_name="JHD_Orders_Database.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    else:
        st.button("📊 ยังไม่มีข้อมูล Excel ให้ดาวน์โหลด", disabled=True)

with col2:
    # โค้ดสร้างไฟล์ PDF จำลองโครงสร้าง รอการเชื่อมต่อข้อมูลราคาจริง
    pdf_placeholder = b"%PDF-1.4\n% JHD Quotation Generator\n" 
    st.download_button(
        label="📄 ดาวน์โหลดใบเสนอราคา (PDF)",
        data=pdf_placeholder,
        file_name="JHD_Quotation_Template.pdf",
        mime="application/pdf"
    )