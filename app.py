import io
import json
from datetime import date, timedelta
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from docx import Document
from google import genai
from google.genai import types
from supabase import create_client

st.set_page_config(
    page_title="Misham : My AI Companion",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&family=Hind+Siliguri:wght@400;500;600;700&display=swap');

    html, body, [class*="css"] {
        font-family: 'Hind Siliguri', 'Plus Jakarta Sans', sans-serif;
    }

    .stApp {
        background:
            radial-gradient(circle at 12% 8%, rgba(56, 189, 248, 0.16), transparent 36%),
            radial-gradient(circle at 88% 14%, rgba(168, 85, 247, 0.15), transparent 38%),
            linear-gradient(180deg, #070b14 0%, #0d1322 55%, #090e1a 100%);
        color: #f8fafc;
    }

    .block-container {
        padding-top: 1.15rem;
        padding-bottom: 3rem;
        max-width: 980px;
    }

    .hero-banner {
        background: linear-gradient(135deg, rgba(15, 23, 42, 0.92) 0%, rgba(30, 41, 59, 0.78) 100%);
        border: 1px solid rgba(125, 211, 252, 0.25);
        box-shadow: 0 18px 45px -15px rgba(2, 132, 199, 0.32);
        border-radius: 20px;
        padding: 20px 22px;
        margin-bottom: 14px;
    }

    .hero-title {
        font-size: clamp(1.45rem, 4.5vw, 2.15rem);
        font-weight: 800;
        letter-spacing: -0.02em;
        background: linear-gradient(90deg, #ffffff 0%, #7dd3fc 55%, #c4b5fd 100%);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        margin: 0;
        line-height: 1.2;
    }

    .hero-sub {
        color: #94a3b8;
        font-size: 0.95rem;
        margin-top: 6px;
        margin-bottom: 0;
    }

    .glass-card {
        background: rgba(15, 23, 42, 0.72);
        backdrop-filter: blur(14px);
        -webkit-backdrop-filter: blur(14px);
        border: 1px solid rgba(148, 163, 184, 0.16);
        border-radius: 18px;
        padding: 16px 18px;
        margin: 10px 0 14px 0;
        box-shadow: 0 10px 28px -12px rgba(0, 0, 0, 0.6);
    }

    .badge-pill {
        display: inline-block;
        padding: 4px 11px;
        border-radius: 999px;
        font-size: 11px;
        font-weight: 700;
        letter-spacing: 0.04em;
        background: linear-gradient(90deg, rgba(56, 189, 248, 0.2), rgba(168, 85, 247, 0.2));
        color: #bae6fd;
        border: 1px solid rgba(125, 211, 252, 0.35);
        margin-bottom: 10px;
    }

    .stat-box {
        background: rgba(30, 41, 59, 0.55);
        border: 1px solid rgba(148, 163, 184, 0.14);
        border-radius: 15px;
        padding: 12px 14px;
        text-align: left;
    }

    .stat-label {
        font-size: 0.78rem;
        color: #94a3b8;
        margin-bottom: 2px;
    }

    .stat-val {
        font-size: 1.25rem;
        font-weight: 800;
        color: #f8fafc;
    }

    .stButton > button, .stDownloadButton > button {
        min-height: 46px;
        border-radius: 12px !important;
        font-weight: 700 !important;
        transition: transform 0.12s ease, box-shadow 0.15s ease !important;
    }

    .stButton > button:active {
        transform: scale(0.98);
    }

    .stTabs [data-baseweb="tab-list"] {
        gap: 6px;
        overflow-x: auto;
        padding-bottom: 4px;
    }

    .stTabs [data-baseweb="tab"] {
        border-radius: 12px !important;
        padding: 8px 14px !important;
        font-weight: 700 !important;
        white-space: nowrap !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

TEXTS = {
    "বাংলা": {
        "title": "⚡ Misham : My AI Companion",
        "subtitle": "ফোনে দ্রুত ভয়েস বা টেক্সট কমান্ডে রুটিন, আয়-ব্যয়, প্রশ্ন তৈরি ও স্মার্ট AI সঙ্গী",
        "lang_label": "ভাষা",
        "tabs": ["🗓️ রুটিন", "💰 আয়-ব্যয়", "🎙️ ভয়েস ও AI", "📝 প্রশ্ন তৈরি"],
        "stat_routine": "মোট রুটিন",
        "stat_income": "মোট আয় (৳)",
        "stat_expense": "মোট ব্যয় (৳)",
        "routine_sub": "ক্লাস ও টিউশনির রুটিন",
        "days": ["শনিবার", "রবিবার", "সোমবার", "মঙ্গলবার", "বুধবার", "বৃহস্পতিবার", "শুক্রবার"],
        "day_lbl": "দিন",
        "time_lbl": "সময়",
        "time_ph": "যেমন: সকাল ৯:০০ - ১০:০০",
        "cat_lbl": "ধরণ",
        "cats": ["Regular Class", "SSC27 Marathon", "টিউশনি", "অন্যান্য"],
        "det_lbl": "বিস্তারিত",
        "det_ph": "যেমন: দশম মেঘনা - গণিত বা টিউশনি নাম",
        "add_routine": "➕ রুটিনে যোগ করো",
        "routine_saved": "রুটিন Supabase-এ সেভ হয়েছে!",
        "no_routine": "এখনো কোনো রুটিন যুক্ত করা হয়নি।",
        "fin_sub": "দৈনিক আয়-ব্যয়ের হিসাব",
        "tx_types": ["ব্যয়", "আয়"],
        "type_lbl": "ধরণ",
        "amt_lbl": "পরিমাণ (টাকা)",
        "desc_lbl": "বিবরণ",
        "desc_ph": "যেমন: যাতায়াত বা টিউশনি বেতন",
        "add_tx": "➕ হিসাবে যোগ করো",
        "tx_saved": "হিসাব Supabase-এ সেভ হয়েছে!",
        "no_tx": "এখনো কোনো আয়-ব্যয়ের এন্ট্রি নেই।",
        "period_hdr": "📊 নির্দিষ্ট দিন, কয়েক দিন বা মাস অনুযায়ী হিসাব",
        "filter_mode_lbl": "হিসাব দেখার ধরণ",
        "filter_modes": ["নির্দিষ্ট দিন", "কয়েক দিন (Date Range)", "নির্দিষ্ট মাস"],
        "pick_day_lbl": "দিন নির্বাচন করো",
        "pick_range_lbl": "শুরুর ও শেষের তারিখ নির্বাচন করো",
        "pick_month_lbl": "মাস নির্বাচন করো",
        "p_income_lbl": "নির্বাচিত সময়ের আয় (৳)",
        "p_expense_lbl": "নির্বাচিত সময়ের ব্যয় (৳)",
        "p_balance_lbl": "নেট ব্যালেন্স (৳)",
        "no_period_tx": "নির্বাচিত সময়ে কোনো আয় বা ব্যয়ের হিসাব পাওয়া যায়নি।",
        "chat_sub": "স্মার্ট ভয়েস ও টেক্সট কমান্ড সেন্টার",
        "quick_lbl": "এক ট্যাপে কুইক কমান্ড টেমপ্লেট:",
        "q_chips": [
            ("💸 আজকের খরচ", "আজ যাতায়াত ও নাস্তা খরচ ৮৫ টাকা লিখে রাখো"),
            ("📅 ক্লাস যোগ", "রবিবার সকাল ১০টায় SSC27 Marathon - পদার্থবিজ্ঞান যোগ করো"),
            ("🧠 SSC27 কুইজ", "SSC27 শিক্ষার্থীদের জন্য গুরুত্বপূর্ণ ৫টি MCQ উত্তরসহ দাও"),
        ],
        "audio_lbl": "🎙️ ভয়েস রেকর্ড করো (শেষ হলে নিচের সাবমিট বাটনে চাপো)",
        "voice_submit_btn": "🚀 ভয়েস সাবমিট ও প্রসেস করো",
        "voice_processing": "ভয়েস শুনে কমান্ড/প্রশ্ন প্রসেস করা হচ্ছে...",
        "no_audio": "আগে মাইক্রোফোনে ভয়েস রেকর্ড করো।",
        "prompt_lbl": "⌨️ অথবা সরাসরি টেক্সট লেখো",
        "prompt_ph": "যেমন: আজ যাতায়াত খরচ ৮০ টাকা লিখে রাখো / রবিবার বিকাল ৪টায় টিউশনি যোগ করো",
        "text_submit_btn": "✨ সাবমিট ও প্রসেস করো",
        "text_processing": "কমান্ড/প্রশ্ন প্রসেস করা হচ্ছে...",
        "empty_prompt": "আগে একটি প্রশ্ন বা কমান্ড লেখো।",
        "ai_lang_hint": "বাংলা ভাষায় স্পষ্ট, পরিচ্ছন্ন ও সংক্ষেপে উত্তর দাও।",
        "confirm_title": "কনফার্মেশন সামারি",
        "edit_btn": "✏️ এডিট করো",
        "edit_box_lbl": "ভয়েস/টেক্সট এডিট করো",
        "reprocess_btn": "🔄 এডিট করা টেক্সট সাবমিট করো",
        "save_btn": "✅ সেভ করো",
        "cancel_btn": "বাতিল",
        "cmd_saved": "সফলভাবে Supabase-এ সেভ হয়েছে! এখন নতুন কমান্ড বা ভয়েস দিতে পারো।",
        "speak_label": "🔊 উত্তর শুনুন",
        "fresh_btn": "🧹 ফ্রেশ করো",
        "q_sub": "ফাইল থেকে প্রশ্নপত্র তৈরি (PDF / ছবি / Word)",
        "upload_lbl": "ফাইল আপলোড করো (PDF, JPG, PNG, WEBP, DOCX)",
        "q_type_lbl": "প্রশ্নের ধরণ",
        "q_types": ["MCQ (বহুনির্বাচনী)", "সংক্ষিপ্ত প্রশ্ন", "সৃজনশীল / বিশ্লেষণমূলক", "মিশ্র প্রশ্ন (MCQ + সংক্ষিপ্ত)"],
        "q_count_lbl": "প্রশ্নের সংখ্যা",
        "q_level_lbl": "শ্রেণি / ব্যাচ",
        "q_level_ph": "যেমন: Class X / SSC27 / XI-XII",
        "q_inst_lbl": "অতিরিক্ত নির্দেশনা (ঐচ্ছিক)",
        "q_inst_ph": "যেমন: শেষে উত্তরমালা দাও, বোর্ড পরীক্ষার মান বজায় রাখো",
        "gen_q_btn": "📝 প্রশ্ন তৈরি করো",
        "gen_q_spin": "ফাইল বিশ্লেষণ করে প্রশ্ন তৈরি হচ্ছে...",
        "no_file_err": "আগে একটি PDF, ছবি বা Word (.docx) ফাইল আপলোড করো।",
        "empty_docx_err": "Word ফাইল থেকে কোনো টেক্সট পাওয়া যায়নি।",
        "q_out_title": "তৈরি হওয়া প্রশ্নপত্র",
        "dl_md_btn": "⬇️ প্রশ্নপত্র ডাউনলোড করো (.md)",
    },
    "English": {
        "title": "⚡ Misham : My AI Companion",
        "subtitle": "Mobile-ready voice & text commands for routine, finance, questions & AI help",
        "lang_label": "Language",
        "tabs": ["🗓️ Routine", "💰 Finance", "🎙️ Voice & AI", "📝 Questions"],
        "stat_routine": "Routine Items",
        "stat_income": "Total Income (৳)",
        "stat_expense": "Total Expense (৳)",
        "routine_sub": "Class & Tuition Routine",
        "days": ["Saturday", "Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday"],
        "day_lbl": "Day",
        "time_lbl": "Time",
        "time_ph": "e.g., 09:00 AM - 10:00 AM",
        "cat_lbl": "Category",
        "cats": ["Regular Class", "SSC27 Marathon", "Tuition", "Other"],
        "det_lbl": "Details",
        "det_ph": "e.g., Class X Meghna - Math or Tuition batch",
        "add_routine": "➕ Add to Routine",
        "routine_saved": "Routine saved to Supabase!",
        "no_routine": "No routine entries yet.",
        "fin_sub": "Daily Income & Expense",
        "tx_types": ["Expense", "Income"],
        "type_lbl": "Type",
        "amt_lbl": "Amount (BDT)",
        "desc_lbl": "Description",
        "desc_ph": "e.g., Rickshaw fare or Tuition fee",
        "add_tx": "➕ Add Entry",
        "tx_saved": "Entry saved to Supabase!",
        "no_tx": "No transactions recorded yet.",
        "period_hdr": "📊 Summary by Day, Date Range, or Month",
        "filter_mode_lbl": "Filter Mode",
        "filter_modes": ["Specific Day", "Date Range", "Specific Month"],
        "pick_day_lbl": "Select Day",
        "pick_range_lbl": "Select Start & End Date",
        "pick_month_lbl": "Select Month",
        "p_income_lbl": "Period Income (৳)",
        "p_expense_lbl": "Period Expense (৳)",
        "p_balance_lbl": "Net Balance (৳)",
        "no_period_tx": "No transactions found for the selected period.",
        "chat_sub": "Smart Voice & Text Command Center",
        "quick_lbl": "One-tap quick command templates:",
        "q_chips": [
            ("💸 Log Expense", "Log 85 BDT travel and snack expense today"),
            ("📅 Add Class", "Add SSC27 Marathon Physics on Sunday at 10 AM"),
            ("🧠 SSC27 Quiz", "Give 5 key MCQs with answers for SSC27 students"),
        ],
        "audio_lbl": "🎙️ Record voice (tap Submit below once finished)",
        "voice_submit_btn": "🚀 Submit & Process Voice",
        "voice_processing": "Listening and processing your voice...",
        "no_audio": "Please record your voice first.",
        "prompt_lbl": "⌨️ Or type your command / question",
        "prompt_ph": "e.g., Log 80 BDT travel expense today / Add tuition Sunday 4 PM",
        "text_submit_btn": "✨ Submit & Process",
        "text_processing": "Processing your request...",
        "empty_prompt": "Please enter a question or command first.",
        "ai_lang_hint": "Reply clearly, neatly, and concisely in English.",
        "confirm_title": "Confirmation Summary",
        "edit_btn": "✏️ Edit Text",
        "edit_box_lbl": "Edit transcribed/typed text",
        "reprocess_btn": "🔄 Resubmit Edited Text",
        "save_btn": "✅ Confirm & Save",
        "cancel_btn": "Cancel",
        "cmd_saved": "Saved to Supabase successfully! Ready for a fresh voice or command.",
        "speak_label": "🔊 Listen",
        "fresh_btn": "🧹 Fresh Start",
        "q_sub": "Generate Questions from File (PDF / Image / Word)",
        "upload_lbl": "Upload a file (PDF, JPG, PNG, WEBP, DOCX)",
        "q_type_lbl": "Question Type",
        "q_types": ["MCQ (Multiple Choice)", "Short Answer", "Creative / Analytical", "Mixed (MCQ + Short)"],
        "q_count_lbl": "Number of Questions",
        "q_level_lbl": "Class / Batch",
        "q_level_ph": "e.g., Class X / SSC27 / XI-XII",
        "q_inst_lbl": "Custom Instructions (Optional)",
        "q_inst_ph": "e.g., Include answer key at the end, exam-standard wording",
        "gen_q_btn": "📝 Generate Questions",
        "gen_q_spin": "Analyzing file and generating questions...",
        "no_file_err": "Please upload a PDF, image, or Word (.docx) file first.",
        "empty_docx_err": "No readable text found inside the Word file.",
        "q_out_title": "Generated Question Paper",
        "dl_md_btn": "⬇️ Download Questions (.md)",
    },
}


def get_clients():
    gemini_key = st.secrets.get("GEMINI_API_KEY", "").strip()
    supa_url = st.secrets.get("SUPABASE_URL", "").strip().rstrip("/")
    supa_key = st.secrets.get("SUPABASE_ANON_KEY", "").strip()

    if not all([gemini_key, supa_url, supa_key]):
        st.error("Missing GEMINI_API_KEY, SUPABASE_URL, or SUPABASE_ANON_KEY in Secrets.")
        st.stop()

    ai_client = genai.Client(api_key=gemini_key)
    db_client = create_client(supa_url, supa_key)
    return ai_client, db_client


def parse_json_safely(raw_text: str) -> dict | None:
    cleaned = (raw_text or "").strip()
    if cleaned.startswith("```"):
        lines = cleaned.splitlines()
        if lines and lines[0].startswith("```"):
            lines = lines[1:]
        if lines and lines[-1].strip() == "```":
            lines = lines[:-1]
        cleaned = "\n".join(lines).strip()
    try:
        data = json.loads(cleaned)
        if isinstance(data, dict):
            return data
    except json.JSONDecodeError:
        pass
    return None


def extract_docx_text(file_bytes: bytes) -> str:
    doc = Document(io.BytesIO(file_bytes))
    parts = []
    for p in doc.paragraphs:
        if p.text and p.text.strip():
            parts.append(p.text.strip())
    for table in doc.tables:
        for row in table.rows:
            cells = [c.text.strip() for c in row.cells if c.text and c.text.strip()]
            if cells:
                parts.append(" | ".join(cells))
    return "\n".join(parts)


def generate_questions_from_upload(
    ai_client,
    uploaded_file,
    q_type: str,
    q_count: int,
    q_level: str,
    q_inst: str,
    lang_hint: str,
) -> tuple[bool, str]:
    file_name = (uploaded_file.name or "").lower()
    file_bytes = uploaded_file.getvalue()
    mime_type = getattr(uploaded_file, "type", "") or ""

    prompt_body = (
        f"Create {q_count} high-quality exam questions of type '{q_type}' based strictly on the provided source material.\n"
        f"Target class/batch: {q_level or 'General school/college'}.\n"
        f"Additional instructions: {q_inst or 'None'}.\n"
        f"{lang_hint}\n"
        "Format cleanly with numbered questions and provide an Answer Key at the bottom."
    )

    models_to_try = ["gemini-3.6-flash", "gemini-3.5-flash-lite"]
    last_error = ""

    if file_name.endswith(".docx"):
        extracted = extract_docx_text(file_bytes)
        if not extracted.strip():
            return False, "EMPTY_DOCX"
        contents = [f"{prompt_body}\n\n--- SOURCE CONTENT ---\n{extracted[:28000]}"]
    else:
        if not mime_type:
            if file_name.endswith(".pdf"):
                mime_type = "application/pdf"
            elif file_name.endswith(".png"):
                mime_type = "image/png"
            elif file_name.endswith(".webp"):
                mime_type = "image/webp"
            else:
                mime_type = "image/jpeg"
        contents = [
            types.Part.from_bytes(data=file_bytes, mime_type=mime_type),
            prompt_body,
        ]

    for model_name in models_to_try:
        try:
            response = ai_client.models.generate_content(
                model=model_name,
                contents=contents,
            )
            text = (response.text or "").strip()
            if text:
                return True, text
        except Exception as exc:
            last_error = str(exc)

    return False, f"AI error: {last_error}"


def voice_to_action_or_chat(ai_client, audio_bytes: bytes, mime_type: str, lang_hint: str) -> dict:
    system_instruction = (
        "You are Misham, a smart voice assistant. First understand the spoken audio accurately. "
        "Decide whether the user wants to perform a database action or just ask a question/chat.\n"
        "Return ONLY valid JSON with keys:\n"
        '{"transcript": "exact spoken words", '
        '"intent": "add_schedule" | "add_transaction" | "chat", '
        '"schedule": {"day_name": "", "time_slot": "", "category": "", "details": ""}, '
        '"transaction": {"type": "ব্যয়" | "আয়", "amount": 0, "description": ""}, '
        '"reply": ""}\n'
        "Rules:\n"
        "- Always fill 'transcript' with what the user said.\n"
        "- If adding class/tuition/routine, set intent='add_schedule' and fill schedule fields cleanly.\n"
        "- If logging income or expense/cost/fee, set intent='add_transaction' with positive numeric amount.\n"
        "- Otherwise set intent='chat' and write a clear helpful answer in 'reply'.\n"
        f"{lang_hint}"
    )
    models_to_try = ["gemini-3.5-flash-lite", "gemini-3.6-flash"]
    last_error = ""
    for model_name in models_to_try:
        try:
            response = ai_client.models.generate_content(
                model=model_name,
                contents=[
                    types.Part.from_bytes(data=audio_bytes, mime_type=mime_type),
                    "Process this voice input according to the system instructions.",
                ],
                config=types.GenerateContentConfig(
                    system_instruction=system_instruction,
                    temperature=0.2,
                ),
            )
            parsed = parse_json_safely(response.text or "")
            if parsed and "intent" in parsed:
                return parsed
        except Exception as exc:
            last_error = str(exc)
    return {"transcript": "", "intent": "chat", "reply": f"AI error: {last_error}"}


def text_to_action_or_chat(ai_client, user_text: str, lang_hint: str) -> dict:
    system_instruction = (
        "You are Misham, a smart assistant. Decide whether the user wants to perform a database action "
        "or just ask a question/chat.\n"
        "Return ONLY valid JSON with keys:\n"
        '{"transcript": "user text", '
        '"intent": "add_schedule" | "add_transaction" | "chat", '
        '"schedule": {"day_name": "", "time_slot": "", "category": "", "details": ""}, '
        '"transaction": {"type": "ব্যয়" | "আয়", "amount": 0, "description": ""}, '
        '"reply": ""}\n'
        "Rules:\n"
        "- Set 'transcript' to the user's input text.\n"
        "- If adding class/tuition/routine, set intent='add_schedule' and fill schedule fields cleanly.\n"
        "- If logging income or expense/cost/fee, set intent='add_transaction' with positive numeric amount.\n"
        "- Otherwise set intent='chat' and write a clear helpful answer in 'reply'.\n"
        f"{lang_hint}"
    )
    models_to_try = ["gemini-3.5-flash-lite", "gemini-3.6-flash"]
    last_error = ""
    for model_name in models_to_try:
        try:
            response = ai_client.models.generate_content(
                model=model_name,
                contents=user_text,
                config=types.GenerateContentConfig(
                    system_instruction=system_instruction,
                    temperature=0.2,
                ),
            )
            parsed = parse_json_safely(response.text or "")
            if parsed and "intent" in parsed:
                if not parsed.get("transcript"):
                    parsed["transcript"] = user_text
                return parsed
        except Exception as exc:
            last_error = str(exc)
    return {"transcript": user_text, "intent": "chat", "reply": f"AI error: {last_error}"}


def reset_workspace(success_msg: str = ""):
    st.session_state.source_text = ""
    st.session_state.is_editing_text = False
    st.session_state.pending_action = None
    st.session_state.last_ai_reply = ""
    st.session_state.voice_key += 1
    st.session_state.text_key += 1
    st.session_state.flash_success = success_msg


def speak_text_widget(text_to_speak: str, btn_label: str, lang_code: str = "bn-BD"):
    safe_text = json.dumps(text_to_speak)
    safe_btn = json.dumps(btn_label)
    html_code = f"""
    <button onclick="speakNow()" style="padding:10px 18px;border-radius:12px;border:1px solid rgba(125,211,252,0.45);cursor:pointer;background:rgba(56,189,248,0.16);color:#e0f2fe;font-weight:700;font-size:14px;">
        <span id="btnLbl"></span>
    </button>
    <script>
    document.getElementById("btnLbl").innerText = {safe_btn};
    function speakNow() {{
        if (!('speechSynthesis' in window)) {{
            alert('Speech synthesis not supported in this browser.');
            return;
        }}
        window.speechSynthesis.cancel();
        const msg = new SpeechSynthesisUtterance({safe_text});
        msg.lang = "{lang_code}";
        msg.rate = 1.0;
        window.speechSynthesis.speak(msg);
    }}
    </script>
    """
    components.html(html_code, height=52)


for key, default_val in {
    "source_text": "",
    "is_editing_text": False,
    "pending_action": None,
    "last_ai_reply": "",
    "voice_key": 0,
    "text_key": 0,
    "flash_success": "",
    "generated_questions": "",
}.items():
    if key not in st.session_state:
        st.session_state[key] = default_val

ai_client, db_client = get_clients()

top_left, top_right = st.columns([3.5, 1.5])
with top_right:
    selected_lang = st.selectbox(
        TEXTS["বাংলা"]["lang_label"] + " / Language",
        ["বাংলা", "English"],
        index=0,
    )

t = TEXTS[selected_lang]
tts_lang = "bn-BD" if selected_lang == "বাংলা" else "en-US"

with top_left:
    st.markdown(
        f"""
        <div class="hero-banner">
            <h1 class="hero-title">{t["title"]}</h1>
            <p class="hero-sub">{t["subtitle"]}</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

rows = db_client.table("schedule").select("id, day_name, time_slot, category, details").order("id", desc=True).limit(50).execute()
tx_rows = db_client.table("transactions").select("id, entry_date, type, amount, description").order("id", desc=True).limit(200).execute()

routine_data = rows.data or []
tx_data = tx_rows.data or []

total_income = sum(float(r.get("amount", 0) or 0) for r in tx_data if r.get("type") in ("আয়", "Income"))
total_expense = sum(float(r.get("amount", 0) or 0) for r in tx_data if r.get("type") in ("ব্যয়", "Expense"))

m1, m2, m3 = st.columns(3)
m1.markdown(
    f'<div class="stat-box"><div class="stat-label">{t["stat_routine"]}</div><div class="stat-val">{len(routine_data)}</div></div>',
    unsafe_allow_html=True,
)
m2.markdown(
    f'<div class="stat-box"><div class="stat-label">{t["stat_income"]}</div><div class="stat-val">{total_income:,.0f}</div></div>',
    unsafe_allow_html=True,
)
m3.markdown(
    f'<div class="stat-box"><div class="stat-label">{t["stat_expense"]}</div><div class="stat-val">{total_expense:,.0f}</div></div>',
    unsafe_allow_html=True,
)

if st.session_state.flash_success:
    st.success(st.session_state.flash_success)
    st.session_state.flash_success = ""

tab_routine, tab_finance, tab_chat, tab_questions = st.tabs(t["tabs"])

with tab_routine:
    st.markdown('<div class="glass-card"><span class="badge-pill">ROUTINE MANAGER</span>', unsafe_allow_html=True)
    st.subheader(t["routine_sub"])
    with st.form("routine_form", clear_on_submit=True):
        col1, col2, col3 = st.columns(3)
        day_name = col1.selectbox(t["day_lbl"], t["days"])
        time_slot = col2.text_input(t["time_lbl"], placeholder=t["time_ph"])
        category = col3.selectbox(t["cat_lbl"], t["cats"])
        details = st.text_input(t["det_lbl"], placeholder=t["det_ph"])
        submitted = st.form_submit_button(t["add_routine"], type="primary", use_container_width=True)

        if submitted and time_slot.strip() and details.strip():
            db_client.table("schedule").insert({
                "day_name": day_name,
                "time_slot": time_slot.strip(),
                "category": category,
                "details": details.strip(),
            }).execute()
            st.success(t["routine_saved"])
            st.rerun()

    if routine_data:
        st.dataframe(routine_data, use_container_width=True)
    else:
        st.info(t["no_routine"])
    st.markdown("</div>", unsafe_allow_html=True)

with tab_finance:
    st.markdown('<div class="glass-card"><span class="badge-pill">FINANCE TRACKER</span>', unsafe_allow_html=True)
    st.subheader(t["fin_sub"])
    with st.form("finance_form", clear_on_submit=True):
        col1, col2, col3 = st.columns(3)
        tx_type = col1.selectbox(t["type_lbl"], t["tx_types"])
        amount = col2.number_input(t["amt_lbl"], min_value=1.0, step=10.0)
        description = col3.text_input(t["desc_lbl"], placeholder=t["desc_ph"])
        tx_submitted = st.form_submit_button(t["add_tx"], type="primary", use_container_width=True)

        if tx_submitted and description.strip():
            db_client.table("transactions").insert({
                "type": tx_type,
                "amount": float(amount),
                "description": description.strip(),
                "entry_date": date.today().isoformat(),
            }).execute()
            st.success(t["tx_saved"])
            st.rerun()

    if tx_data:
        df_tx = pd.DataFrame(tx_data)
        df_tx["parsed_date"] = pd.to_datetime(df_tx.get("entry_date"), errors="coerce").dt.date
        df_tx["amount_num"] = pd.to_numeric(df_tx.get("amount"), errors="coerce").fillna(0.0)
        valid_df = df_tx.dropna(subset=["parsed_date"]).copy()

        st.markdown("---")
        st.markdown(f"#### {t['period_hdr']}")

        modes = t["filter_modes"]
        filter_mode = st.radio(t["filter_mode_lbl"], modes, horizontal=True, key="tx_filter_mode")

        filtered_tx = valid_df

        if filter_mode == modes[0]:
            default_day = valid_df["parsed_date"].max() if not valid_df.empty else date.today()
            chosen_day = st.date_input(t["pick_day_lbl"], value=default_day, key="tx_single_day")
            filtered_tx = valid_df[valid_df["parsed_date"] == chosen_day]

        elif filter_mode == modes[1]:
            min_d = valid_df["parsed_date"].min() if not valid_df.empty else date.today() - timedelta(days=7)
            max_d = valid_df["parsed_date"].max() if not valid_df.empty else date.today()
            date_range = st.date_input(t["pick_range_lbl"], value=(min_d, max_d), key="tx_date_range")
            if isinstance(date_range, (list, tuple)) and len(date_range) == 2:
                start_d, end_d = date_range
                filtered_tx = valid_df[(valid_df["parsed_date"] >= start_d) & (valid_df["parsed_date"] <= end_d)]

        elif filter_mode == modes[2]:
            month_options = sorted({d.strftime("%Y-%m") for d in valid_df["parsed_date"]}, reverse=True)
            if month_options:
                chosen_month = st.selectbox(t["pick_month_lbl"], month_options, key="tx_month_sel")
                filtered_tx = valid_df[valid_df["parsed_date"].apply(lambda d: d.strftime("%Y-%m") == chosen_month)]
            else:
                filtered_tx = valid_df.iloc[0:0]

        p_income = filtered_tx[filtered_tx["type"].isin(["আয়", "Income"])]["amount_num"].sum()
        p_expense = filtered_tx[filtered_tx["type"].isin(["ব্যয়", "Expense"])]["amount_num"].sum()
        p_balance = p_income - p_expense

        c_sum1, c_sum2, c_sum3 = st.columns(3)
        c_sum1.metric(t["p_income_lbl"], f"{p_income:,.0f}")
        c_sum2.metric(t["p_expense_lbl"], f"{p_expense:,.0f}")
        c_sum3.metric(t["p_balance_lbl"], f"{p_balance:,.0f}")

        display_cols = [c for c in ["entry_date", "type", "amount", "description"] if c in filtered_tx.columns]
        if not filtered_tx.empty and display_cols:
            st.dataframe(filtered_tx[display_cols], use_container_width=True)
        else:
            st.info(t["no_period_tx"])
    else:
        st.info(t["no_tx"])
    st.markdown("</div>", unsafe_allow_html=True)

with tab_chat:
    head_l, head_r = st.columns([3.5, 1.5])
    with head_l:
        st.subheader(t["chat_sub"])
    with head_r:
        if st.button(t["fresh_btn"], use_container_width=True, key="manual_fresh_btn"):
            reset_workspace()
            st.rerun()

    st.caption(t["quick_lbl"])
    chip_cols = st.columns(3)
    for idx, (chip_title, chip_cmd) in enumerate(t["q_chips"]):
        if chip_cols[idx].button(chip_title, use_container_width=True, key=f"qchip_{idx}"):
            with st.spinner(t["text_processing"]):
                res = text_to_action_or_chat(ai_client, chip_cmd, t["ai_lang_hint"])
            st.session_state.source_text = res.get("transcript", chip_cmd)
            st.session_state.is_editing_text = False
            if res.get("intent") in ("add_schedule", "add_transaction"):
                st.session_state.pending_action = res
                st.session_state.last_ai_reply = ""
            else:
                st.session_state.pending_action = None
                st.session_state.last_ai_reply = res.get("reply", "")
            st.rerun()

    col_v, col_t = st.columns(2)

    with col_v:
        st.markdown('<div class="glass-card"><span class="badge-pill">VOICE PIPELINE</span>', unsafe_allow_html=True)
        audio_val = st.audio_input(t["audio_lbl"], key=f"voice_rec_{st.session_state.voice_key}")
        if st.button(t["voice_submit_btn"], type="primary", use_container_width=True):
            if audio_val is None:
                st.warning(t["no_audio"])
            else:
                with st.spinner(t["voice_processing"]):
                    audio_bytes = audio_val.getvalue()
                    mime = getattr(audio_val, "type", None) or "audio/wav"
                    res = voice_to_action_or_chat(ai_client, audio_bytes, mime, t["ai_lang_hint"])
                st.session_state.source_text = res.get("transcript", "")
                st.session_state.is_editing_text = False
                if res.get("intent") in ("add_schedule", "add_transaction"):
                    st.session_state.pending_action = res
                    st.session_state.last_ai_reply = ""
                else:
                    st.session_state.pending_action = None
                    st.session_state.last_ai_reply = res.get("reply", "")
        st.markdown("</div>", unsafe_allow_html=True)

    with col_t:
        st.markdown('<div class="glass-card"><span class="badge-pill">TEXT COMMAND</span>', unsafe_allow_html=True)
        typed_input = st.text_area(
            t["prompt_lbl"],
            height=115,
            placeholder=t["prompt_ph"],
            key=f"typed_box_{st.session_state.text_key}",
        )
        if st.button(t["text_submit_btn"], use_container_width=True):
            if not typed_input.strip():
                st.warning(t["empty_prompt"])
            else:
                with st.spinner(t["text_processing"]):
                    res = text_to_action_or_chat(ai_client, typed_input.strip(), t["ai_lang_hint"])
                st.session_state.source_text = res.get("transcript", typed_input.strip())
                st.session_state.is_editing_text = False
                if res.get("intent") in ("add_schedule", "add_transaction"):
                    st.session_state.pending_action = res
                    st.session_state.last_ai_reply = ""
                else:
                    st.session_state.pending_action = None
                    st.session_state.last_ai_reply = res.get("reply", "")
        st.markdown("</div>", unsafe_allow_html=True)

    pending = st.session_state.pending_action
    if pending:
        intent = pending.get("intent")
        st.markdown('<div class="glass-card"><span class="badge-pill">CONFIRMATION</span>', unsafe_allow_html=True)
        st.markdown(f"### {t['confirm_title']}")
        if st.session_state.source_text:
            st.caption(f"“{st.session_state.source_text}”")

        if intent == "add_schedule":
            sch = pending.get("schedule", {})
            st.markdown(
                f"- **{t['day_lbl']}:** {sch.get('day_name') or t['days'][0]}\n"
                f"- **{t['time_lbl']}:** {sch.get('time_slot') or 'নির্ধারিত সময়'}\n"
                f"- **{t['cat_lbl']}:** {sch.get('category') or 'অন্যান্য'}\n"
                f"- **{t['det_lbl']}:** {sch.get('details') or st.session_state.source_text}"
            )
        elif intent == "add_transaction":
            tx = pending.get("transaction", {})
            st.markdown(
                f"- **{t['type_lbl']}:** {tx.get('type') or 'ব্যয়'}\n"
                f"- **{t['amt_lbl']}:** {tx.get('amount') or 0}\n"
                f"- **{t['desc_lbl']}:** {tx.get('description') or st.session_state.source_text}"
            )

        c_save, c_edit, c_cancel = st.columns([2, 1.5, 1.5])
        with c_save:
            if st.button(t["save_btn"], type="primary", use_container_width=True, key="confirm_save_btn"):
                if intent == "add_schedule":
                    sch = pending.get("schedule", {})
                    db_client.table("schedule").insert({
                        "day_name": sch.get("day_name") or t["days"][0],
                        "time_slot": sch.get("time_slot") or "নির্ধারিত সময়",
                        "category": sch.get("category") or "অন্যান্য",
                        "details": sch.get("details") or st.session_state.source_text,
                    }).execute()
                    reset_workspace(t["cmd_saved"])
                    st.rerun()
                elif intent == "add_transaction":
                    tx = pending.get("transaction", {})
                    try:
                        amt_val = float(tx.get("amount", 0))
                    except (TypeError, ValueError):
                        amt_val = 0.0
                    if amt_val > 0:
                        tx_kind = tx.get("type") if tx.get("type") in ("ব্যয়", "আয়", "Expense", "Income") else "ব্যয়"
                        db_client.table("transactions").insert({
                            "type": tx_kind,
                            "amount": amt_val,
                            "description": tx.get("description") or st.session_state.source_text,
                            "entry_date": date.today().isoformat(),
                        }).execute()
                        reset_workspace(t["cmd_saved"])
                        st.rerun()
                    else:
                        st.warning("সঠিক টাকার পরিমাণ পাওয়া যায়নি। এডিট করে আবার সাবমিট করো।")

        with c_edit:
            if st.button(t["edit_btn"], use_container_width=True, key="open_edit_btn"):
                st.session_state.is_editing_text = True
                st.rerun()

        with c_cancel:
            if st.button(t["cancel_btn"], use_container_width=True, key="cancel_pending_btn"):
                reset_workspace()
                st.rerun()

        if st.session_state.is_editing_text:
            edited_val = st.text_area(
                t["edit_box_lbl"],
                value=st.session_state.source_text,
                height=80,
                key="edit_source_area",
            )
            if st.button(t["reprocess_btn"], use_container_width=True, key="reprocess_edited_btn"):
                if edited_val.strip():
                    with st.spinner(t["text_processing"]):
                        new_res = text_to_action_or_chat(ai_client, edited_val.strip(), t["ai_lang_hint"])
                    st.session_state.source_text = edited_val.strip()
                    st.session_state.is_editing_text = False
                    if new_res.get("intent") in ("add_schedule", "add_transaction"):
                        st.session_state.pending_action = new_res
                        st.session_state.last_ai_reply = ""
                    else:
                        st.session_state.pending_action = None
                        st.session_state.last_ai_reply = new_res.get("reply", "")
                    st.rerun()

        st.markdown("</div>", unsafe_allow_html=True)

    if st.session_state.last_ai_reply:
        st.markdown('<div class="glass-card"><span class="badge-pill">AI RESPONSE</span>', unsafe_allow_html=True)
        st.markdown(st.session_state.last_ai_reply)
        c_act1, c_act2 = st.columns([1.5, 1.5])
        with c_act1:
            if st.session_state.source_text:
                if st.button(t["edit_btn"], key="edit_chat_text_btn"):
                    st.session_state.is_editing_text = True
                    st.rerun()
        with c_act2:
            if st.button(t["fresh_btn"], key="fresh_after_reply_btn"):
                reset_workspace()
                st.rerun()
        speak_text_widget(st.session_state.last_ai_reply, t["speak_label"], tts_lang)
        if st.session_state.is_editing_text:
            edited_chat = st.text_area(t["edit_box_lbl"], value=st.session_state.source_text, height=80, key="edit_chat_area")
            if st.button(t["reprocess_btn"], key="reprocess_chat_btn"):
                if edited_chat.strip():
                    with st.spinner(t["text_processing"]):
                        new_res = text_to_action_or_chat(ai_client, edited_chat.strip(), t["ai_lang_hint"])
                    st.session_state.source_text = edited_chat.strip()
                    st.session_state.is_editing_text = False
                    if new_res.get("intent") in ("add_schedule", "add_transaction"):
                        st.session_state.pending_action = new_res
                        st.session_state.last_ai_reply = ""
                    else:
                        st.session_state.pending_action = None
                        st.session_state.last_ai_reply = new_res.get("reply", "")
                    st.rerun()
        st.markdown("</div>", unsafe_allow_html=True)

with tab_questions:
    st.subheader(t["q_sub"])
    st.markdown('<div class="glass-card"><span class="badge-pill">QUESTION GENERATOR</span>', unsafe_allow_html=True)

    uploaded_doc = st.file_uploader(
        t["upload_lbl"],
        type=["pdf", "png", "jpg", "jpeg", "webp", "docx"],
    )

    c_q1, c_q2, c_q3 = st.columns(3)
    selected_q_type = c_q1.selectbox(t["q_type_lbl"], t["q_types"])
    q_count = c_q2.number_input(t["q_count_lbl"], min_value=1, max_value=30, value=10, step=1)
    q_level = c_q3.text_input(t["q_level_lbl"], placeholder=t["q_level_ph"])

    q_inst = st.text_area(t["q_inst_lbl"], height=75, placeholder=t["q_inst_ph"])

    if st.button(t["gen_q_btn"], type="primary", use_container_width=True):
        if uploaded_doc is None:
            st.warning(t["no_file_err"])
        else:
            with st.spinner(t["gen_q_spin"]):
                ok, out_text = generate_questions_from_upload(
                    ai_client=ai_client,
                    uploaded_file=uploaded_doc,
                    q_type=selected_q_type,
                    q_count=int(q_count),
                    q_level=q_level.strip(),
                    q_inst=q_inst.strip(),
                    lang_hint=t["ai_lang_hint"],
                )
            if not ok and out_text == "EMPTY_DOCX":
                st.warning(t["empty_docx_err"])
            else:
                st.session_state.generated_questions = out_text

    st.markdown("</div>", unsafe_allow_html=True)

    if st.session_state.generated_questions:
        st.markdown('<div class="glass-card"><span class="badge-pill">QUESTION PAPER</span>', unsafe_allow_html=True)
        st.markdown(f"### {t['q_out_title']}")
        st.markdown(st.session_state.generated_questions)
        st.download_button(
            label=t["dl_md_btn"],
            data=st.session_state.generated_questions.encode("utf-8"),
            file_name="misham_questions.md",
            mime="text/markdown",
        )
        st.markdown("</div>", unsafe_allow_html=True)
