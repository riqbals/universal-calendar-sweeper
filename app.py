import streamlit as st
import google.generativeai as genai
import pandas as pd
from pypdf import PdfReader
from docx import Document
from PIL import Image
import datetime
import json
import urllib.parse
import os
try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

st.set_page_config(page_title="Universal Calendar Sweeper", page_icon="📅", layout="wide")

st.markdown("""
<style>
    /* Hide Streamlit default footer and main menu */
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    header {background-color: transparent !important;}
    [data-testid="stHeader"] {background-color: transparent !important;}
    .stApp > header > div > div:last-child {display: none;}
    
    /* Premium Modern Typography */
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600&family=Outfit:wght@500;700;800&display=swap');
    
    html, body, [class*="css"] {
        font-family: 'Inter', sans-serif;
    }
    
    /* Subtle Animated Background for the App */
    .stApp {
        background: linear-gradient(135deg, #f6f8fd 0%, #f1f5f9 100%);
    }
    @media (prefers-color-scheme: dark) {
        .stApp {
            background: linear-gradient(135deg, #0f172a 0%, #1e293b 100%);
        }
    }

    /* Gradient Title */
    h1 {
        font-family: 'Outfit', sans-serif !important;
        background: linear-gradient(90deg, #3b82f6 0%, #10b981 100%);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        font-weight: 800 !important;
        letter-spacing: -1px;
    }
    
    /* Modernize inputs and text areas */
    .stTextInput > div > div > input,
    .stTextArea > div > div > textarea {
        border-radius: 12px;
        border: 1px solid rgba(148, 163, 184, 0.3);
        padding: 16px;
        background: rgba(255, 255, 255, 0.7);
        backdrop-filter: blur(10px);
        transition: all 0.3s cubic-bezier(0.4, 0, 0.2, 1);
        box-shadow: inset 0 2px 4px rgba(0,0,0,0.02);
    }
    @media (prefers-color-scheme: dark) {
        .stTextInput > div > div > input,
        .stTextArea > div > div > textarea {
            background: rgba(15, 23, 42, 0.6);
            border: 1px solid rgba(255, 255, 255, 0.1);
            color: #f8fafc;
        }
    }
    .stTextInput > div > div > input:focus,
    .stTextArea > div > div > textarea:focus {
        border-color: #10b981;
        background: #ffffff;
        box-shadow: 0 0 0 4px rgba(16, 185, 129, 0.15);
        outline: none;
    }
    @media (prefers-color-scheme: dark) {
        .stTextInput > div > div > input:focus,
        .stTextArea > div > div > textarea:focus {
            background: rgba(30, 41, 59, 0.9);
        }
    }
    
    /* Sweep Button (Streamlit default buttons) */
    .stButton > button {
        border-radius: 12px;
        border: none;
        background: linear-gradient(135deg, #3b82f6 0%, #10b981 100%);
        color: white !important;
        font-weight: 600;
        letter-spacing: 0.5px;
        padding: 12px 28px;
        transition: all 0.3s ease;
        box-shadow: 0 4px 15px rgba(16, 185, 129, 0.3);
    }
    .stButton > button:hover {
        transform: translateY(-2px) scale(1.02);
        box-shadow: 0 8px 25px rgba(16, 185, 129, 0.4);
        border: none;
    }
    
    /* Glassmorphism Event Cards */
    .event-card {
        background: rgba(255, 255, 255, 0.7);
        backdrop-filter: blur(16px);
        -webkit-backdrop-filter: blur(16px);
        border: 1px solid rgba(255, 255, 255, 0.8);
        border-radius: 20px;
        padding: 28px;
        margin-bottom: 24px;
        display: flex;
        justify-content: space-between;
        align-items: center;
        box-shadow: 0 10px 40px rgba(0, 0, 0, 0.04);
        transition: all 0.4s cubic-bezier(0.175, 0.885, 0.32, 1.275);
    }
    @media (prefers-color-scheme: dark) {
        .event-card {
            background: rgba(30, 41, 59, 0.6);
            border: 1px solid rgba(255, 255, 255, 0.08);
            box-shadow: 0 10px 40px rgba(0, 0, 0, 0.3);
        }
    }
    .event-card:hover {
        transform: translateY(-5px);
        box-shadow: 0 15px 35px rgba(0, 0, 0, 0.08);
        border-color: rgba(255, 255, 255, 1);
    }
    @media (prefers-color-scheme: dark) {
        .event-card:hover {
            box-shadow: 0 15px 35px rgba(0, 0, 0, 0.5);
            border-color: rgba(255, 255, 255, 0.2);
        }
    }
    .event-details h3 {
        margin-top: 0;
        margin-bottom: 10px;
        font-family: 'Outfit', sans-serif;
        font-weight: 700;
        font-size: 1.4rem;
        color: #0f172a;
    }
    @media (prefers-color-scheme: dark) {
        .event-details h3 { color: #f8fafc; }
    }
    .event-details p {
        margin: 6px 0;
        font-size: 1rem;
        color: #475569;
        line-height: 1.5;
    }
    @media (prefers-color-scheme: dark) {
        .event-details p { color: #cbd5e1; }
    }
    
    /* Add to Calendar Button inside Card */
    .add-btn {
        background: linear-gradient(135deg, #6366f1 0%, #a855f7 100%);
        color: white !important;
        padding: 14px 28px;
        text-decoration: none;
        border-radius: 12px;
        font-weight: 600;
        letter-spacing: 0.5px;
        box-shadow: 0 4px 15px rgba(168, 85, 247, 0.3);
        transition: all 0.3s ease;
        white-space: nowrap;
        display: inline-block;
    }
    .add-btn:hover {
        transform: translateY(-3px);
        box-shadow: 0 8px 25px rgba(168, 85, 247, 0.4);
    }
    
    /* Clean up Tabs */
    .stTabs [data-baseweb="tab-list"] {
        gap: 32px;
        background-color: transparent;
    }
    .stTabs [data-baseweb="tab"] {
        height: 50px;
        font-family: 'Outfit', sans-serif;
        font-weight: 600;
        font-size: 1.1rem;
        background-color: transparent;
    }
    .stTabs [aria-selected="true"] {
        color: #3b82f6 !important;
        border-bottom-color: #3b82f6 !important;
        border-bottom-width: 3px !important;
    }
    
    /* Responsive Adjustments */
    @media (max-width: 768px) {
        .event-card {
            flex-direction: column;
            align-items: flex-start;
            gap: 20px;
        }
        .add-btn {
            width: 100%;
            text-align: center;
        }
    }
</style>
""", unsafe_allow_html=True)

col_title, col_settings = st.columns([8, 2])
with col_title:
    st.markdown("<h1 style='display: flex; align-items: center; gap: 12px;'><span style='-webkit-background-clip: none; -webkit-text-fill-color: initial;'>📅</span> Universal Calendar Sweeper</h1>", unsafe_allow_html=True)
with col_settings:
    st.write("")
    st.write("")
    with st.popover("⚙️ Settings", use_container_width=True):
        recur_weeks = st.number_input("Schedule Length (Weeks)", min_value=1, max_value=52, value=14, help="How many weeks should weekly events repeat? (Ignored for one-off events)")

# Try to get API key from environment variables or Streamlit secrets
api_key = os.environ.get("GEMINI_API_KEY")
if not api_key:
    try:
        api_key = st.secrets.get("GEMINI_API_KEY")
    except Exception:
        api_key = None

if api_key:
    genai.configure(api_key=api_key)
else:
    with st.sidebar:
        st.info("💡 **Developer Note:** Add `GEMINI_API_KEY` to your `.env` file or Streamlit Secrets to automatically hide this API key input.")
        api_key = st.text_input("Gemini API Key", type="password")
        if api_key:
            genai.configure(api_key=api_key)

tab1, tab2 = st.tabs(["Paste Text/Chat", "Upload File"])

def parse_with_gemini(content, mime_type=None):
    if not api_key:
        st.error("Please enter your Gemini API Key in the sidebar.")
        return None
    
    # Dynamically find a valid model to prevent 404 errors
    available_models = []
    for m in genai.list_models():
        if 'generateContent' in m.supported_generation_methods:
            available_models.append(m.name)
            
    if not available_models:
        st.error("No generateContent models found for this API Key.")
        return None
        
    # Prefer flash, then pro, then anything else
    model_name = next((m for m in available_models if 'flash' in m.lower()), None)
    if not model_name:
        model_name = next((m for m in available_models if 'pro' in m.lower()), available_models[0])
        
    # Strip "models/" prefix since GenerativeModel handles it
    if model_name.startswith("models/"):
        model_name = model_name[7:]
        
    model = genai.GenerativeModel(model_name)
    
    today = datetime.datetime.now()
    day_of_week = today.strftime('%A')
    date_str = today.strftime('%Y-%m-%d')
    
    system_prompt = f"""
    You are an expert at extracting schedule information from various formats.
    Today's date is {date_str} and it is a {day_of_week}.
    Extract any academic schedules, exam dates, assignment deadlines, or class changes from the input.
    Return a PURE, VALID JSON array (and nothing else) matching this schema:
    [
      {{
        "title": "Name of the assignment, exam, or makeup class",
        "date": "YYYY-MM-DD",
        "time": "HH:MM",
        "notes": "Additional instructions, room number, or lecturer notes",
        "is_recurring": true or false (set to true ONLY if this is a regular weekly class schedule, set to false for exams, assignments, or one-off events)
      }}
    ]
    For the time, use 24-hour format and default to "08:00" if unspecified.
    Do not wrap the response in markdown blocks like ```json. Just return the raw JSON array.
    """
    
    try:
        import re
        generation_config = {"response_mime_type": "application/json"}
        
        if mime_type and mime_type.startswith('image/'):
            response = model.generate_content(
                [system_prompt, content],
                generation_config=generation_config
            )
        else:
            response = model.generate_content(
                system_prompt + "\n\nInput content:\n" + str(content),
                generation_config=generation_config
            )
            
        result_text = response.text.strip()
        
        with st.expander("🔍 Debug: Raw Gemini Output (JSON)"):
            st.code(result_text)
            
        # Strip markdown safely using regex just in case
        result_text = re.sub(r'^```(?:json)?\s*', '', result_text, flags=re.IGNORECASE)
        result_text = re.sub(r'\s*```$', '', result_text)
            
        return json.loads(result_text.strip())
    except Exception as e:
        st.error(f"Error parsing with Gemini: {e}")
        return None

def extract_text_from_file(uploaded_file):
    name = uploaded_file.name.lower()
    if name.endswith('.pdf'):
        reader = PdfReader(uploaded_file)
        text = ""
        for page in reader.pages:
            text += page.extract_text() + "\n"
        return text
    elif name.endswith('.docx'):
        doc = Document(uploaded_file)
        text = "\n".join([para.text for para in doc.paragraphs])
        return text
    elif name.endswith('.xlsx'):
        df = pd.read_excel(uploaded_file)
        return df.to_string()
    elif name.endswith('.csv'):
        df = pd.read_csv(uploaded_file)
        return df.to_string()
    return None

def generate_google_calendar_url(event, recur_weeks):
    title = urllib.parse.quote(event.get('title', 'Event'))
    date_str = event.get('date', '')
    time_str = event.get('time', '08:00')
    notes = urllib.parse.quote(event.get('notes', ''))
    
    try:
        start_dt = datetime.datetime.strptime(f"{date_str} {time_str}", "%Y-%m-%d %H:%M")
        end_dt = start_dt + datetime.timedelta(hours=1)
        
        start_format = start_dt.strftime("%Y%m%dT%H%M%S")
        end_format = end_dt.strftime("%Y%m%dT%H%M%S")
        
        url = f"https://calendar.google.com/calendar/render?action=TEMPLATE&text={title}&dates={start_format}/{end_format}&details={notes}"
        
        if event.get('is_recurring', False):
            url += f"&recur=RRULE:FREQ=WEEKLY;COUNT={recur_weeks}"
            
        return url
    except Exception as e:
        return "#"

def render_events(events, recur_weeks):
    if not events:
        st.info("No events found.")
        return
        
    # 1. Deduplicate exact matches (prevent redundant schedules)
    unique_events = []
    seen_exact = set()
    for e in events:
        # Create a unique identifier for the event
        identifier = (str(e.get('title')).lower().strip(), e.get('date'), e.get('time'))
        if identifier not in seen_exact:
            seen_exact.add(identifier)
            unique_events.append(e)
            
    # 2. Detect time conflicts (different events at the same time)
    time_slots = {}
    for e in unique_events:
        slot = (e.get('date'), e.get('time'))
        # Only count valid date/times towards conflicts
        if slot[0] != 'N/A' and slot[1] != 'N/A':
            time_slots[slot] = time_slots.get(slot, 0) + 1
        
    for event in unique_events:
        url = generate_google_calendar_url(event, recur_weeks)
        title = event.get('title', 'Untitled Event')
        date = event.get('date', 'N/A')
        time = event.get('time', 'N/A')
        notes = event.get('notes', 'None')
        
        # Check if this specific event shares a time slot with another event
        slot = (date, time)
        has_conflict = time_slots.get(slot, 0) > 1
        
        recurring_badge = '<span style="background:#e8f0fe; color:#1967d2; padding:2px 8px; border-radius:12px; font-size:12px; font-weight:600; margin-left:8px;">🔁 Weekly</span>' if event.get('is_recurring') else ''
        conflict_badge = '<span style="background:#fce8e6; color:#d93025; padding:2px 8px; border-radius:12px; font-size:12px; font-weight:600; margin-left:8px;" title="Another event is scheduled at this exact time!">⚠️ Time Conflict</span>' if has_conflict else ''
        
        st.markdown(f"""
        <div class="event-card">
            <div class="event-details">
                <h3>{title} {recurring_badge} {conflict_badge}</h3>
                <p>📅 <b>Date:</b> {date} &nbsp;&nbsp; 🕒 <b>Time:</b> {time}</p>
                <p>📝 <b>Notes:</b> {notes}</p>
            </div>
            <div>
                <a href="{url}" target="_blank" class="add-btn">+ Add to Google Calendar</a>
            </div>
        </div>
        """, unsafe_allow_html=True)

with tab1:
    text_input = st.text_area("Paste schedule text or chat history here:", height=200)
    if st.button("Sweep Schedules ✨", key="text_btn"):
        if text_input:
            with st.spinner("Analyzing text..."):
                events = parse_with_gemini(text_input)
                if events is not None:
                    render_events(events, recur_weeks)
        else:
            st.warning("Please enter some text.")

with tab2:
    uploaded_file = st.file_uploader("Upload a file", type=['png', 'jpg', 'jpeg', 'pdf', 'docx', 'xlsx', 'csv'])
    if st.button("Sweep Schedules ✨", key="file_btn"):
        if uploaded_file is not None:
            with st.spinner("Analyzing file..."):
                if uploaded_file.name.lower().endswith(('.png', '.jpg', '.jpeg')):
                    image = Image.open(uploaded_file)
                    events = parse_with_gemini(image, mime_type=f"image/{uploaded_file.name.split('.')[-1]}")
                else:
                    text = extract_text_from_file(uploaded_file)
                    if text and text.strip():
                        with st.expander("🔍 Debug: Raw Extracted Text from File"):
                            st.text(text[:3000] + ("..." if len(text) > 3000 else ""))
                        events = parse_with_gemini(text)
                    else:
                        st.error("Could not extract any readable text from this file. If it's a scanned PDF, try converting it to an image first.")
                        events = None
                
                if events is not None:
                    render_events(events, recur_weeks)
        else:
            st.warning("Please upload a file.")
