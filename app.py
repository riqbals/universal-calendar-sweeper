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
    header {background-color: transparent;}
    [data-testid="stHeader"] {background-color: transparent;}
    .stApp > header > div > div:last-child {display: none;} /* Hides just the top right menu */
    
    /* Global modern typography */
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');
    html, body, [class*="css"] {
        font-family: 'Inter', sans-serif;
    }
    
    /* Modernize inputs and buttons */
    .stTextInput > div > div > input,
    .stTextArea > div > div > textarea {
        border-radius: 8px;
        border: 1px solid var(--faded-text-color);
        padding: 12px;
        transition: all 0.3s ease;
    }
    .stTextInput > div > div > input:focus,
    .stTextArea > div > div > textarea:focus {
        border-color: #34A853;
        box-shadow: 0 0 0 2px rgba(52, 168, 83, 0.2);
    }
    
    .stButton > button {
        border-radius: 8px;
        border: 1px solid transparent;
        background-color: #f0f2f6;
        color: #31333F;
        font-weight: 500;
        padding: 12px 24px;
        transition: all 0.2s ease;
    }
    @media (prefers-color-scheme: dark) {
        .stButton > button {
            background-color: #2b2b36;
            color: #fafafa;
        }
    }
    .stButton > button:hover {
        transform: translateY(-2px);
        box-shadow: 0 4px 12px rgba(0,0,0,0.1);
        border-color: #34A853;
        color: #34A853;
    }
    
    /* Custom Event Card */
    .event-card {
        background-color: var(--secondary-background-color);
        border: 1px solid var(--faded-text-color);
        border-radius: 12px;
        padding: 24px;
        margin-bottom: 24px;
        display: flex;
        justify-content: space-between;
        align-items: center;
        box-shadow: 0 4px 6px rgba(0,0,0,0.02);
        transition: transform 0.2s ease, box-shadow 0.2s ease;
    }
    .event-card:hover {
        transform: translateY(-2px);
        box-shadow: 0 8px 16px rgba(0,0,0,0.06);
    }
    .event-details h3 {
        margin-top: 0;
        margin-bottom: 8px;
        font-weight: 600;
        font-size: 1.25rem;
    }
    .event-details p {
        margin: 4px 0;
        font-size: 0.95rem;
        color: var(--text-color);
        opacity: 0.9;
    }
    .add-btn {
        background-color: #34A853;
        color: white !important;
        padding: 12px 24px;
        text-decoration: none;
        border-radius: 8px;
        font-weight: 600;
        box-shadow: 0 4px 6px rgba(52, 168, 83, 0.2);
        transition: transform 0.2s ease, box-shadow 0.2s ease;
        white-space: nowrap;
    }
    .add-btn:hover {
        transform: translateY(-2px);
        box-shadow: 0 6px 12px rgba(52, 168, 83, 0.3);
    }
    
    /* Responsive Adjustments */
    @media (max-width: 768px) {
        .event-card {
            flex-direction: column;
            align-items: flex-start;
            gap: 16px;
        }
        .add-btn {
            width: 100%;
            text-align: center;
        }
    }
</style>
""", unsafe_allow_html=True)

st.title("📅 Universal Calendar Sweeper")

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
        st.info("💡 **Developer Note:** Add `GEMINI_API_KEY` to your `.env` file or Streamlit Secrets to automatically hide this sidebar for your users.")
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
        "notes": "Additional instructions, room number, or lecturer notes"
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

def generate_google_calendar_url(event):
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
        return url
    except Exception as e:
        return "#"

def render_events(events):
    if not events:
        st.info("No events found.")
        return
        
    for event in events:
        url = generate_google_calendar_url(event)
        title = event.get('title', 'Untitled Event')
        date = event.get('date', 'N/A')
        time = event.get('time', 'N/A')
        notes = event.get('notes', 'None')
        
        st.markdown(f"""
        <div class="event-card">
            <div class="event-details">
                <h3>{title}</h3>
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
                    render_events(events)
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
                    render_events(events)
        else:
            st.warning("Please upload a file.")
