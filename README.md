# 📅 Universal Calendar Sweeper

A stunning, minimalist AI-powered web application that extracts events, schedules, deadlines, and meetings from raw text, images, PDFs, and spreadsheets, and converts them into one-click "Add to Google Calendar" links.

Built with **Streamlit**, **Google Gemini 1.5**, and an ultra-premium glassmorphism user interface.

## ✨ Features

- **Multi-Format Extraction:** Seamlessly parses raw text, `.pdf`, `.docx`, `.csv`, `.xlsx`, and images (`.png`, `.jpg`).
- **AI-Powered:** Uses Google's native multimodal Gemini LLMs to contextually understand schedules, even when they say "Next Friday".
- **Dynamic Model Discovery:** Automatically hooks into the best `generateContent` model available for your Gemini API key (resolves any regional 404 endpoint errors).
- **Smart Recurring Events:** Set the default "Schedule Length" and the AI will intelligently attach recurring `RRULE` URL parameters for your weekly classes and meetings.
- **Conflict Detection:** Silently deduplicates redundant event logs and prominently displays a `⚠️ Time Conflict` badge if two events are scheduled at the exact same time.
- **Premium UI/UX:** Ultra-modern glassmorphism design with backdrop blurs, fluid mesh gradients, custom Google fonts, and deep dark-mode compatibility.

## 🚀 Quick Start (Local Setup)

1. **Clone the repository:**
   ```bash
   git clone https://github.com/riqbals/universal-calendar-sweeper.git
   cd universal-calendar-sweeper
   ```

2. **Install dependencies:**
   ```bash
   pip install -r requirements.txt
   ```

3. **Configure API Key (Optional but recommended):**
   Create a `.env` file in the root directory and add your Google Gemini API Key:
   ```env
   GEMINI_API_KEY="your-api-key-here"
   ```
   *(If you don't add a `.env` file, the app will safely prompt you for a key via the UI.)*

4. **Run the App:**
   ```bash
   streamlit run app.py
   ```

## 🌍 Deployment

To deploy this app on **Streamlit Community Cloud** so your friends can use it without entering a key:
1. Push this repository to GitHub.
2. Go to [share.streamlit.io](https://share.streamlit.io/) and create a new app linked to this repo.
3. In the **Advanced Settings -> Secrets** section, add your Gemini API Key:
   ```toml
   GEMINI_API_KEY = "your-api-key-here"
   ```
4. Deploy! The sidebar API input will automatically hide itself when the secret is detected on the server.
