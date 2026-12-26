import streamlit as st
import json
import re
import datetime
import time
import base64
import os
import requests
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go

# ==========================================
# CONFIG
# ==========================================
st.set_page_config(
    page_title="AI Study Planner Pro",
    page_icon="📚",
    layout="wide",
    initial_sidebar_state="collapsed"
)

USERS_FILE = "users_db.xlsx"
SUBJECTS_FILE = "subjects_db.xlsx"
LOGS_FILE = "logs_db.xlsx"

PRIORITY_ORDER = {"High": 0, "Medium": 1, "Low": 2}
PRIORITY_COLOR = {"High": "#F87171", "Medium": "#FBBF24", "Low": "#34D399"}

QUOTES = [
    "Small daily improvements lead to staggering long-term results.",
    "Discipline is choosing between what you want now and what you want most.",
    "The expert in anything was once a beginner.",
    "Focus on progress, not perfection.",
    "Your future is created by what you do today, not tomorrow.",
    "A little progress each day adds up to big results.",
    "Consistency beats intensity.",
    "Study smart, not just hard.",
    "Every hour of focused work is an investment in yourself.",
    "Done is better than perfect -- keep moving forward.",
]

BEEP_B64 = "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"

def book_icon(size=32):
    return f'''<svg width="{size}" height="{size}" viewBox="0 0 24 24" xmlns="http://www.w3.org/2000/svg" style="vertical-align:middle;flex-shrink:0;">
    <rect x="3" y="4" width="7.5" height="16" rx="1.5" fill="#38BDF8"/>
    <rect x="13.5" y="4" width="7.5" height="16" rx="1.5" fill="#818CF8"/>
    <rect x="10.6" y="4" width="2.8" height="16" fill="#34D399"/>
    </svg>'''


# ==========================================
# EXCEL DATABASE FUNCTIONS
# ==========================================
def init_excel_db():
    if not os.path.exists(USERS_FILE):
        pd.DataFrame(columns=["Username", "Password", "Join_Date"]).to_excel(USERS_FILE, index=False)
    
    if not os.path.exists(SUBJECTS_FILE):
        pd.DataFrame(columns=[
            "Username", "Name", "Duration", "Priority", "Category", 
            "Deadline", "Completed", "Added_Date"
        ]).to_excel(SUBJECTS_FILE, index=False)
        
    if not os.path.exists(LOGS_FILE):
        pd.DataFrame(columns=["Username", "Date", "Minutes"]).to_excel(LOGS_FILE, index=False)

def register_user(username, password):
    df = pd.read_excel(USERS_FILE)
    if username in df['Username'].values:
        return False
    new_user = pd.DataFrame([{"Username": username, "Password": password, "Join_Date": datetime.date.today().isoformat()}])
    df = pd.concat([df, new_user], ignore_index=True)
    df.to_excel(USERS_FILE, index=False)
    return True

def authenticate_user(username, password):
    df = pd.read_excel(USERS_FILE)
    user = df[(df['Username'] == username) & (df['Password'] == password)]
    return not user.empty

def load_user_subjects(username):
    df = pd.read_excel(SUBJECTS_FILE)
    user_df = df[df['Username'] == username].copy()
    user_df = user_df.rename(columns={"Name": "name", "Duration": "duration", "Priority": "priority", "Category": "category", "Deadline": "deadline", "Completed": "completed", "Added_Date": "added"})
    # Excel ke khali cells NaN (float) ban jaate hain, unhe saaf text banao
    for col in ["name", "category", "deadline", "added", "priority"]:
        user_df[col] = user_df[col].astype(object).where(user_df[col].notna(), "").map(lambda v: str(v).strip())
    user_df["deadline"] = user_df["deadline"].str[:10]  # sirf YYYY-MM-DD
    user_df["priority"] = user_df["priority"].replace("", "Medium")
    user_df["duration"] = pd.to_numeric(user_df["duration"], errors="coerce").fillna(60).astype(int)
    user_df["completed"] = user_df["completed"].fillna(False).astype(bool)
    return user_df.to_dict('records')

def save_user_subjects(username, current_subjects):
    df = pd.read_excel(SUBJECTS_FILE)
    df = df[df['Username'] != username]
    if current_subjects:
        new_df = pd.DataFrame(current_subjects)
        new_df = new_df.rename(columns={"name": "Name", "duration": "Duration", "priority": "Priority", "category": "Category", "deadline": "Deadline", "completed": "Completed", "added": "Added_Date"})
        new_df['Username'] = username
        df = pd.concat([df, new_df], ignore_index=True)
    df.to_excel(SUBJECTS_FILE, index=False)

def load_user_logs(username):
    df = pd.read_excel(LOGS_FILE)
    user_df = df[df['Username'] == username]
    return dict(zip(user_df['Date'], user_df['Minutes']))

def save_user_log(username, date_str, minutes):
    df = pd.read_excel(LOGS_FILE)
    mask = (df['Username'] == username) & (df['Date'] == date_str)
    if mask.any():
        df.loc[mask, 'Minutes'] += minutes
    else:
        new_row = pd.DataFrame([{"Username": username, "Date": date_str, "Minutes": minutes}])
        df = pd.concat([df, new_row], ignore_index=True)
    df.to_excel(LOGS_FILE, index=False)

init_excel_db()


# ==========================================
# SESSION STATE
# ==========================================
defaults = {
    "authenticated": False,
    "username": "Guest",
    "subjects": [],
    "daily_log": {},
    "daily_goal_minutes": 120,
    "gemini_api_key": "",
    "ai_output": "",
    "ai_output_title": "",
    "ai_chat": [],
    "ai_query": "",
    "chat_messages": [],
    "pending_prompt": None,
    "deep_think": False,
    "theme": "Dark",
    "pomodoro_cycles_done": 0,
    "auto_cycle": True,
    "search_query": "",
    "filter_priority": "All",
    "sort_by": "Added order",
    "editing_idx": None,
    "timer_mode": "Focus",
    "timer_total_sec": 25 * 60,
    "timer_remaining_sec": 25 * 60,
    "timer_running": False,
    "timer_end_ts": None,
    "timer_done": False,
    "play_sound": False,
}
for k, v in defaults.items():
    if k not in st.session_state:
        st.session_state[k] = v


# ==========================================
# THEME / STYLING
# ==========================================
def inject_css(theme):
    if theme == "Dark":
        bg, panel, panel2, text, subtext, border, accent = ("#14122B", "#211E45", "#2D2960", "#F7F5FF", "#B4AFD9", "#3D3875", "#A78BFA")
    else:
        bg, panel, panel2, text, subtext, border, accent = ("#F6F4FF", "#FFFFFF", "#EEEAFF", "#1E1B3A", "#5B5780", "#DDD6FE", "#6D28D9")

    st.markdown(f"""
    <style>
        .stApp {{ background: radial-gradient(circle at 0% 0%, rgba(124,92,255,0.22), transparent 40%), radial-gradient(circle at 100% 10%, rgba(255,107,157,0.18), transparent 38%), radial-gradient(circle at 50% 100%, rgba(45,212,191,0.14), transparent 45%), {bg} !important; color: {text} !important; }}
        [data-testid="stHeader"] {{ background: transparent !important; }}
        p, span, label, div, h1, h2, h3, h4, h5, h6 {{ color: {text} !important; }}
        [data-testid="stCaptionContainer"] * {{ color: {subtext} !important; }}
        .main-header {{ font-size: 32px; font-weight: 800; background: linear-gradient(90deg, #7C5CFF, #FF6B9D, #F59E0B); -webkit-background-clip: text; -webkit-text-fill-color: transparent; }}
        .sub-header {{ color: {subtext} !important; font-size: 14px; margin-bottom: 18px; }}
        .stTextInput input, .stTextArea textarea, .stNumberInput input, .stDateInput input {{ background-color: {panel} !important; color: {text} !important; border: 1px solid {border} !important; border-radius: 10px !important; }}
        .stTextInput input:focus, .stTextArea textarea:focus, .stNumberInput input:focus, .stDateInput input:focus {{ border-color: #FF6B9D !important; box-shadow: 0 0 0 3px rgba(255,107,157,0.25) !important; }}
        div[data-baseweb="select"] > div {{ background-color: {panel} !important; border: 1px solid {border} !important; }}
        div[data-baseweb="popover"], ul[role="listbox"], div[data-baseweb="menu"], div[data-baseweb="calendar"], ul[role="listbox"] li {{ background-color: {panel} !important; }}
        ul[role="listbox"] li:hover, ul[role="listbox"] li[aria-selected="true"] {{ background-color: {panel2} !important; }}
        [data-testid="stExpander"], [data-testid="stForm"] {{ background-color: {panel} !important; border: 1px solid {border} !important; border-radius: 16px !important; }}
        [data-testid="stChatMessage"], [data-testid="stChatInput"] > div {{ background-color: {panel} !important; border-radius: 14px !important; }}
        [data-testid="stChatInput"] textarea {{ color: {text} !important; }}

        /* Tabs: rangeen pills */
        .stTabs [data-baseweb="tab-list"] {{ gap: 8px; background: {panel}; padding: 6px; border-radius: 14px; }}
        .stTabs [data-baseweb="tab"] {{ border-radius: 10px; padding: 6px 18px; height: auto; }}
        .stTabs [aria-selected="true"] {{ background: linear-gradient(90deg, #7C5CFF, #DB2777) !important; }}
        .stTabs [aria-selected="true"] * {{ color: #FFFFFF !important; font-weight: 700; }}
        .stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"] {{ display: none; }}

        /* Buttons */
        div.stButton > button, div.stDownloadButton > button, div.stFormSubmitButton > button {{ background: linear-gradient(90deg, #6D4AFF, #DB2777) !important; border: none !important; border-radius: 10px !important; transition: 0.15s; }}
        div.stFormSubmitButton > button {{ background: linear-gradient(90deg, #0F766E, #0369A1) !important; width: 100%; }}
        div.stButton > button *, div.stDownloadButton > button *, div.stFormSubmitButton > button * {{ color: #FFFFFF !important; font-weight: 700 !important; }}
        div.stButton > button:hover, div.stFormSubmitButton > button:hover {{ box-shadow: 0 6px 16px rgba(219,39,119,0.35) !important; transform: translateY(-2px); }}
        [data-testid="stProgress"] [role="progressbar"] > div > div {{ background: linear-gradient(90deg, #7C5CFF, #FF6B9D, #FFC857) !important; }}

        /* Cards */
        .badge {{ font-size: 11px; border-radius: 20px; padding: 2px 10px; margin-left: 6px; font-weight: 700; color: #14122B !important; display: inline-block; }}
        .subject-card {{ background: {panel}; border: 1px solid {border}; border-left: 6px solid; border-radius: 12px; padding: 10px 14px; font-weight: 600; font-size: 16px; }}
        .timer-card {{ background: linear-gradient(135deg, #6D4AFF, #DB2777); padding: 20px; border-radius: 20px; text-align: center; margin-bottom: 12px; box-shadow: 0 10px 24px rgba(124,92,255,0.35); }}
        .timer-card div {{ color: #FFFFFF !important; }}
        .timer-num {{ font-size: 50px; font-weight: bold; font-family: monospace; margin: 6px 0; }}
        .clock-card {{ background: linear-gradient(135deg, #0F766E, #1D4ED8); border-radius: 20px; padding: 16px; text-align: center; margin-bottom: 14px; }}
        .clock-card div {{ color: #FFFFFF !important; }}
        .clock-num {{ font-size: 28px; font-weight: bold; font-family: monospace; margin: 4px 0; }}
        [data-testid="stMetric"] {{ background: {panel} !important; padding: 14px 18px !important; border-radius: 14px !important; border: 1px solid {border} !important; border-top: 5px solid #7C5CFF !important; }}
        [data-testid="stHorizontalBlock"] > div:nth-child(2) [data-testid="stMetric"] {{ border-top-color: #2DD4BF !important; }}
        [data-testid="stHorizontalBlock"] > div:nth-child(3) [data-testid="stMetric"] {{ border-top-color: #38BDF8 !important; }}
        [data-testid="stHorizontalBlock"] > div:nth-child(4) [data-testid="stMetric"] {{ border-top-color: #FF6B9D !important; }}
        [data-testid="stHorizontalBlock"] > div:nth-child(5) [data-testid="stMetric"] {{ border-top-color: #F59E0B !important; }}
        .quote-box {{ background: linear-gradient(90deg, rgba(124,92,255,0.22), rgba(255,107,157,0.18), rgba(255,200,87,0.18)); border-left: 6px solid #FFC857; border-radius: 12px; padding: 12px 16px; font-style: italic; margin-bottom: 14px; }}
        .streak-pill {{ display:inline-block; background: linear-gradient(90deg, #FFC857, #FB923C); color:#14122B !important; font-weight:800; border-radius: 20px; padding: 8px 18px; font-size: 14px; }}
    </style>
    """, unsafe_allow_html=True)

inject_css(st.session_state.theme)


# ==========================================
# HELPERS
# ==========================================
def today_key():
    return datetime.date.today().isoformat()

def log_minutes(minutes):
    key = today_key()
    st.session_state.daily_log[key] = st.session_state.daily_log.get(key, 0) + minutes
    save_user_log(st.session_state.username, key, minutes)

def compute_streak():
    log = st.session_state.daily_log
    d = datetime.date.today()
    if log.get(d.isoformat(), 0) <= 0:
        d = d - datetime.timedelta(days=1)
    streak = 0
    while log.get(d.isoformat(), 0) > 0:
        streak += 1
        d = d - datetime.timedelta(days=1)
    return streak

def get_remaining():
    if st.session_state.timer_running and st.session_state.timer_end_ts:
        return max(0, int(round(st.session_state.timer_end_ts - time.time())))
    return st.session_state.timer_remaining_sec

def start_timer():
    if st.session_state.timer_remaining_sec <= 0:
        st.session_state.timer_remaining_sec = st.session_state.timer_total_sec
    st.session_state.timer_end_ts = time.time() + st.session_state.timer_remaining_sec
    st.session_state.timer_running = True
    st.session_state.timer_done = False

def pause_timer():
    st.session_state.timer_remaining_sec = get_remaining()
    st.session_state.timer_running = False
    st.session_state.timer_end_ts = None

def set_timer(minutes, mode=None):
    st.session_state.timer_total_sec = int(minutes) * 60
    st.session_state.timer_remaining_sec = int(minutes) * 60
    st.session_state.timer_running = False
    st.session_state.timer_end_ts = None
    st.session_state.timer_done = False
    if mode:
        st.session_state.timer_mode = mode

def advance_pomodoro_cycle():
    if st.session_state.timer_mode == "Focus":
        log_minutes(st.session_state.timer_total_sec // 60)
        st.session_state.pomodoro_cycles_done += 1
        if st.session_state.auto_cycle:
            if st.session_state.pomodoro_cycles_done % 4 == 0:
                set_timer(15, mode="Long Break")
            else:
                set_timer(5, mode="Short Break")
    else:
        if st.session_state.auto_cycle:
            set_timer(25, mode="Focus")

FAST_MODELS = ["gemini-3.5-flash-lite", "gemini-flash-lite-latest", "gemini-flash-latest", "gemini-2.5-flash"]
DEEP_MODELS = ["gemini-flash-latest", "gemini-3.5-flash", "gemini-3.5-flash-lite", "gemini-2.5-flash"]

def get_models(deep=False):
    return DEEP_MODELS if deep else FAST_MODELS

def thinking_config(model, deep=False):
    """Kam thinking = jaldi jawab."""
    if "2.5" in model:
        return {"thinkingBudget": 2048 if deep else 0}
    if deep:
        return {"thinkingLevel": "medium"}
    return {"thinkingLevel": "minimal" if "lite" in model else "low"}

def get_default_api_key():
    """Key from Streamlit secrets or environment, so you don't retype it."""
    try:
        if "GEMINI_API_KEY" in st.secrets:
            return st.secrets["GEMINI_API_KEY"]
    except Exception:
        pass
    return os.environ.get("GEMINI_API_KEY", "")

def call_gemini(prompt_text, api_key, system_text=None):
    """Calls Gemini, automatically trying newer models if one is unavailable."""
    if not api_key:
        raise Exception("No API key. Add your Gemini key in 'API Configuration'.")
    headers = {"Content-Type": "application/json", "x-goog-api-key": api_key}
    last_err = "Unknown error"
    started = time.time()
    for model in get_models():
        if time.time() - started > 60:
            break  # never make the user wait more than ~1 minute
        payload = {"contents": [{"role": "user", "parts": [{"text": prompt_text}]}],
                   "generationConfig": {"temperature": 0.7, "maxOutputTokens": 4096}}
        payload["generationConfig"]["thinkingConfig"] = thinking_config(model)
        if system_text:
            payload["systemInstruction"] = {"parts": [{"text": system_text}]}
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
        try:
            response = requests.post(url, headers=headers, json=payload, timeout=25)
        except requests.exceptions.Timeout:
            last_err = "Request timed out. Check your internet connection."
            continue
        except requests.exceptions.RequestException as e:
            last_err = f"Network problem: {e}"
            continue
        try:
            data = response.json()
        except ValueError:
            last_err = f"Bad response from server (HTTP {response.status_code})"
            continue
        if response.status_code == 200:
            cands = data.get("candidates") or []
            if not cands:
                reason = data.get("promptFeedback", {}).get("blockReason", "no answer returned")
                raise Exception(f"Gemini returned no answer ({reason}). Try rephrasing.")
            parts = cands[0].get("content", {}).get("parts", [])
            text = "".join(p.get("text", "") for p in parts).strip()
            if text:
                return text
            last_err = "Empty answer from model"
            continue
        msg = data.get("error", {}).get("message", f"HTTP {response.status_code}")
        if response.status_code in (400, 401, 403) and "API key" in msg:
            raise Exception("Your API key is invalid or not allowed. Create a new one at aistudio.google.com/apikey")
        last_err = f"{model}: {msg}"
        continue  # any other problem with this model: try the next one
    raise Exception(f"All Gemini models failed. Last error: {last_err}")

def stream_gemini(messages, api_key, system_text, deep=True):
    """ChatGPT-style: sends the whole conversation, yields the answer piece by piece."""
    if not api_key:
        raise Exception("No API key. Add your Gemini key in 'API Configuration'.")
    headers = {"Content-Type": "application/json", "x-goog-api-key": api_key}
    contents = [{"role": "user" if m["role"] == "user" else "model", "parts": [{"text": m["api"]}]}
                for m in messages[-10:]]
    last_err = "Unknown error"
    started = time.time()
    for attempt, model in enumerate(get_models(deep)):
        if time.time() - started > 120:
            break
        use_deep = deep and attempt == 0          # only the first model thinks deeply; fallbacks go fast
        gen_cfg = {"temperature": 0.7, "maxOutputTokens": 8192}
        gen_cfg["thinkingConfig"] = thinking_config(model, use_deep)
        payload = {"contents": contents, "generationConfig": gen_cfg}
        if system_text:
            payload["systemInstruction"] = {"parts": [{"text": system_text}]}
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:streamGenerateContent?alt=sse"
        try:
            r = requests.post(url, headers=headers, json=payload, timeout=(10, 45 if use_deep else 25), stream=True)
        except requests.exceptions.RequestException as e:
            last_err = f"Network problem: {e}"
            continue
        if r.status_code != 200:
            try:
                d = r.json()
                if isinstance(d, list) and d: d = d[0]
                msg = d.get("error", {}).get("message", f"HTTP {r.status_code}")
            except Exception:
                msg = f"HTTP {r.status_code}"
            if r.status_code in (400, 401, 403) and "API key" in msg:
                raise Exception("Your API key is invalid or not allowed. Create a new one at aistudio.google.com/apikey")
            last_err = f"{model}: {msg}"
            continue
        r.encoding = "utf-8"
        got = False
        try:
            for line in r.iter_lines(decode_unicode=True):
                if not line or not line.startswith("data:"):
                    continue
                try:
                    chunk = json.loads(line[5:].strip())
                except ValueError:
                    continue
                for cand in chunk.get("candidates", []) or []:
                    for p in cand.get("content", {}).get("parts", []) or []:
                        if p.get("thought"):
                            continue
                        t = p.get("text", "")
                        if t:
                            got = True
                            yield t
        except requests.exceptions.RequestException as e:
            if got:
                return
            last_err = f"Connection dropped: {e}"
            continue
        if got:
            return
        last_err = f"{model}: empty answer"
    raise Exception(f"All Gemini models failed. Last error: {last_err}")

def subjects_summary(only_pending=False):
    rows = []
    for s in st.session_state.subjects:
        if only_pending and s.get("completed"):
            continue
        line = f"- {s['name']} | {s['duration']} min | priority {s.get('priority','Medium')}"
        if s.get("category"): line += f" | category {s['category']}"
        if s.get("deadline"): line += f" | target date {s['deadline']}"
        line += " | DONE" if s.get("completed") else " | pending"
        rows.append(line)
    return "\n".join(rows) or "(no subjects added yet)"

def smart_next_subject():
    """Local (no-AI) score: priority + deadline urgency. Returns (subject, reason) or None."""
    best, best_score, reason = None, -1, ""
    today = datetime.date.today()
    for s in st.session_state.subjects:
        if s.get("completed"):
            continue
        score = {"High": 30, "Medium": 20, "Low": 10}.get(s.get("priority", "Medium"), 20)
        why = f"{s.get('priority','Medium')} priority"
        if s.get("deadline"):
            try:
                days = (datetime.date.fromisoformat(s["deadline"]) - today).days
                if days < 0: score += 60; why = f"overdue by {-days} day(s)"
                elif days <= 3: score += 45; why = f"due in {days} day(s)"
                elif days <= 7: score += 25; why = f"due in {days} days"
            except ValueError:
                pass
        if score > best_score:
            best, best_score, reason = s, score, why
    return (best, reason) if best else None


# ==========================================
# LOGIN SCREEN
# ==========================================
if not st.session_state.authenticated:
    col1, col2, col3 = st.columns([1, 1.2, 1])
    with col2:
        st.markdown(f"<div style='text-align: center;'>{book_icon(56)}</div>", unsafe_allow_html=True)
        st.markdown("<h2 style='text-align: center;'><span class='main-header'>AI Study Planner Pro</span></h2>", unsafe_allow_html=True)
        
        tab_login, tab_register = st.tabs(["🔐 Login", "📝 Register"])
        
        with tab_login:
            with st.form("login_form"):
                uname_login = st.text_input("Username", placeholder="Enter username")
                pwd_login = st.text_input("Password", type="password", placeholder="Enter password")
                submit_login = st.form_submit_button("🚀 Login")

                if submit_login:
                    if uname_login.strip() and pwd_login.strip():
                        if authenticate_user(uname_login.strip(), pwd_login.strip()):
                            st.session_state.authenticated = True
                            st.session_state.username = uname_login.strip()
                            st.session_state.subjects = load_user_subjects(st.session_state.username)
                            st.session_state.daily_log = load_user_logs(st.session_state.username)
                            st.rerun()
                        else:
                            st.error("Invalid Username or Password!")
                    else:
                        st.error("Please enter both username and password.")
        
        with tab_register:
            with st.form("register_form"):
                uname_reg = st.text_input("New Username", placeholder="Choose a username")
                pwd_reg = st.text_input("New Password", type="password", placeholder="Create a password")
                submit_reg = st.form_submit_button("✅ Register Account")
                
                if submit_reg:
                    if uname_reg.strip() and pwd_reg.strip():
                        if register_user(uname_reg.strip(), pwd_reg.strip()):
                            st.success("Registration Successful! Please go to the Login tab.")
                        else:
                            st.error("Username already exists!")
                    else:
                        st.error("Please enter both fields.")
    st.stop()


# ==========================================
# TOP NAVIGATION BAR
# ==========================================
top_left, top_mid, top_right = st.columns([6, 2, 2])
with top_left:
    st.markdown(f"<div style='display:flex;align-items:center;gap:10px;'>{book_icon(30)}<span class='main-header' style='margin-bottom:0;'>AI Study Planner Pro</span></div>", unsafe_allow_html=True)
    st.markdown(f"<div class='sub-header'>Welcome back, {st.session_state.username} 👋 -- let's make today count.</div>", unsafe_allow_html=True)
with top_mid:
    new_theme = st.selectbox("Theme", ["Dark", "Light"], index=0 if st.session_state.theme == "Dark" else 1, label_visibility="collapsed")
    if new_theme != st.session_state.theme:
        st.session_state.theme = new_theme
        st.rerun()
with top_right:
    st.markdown(f"User: <b>{st.session_state.username}</b>", unsafe_allow_html=True)
    if st.button("🚪 Logout", key="logout_btn"):
        st.session_state.authenticated = False
        st.session_state.username = "Guest"
        st.session_state.subjects = []
        st.session_state.daily_log = {}
        st.rerun()

today_minutes = st.session_state.daily_log.get(today_key(), 0)
streak = compute_streak()

qc1, qc2 = st.columns([3, 1])
with qc1:
    quote_idx = datetime.date.today().toordinal() % len(QUOTES)
    st.markdown(f"<div class='quote-box'>💡 {QUOTES[quote_idx]}</div>", unsafe_allow_html=True)
with qc2:
    st.markdown(f"<div style='text-align:right; padding-top:6px;'><span class='streak-pill'>🔥 {streak} day streak</span></div>", unsafe_allow_html=True)

tab_tracker, tab_ai, tab_analytics = st.tabs(["📖 Study Tracker", "✨ AI Assistant", "📊 Analytics"])

# ==========================================
# 1. STUDY TRACKER TAB
# ==========================================
with tab_tracker:
    col_main, col_side = st.columns([2.5, 1.3])

    with col_main:
        # Daily goal progress
        goal = st.session_state.daily_goal_minutes
        goal_pct = min(1.0, today_minutes / goal) if goal > 0 else 0.0
        gcol1, gcol2 = st.columns([3, 1])
        with gcol1:
            st.markdown(f"**Today's Goal:** {today_minutes} / {goal} min")
            st.progress(goal_pct)
        with gcol2:
            new_goal = st.number_input("Daily goal (min)", min_value=15, max_value=900, value=goal, step=15, label_visibility="collapsed")
            if new_goal != goal:
                st.session_state.daily_goal_minutes = new_goal
                st.rerun()

        st.divider()
        st.subheader("Add New Subject")
        with st.form("add_subject_form", clear_on_submit=True):
            f_col1, f_col2, f_col3 = st.columns([3, 1.3, 1.3])
            sub_name = f_col1.text_input("Subject Name", placeholder="e.g. SQL, Python, Bank PO Reasoning")
            sub_duration = f_col2.number_input("Duration (min)", min_value=15, max_value=600, value=60, step=15)
            sub_priority = f_col3.selectbox("Priority", ["High", "Medium", "Low"], index=1)
            f_col4, f_col5 = st.columns([2, 2])
            sub_category = f_col4.text_input("Category (optional)", placeholder="e.g. Exam Prep, Coding")
            with f_col5:
                want_deadline = st.checkbox("Set target date", value=False)
                sub_deadline = st.date_input("Target date", value=datetime.date.today(), disabled=not want_deadline, label_visibility="collapsed")
            
            submitted = st.form_submit_button("➕ Add Subject")
            if submitted and sub_name.strip():
                st.session_state.subjects.append({
                    "name": sub_name.strip(), "duration": sub_duration, "priority": sub_priority,
                    "category": sub_category.strip(), "deadline": sub_deadline.isoformat() if want_deadline else "",
                    "completed": False, "added": datetime.date.today().isoformat(),
                })
                save_user_subjects(st.session_state.username, st.session_state.subjects)
                st.rerun()

        st.subheader("Today's Study Plan")
        
        # Search / filter / sort
        fc1, fc2, fc3 = st.columns([2, 1.2, 1.2])
        st.session_state.search_query = fc1.text_input("Search subjects", value=st.session_state.search_query, placeholder="🔍 Search...", label_visibility="collapsed")
        st.session_state.filter_priority = fc2.selectbox("Filter", ["All", "High", "Medium", "Low"], index=["All", "High", "Medium", "Low"].index(st.session_state.filter_priority), label_visibility="collapsed")
        st.session_state.sort_by = fc3.selectbox("Sort", ["Added order", "Priority", "Duration (desc)", "Name (A-Z)"], index=["Added order", "Priority", "Duration (desc)", "Name (A-Z)"].index(st.session_state.sort_by), label_visibility="collapsed")

        if not st.session_state.subjects:
            st.info("No subjects added yet. Add a subject above to begin your study plan!")
        else:
            indexed = list(enumerate(st.session_state.subjects))
            if st.session_state.search_query.strip():
                q = st.session_state.search_query.strip().lower()
                indexed = [(i, s) for i, s in indexed if q in s["name"].lower() or q in s.get("category", "").lower()]
            if st.session_state.filter_priority != "All":
                indexed = [(i, s) for i, s in indexed if s.get("priority", "Medium") == st.session_state.filter_priority]
            
            if st.session_state.sort_by == "Priority": indexed.sort(key=lambda x: PRIORITY_ORDER.get(x[1].get("priority", "Medium"), 1))
            elif st.session_state.sort_by == "Duration (desc)": indexed.sort(key=lambda x: -x[1]["duration"])
            elif st.session_state.sort_by == "Name (A-Z)": indexed.sort(key=lambda x: x[1]["name"].lower())

            if not indexed: st.warning("No subjects match your search/filter.")

            for idx, item in indexed:
                # INLINE EDITING
                if st.session_state.editing_idx == idx:
                    with st.form(f"edit_form_{idx}"):
                        e1, e2, e3 = st.columns([3, 1.3, 1.3])
                        new_name = e1.text_input("Name", value=item["name"])
                        new_duration = e2.number_input("Duration (min)", min_value=15, max_value=600, value=item["duration"], step=15)
                        new_priority = e3.selectbox("Priority", ["High", "Medium", "Low"], index=["High", "Medium", "Low"].index(item.get("priority", "Medium")))
                        e4, e5 = st.columns(2)
                        if e4.form_submit_button("💾 Save"):
                            st.session_state.subjects[idx].update({"name": new_name.strip() or item["name"], "duration": new_duration, "priority": new_priority})
                            st.session_state.editing_idx = None
                            save_user_subjects(st.session_state.username, st.session_state.subjects)
                            st.rerun()
                        if e5.form_submit_button("Cancel"):
                            st.session_state.editing_idx = None
                            st.rerun()
                    continue

                # NORMAL VIEW
                card_col1, card_col2, card_col3, card_col4 = st.columns([0.6, 5.4, 0.6, 0.6])
                with card_col1:
                    is_done = st.checkbox("done", value=item["completed"], key=f"check_{idx}", label_visibility="collapsed")
                    if is_done != item["completed"]:
                        st.session_state.subjects[idx]["completed"] = is_done
                        if is_done: log_minutes(item["duration"])
                        save_user_subjects(st.session_state.username, st.session_state.subjects)
                        st.rerun()
                with card_col2:
                    strike = "line-through" if item["completed"] else "none"
                    opacity = "0.55" if item["completed"] else "1"
                    badge_bg = PRIORITY_COLOR.get(item.get("priority", "Medium"), "#38BDF8")
                    cat_html = f"<span class='badge' style='background-color:#C4B5FD;'>{item.get('category','')}</span>" if item.get('category','') else ""
                    deadline_html = f"<span style='font-size:11px;color:#94A3B8;margin-left:8px;'>📅 {item.get('deadline','')}</span>" if item.get('deadline','') else ""
                    st.markdown(
                        f"<div class='subject-card' style='border-left-color:{badge_bg}; text-decoration:{strike}; opacity:{opacity};'>"
                        f"{item['name']} <span class='badge' style='background-color:{badge_bg};'>{item.get('priority','Medium')}</span>"
                        f"<span class='badge' style='background-color:{'#6EE7B7' if item['completed'] else '#7DD3FC'};'>{item['duration']} mins</span>"
                        f"{cat_html}{deadline_html}</div>", unsafe_allow_html=True
                    )
                with card_col3:
                    if st.button("✏️", key=f"edit_{idx}"):
                        st.session_state.editing_idx = idx
                        st.rerun()
                with card_col4:
                    if st.button("❌", key=f"del_{idx}"):
                        st.session_state.subjects.pop(idx)
                        save_user_subjects(st.session_state.username, st.session_state.subjects)
                        st.rerun()

            # Bulk Actions
            bc1, bc2 = st.columns(2)
            if bc1.button("🗑️ Clear completed"):
                st.session_state.subjects = [s for s in st.session_state.subjects if not s["completed"]]
                save_user_subjects(st.session_state.username, st.session_state.subjects)
                st.rerun()
            if bc2.button("🔄 Reset all to pending"):
                for s in st.session_state.subjects: s["completed"] = False
                save_user_subjects(st.session_state.username, st.session_state.subjects)
                st.rerun()

    with col_side:
        @st.fragment(run_every=1)
        def render_clock():
            now = datetime.datetime.now()
            st.markdown(f"<div class='clock-card'><div style='font-size: 11px; text-transform: uppercase; letter-spacing: 1.5px; color: #94A3B8;'>Current Time</div><div class='clock-num'>{now.strftime('%I:%M:%S %p')}</div><div style='font-size: 12px; color: #CBD5E1;'>{now.strftime('%A, %d %B %Y')}</div></div>", unsafe_allow_html=True)
        render_clock()

        st.checkbox("🔁 Auto-cycle Pomodoro", key="auto_cycle")

        @st.fragment(run_every=1)
        def render_timer():
            rem = get_remaining()
            if st.session_state.timer_running and rem <= 0:
                st.session_state.timer_running = False
                st.session_state.timer_end_ts = None
                st.session_state.timer_remaining_sec = 0
                st.session_state.timer_done = True
                st.session_state.play_sound = True
                advance_pomodoro_cycle()
                st.rerun(scope="app")

            sub_text = "Timer running..." if st.session_state.timer_running else "Ready to start"
            st.markdown(f"<div class='timer-card'><div style='font-size: 11px; letter-spacing: 1.5px; text-transform: uppercase; color: #A5B4FC;'>{st.session_state.timer_mode.upper()} TIMER</div><div class='timer-num'>{rem // 60:02d}:{rem % 60:02d}</div><div style='font-size: 12px; color: #E2E8F0;'>{sub_text}</div></div>", unsafe_allow_html=True)
            total = st.session_state.timer_total_sec
            st.progress(max(0.0, min(1.0, rem / total)) if total > 0 else 0.0)
        render_timer()

        if st.session_state.timer_done:
            st.balloons()
            st.success("Session completed!") if st.session_state.timer_mode == "Focus" else st.info("Break's over!")
            st.session_state.timer_done = False

        if st.session_state.play_sound:
            try: st.audio(base64.b64decode(BEEP_B64), format="audio/wav", autoplay=True)
            except: pass
            st.session_state.play_sound = False

        # Presets & Controls
        st.caption("Presets:")
        p1, p2, p3, p4 = st.columns(4)
        p1.button("5m", on_click=set_timer, args=(5, "Short Break"), use_container_width=True)
        p2.button("10m", on_click=set_timer, args=(10, "Short Break"), use_container_width=True)
        p3.button("25m", on_click=set_timer, args=(25, "Focus"), use_container_width=True)
        p4.button("2h", on_click=set_timer, args=(120, "Focus"), use_container_width=True)

        c1, c2 = st.columns([2, 1])
        custom_mins = c1.number_input("Mins", min_value=1, max_value=600, value=45, label_visibility="collapsed")
        c2.button("Set", on_click=set_timer, args=(custom_mins, "Focus"), use_container_width=True)

        b1, b2 = st.columns(2)
        if st.session_state.timer_running: b1.button("⏸️ Pause", on_click=pause_timer, use_container_width=True)
        else: b1.button("▶️ Start", on_click=start_timer, use_container_width=True)
        b2.button("🔄 Reset", on_click=set_timer, args=(st.session_state.timer_total_sec // 60, st.session_state.timer_mode), use_container_width=True)

# ==========================================
# 2. AI ASSISTANT TAB  (ChatGPT-style chat)
# ==========================================
def build_system_prompt():
    return ("You are a smart, friendly AI assistant, like ChatGPT. You can answer ANY question: studies, homework, "
            "coding, career, general knowledge, advice, writing, math, daily life. You are especially great as a study coach. "
            "Think carefully before answering and give accurate, well-structured, helpful answers (use headings, bullet points, "
            "steps and examples when useful; keep simple questions short). "
            "Always reply in the SAME language and style the user writes in (English, Hindi, Hinglish / Roman Hindi, Urdu, etc.). "
            "If you are not sure about something, say so honestly instead of guessing.\n\n"
            f"Today's date: {today_key()}.\n"
            "The user's study planner currently contains these subjects (mention them ONLY when relevant to the question):\n"
            f"{subjects_summary()}")

def queue_prompt(display, api_text=None):
    st.session_state.pending_prompt = (display, api_text or display)

with tab_ai:
    st.subheader("✨ Smart AI Study Assistant")

    if not st.session_state.gemini_api_key:
        st.session_state.gemini_api_key = get_default_api_key()
    with st.expander("🔑 API Configuration", expanded=(st.session_state.gemini_api_key == "")):
        key_input = st.text_input("Enter Google Gemini API Key", type="password", value=st.session_state.gemini_api_key,
                                  help="Free key: aistudio.google.com/apikey")
        k1, k2 = st.columns(2)
        if k1.button("Save Key"):
            st.session_state.gemini_api_key = key_input.strip()
            st.success("API Key saved!")
        if k2.button("🔌 Test Connection"):
            try:
                call_gemini("Reply with the single word: OK", key_input.strip() or st.session_state.gemini_api_key)
                st.session_state.gemini_api_key = key_input.strip() or st.session_state.gemini_api_key
                st.success("Connected! AI is working ✅")
            except Exception as err:
                st.error(f"Connection failed: {err}")

    # ---- Smart insights (work even without an API key) ----
    pending = [x for x in st.session_state.subjects if not x.get("completed")]
    goal_left = max(0, st.session_state.daily_goal_minutes - st.session_state.daily_log.get(today_key(), 0))
    i1, i2, i3 = st.columns(3)
    nxt = smart_next_subject()
    if nxt:
        i1.info(f"👉 **Study next:** {nxt[0]['name']}\n\n_{nxt[1]}_")
    else:
        i1.success("🎉 Nothing pending. Add a new subject!")
    i2.info(f"🎯 **Daily goal left:** {goal_left} min\n\n_{len(pending)} subject(s) pending_")
    pend_min = sum(x["duration"] for x in pending)
    i3.info(f"⏳ **Pending workload:** {round(pend_min/60, 1)} hrs\n\n_🔥 Streak: {streak} day(s)_")

    # ---- Chat settings ----
    s1, s2 = st.columns([3, 1])
    st.session_state.deep_think = s1.toggle("🧠 Deep thinking (slower, smarter answers)", value=st.session_state.deep_think)
    if s2.button("🗑️ New chat", use_container_width=True):
        st.session_state.chat_messages = []
        st.rerun()

    # ---- Smart tools ----
    with st.expander("🪄 Smart Tools (timetable, quiz, flashcards...)"):
        t1, t2, t3 = st.columns(3)
        hours_today = t1.slider("Hours available today", 1, 12, 4)
        start_time = t2.time_input("Start time", value=datetime.time(9, 0))
        style = t3.selectbox("Study style", ["Balanced", "Intense focus", "Relaxed", "Exam crunch"])
        subj_names = [x["name"] for x in st.session_state.subjects]
        topic_pick = st.selectbox("Subject for Quiz / Flashcards / Explain", subj_names or ["(add a subject first)"])

        b1, b2, b3 = st.columns(3)
        b4, b5, b6 = st.columns(3)
        if b1.button("🗓️ Today's Time-table", use_container_width=True):
            queue_prompt("🗓️ Make my time-table for today",
                         f"Make an hour-by-hour study timetable for TODAY starting at {start_time.strftime('%I:%M %p')} with {hours_today} hours available. "
                         f"Style: {style}. Use Pomodoro-style blocks with short breaks and one longer break. Put high priority and nearest-deadline subjects first. Only PENDING subjects.")
        if b2.button("📅 Weekly Study Plan", use_container_width=True):
            queue_prompt("📅 Make my 7-day study plan",
                         f"Create a 7-day study plan starting {today_key()} using about {hours_today} hours per day. Style: {style}. Respect target dates, include one lighter revision day and rest time. Only PENDING subjects.")
        if b3.button("🎯 What should I study now?", use_container_width=True):
            queue_prompt("🎯 What should I study right now?",
                         "Based on priority, deadlines and workload, tell me exactly what to study right now and why, then the next 2 things after it.")
        if b4.button("❓ Quiz me (5 questions)", use_container_width=True):
            queue_prompt(f"❓ Quiz me on {topic_pick}",
                         f"Create a 5-question quiz (mix of MCQ and short answer) on '{topic_pick}'. Put all answers with short explanations at the very end under 'Answers'.")
        if b5.button("🃏 Make Flashcards", use_container_width=True):
            queue_prompt(f"🃏 Flashcards for {topic_pick}",
                         f"Create 8 flashcards on '{topic_pick}' in the format 'Q: ... / A: ...' focusing on key concepts.")
        if b6.button("💡 Explain simply", use_container_width=True):
            queue_prompt(f"💡 Explain {topic_pick} simply",
                         f"Explain '{topic_pick}' simply like I'm a beginner: short overview, 3 key ideas, one real-life example, 3 common mistakes.")

    q1, q2, q3, q4 = st.columns(4)
    if q1.button("🧠 Beat procrastination", use_container_width=True):
        queue_prompt("Give me 5 practical tips to beat procrastination while studying.")
    if q2.button("📝 Active recall", use_container_width=True):
        queue_prompt("Explain active recall and spaced repetition in simple terms.")
    if q3.button("⏱️ Best Pomodoro plan", use_container_width=True):
        queue_prompt("Suggest an optimal Pomodoro work/break schedule for a 4-hour study session.")
    if q4.button("😮‍💨 I feel stressed", use_container_width=True):
        queue_prompt("I feel stressed and overwhelmed about my studies. Give me a calming, practical plan for the next hour.")

    st.divider()
    chat_box = st.container()
    typed = st.chat_input("Ask me anything... study, coding, career, general questions 💬")

    new_msg = None
    if st.session_state.pending_prompt:
        new_msg = st.session_state.pending_prompt
        st.session_state.pending_prompt = None
    elif typed and typed.strip():
        new_msg = (typed.strip(), typed.strip())

    with chat_box:
        if not st.session_state.chat_messages and not new_msg:
            st.info("👋 Hi! Ask me anything, like ChatGPT. Study doubts, explanations, coding help, career advice, or general questions. "
                    "Try: *\"Explain photosynthesis simply\"* or *\"Mujhe time table bana do\"*.")
        for m in st.session_state.chat_messages:
            with st.chat_message(m["role"], avatar="🧑‍🎓" if m["role"] == "user" else "🤖"):
                st.markdown(m["content"])

        if new_msg:
            display, api_text = new_msg
            key = st.session_state.gemini_api_key or get_default_api_key()
            st.session_state.chat_messages.append({"role": "user", "content": display, "api": api_text})
            with st.chat_message("user", avatar="🧑‍🎓"):
                st.markdown(display)
            with st.chat_message("assistant", avatar="🤖"):
                if not key:
                    st.error("Please add your Gemini API key in 'API Configuration' first.")
                    st.session_state.chat_messages.pop()
                else:
                    try:
                        with st.spinner("🧠 Thinking deeply..." if st.session_state.deep_think else "Thinking..."):
                            gen = stream_gemini(st.session_state.chat_messages, key, build_system_prompt(), st.session_state.deep_think)
                            first = next(gen)          # wait for the first piece (this is the 'thinking' time)
                        def _all():
                            yield first
                            for piece in gen:
                                yield piece
                        answer = st.write_stream(_all())
                        st.session_state.chat_messages.append({"role": "assistant", "content": answer, "api": answer})
                    except Exception as stream_err:
                        # streaming can be blocked by some networks/antivirus -> try the normal way
                        try:
                            recent = st.session_state.chat_messages[-6:]
                            convo = "\n".join(("User: " if m["role"] == "user" else "Assistant: ") + m["api"] for m in recent)
                            with st.spinner("Trying again in safe mode..."):
                                answer = call_gemini("Conversation so far:\n" + convo + "\n\nReply to the last User message.",
                                                     key, build_system_prompt())
                            st.markdown(answer)
                            st.session_state.chat_messages.append({"role": "assistant", "content": answer, "api": answer})
                        except Exception as err:
                            st.error(f"AI error: {err}")
                            st.caption("Tip: check your internet / turn off VPN or proxy, then press 🔌 Test Connection.")
                            st.session_state.chat_messages.pop()

        if st.session_state.chat_messages:
            chat_txt = "\n\n".join(("You: " if m["role"] == "user" else "AI: ") + m["content"] for m in st.session_state.chat_messages)
            st.download_button("⬇️ Download chat", chat_txt.encode("utf-8"), file_name="study_chat.txt", mime="text/plain")

# ==========================================
# 3. ANALYTICS TAB
# ==========================================
with tab_analytics:
    st.subheader("📊 Performance & Analytics")
    total_subs = len(st.session_state.subjects)
    completed_subs = len([s for s in st.session_state.subjects if s["completed"]])
    total_minutes = sum(s["duration"] for s in st.session_state.subjects)
    total_hours = round(total_minutes / 60, 1)
    progress_pct = int((completed_subs / total_subs) * 100) if total_subs > 0 else 0

    m1, m2, m3, m4, m5 = st.columns(5)
    m1.metric("Total Subjects", total_subs)
    m2.metric("Completed", completed_subs)
    m3.metric("Planned Hours", f"{total_hours} hrs")
    m4.metric("Progress", f"{progress_pct}%")
    m5.metric("Current Streak", f"{streak} 🔥")

    st.write("### Overall Completion Rate")
    st.progress(progress_pct / 100 if total_subs > 0 else 0.0)
    st.divider()

    # 7-DAY TREND CHART
    st.write("### 📈 Last 7 Days -- Minutes Studied")
    days = [datetime.date.today() - datetime.timedelta(days=i) for i in range(6, -1, -1)]
    day_labels = [d.strftime("%a %d") for d in days]
    day_minutes = [st.session_state.daily_log.get(d.isoformat(), 0) for d in days]
    fig_trend = go.Figure()
    fig_trend.add_trace(go.Bar(x=day_labels, y=day_minutes, marker_color=["#7C5CFF" if m > 0 else "#C4B5FD" for m in day_minutes], name="Minutes studied"))
    fig_trend.add_hline(y=st.session_state.daily_goal_minutes, line_dash="dash", line_color="#FF6B9D", annotation_text="Daily goal", annotation_position="top right")
    fig_trend.update_layout(template="plotly_dark" if st.session_state.theme == "Dark" else "plotly_white", paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)", margin=dict(t=20, b=10, l=10, r=10), height=280)
    st.plotly_chart(fig_trend, use_container_width=True)

    if st.session_state.subjects:
        df = pd.DataFrame(st.session_state.subjects)
        df["status"] = df["completed"].map({True: "Completed", False: "Pending"})
        
        chart_col1, chart_col2 = st.columns(2)
        with chart_col1:
            fig_pie = px.pie(df, names="name", values="duration", title="⏱️ Time Allocation by Subject", hole=0.45, template="plotly_dark" if st.session_state.theme == "Dark" else "plotly_white", color_discrete_sequence=["#7C5CFF","#FF6B9D","#FFC857","#2DD4BF","#38BDF8","#FB923C"])
            fig_pie.update_traces(textposition="inside", textinfo="percent+label")
            fig_pie.update_layout(paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)", showlegend=False, margin=dict(t=40, b=10, l=10, r=10))
            st.plotly_chart(fig_pie, use_container_width=True)
            
        with chart_col2:
            fig_bar = px.bar(df, x="name", y="duration", color="status", title="📌 Duration & Completion Status", template="plotly_dark" if st.session_state.theme == "Dark" else "plotly_white", color_discrete_map={"Completed": "#2DD4BF", "Pending": "#FF6B9D"}, labels={"duration": "Minutes", "name": "Subject"})
            fig_bar.update_layout(paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)", margin=dict(t=40, b=10, l=10, r=10))
            st.plotly_chart(fig_bar, use_container_width=True)

        st.write("### 🎯 Time by Priority")
        fig_prio = px.bar(df.groupby("priority", as_index=False)["duration"].sum(), x="priority", y="duration", color="priority", color_discrete_map=PRIORITY_COLOR, template="plotly_dark" if st.session_state.theme == "Dark" else "plotly_white", labels={"duration": "Minutes"})
        fig_prio.update_layout(paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)", margin=dict(t=20, b=10, l=10, r=10), height=260, showlegend=False)
        st.plotly_chart(fig_prio, use_container_width=True)

        st.write("### 📤 Export")
        csv_data = df.drop(columns=["status"], errors="ignore").to_csv(index=False).encode("utf-8")
        st.download_button("Download subjects as CSV", data=csv_data, file_name="study_subjects.csv", mime="text/csv")
    else:
        st.info("Add subjects to view graphical time distribution.")