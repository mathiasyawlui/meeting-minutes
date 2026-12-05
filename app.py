import io
import os
import re
import time
import hmac
import threading
from datetime import datetime, timezone

import streamlit as st
from docx import Document
from google import genai
from google.genai import errors, types

st.set_page_config(page_title="Meeting Minutes Assistant", page_icon="📝")

# ---------- Styling and animations ----------
st.markdown("""
<style>
@keyframes fadeUp {
  from { opacity: 0; transform: translateY(16px); }
  to   { opacity: 1; transform: none; }
}
@keyframes gradientShift {
  0%   { background-position: 0% 50%; }
  50%  { background-position: 100% 50%; }
  100% { background-position: 0% 50%; }
}
@keyframes floaty {
  0%, 100% { transform: translateY(0) rotate(-4deg); }
  50%      { transform: translateY(-8px) rotate(4deg); }
}

.hero {
  padding: 2rem 1.6rem 1.7rem;
  border-radius: 22px;
  color: #fff;
  background: linear-gradient(120deg, #4f46e5, #7c3aed, #db2777, #4f46e5);
  background-size: 300% 300%;
  animation: fadeUp .7s ease both, gradientShift 14s ease infinite;
  box-shadow: 0 14px 40px rgba(124, 58, 237, .30);
  margin-bottom: 1.2rem;
}
.hero h1 { margin: 0 0 .3rem; font-size: 2rem; line-height: 1.2; color: #fff; }
.hero p  { margin: 0; opacity: .92; font-size: 1.02rem; }
.hero .icon { display: inline-block; animation: floaty 3.2s ease-in-out infinite; }

.chips { display: flex; flex-wrap: wrap; gap: .5rem; margin-top: 1rem; }
.chip {
  background: rgba(255, 255, 255, .18);
  border: 1px solid rgba(255, 255, 255, .28);
  padding: .3rem .8rem;
  border-radius: 999px;
  font-size: .85rem;
  backdrop-filter: blur(6px);
  animation: fadeUp .7s ease both;
}
.chip:nth-child(2) { animation-delay: .12s; }
.chip:nth-child(3) { animation-delay: .24s; }

/* Buttons */
.stButton > button, .stDownloadButton > button {
  border-radius: 12px;
  transition: transform .15s ease, box-shadow .15s ease;
}
.stButton > button:hover, .stDownloadButton > button:hover {
  transform: translateY(-2px);
  box-shadow: 0 8px 22px rgba(124, 58, 237, .35);
}
.stButton > button:active, .stDownloadButton > button:active {
  transform: translateY(0) scale(.98);
}
.stButton > button[kind="primary"],
button[data-testid="stBaseButton-primary"],
button[data-testid="stBaseButton-primaryFormSubmit"] {
  background: linear-gradient(120deg, #4f46e5, #7c3aed);
  border: none;
  color: #fff;
}
button[data-testid="stBaseButton-primaryFormSubmit"] {
  border-radius: 12px;
  transition: transform .15s ease, box-shadow .15s ease;
}
button[data-testid="stBaseButton-primaryFormSubmit"]:hover {
  transform: translateY(-2px);
  box-shadow: 0 8px 22px rgba(124, 58, 237, .35);
}

/* Tabs */
button[data-baseweb="tab"] { transition: color .2s ease, transform .2s ease; }
button[data-baseweb="tab"]:hover { transform: translateY(-1px); }

/* Upload box */
[data-testid="stFileUploaderDropzone"] {
  border: 2px dashed rgba(124, 58, 237, .45);
  border-radius: 16px;
  transition: border-color .2s ease, box-shadow .2s ease, transform .2s ease;
}
[data-testid="stFileUploaderDropzone"]:hover {
  border-color: #7c3aed;
  box-shadow: 0 0 0 4px rgba(124, 58, 237, .12);
  transform: translateY(-1px);
}

/* Text area focus glow */
textarea { border-radius: 12px !important; }

/* Result card */
.st-key-result_card {
  animation: fadeUp .6s ease both;
  border: 1px solid rgba(128, 128, 128, .28);
  border-left: 5px solid #7c3aed;
  border-radius: 18px;
  padding: 1.2rem 1.5rem;
  background: rgba(128, 128, 128, .07);
  margin-top: .8rem;
}
.st-key-result_card table { border-radius: 12px; overflow: hidden; }

.footer {
  text-align: center; opacity: .55; font-size: .8rem; margin-top: 2.5rem;
}
/* Hide the top toolbar (Fork, GitHub, menu) */
[data-testid="stToolbar"] { display: none !important; }
[data-testid="stDecoration"] { display: none !important; }

@media (prefers-reduced-motion: reduce) {
  * { animation: none !important; transition: none !important; }
}
</style>

<div class="hero">
  <h1><span class="icon">📝</span> Meeting Minutes Assistant</h1>
  <p>Turn a messy discussion or a voice note into clear minutes in seconds.</p>
  <div class="chips">
    <span class="chip">1 · Paste or upload</span>
    <span class="chip">2 · AI writes the minutes</span>
    <span class="chip">3 · Download as Word</span>
  </div>
</div>
""", unsafe_allow_html=True)
# ---------- Access control and usage limits ----------
def get_secret(name, default=None):
    value = os.environ.get(name)
    if value:
        return value
    try:
        return st.secrets[name]
    except Exception:
        return default


APP_PASSWORD = get_secret("APP_PASSWORD")
DAILY_LIMIT = int(get_secret("DAILY_LIMIT", 30))
SESSION_LIMIT = int(get_secret("SESSION_LIMIT", 10))

if not APP_PASSWORD:
    st.error("APP_PASSWORD is not set. Add it to your secrets and restart.")
    st.stop()

if not st.session_state.get("authed"):
    with st.form("login"):
        pw = st.text_input("Enter the access password", type="password")
        entered = st.form_submit_button("Unlock", type="primary")
    if entered:
        if hmac.compare_digest(pw.encode(), str(APP_PASSWORD).encode()):
            st.session_state.authed = True
            st.rerun()
        else:
            time.sleep(1)  # slows down guessing
            st.error("Wrong password. Please try again.")
    st.stop()


@st.cache_resource
def usage_store():
    """One shared counter for everyone using the app."""
    return {"lock": threading.Lock(), "day": None, "count": 0}


def today():
    return datetime.now(timezone.utc).date().isoformat()


def used_today():
    store = usage_store()
    with store["lock"]:
        if store["day"] != today():
            store["day"], store["count"] = today(), 0
        return store["count"]


def try_consume():
    """Reserve one use. Returns (ok, message)."""
    store = usage_store()
    with store["lock"]:
        if store["day"] != today():
            store["day"], store["count"] = today(), 0
        uses = st.session_state.get("session_uses", 0)
        if uses >= SESSION_LIMIT:
            return False, f"You've used your {SESSION_LIMIT} generations for this visit. Please come back later."
        if store["count"] >= DAILY_LIMIT:
            return False, "The daily limit has been reached. Please try again tomorrow."
        store["count"] += 1
        st.session_state.session_uses = uses + 1
        return True, ""


def refund():
    """Give the use back if the request failed."""
    store = usage_store()
    with store["lock"]:
        store["count"] = max(0, store["count"] - 1)
        st.session_state.session_uses = max(0, st.session_state.get("session_uses", 1) - 1)

# ---------- API key ----------
api_key = os.environ.get("GEMINI_API_KEY")
if not api_key:
    try:
        api_key = st.secrets["GEMINI_API_KEY"]
    except Exception:
        api_key = None
if not api_key:
    st.error("No API key found. Set GEMINI_API_KEY and restart.")
    st.stop()

client = genai.Client(api_key=api_key)

PROMPT = """You are a professional meeting secretary.
From the meeting content, produce:
1. SUMMARY: 3-4 sentences.
2. DECISIONS: bullet list of what was agreed, including any conditions.
3. ACTION ITEMS: a table with Owner | Task | Deadline (write "Not stated" if missing).
4. OPEN QUESTIONS: everything unresolved, including anything postponed, deferred
   to "later" or "next week", or left without an owner.
5. RECAP MESSAGE: a short, friendly message that can be pasted into WhatsApp on
   its own. Start with the key decisions in one or two lines, then one line per
   person with their task and deadline, then the next meeting date. Do not refer
   to "the list above" or "the table".
Only use information from the content. Never invent names, dates or decisions.
For audio, if a name, acronym or number is unclear, write it exactly as heard
or write "unclear". Never expand an acronym unless it was spoken in full."""

# Primary model first, then a backup. Confirm the backup name in AI Studio.
MODELS = ["gemini-3.5-flash-lite", "gemini-3.5-flash"]

def generate(contents):
    last_error = None
    for model in MODELS:
        for attempt in range(3):
            try:
                return client.models.generate_content(
                    model=model,
                    contents=contents,
                    config=types.GenerateContentConfig(temperature=0.2),
                ).text
            except errors.ServerError as e:      # 503 and other server-side errors
                last_error = e
                time.sleep(2 * (attempt + 1))    # wait 2s, 4s, 6s
            except errors.ClientError as e:
                if e.code == 429:                # rate limit
                    last_error = e
                    time.sleep(5)
                else:
                    raise                        # key or request problems should show up
    raise last_error


def run(contents):
    """Returns (result, error_message). Exactly one of them is None."""
    try:
        return generate(contents), None
    except errors.ServerError:
        return None, "Google's AI is busy right now. Please wait a minute and try again."
    except errors.ClientError as e:
        if e.code == 429:
            return None, "Too many requests. Please wait a minute and try again."
        return None, f"Request failed ({e.code}). Check your API key and model name."
    except Exception as e:
        return None, f"Something went wrong: {e}"


# ---------- Word export ----------
def add_runs(paragraph, text):
    """Turn **bold** markers into real bold text."""
    for part in re.split(r"(\*\*.+?\*\*)", text):
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            paragraph.add_run(part[2:-2]).bold = True
        else:
            paragraph.add_run(part)

def markdown_to_docx(md, title="Meeting Minutes"):
    doc = Document()
    doc.add_heading(title, 0)
    doc.add_paragraph(datetime.now().strftime("%d %B %Y"))
    lines = md.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line:
            i += 1
            continue

        # Tables
        if line.startswith("|"):
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                is_separator = all(re.fullmatch(r":?-{2,}:?", c) for c in cells if c)
                if not is_separator:
                    rows.append(cells)
                i += 1
            if rows:
                cols = max(len(r) for r in rows)
                table = doc.add_table(rows=len(rows), cols=cols)
                table.style = "Table Grid"
                for r, row in enumerate(rows):
                    for c in range(cols):
                        cell = table.cell(r, c)
                        cell.text = ""
                        text = row[c] if c < len(row) else ""
                        run = cell.paragraphs[0].add_run(text.replace("**", ""))
                        run.bold = (r == 0)
            continue

        # Headings: "### 1. SUMMARY" or "**1. SUMMARY**"
        m = re.match(r"^#{1,6}\s*(.*)", line)
        bold_only = re.fullmatch(r"\*\*(.+)\*\*", line)
        if m:
            doc.add_heading(m.group(1).replace("**", ""), level=1)
        elif bold_only:
            doc.add_heading(bold_only.group(1), level=1)
        # Bullets
        elif re.match(r"^[*-]\s+", line):
            p = doc.add_paragraph(style="List Bullet")
            add_runs(p, re.sub(r"^[*-]\s+", "", line))
        # Normal text
        else:
            add_runs(doc.add_paragraph(), line)
        i += 1

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


# ---------- App state ----------
SAMPLE = """Weekly Team Meeting, Friday 4 December
Attendees: Kofi, Ama, Selorm, Efua

Kofi: The clean-up event was set for the 14th, but the venue is only free on the 20th.
Ama: The 20th works for me. We should confirm with the assembly office first. Selorm, can you call them?
Selorm: Yes, I'll call them on Monday and confirm the permit.
Kofi: Good. So the event moves to the 20th, as long as the permit is confirmed.
Efua: We have 800 cedis. About 300 for refreshments and 200 for gloves and bags.
Kofi: That leaves 300. Let's keep it as a reserve and decide later.
Ama: I'll design the flyer and post it on social media by Wednesday. Efua, can you send me the logo?
Efua: I'll send it tonight, and I'll get quotes for gloves and bags before Thursday.
Selorm: What about volunteers? We don't have a number yet.
Kofi: Let's ask people to sign up through the flyer. Nobody has decided who will lead the sign-up sheet.
Ama: Should we invite the local radio station? I'm not sure.
Kofi: Let's revisit next week. Next meeting is Friday 11 December."""

st.session_state.setdefault("result", None)
st.session_state.setdefault("error", None)
st.session_state.setdefault("transcript", "")


def use_sample():
    st.session_state.transcript = SAMPLE


def generate_minutes(contents, label):
    ok, message = try_consume()
    if not ok:
        st.session_state.result = None
        st.session_state.error = message
        return
    with st.status(label, expanded=False) as status:
        result, error = run(contents)
        if result:
            status.update(label="Minutes ready", state="complete")
        else:
            status.update(label="Something went wrong", state="error")
    if not result:
        refund()
    st.session_state.result = result
    st.session_state.error = error
    if result:
        st.toast("Your minutes are ready!", icon="✅")


# ---------- Inputs ----------
quota_slot = st.empty()
meeting_title = st.text_input("Meeting title (optional)",
                              placeholder="e.g. Weekly team meeting")

tab1, tab2 = st.tabs(["✍️ Paste transcript", "🎙️ Upload audio"])

with tab1:
    st.text_area("Paste your meeting notes or transcript", key="transcript",
                 height=250, placeholder="Paste notes, a chat discussion, or a transcript here...")
    c1, c2, _ = st.columns([1.3, 1.5, 1.2])
    with c1:
        go_text = st.button("✨ Generate minutes", key="go_text", type="primary")
    with c2:
        st.button("Try a sample meeting", on_click=use_sample)
    if go_text:
        if st.session_state.transcript.strip():
            generate_minutes([PROMPT, st.session_state.transcript], "Writing your minutes...")
        else:
            st.warning("Paste some notes first, or try the sample meeting.")

with tab2:
    audio = st.file_uploader("Upload a voice note or recording",
                             type=["mp3", "wav", "m4a", "ogg"])
    go_audio = st.button("✨ Generate minutes", key="go_audio", type="primary")
    if go_audio:
        if audio:
            part = types.Part.from_bytes(data=audio.read(),
                                         mime_type=audio.type or "audio/ogg")
            generate_minutes([PROMPT, part], "Listening and writing your minutes...")
        else:
            st.warning("Upload a voice note first.")

# ---------- Output ----------
result = st.session_state.result
error = st.session_state.error

if result:
    with st.container(key="result_card"):
        st.markdown(result)

    d1, d2, _ = st.columns([1.6, 1.2, 1])
    with d1:
        st.download_button(
            "⬇️ Download Word (.docx)",
            markdown_to_docx(result, meeting_title.strip() or "Meeting Minutes"),
            file_name="minutes.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            on_click="ignore",
        )
    with d2:
        st.download_button("Download .txt", result, file_name="minutes.txt",
                           on_click="ignore")

    with st.expander("Copy as plain text"):
        st.code(result, language=None)
elif error:
    st.error(error)

quota_slot.caption(f"Minutes left today: {max(0, DAILY_LIMIT - used_today())} of {DAILY_LIMIT}")
st.markdown('<div class="footer">Made with Streamlit and Gemini</div>',
            unsafe_allow_html=True)