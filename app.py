"""AI Resume / CV Analyzer - web version.
 
Same colours, layout and wording as the desktop (Tkinter) app.
All reading / analysis / export logic comes from analyzer_core.py.
"""
import html
import os
import re
import tempfile
from pathlib import Path
 
import streamlit as st
 
import analyzer_core as core
 
# ------------------------------------------------------------
# THEME  (copied from the desktop app's Theme class)
# ------------------------------------------------------------
BG, CARD, TEXT, MUTED, BORDER = "#F4F5FB", "#FFFFFF", "#1E2140", "#6C7293", "#E2E5F3"
PRIMARY, PRIMARY_DARK, PRIMARY_SOFT, ACCENT = "#4F46E5", "#3F38C4", "#EEF0FF", "#06B6D4"
SUCCESS, WARNING, DANGER = "#10B981", "#F59E0B", "#EF4444"
HEAD_FROM, HEAD_TO, TRACK = "#2A2784", "#6D4AE8", "#EDEFF8"
 
CATEGORY_COLORS = {
    "Programming & Technology": "#4F46E5",
    "Data & Analytics": "#0EA5E9",
    "Digital Marketing": "#EC4899",
    "Finance & Accounting": "#10B981",
    "Business & Management": "#F59E0B",
    "Human Resources": "#8B5CF6",
    "Soft Skills": "#64748B",
}
AVATAR_COLORS = ["#4F46E5", "#0EA5E9", "#EC4899", "#10B981", "#F59E0B", "#8B5CF6", "#EF4444", "#14B8A6"]
 
st.set_page_config(page_title=core.APP_TITLE, page_icon="📄", layout="wide",
                   initial_sidebar_state="collapsed")
 
CSS = f"""
<style>
:root {{
  color-scheme: light;
  --app-bg: {BG};
  --app-card: {CARD};
  --app-text: {TEXT};
  --app-muted: {MUTED};
  --app-border: {BORDER};
  --app-primary: {PRIMARY};
  --app-primary-dark: {PRIMARY_DARK};
  --app-primary-soft: {PRIMARY_SOFT};
  --app-track: {TRACK};
}}

html, body, [class*="css"], .stApp {{
  font-family: "Segoe UI", "Inter", system-ui, -apple-system, Roboto, Arial, sans-serif;
  color: var(--app-text);
}}
.stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"] {{ background: var(--app-bg) !important; color: var(--app-text) !important; color-scheme: light; }}
[data-testid="stWidgetLabel"] *, .stApp label {{ color: var(--app-text); }}
header[data-testid="stHeader"], #MainMenu, footer, [data-testid="stToolbar"],
[data-testid="stDecoration"] {{ display: none !important; }}
.block-container, [data-testid="stMainBlockContainer"] {{ padding: 0 22px 24px 22px !important; max-width: 100% !important; }}
/* helper elements that must not take up space: the <style> block and the invisible script frames */
div[data-testid="stElementContainer"]:has(iframe[data-testid="stIFrame"]):not([data-rs-show]),
div[data-testid="stElementContainer"]:has(style) {{ position:absolute !important; width:0 !important; height:0 !important;
  overflow:hidden !important; margin:0 !important; padding:0 !important; }}

/* ---------- gradient header ---------- */
.hdr {{ margin: 0 -22px 0 -22px; padding: 26px 34px; display:flex; align-items:center; gap:18px;
  background: linear-gradient(90deg, {HEAD_FROM}, {HEAD_TO}); color:#fff; }}
.hdr .logo {{ width:62px; height:62px; border-radius:50%; background:rgba(255,255,255,.16);
  display:flex; align-items:center; justify-content:center; font-size:30px; position:relative; flex:0 0 auto; }}
.hdr .logo .ok {{ position:absolute; right:-2px; bottom:-2px; width:22px; height:22px; border-radius:50%;
  background:{SUCCESS}; border:2px solid #fff; font-size:13px; line-height:18px; text-align:center; font-weight:700; }}
.hdr h1 {{ margin:0; font-size:27px; font-weight:700; color:#fff; letter-spacing:.2px; padding:0; }}
.hdr p {{ margin:4px 0 0 0; font-size:14px; color:#D9DCFF; }}
.hdr .chips {{ margin-left:auto; display:flex; gap:10px; flex-wrap:wrap; justify-content:flex-end; }}
.hdr .chip {{ background:rgba(255,255,255,.16); border-radius:20px; padding:7px 16px; font-size:13px; color:#E4E6FF; }}
.hdr .chip b {{ color:#fff; font-size:14px; margin-right:6px; }}
.strip {{ height:4px; margin: 0 -22px 14px -22px; background:var(--app-track); overflow:hidden; }}
.strip.on i {{ display:block; height:4px; width:35%; background:linear-gradient(90deg,var(--app-primary),{ACCENT});
  animation: slide 1.2s infinite ease-in-out; }}
@keyframes slide {{ 0% {{margin-left:-35%}} 100% {{margin-left:100%}} }}

/* ---------- cards ---------- */
.card {{ background:var(--app-card); border:1px solid var(--app-border); border-radius:12px; padding:16px 18px; }}
.card h3 {{ margin:0; font-size:16px; font-weight:700; color:var(--app-text); }}
.card .sub {{ font-size:12px; color:var(--app-muted); margin:2px 0 12px 0; }}
.kpi {{ background:var(--app-card); border:1px solid var(--app-border); border-radius:12px; padding:14px 18px 14px 20px; position:relative; overflow:hidden; }}
.kpi::before {{ content:""; position:absolute; left:0; top:0; bottom:0; width:5px; background:var(--c); }}
.kpi .cap {{ font-size:11px; font-weight:700; color:var(--app-muted); letter-spacing:.8px; text-transform:uppercase; }}
.kpi .val {{ font-size:30px; font-weight:700; color:var(--app-text); line-height:1.25; }}
.kpi .val.s {{ font-size:19px; padding:7px 0; }}

/* ---------- bar charts ---------- */
.bar {{ display:flex; align-items:center; gap:10px; height:30px; }}
.bar .lab {{ width:var(--lw,172px); flex:0 0 var(--lw,172px); font-size:12.5px; color:var(--app-text); white-space:nowrap;
  overflow:hidden; text-overflow:ellipsis; text-align:right; }}
.bar .track {{ flex:1; height:12px; background:var(--app-track); border-radius:6px; overflow:hidden; }}
.bar .fill {{ height:100%; border-radius:6px; background:var(--c,var(--app-primary)); }}
.bar .num {{ width:48px; font-size:12px; font-weight:700; color:var(--app-muted); }}

/* ---------- chips ---------- */
.chips2 {{ display:flex; flex-wrap:wrap; gap:7px; }}
.c2 {{ padding:4px 12px; border-radius:14px; font-size:12.5px; background:var(--bg); color:var(--fg); }}
.muted {{ color:var(--app-muted); font-size:13px; }}
.dot {{ display:inline-block; width:12px; height:12px; border-radius:50%; background:var(--c); margin-right:7px; vertical-align:-1px; }}

/* ---------- cv list ---------- */
.cvc {{ display:flex; align-items:center; gap:12px; }}
.av {{ width:42px; height:42px; border-radius:50%; flex:0 0 42px; color:#fff; font-weight:700; font-size:14px;
  display:flex; align-items:center; justify-content:center; background:var(--c); }}
.cvc .t {{ font-size:14px; font-weight:700; color:var(--app-text); line-height:1.2; }}
.cvc .s {{ font-size:12px; color:var(--app-muted); }}
.pbar {{ height:5px; background:var(--app-track); border-radius:3px; margin-top:6px; overflow:hidden; }}
.pbar i {{ display:block; height:100%; background:var(--c); }}
.badge {{ background:var(--app-primary-soft); color:var(--app-primary-dark); font-size:12px; font-weight:700; border-radius:10px; padding:1px 9px; margin-left:8px; }}
div[class*="st-key-cv_"] {{ background:var(--app-card); border:1px solid var(--app-border); border-radius:12px; padding:10px 12px; margin-bottom:8px; }}
div[class*="st-key-cv_"].sel {{ border-color:var(--app-primary); }}
div[class*="st-key-cvsel_"] {{ background:var(--app-card); border:2px solid var(--app-primary); border-radius:12px; padding:10px 12px; margin-bottom:8px; }}

/* ---------- table ---------- */
.tw {{ overflow-x:auto; }}
table.t {{ width:100%; border-collapse:collapse; font-size:13.5px; }}
table.t th {{ background:var(--app-primary-soft); color:var(--app-primary-dark); font-size:12px; font-weight:700; padding:11px 12px; text-align:left; white-space:nowrap; }}
table.t td {{ padding:9px 12px; border-bottom:1px solid var(--app-border); color:var(--app-text); }}
table.t tr:nth-child(odd) td {{ background:var(--app-primary-soft); }}
table.t .c {{ text-align:center; }}

/* ---------- skill matrix ---------- */
table.m {{ border-collapse:separate; border-spacing:3px; font-size:12px; }}
table.m th.sk {{ writing-mode:vertical-rl; transform:rotate(180deg); font-weight:600; color:var(--app-muted); padding:4px 0; height:120px; white-space:nowrap; font-size:11.5px; }}
table.m td.nm {{ padding-right:12px; white-space:nowrap; font-weight:600; color:var(--app-text); text-align:right; }}
table.m td.cell {{ width:24px; height:24px; border-radius:6px; background:var(--app-track); }}

/* ---------- detail ---------- */
.dh {{ display:flex; align-items:center; gap:18px; }}
.dh .av {{ width:72px; height:72px; flex:0 0 72px; font-size:24px; }}
.dh h2 {{ margin:0; font-size:25px; font-weight:700; color:var(--app-text); padding:0; }}
.pill {{ display:inline-block; background:var(--app-primary-soft); color:var(--app-primary-dark); font-size:12.5px; padding:3px 11px; border-radius:6px; margin:7px 7px 0 0; }}
.stats {{ margin-top:10px; font-size:13px; color:var(--app-muted); }}
.stats b {{ color:var(--app-primary); font-size:20px; margin-left:0; }}
.stats span {{ margin-right:22px; }}
.ring {{ width:108px; height:108px; border-radius:50%; flex:0 0 108px; margin-left:auto; position:relative;
  background: conic-gradient(var(--c) calc(var(--p)*1%), var(--app-track) 0); }}
.ring::after {{ content:""; position:absolute; inset:12px; background:var(--app-card); border-radius:50%; }}
.ring span {{ position:absolute; inset:0; display:flex; flex-direction:column; align-items:center; justify-content:center; z-index:2; }}
.ring b {{ font-size:22px; color:var(--app-text); line-height:1; }}
.ring small {{ font-size:11px; color:var(--app-muted); }}
.dt {{ font-size:19px; font-weight:700; color:var(--app-text); margin:2px 0 2px 0; }}
.dm {{ font-size:13px; color:var(--app-muted); margin-bottom:10px; }}
.sec {{ font-size:14px; font-weight:700; color:var(--app-primary-dark); margin:16px 0 5px 0; }}
.fld {{ font-size:14px; margin:3px 0; }} .fld b {{ color:var(--app-text); }}
.num {{ color:var(--app-primary-dark); font-weight:700; }}
.li {{ font-size:14px; margin:4px 0; }}
.metric {{ font-size:16px; font-weight:700; color:var(--app-primary-dark); margin:2px 0 6px 0; }}
.role {{ font-size:15px; font-weight:700; color:var(--app-text); margin-top:12px; }}
.subh {{ font-size:12.5px; font-style:italic; color:var(--app-muted); margin-bottom:3px; }}
.okk {{ color:{SUCCESS}; font-weight:700; }} .bad {{ color:#9AA0C8; }}

/* ---------- empty state ---------- */
.empty {{ text-align:center; padding:70px 20px; }}
.empty .ic {{ width:76px; height:76px; border-radius:50%; background:var(--app-primary-soft); margin:0 auto 16px auto;
  display:flex; align-items:center; justify-content:center; font-size:34px; }}
.empty h3 {{ font-size:20px; margin:0 0 6px 0; color:var(--app-text); }}
.empty p {{ color:var(--app-muted); font-size:14px; max-width:520px; margin:0 auto; }}

/* ---------- streamlit widgets (always light, same look as the desktop app) ---------- */
[data-testid="stFileUploader"] section, [data-testid="stFileUploaderDropzone"] {{ background:#FFFFFF !important; border:2px dashed #C5CAF0 !important; border-radius:14px; padding:20px 16px; }}
[data-testid="stFileUploader"] section:hover, [data-testid="stFileUploaderDropzone"]:hover {{ border-color:var(--app-primary) !important; background:var(--app-primary-soft) !important; }}
[data-testid="stFileUploaderDropzoneInstructions"], [data-testid="stFileUploaderDropzoneInstructions"] * ,
[data-testid="stFileUploader"] small {{ color:var(--app-muted) !important; }}
[data-testid="stFileUploaderDropzone"] button {{ background:var(--app-primary) !important; color:#FFFFFF !important; border:1px solid var(--app-primary) !important;
  border-radius:10px; font-weight:600; }}
[data-testid="stFileUploaderDropzone"] button *  {{ color:#FFFFFF !important; }}
[data-testid="stFileUploaderDropzone"] button:hover {{ background:var(--app-primary-dark) !important; }}

.stButton > button, .stDownloadButton > button {{ border-radius:10px; border:1px solid #C5CAF0 !important; background:#FFFFFF !important;
  color:var(--app-primary-dark) !important; font-weight:600; box-shadow:none; }}
.stButton > button *, .stDownloadButton > button * {{ color:inherit !important; }}
.stButton > button:hover, .stDownloadButton > button:hover {{ border-color:var(--app-primary) !important; color:var(--app-primary) !important; background:var(--app-primary-soft) !important; }}
.stButton > button:disabled {{ background:#F1F2FA !important; color:#9AA0C8 !important; border-color:var(--app-border) !important; opacity:1; }}
.stButton > button[kind="primary"], .stDownloadButton > button[kind="primary"] {{ background:var(--app-primary) !important; color:#FFFFFF !important;
  border-color:var(--app-primary) !important; padding:.55rem 1.6rem; }}
.stButton > button[kind="primary"]:hover, .stDownloadButton > button[kind="primary"]:hover {{ background:var(--app-primary-dark) !important; color:#FFFFFF !important; }}

/* Download Report button */
[data-testid="stPopover"] button {{ background:var(--app-primary) !important; color:#FFFFFF !important; border:1px solid var(--app-primary) !important;
  border-radius:10px; font-weight:600; min-height:42px; }}
[data-testid="stPopover"] button * {{ color:#FFFFFF !important; fill:#FFFFFF !important; }}
[data-testid="stPopover"] button:hover {{ background:var(--app-primary-dark) !important; }}
[data-testid="stPopoverBody"] {{ background:#FFFFFF !important; color:var(--app-text) !important; border:1px solid var(--app-border); border-radius:12px; }}
[data-testid="stPopoverBody"] label *, [data-testid="stPopoverBody"] p, [data-testid="stPopoverBody"] span {{ color:var(--app-text); }}

/* Combined Analysis / Candidate Detail switch */
button[data-variant="segmented_control"], button[data-testid^="stBaseButton-segmented_control"] {{ background:#FFFFFF !important; color:var(--app-primary-dark) !important;
  border:1px solid #C5CAF0 !important; font-weight:600; min-height:40px; box-shadow:none !important; }}
button[data-variant="segmented_control"] *, button[data-testid^="stBaseButton-segmented_control"] * {{ color:inherit !important; }}
button[data-variant="segmented_control"]:hover, button[data-testid^="stBaseButton-segmented_control"]:hover {{ background:var(--app-primary-soft) !important; }}
button[data-variant="segmented_control"][aria-checked="true"], button[data-variant="segmented_control"][data-selected="true"],
button[data-testid="stBaseButton-segmented_controlActive"], button[data-testid^="stBaseButton-segmented_control"][aria-pressed="true"] {{
  background:var(--app-primary) !important; color:#FFFFFF !important; border-color:var(--app-primary) !important; }}

button[data-baseweb="tab"] {{ font-weight:600; color:var(--app-muted) !important; background:transparent !important; }}
button[data-baseweb="tab"][aria-selected="true"] {{ color:var(--app-primary) !important; }}
[data-baseweb="tab-highlight"] {{ background:var(--app-primary) !important; }}
[data-baseweb="tab-border"] {{ background:var(--app-border) !important; }}
[data-testid="stTab"] {{ color:var(--app-muted) !important; font-weight:600; background:transparent !important; }}
[data-testid="stTab"] * {{ color:inherit !important; }}
[data-testid="stTab"][aria-selected="true"], [data-testid="stTab"][data-selected="true"] {{ color:var(--app-primary) !important; }}
[data-testid="stTab"]:hover {{ color:var(--app-primary-dark) !important; }}
.react-aria-SelectionIndicator {{ background:var(--app-primary) !important; border-color:var(--app-primary) !important; }}
[role="tablist"] {{ border-color:var(--app-border) !important; }}

[data-testid="stHeaderActionElements"] {{ display:none !important; }}
table.t, table.t th, table.t td {{ border-left:0 !important; border-right:0 !important; border-top:0 !important; }}
table.t th {{ border-bottom:1px solid var(--app-border) !important; }}
table.t td {{ border-bottom:1px solid var(--app-border) !important; }}
/* radio buttons */
[data-testid="stRadioOption"] > div > div:first-child {{ background:#FFFFFF !important; border:2px solid #C5CAF0 !important; box-sizing:border-box; }}
[data-testid="stRadioOption"] > div > div:first-child > div {{ background:transparent !important; }}
[data-testid="stRadioOption"][data-selected="true"] > div > div:first-child {{ border-color:var(--app-primary) !important; }}
[data-testid="stRadioOption"][data-selected="true"] > div > div:first-child > div {{ background:var(--app-primary) !important; }}
/* notices (success / warning / error) in light colours */
[data-testid="stAlertContainer"] {{ background:#EEF0FF !important; border:1px solid #C5CAF0 !important; border-radius:10px; }}
[data-testid="stAlertContainer"] * {{ color:var(--app-text) !important; }}
[data-testid="stAlertContainer"]:has([data-testid="stAlertContentSuccess"]) {{ background:#E6F8F1 !important; border-color:#9FE0C6 !important; }}
[data-testid="stAlertContainer"]:has([data-testid="stAlertContentSuccess"]) * {{ color:#0B7A57 !important; }}
[data-testid="stAlertContainer"]:has([data-testid="stAlertContentWarning"]) {{ background:#FFF6E0 !important; border-color:#F5D78A !important; }}
[data-testid="stAlertContainer"]:has([data-testid="stAlertContentError"]) {{ background:#FDECEC !important; border-color:#F5B5B5 !important; }}

[data-baseweb="input"], [data-baseweb="base-input"], [data-baseweb="textarea"], [data-baseweb="select"] > div {{ background:#FFFFFF !important; border-color:var(--app-border) !important; border-radius:10px; }}
[data-testid="stTextInputRootElement"], [data-testid="stTextAreaRootElement"], [data-testid="stNumberInputContainer"] {{ background:#FFFFFF !important;
  border:1px solid var(--app-border) !important; border-radius:10px !important; box-shadow:none !important; }}
[data-testid="stTextInputRootElement"]:focus-within, [data-testid="stTextAreaRootElement"]:focus-within {{ border-color:var(--app-primary) !important; }}
input, textarea {{ color:var(--app-text) !important; -webkit-text-fill-color:var(--app-text) !important; background:#FFFFFF !important; }}
input::placeholder, textarea::placeholder {{ color:var(--app-muted) !important; -webkit-text-fill-color:var(--app-muted) !important; }}
[data-baseweb="select"] * {{ color:var(--app-text); }}
[data-baseweb="menu"], [data-baseweb="popover"] ul {{ background:#FFFFFF !important; }}
[data-baseweb="menu"] li {{ color:var(--app-text) !important; }}
[data-testid="stExpander"] details {{ background:#FFFFFF !important; border:1px solid var(--app-border) !important; border-radius:12px; }}
[data-testid="stExpander"] summary, [data-testid="stExpander"] summary * {{ color:var(--app-text) !important; }}
div[class*="st-key-modebar"] [data-testid="stSegmentedControl"] button, div[class*="st-key-modebar"] label {{ border-radius:22px; }}
.foot {{ font-size:12px; color:var(--app-muted); display:flex; justify-content:space-between; margin-top:14px; }}
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)
 
 
# ------------------------------------------------------------
# small helpers (same behaviour as the desktop app)
# ------------------------------------------------------------
def esc(x):
    return html.escape(str(x if x is not None else ""))
 
 
def shorten(text, limit):
    text = text or ""
    return text if len(text) <= limit else text[:limit - 1].rstrip() + "…"
 
 
def initials(text):
    words = re.findall(r"[A-Za-zÀ-ÿ]+", text or "")
    if not words:
        return "?"
    if len(words) == 1:
        return words[0][:2].upper()
    return (words[0][0] + words[-1][0]).upper()
 
 
def avatar_color(key):
    return AVATAR_COLORS[sum(ord(ch) for ch in (key or "?")) % len(AVATAR_COLORS)]
 
 
def level_color(p):
    return SUCCESS if p >= 75 else WARNING if p >= 50 else DANGER
 
 
def pct_text(v):
    t = f"{v + 1e-9:.1f}"
    return (t[:-2] if t.endswith(".0") else t) + "%"
 
 
def _mix(c1, c2, t):
    a = [int(c1.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)]
    b = [int(c2.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)]
    return "#%02x%02x%02x" % tuple(round(a[i] + (b[i] - a[i]) * t) for i in range(3))
 
 
def chips(items, bg, fg):
    if not items:
        return ""
    return '<div class="chips2">' + "".join(
        f'<span class="c2" style="--bg:{bg};--fg:{fg}">{esc(i)}</span>' for i in items) + "</div>"
 
 
def bar_rows(items, color=PRIMARY, label_w=172, fmt=None, color_fn=None, max_value=None):
    if not items:
        return '<div class="muted">Nothing to show yet.</div>'
    top = max_value or max(v for _l, v in items) or 1
    out = []
    for label, value in items:
        c = color_fn(value) if color_fn else color
        w = max(2, min(100, value / top * 100))
        out.append(
            f'<div class="bar" style="--lw:{label_w}px"><div class="lab" title="{esc(label)}">{esc(label)}</div>'
            f'<div class="track"><div class="fill" style="width:{w:.1f}%;--c:{c}"></div></div>'
            f'<div class="num">{esc(fmt(value) if fmt else value)}</div></div>')
    return "".join(out)
 
 
def card(title, subtitle, body):
    sub = f'<div class="sub">{esc(subtitle)}</div>' if subtitle else ""
    return f'<div class="card"><h3>{esc(title)}</h3>{sub}{body}</div>'
 
 
def empty_state(title, text, icon="➕"):
    st.markdown(f'<div class="empty"><div class="ic">{icon}</div><h3>{esc(title)}</h3><p>{esc(text)}</p></div>',
                unsafe_allow_html=True)
 
 
import json
import streamlit.components.v1 as components

# ------------------------------------------------------------
# state & persistence
# ------------------------------------------------------------
S = st.session_state
S.setdefault("entries", [])
S.setdefault("next_id", 1)
S.setdefault("selected", None)
S.setdefault("uploader_key", 0)
S.setdefault("notice", None)

def save_current_state():
    """Save analysis state to browser localStorage to prevent accidental data loss."""
    if S.entries:
        try:
            # Prepare serializable state
            state_data = {
                "entries": [{
                    "id": e["id"],
                    "sig": list(e["sig"]) if isinstance(e.get("sig"), (list, tuple)) else e.get("sig"),
                    "name": e["name"],
                    "status": e["status"],
                    "analysis": e["analysis"],
                    "error": e["error"]
                } for e in S.entries],
                "next_id": S.next_id,
                "selected": S.selected
            }
            json_str = json.dumps(state_data)
            components.html(f"""
            <script>
                try {{
                    localStorage.setItem("resume_analyzer_session", JSON.stringify({json.dumps(json_str)}));
                }} catch(e) {{ console.error("Could not save session to localStorage", e); }}
            </script>
            """, height=0)
        except Exception as err:
            pass

# Check and render "Restore session" banner if localStorage has saved state
restore_banner_html = """
<style>html,body{margin:0;font-family:"Segoe UI",system-ui,-apple-system,Roboto,Arial,sans-serif}</style>
<div id="restore-banner" style="display:none; background:#EEF0FF; border:1px solid #4F46E5; padding:10px 16px; border-radius:8px; margin-bottom:14px; align-items:center; justify-content:space-between;">
    <span style="color:#1E2140; font-size:13.5px;"><b>Restored session found!</b> Previous analysis data is available.</span>
    <div>
        <button onclick="restoreSession()" style="background:#4F46E5; color:white; border:none; padding:6px 12px; border-radius:6px; cursor:pointer; font-weight:600; margin-right:8px;">Restore Session</button>
        <button onclick="dismissBanner()" style="background:transparent; color:#6C7293; border:1px solid #C5CAF0; padding:6px 12px; border-radius:6px; cursor:pointer;">Dismiss</button>
    </div>
</div>
<script>
    function sizeFrame(h) {
        try { const fe = window.frameElement; if (fe) { fe.setAttribute("height", h); fe.style.height = h + "px";
            if (h) { fe.parentElement.setAttribute("data-rs-show", "1"); } else { fe.parentElement.removeAttribute("data-rs-show"); } } } catch (e) {}
    }
    const saved = localStorage.getItem("resume_analyzer_session");
    if (saved && !sessionStorage.getItem("restore_dismissed")) {
        const banner = document.getElementById("restore-banner");
        if (banner) { banner.style.display = "flex"; sizeFrame(64); }
    }
    function restoreSession() {
        const saved = localStorage.getItem("resume_analyzer_session");
        if (saved) {
            // Signal to python via custom URL param or trigger reload
            const data = JSON.parse(saved);
            const url = new URL(window.location.href);
            url.searchParams.set("restore_data", encodeURIComponent(data));
            window.location.href = url.toString();
        }
    }
    function dismissBanner() {
        sessionStorage.setItem("restore_dismissed", "true");
        const banner = document.getElementById("restore-banner");
        if (banner) banner.style.display = "none";
        sizeFrame(0);
    }
</script>
"""
components.html(restore_banner_html, height=0)

# Check for restore query param
if "restore_data" in st.query_params:
    try:
        raw_data = st.query_params.get("restore_data")
        import urllib.parse
        decoded = urllib.parse.unquote(raw_data)
        restored = json.loads(json.loads(decoded)) if isinstance(decoded, str) else json.loads(decoded)
        if isinstance(restored, dict) and "entries" in restored:
            # Convert back signatures to tuples
            for e in restored["entries"]:
                if isinstance(e.get("sig"), list):
                    e["sig"] = tuple(e["sig"])
            S.entries = restored["entries"]
            S.next_id = restored.get("next_id", len(S.entries) + 1)
            S.selected = restored.get("selected")
            S.notice = ("success", "Session restored from browser storage!")
            # Clear restore query param
            st.query_params.clear()
            st.rerun()
    except Exception as e:
        st.query_params.clear()

 
 
def analyse_uploads(files):
    known = {e["sig"] for e in S.entries}
    added = dup = 0
    for f in files:
        sig = (f.name, f.size)
        if sig in known:
            dup += 1
            continue
        known.add(sig)
        entry = {"id": S.next_id, "sig": sig, "name": f.name, "status": "done", "analysis": None, "error": None}
        S.next_id += 1
        suffix = Path(f.name).suffix
        with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
            tmp.write(f.getbuffer())
            path = tmp.name
        try:
            analysis = core.analyze_resume(path)
            analysis["_id"] = entry["id"]
            analysis["filename"] = f.name
            analysis["file"] = f.name
            entry["analysis"] = analysis
        except Exception as error:  # shown on the red card, like the desktop app
            entry["status"], entry["error"] = "error", str(error)
        finally:
            try:
                os.unlink(path)
            except OSError:
                pass
        S.entries.append(entry)
        added += 1
        if S.selected is None and entry["status"] == "done":
            S.selected = entry["id"]
    save_current_state()
    msg = f"Added {added} CV{'s' if added != 1 else ''} — analysis finished."
    if dup:
        msg += f"  ({dup} already in the list)"
    S.notice = ("success" if added else "warning",
                msg if added else "Those CVs are already in your list.")
 
 
def get_entry(eid):
    return next((e for e in S.entries if e["id"] == eid), None)
 
 
done = [e for e in S.entries if e["status"] == "done" and e["analysis"]]
 
# ------------------------------------------------------------
# header
# ------------------------------------------------------------
avg = sum(e["analysis"]["completeness"] for e in done) / len(done) if done else 0
st.markdown(
    f'<div class="hdr"><div class="logo">📄<span class="ok">✓</span></div>'
    f'<div><h1>{esc(core.APP_TITLE)}</h1>'
    f'<p>Add one or many CVs, analyze them together, and download a Word or Excel report.</p></div>'
    f'<div class="chips"><span class="chip"><b>{len(done)}</b>CVs analyzed</span>'
    f'<span class="chip"><b>{avg:.0f}%</b>avg. complete</span></div></div>'
    f'<div class="strip"></div>', unsafe_allow_html=True)
 
if S.notice:
    kind, text = S.notice
    {"success": st.success, "warning": st.warning}.get(kind, st.info)(text)
    S.notice = None
 
left, right = st.columns([1, 2.7], gap="large")
 
# ------------------------------------------------------------
# LEFT: add + list
# ------------------------------------------------------------
with left:
    st.markdown(
        f'<div style="text-align:center;font-weight:700;font-size:16px;margin-bottom:2px">Drop your CVs here</div>'
        f'<div style="text-align:center;color:{MUTED};font-size:13px">or click Browse — add as many as you like</div>',
        unsafe_allow_html=True)
    uploads = st.file_uploader(
        "Add CVs", accept_multiple_files=True, label_visibility="collapsed",
        type=["pdf", "docx", "doc", "rtf", "odt", "txt", "png", "jpg", "jpeg", "pptx", "xlsx", "xls", "csv"],
        key=f"up_{S.uploader_key}")
    if uploads:
        with st.spinner("Reading your CVs…"):
            analyse_uploads(uploads)
        S.uploader_key += 1
        st.rerun()
 
    c1, c2, c3 = st.columns([1.2, 0.7, 0.8])
    c1.markdown(f'<span style="font-weight:700;font-size:16px">Your CVs</span>'
                f'<span class="badge">{len(S.entries)}</span>', unsafe_allow_html=True)
    if c3.button("Clear all", use_container_width=True, disabled=not S.entries):
        S.entries, S.selected = [], None
        save_current_state()
        st.rerun()
 
    if not S.entries:
        st.markdown(f'<div class="card muted" style="text-align:center;padding:34px 16px">No CVs yet.<br>'
                    f'Drop files on the box above<br>or click Browse to choose them.</div>',
                    unsafe_allow_html=True)
 
    for e in S.entries:
        sel = e["id"] == S.selected
        with st.container(key=f"{'cvsel' if sel else 'cv'}_{e['id']}"):
            if e["status"] == "done":
                a = e["analysis"]
                label = core.candidate_label(a)
                pct = a["completeness"]
                st.markdown(
                    f'<div class="cvc"><div class="av" style="--c:{avatar_color(label)}">{esc(initials(label))}</div>'
                    f'<div style="flex:1;min-width:0"><div class="t">{esc(shorten(label, 30))}</div>'
                    f'<div class="s">{pct_text(pct)} complete · {len(a["all_skills"])} skills</div>'
                    f'<div class="pbar"><i style="width:{pct}%;--c:{level_color(pct)}"></i></div></div></div>',
                    unsafe_allow_html=True)
            else:
                st.markdown(
                    f'<div class="cvc"><div class="av" style="--c:{DANGER}">!</div><div style="flex:1;min-width:0">'
                    f'<div class="t">{esc(shorten(e["name"], 30))}</div>'
                    f'<div class="s" style="color:{DANGER}">Could not be analyzed</div></div></div>',
                    unsafe_allow_html=True)
            b1, b2 = st.columns(2)
            if b1.button("Open", key=f"open_{e['id']}", use_container_width=True):
                S.selected = e["id"]
                S["mode"] = "Candidate Detail"
                st.rerun()
            if b2.button("Remove", key=f"rm_{e['id']}", use_container_width=True):
                S.entries = [x for x in S.entries if x["id"] != e["id"]]
                if S.selected == e["id"]:
                    S.selected = next((x["id"] for x in S.entries if x["status"] == "done"), None)
                save_current_state()
                st.rerun()
 
# ------------------------------------------------------------
# RIGHT: analysis
# ------------------------------------------------------------
with right:
    top_l, top_r = st.columns([2.2, 1])
    with top_l:
        with st.container(key="modebar"):
            mode = st.segmented_control("View", ["Combined Analysis", "Candidate Detail"],
                                        default="Combined Analysis", key="mode",
                                        label_visibility="collapsed") or "Combined Analysis"
    with top_r:
        export_slot = st.container()
 
    target_text = ""
    jd_text = ""
    if mode == "Combined Analysis":
        t1, t2 = st.columns([2.2, 1])
        target_text = t2.text_input("Target skills", placeholder="e.g. Python, SQL, Power BI",
                                    key="target", help="Type the skills you want. Each CV gets a match %.")

        # Full JD paste area with skill extraction
        with st.expander("📋 Paste Full Job Description (Optional)", expanded=False):
            jd_text = st.text_area(
                "Job Description",
                placeholder="Paste the full job description here...",
                height=200,
                key="jd_text",
                help="Paste a full job description. Click 'Extract Skills' to populate target skills from the JD."
            )
            if st.button("🔍 Extract Skills from JD", key="extract_jd_skills", use_container_width=True):
                if jd_text.strip():
                    jd_skills = core.extract_skills_by_category(jd_text)
                    # Flatten skills from all categories
                    all_jd_skills = []
                    for cat, skills in jd_skills.items():
                        all_jd_skills.extend(skills)
                    if all_jd_skills:
                        # Update session state target skills
                        st.session_state.target = ", ".join(all_jd_skills)
                        st.success(f"Extracted {len(all_jd_skills)} skills from JD!")
                        st.rerun()
                    else:
                        st.warning("No recognized skills found in the job description.")
                else:
                    st.warning("Please paste a job description first.")

    # Use target from session state (may have been updated by JD extraction)
    required = core.parse_required_skills(S.get("target", "")) if S.get("target") else []
    combined = core.build_combined_analysis([e["analysis"] for e in done], required) if done else None
 
    # ---------- download report ----------
    with export_slot:
        with st.popover("↓  Download Report", use_container_width=True):
            if not done:
                st.caption("Analyze at least one CV first, then download the report.")
            else:
                fmt = st.radio("File type", ["Word Document", "Excel Workbook", "Text File"], key="fmt")
                sel_entry = get_entry(S.selected)
                scope_opts = ["All CVs"] + (["Selected CV only"] if sel_entry and sel_entry["status"] == "done" else [])
                scope = st.radio("What to include", scope_opts, key="scope")
                key = {"Word Document": ("docx", ".docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
                       "Excel Workbook": ("xlsx", ".xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
                       "Text File": ("txt", ".txt", "text/plain")}[fmt]
                analyses = [sel_entry["analysis"]] if scope == "Selected CV only" else [e["analysis"] for e in done]
                try:
                    comb = core.build_combined_analysis(analyses, required)
                    with tempfile.TemporaryDirectory() as tmpdir:
                        out = os.path.join(tmpdir, "report" + key[1])
                        core.EXPORTERS[key[0]](out, analyses, comb)
                        data = Path(out).read_bytes()
                    st.download_button("Download", data=data, type="primary", use_container_width=True,
                                       file_name=core.default_report_name(len(analyses)) + key[1], mime=key[2])
                except Exception as err:
                    st.error(f"Export error: {err}")
 
    # ---------- COMBINED ----------
    if mode == "Combined Analysis":
        if not done:
            if S.entries:
                empty_state("Nothing to compare yet",
                            "None of the CVs could be analyzed. Check the red cards on the left.", "!")
            else:
                empty_state("Add CVs to see them analyzed together",
                            "Drop several CVs on the left. You'll get a ranking, a skill heat-map, "
                            "shared and distinctive skills — and a Word or Excel report to download.")
        else:
            count = combined["count"]
            t_dash, t_cmp, t_mat = st.tabs(["Dashboard", "Compare Candidates", "Skill Matrix"])
 
            # ---- dashboard ----
            with t_dash:
                k = st.columns(4)
                kp = [("CVs analyzed", str(count), PRIMARY, False),
                      ("Avg. complete", f"{combined['avg_completeness']:.1f}%", SUCCESS, False),
                      ("Unique skills", str(combined["total_unique_skills"]), ACCENT, False),
                      ("Top area", combined["top_area"], WARNING, len(combined["top_area"]) > 12)]
                for col, (cap, val, c, small) in zip(k, kp):
                    col.markdown(f'<div class="kpi" style="--c:{c}"><div class="cap">{esc(cap)}</div>'
                                 f'<div class="val{" s" if small else ""}">{esc(val)}</div></div>',
                                 unsafe_allow_html=True)
                st.write("")
                a, b = st.columns([3, 2])
                a.markdown(card("Most common skills", "The skills that appear in most CVs",
                                bar_rows([(s, c) for s, c, _h in combined["skill_freq"][:10]], PRIMARY, 150,
                                         lambda v: f"{int(v)}/{count}", max_value=count)), unsafe_allow_html=True)
                b.markdown(card("Career areas", "Where the candidates work",
                                bar_rows([(s, c) for s, c, _h in combined["career_freq"][:8]], ACCENT, 150,
                                         lambda v: f"{int(v)}/{count}", max_value=count)), unsafe_allow_html=True)
                st.write("")
                by_c = sorted(combined["rows"], key=lambda r: (-r["completeness"], r["label"].lower()))
                st.markdown(card("Profile completeness",
                                 "How many CV sections were found for each candidate",
                                 bar_rows([(r["label"], r["completeness"]) for r in by_c[:12]], label_w=210,
                                          fmt=lambda v: f"{v:.1f}%", color_fn=level_color, max_value=100)),
                            unsafe_allow_html=True)
                st.write("")
                c1, c2 = st.columns(2)
                common = chips(combined["common_skills"], "#D8F5EE", "#0B7A57") or \
                    '<div class="muted">Add at least two CVs to see shared skills.</div>'
                c1.markdown(card("Skills every CV shares", "Common ground across the whole group", common),
                            unsafe_allow_html=True)
                uniq = combined["unique_skills"]
                if not uniq:
                    ub = ('<div class="muted">Add at least two CVs to see what makes each candidate different.</div>'
                          if count < 2 else '<div class="muted">No skills are unique to a single candidate.</div>')
                else:
                    parts = []
                    for n, (label, skills) in enumerate(uniq.items()):
                        if n >= 6:
                            parts.append(f'<div class="muted">+ {len(uniq) - n} more candidates (see Compare)</div>')
                            break
                        col = avatar_color(label)
                        parts.append(f'<div style="margin-top:{0 if n == 0 else 12}px;margin-bottom:5px">'
                                     f'<span class="dot" style="--c:{col}"></span><b>{esc(shorten(label, 34))}</b></div>'
                                     + chips(skills[:14], _mix(col, "#FFFFFF", .86), _mix(col, "#000000", .3)))
                    ub = "".join(parts)
                c2.markdown(card("Distinctive skills", "Skills that only one candidate has", ub), unsafe_allow_html=True)
 
            # ---- compare ----
            with t_cmp:
                f1, f2, f3 = st.columns([2.2, 1.2, 1])
                query = f1.text_input("Filter", placeholder="Filter by name, skill, role or career area…",
                                      label_visibility="collapsed").lower().strip()
                has_match = bool(combined["required"])
                sort_opts = ["Rank", "Candidate", "Email", "Phone", "Completeness", "Skills", "Career Area"] + \
                            (["Match"] if has_match else [])
                sort_by = f2.selectbox("Sort by", sort_opts, label_visibility="collapsed")
                desc = f3.toggle("Descending", value=sort_by in ("Completeness", "Skills", "Match"))
                rows = []
                for r in combined["rows"]:
                    hay = " ".join([r["label"], r["email"], r["filename"], r["top_area"]]
                                   + r["skills"] + r["career_areas"] + r["roles"]).lower()
                    if not query or query in hay:
                        rows.append(r)
                keyf = {"Rank": lambda r: r["rank"], "Candidate": lambda r: r["label"].lower(),
                        "Email": lambda r: (r["email"] or "~").lower(), "Phone": lambda r: r["phone"] or "~",
                        "Completeness": lambda r: r["completeness"], "Skills": lambda r: r["skill_count"],
                        "Career Area": lambda r: r["top_area"].lower(),
                        "Match": lambda r: r["match_pct"] if r["match_pct"] is not None else -1}[sort_by]
                rows.sort(key=keyf, reverse=desc)

                # Build DataFrame for st.dataframe with row selection
                import pandas as pd
                df_data = []
                for r in rows:
                    row = {
                        "#": r["rank"],
                        "Candidate": r["label"],
                        "Email": r["email"] or "—",
                        "Phone": r["phone"] or "—",
                        "Completeness": r["completeness"],
                        "Skills": r["skill_count"],
                        "Career Area": r["top_area"],
                    }
                    if has_match:
                        row["Match"] = f'{r["match_pct"]:.0f}%  ({len(r["matched"])}/{len(combined["required"])})'
                        row["Match_Pct"] = r["match_pct"]  # for sorting/progress bar
                    row["_id"] = r.get("entry_id")  # store id for selection
                    df_data.append(row)

                if df_data:
                    df = pd.DataFrame(df_data)

                    # Configure columns
                    col_config = {
                        "#": st.column_config.NumberColumn("#", width="small"),
                        "Candidate": st.column_config.TextColumn("Candidate", width="medium"),
                        "Email": st.column_config.TextColumn("Email", width="medium"),
                        "Phone": st.column_config.TextColumn("Phone", width="small"),
                        "Completeness": st.column_config.ProgressColumn(
                            "Completeness",
                            min_value=0,
                            max_value=100,
                            format="%.1f%%",
                            width="medium",
                        ),
                        "Skills": st.column_config.NumberColumn("Skills", width="small"),
                        "Career Area": st.column_config.TextColumn("Career Area", width="medium"),
                    }
                    if has_match:
                        col_config["Match"] = st.column_config.ProgressColumn(
                            "Match",
                            min_value=0,
                            max_value=100,
                            format="%d%%",
                            width="medium",
                        )
                        col_config["Match_Pct"] = None  # hide
                        col_config["_id"] = None  # hide

                    # Display interactive dataframe with row selection
                    event = st.dataframe(
                        df,
                        column_config=col_config,
                        use_container_width=True,
                        hide_index=True,
                        on_select="rerun",
                        selection_mode="single-row",
                    )

                    # Handle row selection - open Candidate Detail
                    if event.selection.rows:
                        selected_idx = event.selection.rows[0]
                        selected_row = df.iloc[selected_idx]
                        selected_id = selected_row.get("_id")
                        if selected_id:
                            S.selected = selected_id
                            S["mode"] = "Candidate Detail"
                            st.rerun()

                    info = f"{len(rows)} of {len(combined['rows'])} CVs"
                    if has_match and combined["rows"]:
                        best = combined["rows"][0]
                        info += f"  ·  Best: {shorten(best['label'], 18)} ({best['match_pct']:.0f}%)"
                    st.caption(info + "  ·  Click a row to open Candidate Detail")
                else:
                    st.info("No candidates match the current filter.")
 
            # ---- matrix ----
            with t_mat:
                skills = [s for s, _c, _h in combined["skill_freq"][:30]]
                cat_of = {}
                for e in done:
                    for cat, lst in e["analysis"]["skills_by_category"].items():
                        for s in lst:
                            cat_of.setdefault(s, cat)
                head = "".join(f'<th class="sk">{esc(s)}</th>' for s in skills)
                body = []
                for r in combined["rows"]:
                    has = set(r["skills"])
                    tds = []
                    for s in skills:
                        if s in has:
                            col = CATEGORY_COLORS.get(cat_of.get(s, ""), PRIMARY)
                            tds.append(f'<td class="cell" title="{esc(r["label"])} — {esc(s)}" style="background:{col}"></td>')
                        else:
                            tds.append('<td class="cell"></td>')
                    body.append(f'<tr><td class="nm">{esc(shorten(r["label"], 26))}</td>{"".join(tds)}</tr>')
                legend = "".join(f'<span style="margin-right:14px"><span class="dot" style="--c:{c}"></span>'
                                 f'<span class="muted" style="font-size:12px">{esc(n)}</span></span>'
                                 for n, c in CATEGORY_COLORS.items())
                st.markdown(
                    f'<div class="card"><h3>Who has which skill</h3><div class="sub">The 30 most common skills across '
                    f'all CVs. Hover a cell for details.</div><div class="tw"><table class="m"><thead><tr><th></th>{head}'
                    f'</tr></thead><tbody>{"".join(body)}</tbody></table></div>'
                    f'<div style="margin-top:12px">{legend}</div></div>', unsafe_allow_html=True)
 
    # ---------- DETAIL ----------
    else:
        entry = get_entry(S.selected)
        if not S.entries:
            empty_state("No CVs yet", "Add a CV and its detailed profile will show up here.")
        elif entry is None:
            empty_state("Pick a CV from your list", "Click Open on any card on the left to see that candidate's full profile.")
        elif entry["status"] == "error":
            empty_state("This CV couldn't be analyzed", f"{entry['name']} — {entry['error']}", "!")
        else:
            d = entry["analysis"]
            label = core.candidate_label(d)
            pills = "".join(f'<span class="pill">{esc(t)}</span>' for t in
                            (d["email"] or "No email found", d["phone"] or "No phone found", d["filename"]))
            stats = "".join(f'<span><b>{v}</b> {c}</span>' for v, c in
                            ((len(d["all_skills"]), "skills"), (len(d["roles"]), "job roles"),
                             (len(d["career_areas"]), "career areas"), (len(d["languages"]), "languages")))
            pct = d["completeness"]
            st.markdown(
                f'<div class="card"><div class="dh"><div class="av" style="--c:{avatar_color(label)}">{esc(initials(label))}</div>'
                f'<div><h2>{esc(label)}</h2><div>{pills}</div><div class="stats">{stats}</div></div>'
                f'<div class="ring" style="--p:{pct};--c:{level_color(pct)}"><span><b>{pct:.0f}%</b><small>complete</small></span></div>'
                f'</div></div>', unsafe_allow_html=True)
            st.write("")
 
            def numbered(items):
                return "".join(f'<div class="li"><span class="num">{i}.</span> {esc(t)}</div>'
                               for i, t in enumerate(items, 1))
 
            t_ov, t_sk, t_ex, t_ed, t_ce = st.tabs(
                ["Overview", "Skills", "Experience", "Education", "Courses & Certifications"])
 
            with t_ov:
                h = ['<div class="dt">Resume Overview</div>'
                     '<div class="dm">A structured summary of the candidate profile and resume quality.</div>',
                     '<div class="sec">Candidate Information</div>']
                for lab, val in (("Candidate Name", d["name"]), ("Email", d["email"]),
                                 ("Phone", d["phone"]), ("Resume File", d["filename"])):
                    h.append(f'<div class="fld"><b>{lab}:</b> {esc(val or "Not detected")}</div>')
                h.append('<div class="sec">Career Areas Identified</div>')
                h.append(numbered(d["career_areas"]) if d["career_areas"] else
                         '<div class="muted">No specific career area confidently identified.</div>')
                h.append('<div class="sec">Job Roles / Positions Detected</div>')
                h.append(numbered(d["roles"]) if d["roles"] else
                         '<div class="muted">No specific job roles detected.</div>')
                if required:
                    matched = [r for r in required if core.skill_in_resume(d, r)]
                    missing = [r for r in required if r not in matched]
                    h.append('<div class="sec">Match With Target Skills</div>'
                             f'<div class="metric">{len(matched) / len(required) * 100:.0f}% match</div>'
                             f'<div class="fld"><b>Matched:</b> {esc(", ".join(matched) or "none")}</div>'
                             f'<div class="fld"><b>Missing:</b> {esc(", ".join(missing) or "none")}</div>')
                h.append('<div class="sec">Resume Completeness</div>'
                         f'<div class="metric">Completeness Score: {pct:.1f}%</div>'
                         '<div class="sec" style="margin-top:6px">Section Check</div>')
                for i, (sec, ok) in enumerate(d["section_status"].items(), 1):
                    mark = '<span class="okk">✓ Present</span>' if ok else '<span class="bad">Not detected</span>'
                    h.append(f'<div class="li"><span class="num">{i}.</span> <b>{esc(sec)}</b> — {mark}</div>')
                parts = []
                if d["name"]:
                    parts.append(f"The resume belongs to {d['name']}.")
                if d["career_areas"]:
                    parts.append(f"The strongest career areas identified are {', '.join(d['career_areas'][:3])}.")
                if d["all_skills"]:
                    parts.append(f"The resume contains {len(d['all_skills'])} recognized skills.")
                if d["experience"]:
                    parts.append("Professional experience information is present in the resume.")
                if d["education"]:
                    parts.append("Educational qualifications are present.")
                if d["certifications"]:
                    parts.append("Courses or certifications were detected.")
                if d["languages"]:
                    parts.append("Language information is also present.")
                h.append('<div class="sec">Analysis Summary</div><div class="fld">'
                         + esc(" ".join(parts) or "The application was unable to identify enough structured information.")
                         + "</div>")
                st.markdown("".join(h), unsafe_allow_html=True)
 
            with t_sk:
                h = ['<div class="dt">Skills Identified From Resume</div>'
                     '<div class="dm">Skills are grouped by category for easier evaluation.</div>']
                if not d["skills_by_category"]:
                    h.append('<div class="muted">No skills were detected from the master skill dictionary.</div>')
                else:
                    for cat, lst in d["skills_by_category"].items():
                        col = CATEGORY_COLORS.get(cat, PRIMARY)
                        h.append(f'<div style="margin:16px 0 7px 0"><span class="dot" style="--c:{col}"></span>'
                                 f'<b>{esc(cat)}</b> <span class="muted">&nbsp;{len(lst)}</span></div>'
                                 + chips(lst, _mix(col, "#FFFFFF", .87), _mix(col, "#000000", .28)))
                    h.append(f'<div style="margin-top:20px;font-weight:700;color:{PRIMARY_DARK}">'
                             f'Total Unique Skills Detected: {len(d["all_skills"])}</div>')
                st.markdown("".join(h), unsafe_allow_html=True)
 
            with t_ex:
                if not d["experience"]:
                    st.markdown('<div class="muted">No dedicated Experience section was detected.</div>', unsafe_allow_html=True)
                else:
                    formatted = core.format_experience_full(d["experience"])
                    for i, blk in enumerate([b.strip() for b in formatted.split("\n\n") if b.strip()], 1):
                        lines = blk.splitlines()
                        # Use a toggle for full experience to keep the UI clean
                        with st.expander(f"{i}. {lines[0]}", expanded=True):
                            if len(lines) > 1:
                                st.markdown(f'<div class="subh">{esc(lines[1])}</div>', unsafe_allow_html=True)
                            for j, ln in enumerate(lines[2:], 1):
                                st.markdown(f'<div class="li" style="margin-left:18px"><span class="num">{j}.</span> '
                                            f'{esc(ln.strip().lstrip("•").strip())}</div>', unsafe_allow_html=True)
 
            def education_rows(lines):
                """Turn raw Education lines into (headers, rows) so related details sit side by side."""
                hdr_words = {"degree", "qualification", "qualifications", "course", "examination", "exam",
                             "level", "class", "institution", "institute", "university", "college", "school",
                             "board", "year", "years", "passing", "of", "percentage", "cgpa", "gpa", "grade",
                             "marks", "score", "result", "specialization", "specialisation", "stream",
                             "subject", "duration", "period", "location", "and", "name", "from", "to",
                             "programme", "program", "%", "completed", "status"}
                yr_re = re.compile(r"\b(?:19|20)\d{2}\b")
                score_re = re.compile(r"(\d{1,3}(?:\.\d+)?\s*%|\b(?:cgpa|gpa|sgpa)\b\s*[:\-]?\s*\d+(?:\.\d+)?"
                                      r"(?:\s*/\s*\d+(?:\.\d+)?)?|\b\d{1,2}(?:\.\d+)?\s*(?:cgpa|gpa|sgpa)\b|"
                                      r"\b\d(?:\.\d+)?\s*/\s*(?:4|5|10)(?:\.0+)?\b)", re.I)
                deg_re = re.compile(r"\b(bachelor|master|mba|bba|bca|mca|b\.?\s?com|m\.?\s?com|b\.?\s?tech|m\.?\s?tech|"
                                    r"b\.?\s?sc|m\.?\s?sc|b\.?\s?a|m\.?\s?a|b\.?\s?e|m\.?\s?e|ph\.?\s?d|doctorate|"
                                    r"diploma|degree|hsc|ssc|sslc|cbse|icse|higher secondary|secondary|intermediate|"
                                    r"graduation|post[- ]?graduat\w*|under[- ]?graduat\w*|certificate|10th|12th|"
                                    r"x|xii|class\s*(?:x|xii|10|12)|pgdm|pgdba|llb|llm|mbbs|b\.?\s?pharm|ca|cma|cs)\b", re.I)
                inst_re = re.compile(r"\b(university|college|school|institute|institution|academy|board|vidyalaya|"
                                     r"vidyapeeth|polytechnic|iit|nit|iim|campus)\b", re.I)

                def is_hdr(s):
                    w = re.findall(r"[a-z%]+", s.lower())
                    return 0 < len(w) <= 4 and all(x in hdr_words for x in w) and not yr_re.search(s)

                def clean(s):
                    return re.sub(r"^[\s•●▪■◦\-–—*·]+", "", s).strip()

                lines = [clean(x) for x in lines if clean(x)]
                # drop the section title if it is repeated inside the text
                while lines and re.fullmatch(r"(?:(?:educational|academic)\s*qualifications?|education|academics?)"
                                             r"(?:\s*(?:details|background))?\s*:?", lines[0], re.I):
                    lines.pop(0)
                if not lines:
                    return [], []

                # A) lines already split into cells with | / tab / 2+ spaces
                split = [[c.strip() for c in re.split(r"\s*\|\s*|\t+|\s{2,}", ln) if c.strip()] for ln in lines]
                multi = [c for c in split if len(c) > 1]
                if len(multi) >= max(2, len(lines) * 0.6):
                    ncol = max(len(c) for c in multi)
                    rows = [c + [""] * (ncol - len(c)) for c in split if len(c) > 1]
                    if all(is_hdr(c) for c in rows[0] if c):
                        heads, rows = rows[0], rows[1:]
                    else:
                        heads = [""] * ncol
                    return heads, rows

                # B2) wrapped headings first ("Course /", "Programme", "Board / University Name", "CGPA/", "Passing", "(%)",
                #     "Year") followed by the cell text, where long cells wrap onto extra lines
                def hdr_group(t):
                    w = set(re.findall(r"[a-z%]+", t.lower()))
                    if w & {"course", "programme", "program", "degree", "qualification", "examination", "exam", "level",
                            "class", "stream"}:
                        return "deg"
                    if w & {"board", "university", "institution", "institute", "college", "school"}:
                        return "inst"
                    if w & {"cgpa", "gpa", "percentage", "grade", "marks", "score", "result", "%"}:
                        return "score"
                    if w & {"year", "period", "duration"}:
                        return "year"
                    return None

                def is_year(t):
                    return len(t) <= 24 and bool(yr_re.search(t)) and len(re.findall(r"[A-Za-z]{4,}", t)) == 0 \
                        or bool(re.fullmatch(r"(?:(?:19|20)\d{2}\s*[-/ ,]\s*[A-Za-z]{3,9}|[A-Za-z]{3,9}\s*[-/ ,]\s*(?:19|20)\d{2})", t))

                def is_score(t):
                    return bool(re.fullmatch(r"\d{1,3}(?:\.\d+)?\s*%?", t)) or bool(score_re.fullmatch(t))

                k0 = 0
                while k0 < len(lines) and not is_hdr(lines[k0]):
                    k0 += 1
                k1 = k0
                while k1 < len(lines) and is_hdr(lines[k1]):
                    k1 += 1
                if k0 == 0 and k1 >= 2:
                    groups, pending = [], []
                    for t in lines[:k1]:
                        g = hdr_group(t)
                        if g is None:
                            pending.append(t)
                        elif any(x[0] == g for x in groups):
                            next(x for x in groups if x[0] == g)[1].extend(pending + [t])
                            pending = []
                        else:
                            groups.append([g, pending + [t]])
                            pending = []
                    keys = [g[0] for g in groups]
                    vals = lines[k1:]
                    typed = {"year": is_year, "score": is_score}
                    if len(set(keys)) == len(keys) and len(keys) >= 2 and keys[-1] in typed and vals:
                        k = len(keys)
                        anchors = [n for n, v in enumerate(vals) if typed[keys[-1]](v)]
                        starts = [a - (k - 1) for a in anchors]
                        ok = bool(anchors) and starts[0] >= 0 and all(
                            starts[n] > anchors[n - 1] for n in range(1, len(starts)))
                        if ok:
                            for st, a in zip(starts, anchors):
                                core = vals[st:a + 1]
                                for key, v in zip(keys, core):
                                    if key in typed and not typed[key](v):
                                        ok = False
                        if ok:
                            heads = []
                            for key, ls in groups:
                                h = re.sub(r"\s*/\s*", " / ", " ".join(ls)).strip(" /")
                                heads.append(re.sub(r"\s+", " ", h))
                            text_cols = [n for n, key in enumerate(keys) if key in ("deg", "inst")]
                            rows = [vals[st:a + 1] for st, a in zip(starts, anchors)]
                            for r in range(len(rows)):
                                lo = anchors[r] + 1
                                hi = starts[r + 1] if r + 1 < len(rows) else len(vals)
                                def style(t):
                                    return "U" if t.upper() == t and re.search(r"[A-Z]", t) else "M"
                                base = list(rows[r])
                                for n, c in enumerate(vals[lo:hi]):
                                    order = list(reversed(text_cols)) or [0]
                                    tgt = order[min(n, len(order) - 1)]
                                    same = [t for t in text_cols if style(base[t]) == style(c)]
                                    if len(same) == 1:
                                        tgt = same[0]
                                    elif len(vals[lo:hi]) == 1 and "deg" in keys and deg_re.search(c) and not inst_re.search(c):
                                        tgt = keys.index("deg")
                                    rows[r][tgt] = (rows[r][tgt] + " " + c).strip()
                            return heads, rows

                # B) headings listed first, details listed after them
                i = 0
                while i < len(lines) and not is_hdr(lines[i]):
                    i += 1
                j = i
                while j < len(lines) and is_hdr(lines[j]):
                    j += 1
                k = j - i
                if k >= 2 and i == 0:
                    heads, vals = lines[i:j], lines[j:]
                    if vals:
                        n = len(vals) // k
                        if n and len(vals) % k == 0:
                            by_row = [vals[r * k:(r + 1) * k] for r in range(n)]
                            by_col = [[vals[c * n + r] for c in range(k)] for r in range(n)]
                            def fit(rows):  # how well each column looks like its heading
                                s = 0
                                for r in rows:
                                    for h, v in zip(heads, r):
                                        hl = h.lower()
                                        if "year" in hl or "period" in hl or "duration" in hl:
                                            s += bool(yr_re.search(v))
                                        elif any(x in hl for x in ("percent", "cgpa", "gpa", "grade", "marks", "score", "%")):
                                            s += bool(score_re.search(v) or re.search(r"\d", v))
                                        elif any(x in hl for x in ("institut", "universit", "college", "school", "board")):
                                            s += bool(inst_re.search(v))
                                        elif any(x in hl for x in ("degree", "qualification", "course", "exam", "level", "class")):
                                            s += bool(deg_re.search(v))
                                return s
                            return heads, (by_col if fit(by_col) > fit(by_row) else by_row)

                # C) no headings: group the lines belonging to each qualification
                period_re = re.compile(r"((?:\b(?:19|20)\d{2}\b|\bpresent\b)\s*(?:-|–|—|to)\s*(?:\b(?:19|20)\d{2}\b|\bpresent\b)"
                                       r"|\b(?:19|20)\d{2}\b)", re.I)
                entries, cur = [], {}

                def flush():
                    nonlocal cur
                    if cur:
                        entries.append(cur)
                    cur = {}

                for ln in lines:
                    m = period_re.search(ln)
                    period = m.group(1) if m else ""
                    sc = score_re.search(ln)
                    score = sc.group(0).strip() if sc else ""
                    rest = ln
                    for part in (period, sc.group(0) if sc else ""):
                        if part:
                            rest = rest.replace(part, " ", 1)
                    rest = re.sub(r"\(\s*\)|\[\s*\]", " ", rest)
                    rest = re.sub(r"\s+", " ", rest).strip(" ,;:-–—|")
                    rest = re.sub(r"\b(?:year|passing|passed|completed|score|percentage|marks|grade)\b\s*[:\-]?\s*$", "",
                                  rest, flags=re.I).strip(" ,;:-–—|")
                    parts = [p.strip(" ,;:-–—|") for p in
                             re.split(r"\s+[-–—|]\s+|\s*\|\s*|,\s*|\s+(?:from|at)\s+", rest) if p.strip(" ,;:-–—|")]
                    # re-join pieces that were split inside brackets, e.g. "Higher Secondary (HSC" + ")"
                    merged = []
                    for p in parts:
                        if merged and merged[-1].count("(") > merged[-1].count(")"):
                            merged[-1] += ", " + p
                        else:
                            merged.append(p)
                    deg = inst = ""
                    extra = []
                    for p in merged:
                        is_inst, is_deg = bool(inst_re.search(p)), bool(deg_re.search(p))
                        if is_inst and not inst:
                            inst = p
                        elif is_deg and not deg:
                            deg = p
                        elif not deg and not is_inst:
                            deg = p
                        else:
                            extra.append(p)
                    if extra and not inst:
                        inst = extra.pop()
                    if extra and deg and inst:          # e.g. "MBA, Finance, Symbiosis" -> MBA (Finance)
                        deg += " (" + ", ".join(extra) + ")"
                        extra = []
                    # start a new qualification when this line brings something the current one already has
                    if (deg and cur.get("deg")) or (inst and cur.get("inst") and not deg and cur.get("deg") is not None
                                                    and (cur.get("period") or cur.get("score"))) \
                            or (period and cur.get("period") and not deg and not inst):
                        flush()
                    for key, val in (("deg", deg), ("inst", inst), ("period", period), ("score", score)):
                        if val and key not in cur:
                            cur[key] = val
                    if extra:
                        cur["more"] = "; ".join(filter(None, [cur.get("more", "")] + extra))
                flush()
                cols = [("deg", "Qualification"), ("inst", "Institution / Board"), ("period", "Year"),
                        ("score", "Score"), ("more", "Details")]
                cols = [(k, h) for k, h in cols if any(e.get(k) for e in entries)]
                if not entries or not cols:
                    return [], []
                return [h for _, h in cols], [[e.get(k, "") for k, _ in cols] for e in entries]

            def education_table(lines):
                try:
                    heads, rows = education_rows(lines)
                except Exception:
                    heads, rows = [], []
                if not rows:  # could not work out the columns: still show every line, in resume order, inside a table
                    heads, rows = ["Education details"], [[x] for x in lines]
                th = "".join(f"<th>{esc(h)}</th>" for h in heads) if any(heads) else ""
                body = "".join("<tr>" + "".join(f"<td>{esc(c) if c else '—'}</td>" for c in r) + "</tr>" for r in rows)
                return '<div class="tw"><table class="t">' + (f"<thead><tr>{th}</tr></thead>" if th else "") + f"<tbody>{body}</tbody></table></div>"

            with t_ed:
                h = ['<div class="dt">Education</div><div class="dm">Educational qualifications identified from the resume.</div>']
                lines = [x.strip() for x in (d["education"] or "").splitlines() if x.strip()]
                h.append(education_table(lines) if lines else '<div class="muted">No dedicated Education information was detected.</div>')
                st.markdown("".join(h), unsafe_allow_html=True)
 
            with t_ce:
                h = ['<div class="dt">Courses &amp; Certifications</div>'
                     '<div class="dm">Courses and certification information identified from the resume.</div>'
                     '<div class="sec">Courses / Certifications</div>']
                lines = [x.strip() for x in (d["certifications"] or "").splitlines() if x.strip()]
                h.append(numbered(lines) if lines else
                         '<div class="muted">No dedicated Courses or Certifications section was detected.</div>')
                h.append('<div class="sec">Languages</div>')
                h.append(numbered(d["languages"]) if d["languages"] else
                         '<div class="muted">No languages were confidently detected.</div>')
                st.markdown("".join(h), unsafe_allow_html=True)
 
st.markdown('<div class="foot"><span></span><span>Upload CVs on the left · pick a view above · '
            'download your report any time</span></div>', unsafe_allow_html=True)
