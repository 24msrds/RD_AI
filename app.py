"""
RD AI — Built by Rahul Dominick
Data Science Graduate At Jain University Bangalore India· 
Multi-source RAG + Vision + Document Processing + Live Web Search
"""

import streamlit as st
import requests
import base64
import json
import re
import sqlite3
import io
import time
import traceback
import pandas as pd
from datetime import datetime, timezone, timedelta
from groq import Groq

IST = timezone(timedelta(hours=5, minutes=30))

def now_ist():
    return datetime.now(IST)

def fmt_ist(dt=None):
    if dt is None:
        dt = now_ist()
    return dt.strftime("%d %b %Y  %H:%M IST")

# ── Optional packages ────────────────────────────
try:
    from ddgs import DDGS
    DDG_OK = True
except ImportError:
    try:
        from duckduckgo_search import DDGS
        DDG_OK = True
    except ImportError:
        DDG_OK = False

try:
    import docx
    DOCX_OK = True
except ImportError:
    DOCX_OK = False

try:
    import PyPDF2
    PDF_OK = True
except ImportError:
    PDF_OK = False

# ── Page config ───────────────────────────────────
RD_FAVICON = (
    "data:image/svg+xml,"
    "%3Csvg%20xmlns='http://www.w3.org/2000/svg'%20viewBox='0%200%20100%20100'%3E"
    "%3Crect%20width='100'%20height='100'%20rx='22'%20fill='%230c0c0c'/%3E"
    "%3Cellipse%20cx='50'%20cy='56'%20rx='28'%20ry='22'%20fill='none'%20stroke='%2310a37f'%20stroke-width='2.2'/%3E"
    "%3Cpath%20d='M22%2048%20Q28%2028%2050%2024%20Q72%2028%2078%2048'%20fill='none'%20stroke='%2310a37f'%20stroke-width='2.2'/%3E"
    "%3Cellipse%20cx='36'%20cy='46'%20rx='9'%20ry='6.5'%20fill='%2310a37f'%20opacity='.9'/%3E"
    "%3Cellipse%20cx='36'%20cy='46'%20rx='4.5'%20ry='3.5'%20fill='%23000'/%3E"
    "%3Ccircle%20cx='38'%20cy='44'%20r='1.5'%20fill='%233aba78'/%3E"
    "%3Cellipse%20cx='64'%20cy='46'%20rx='9'%20ry='6.5'%20fill='%2310a37f'%20opacity='.9'/%3E"
    "%3Cellipse%20cx='64'%20cy='46'%20rx='4.5'%20ry='3.5'%20fill='%23000'/%3E"
    "%3Ccircle%20cx='66'%20cy='44'%20r='1.5'%20fill='%233aba78'/%3E"
    "%3Cpath%20d='M38%2064%20Q50%2070%2062%2064'%20fill='none'%20stroke='%2310a37f'%20stroke-width='1.8'%20stroke-linecap='round'/%3E"
    "%3Ccircle%20cx='50'%20cy='58'%20r='1.2'%20fill='%2310a37f'%20opacity='.5'/%3E"
    "%3C/svg%3E"
)

st.set_page_config(
    page_title="RD AI by Rahul Dominick",
    page_icon=RD_FAVICON,
    layout="centered",
    initial_sidebar_state="collapsed"
)
# ── CSS ───────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@300;400;500;600;700;800&family=JetBrains+Mono:wght@400;500&display=swap');
html,body,.stApp,[data-testid="stAppViewContainer"],[data-testid="stMain"],[data-testid="stMainBlockContainer"]{font-family:'Space Grotesk',sans-serif!important;background:#0c0c0c!important;color:#c8c8c8!important;}
#MainMenu,footer,header{visibility:hidden;}
.block-container{max-width:760px!important;padding:0 1.2rem 160px!important;margin:0 auto!important;}
.topbar{position:fixed;top:0;left:0;right:0;height:54px;background:rgba(12,12,12,0.99);backdrop-filter:blur(20px);border-bottom:1px solid #161616;display:flex;align-items:center;justify-content:space-between;padding:0 1.4rem;z-index:1000;}
.tb-left{display:flex;align-items:center;gap:10px;}
.tb-logo{width:36px;height:36px;background:linear-gradient(135deg,#10a37f,#0a6e58);border-radius:11px;display:flex;flex-direction:column;align-items:center;justify-content:center;box-shadow:0 0 0 1px #10a37f35,0 0 18px #10a37f18;animation:logoPulse 3s ease-in-out infinite;}
.tb-lt{font-size:0.82rem;font-weight:800;color:#fff;letter-spacing:-0.5px;}
.tb-ls{font-size:0.28rem;font-weight:600;color:rgba(255,255,255,0.5);letter-spacing:2px;text-transform:uppercase;}
.tb-name{font-size:0.98rem;font-weight:700;color:#d0d0d0;}
.tb-chip{font-size:0.67rem;color:#10a37f;background:#10a37f0e;border:1px solid #10a37f25;padding:2px 9px;border-radius:20px;font-weight:600;}
.tb-builder{font-size:0.63rem;color:#333;font-style:italic;}
.tb-right{display:flex;align-items:center;gap:8px;}
.tb-dot{width:6px;height:6px;background:#10a37f;border-radius:50%;display:inline-block;animation:logoPulse 2s infinite;}
.tb-clock{font-size:0.7rem;color:#2a2a2a;font-family:'JetBrains Mono',monospace;}
.top-gap{margin-top:68px;}
[data-testid="stSidebar"]{background:#080808!important;border-right:1px solid #141414!important;}
[data-testid="stSidebar"] *{color:#c8c8c8!important;}
.sl{font-size:0.58rem;font-weight:700;letter-spacing:2.5px;text-transform:uppercase;color:#222!important;padding:1rem 0 0.35rem;display:block;}
[data-testid="stChatMessage"]{background:transparent!important;border:none!important;padding:0.55rem 0!important;}
code{font-family:'JetBrains Mono',monospace!important;background:#141414!important;color:#d4915a!important;border-radius:5px!important;padding:2px 6px!important;font-size:0.81em!important;}
pre{background:#0a0a0a!important;border:1px solid #1a1a1a!important;border-radius:12px!important;padding:1.1rem!important;}
pre code{color:#a8b0c0!important;background:transparent!important;padding:0!important;}
[data-testid="stChatInput"]{display:none!important;}
[data-testid="stBottom"]{display:none!important;}
.stButton>button{background:#0f0f0f!important;color:#888!important;border:1px solid #1a1a1a!important;border-radius:9px!important;font-size:0.78rem!important;font-weight:500!important;padding:5px 13px!important;transition:all 0.15s!important;font-family:'Space Grotesk',sans-serif!important;}
.stButton>button:hover{background:#10a37f10!important;border-color:#10a37f50!important;color:#10a37f!important;}
[data-testid="stSelectbox"]>div>div{background:#0f0f0f!important;border-color:#1a1a1a!important;border-radius:9px!important;}
[data-testid="stToggle"]{accent-color:#10a37f!important;}
[data-testid="stMetric"]{background:#0e0e0e!important;border:1px solid #161616!important;border-radius:12px!important;padding:0.85rem!important;}
[data-testid="stMetricValue"]{color:#10a37f!important;font-size:1.3rem!important;}
[data-testid="stMetricLabel"]{color:#2e2e2e!important;font-size:0.68rem!important;}
[data-testid="stExpander"]{background:#0e0e0e!important;border:1px solid #161616!important;border-radius:12px!important;}
[data-testid="stFileUploader"]{background:#0e0e0e!important;border:1px dashed #1a1a1a!important;border-radius:12px!important;}
.wc{display:flex;flex-direction:column;align-items:center;padding:2.5rem 1rem 0.5rem;text-align:center;opacity:1;animation:fadeUp 0.5s ease;animation-fill-mode:both;}
.rd-logo-big{width:82px;height:82px;background:linear-gradient(135deg,#10a37f 0%,#0a6e58 55%,#064d3f 100%);border-radius:26px;display:flex;flex-direction:column;align-items:center;justify-content:center;margin:0 auto 1.4rem;box-shadow:0 0 0 1px #10a37f30,0 0 60px #10a37f18;animation:logoPulse 3s ease-in-out infinite;}
.rl-big-t{font-size:1.65rem;font-weight:800;color:#fff;letter-spacing:-1px;line-height:1;}
.rl-big-s{font-size:0.36rem;font-weight:600;color:rgba(255,255,255,0.5);letter-spacing:2.5px;text-transform:uppercase;margin-top:2px;}
.wc-title{font-size:1.95rem;font-weight:800;margin-bottom:0.45rem;background:linear-gradient(120deg,#c8c8c8 30%,#10a37f);-webkit-background-clip:text;-webkit-text-fill-color:transparent;}
.wc-sub{font-size:0.87rem;color:#3a3a3a;line-height:1.7;max-width:420px;margin-bottom:0.4rem;}
.builder-tag{font-size:0.72rem;color:#10a37f;font-style:italic;margin-bottom:1.4rem;font-family:'JetBrains Mono',monospace;}
.free-badge{display:inline-block;background:#0d2a10;color:#3aba78;border:1px solid #1a4020;border-radius:20px;padding:3px 12px;font-size:0.68rem;font-weight:700;margin-bottom:1rem;font-family:'JetBrains Mono',monospace;}
.flow-box{display:flex;align-items:center;justify-content:center;gap:0;flex-wrap:wrap;margin-bottom:1.8rem;}
.flow-step{background:#0e0e0e;border:1px solid #1a1a1a;border-radius:10px;padding:8px 12px;font-size:0.68rem;color:#555;font-family:'JetBrains Mono',monospace;text-align:center;}
.flow-step b{display:block;color:#10a37f;font-size:0.72rem;margin-bottom:2px;}
.flow-arr{color:#222;font-size:1rem;padding:0 5px;}
.sug{background:#0e0e0e;border:1px solid #161616;border-radius:14px;padding:16px 14px;text-align:left;transition:all 0.2s;margin-bottom:2px;}
.sug:hover{border-color:#10a37f35;background:#10a37f05;transform:translateY(-2px);}
.sug-ico{font-size:1.3rem;display:block;margin-bottom:8px;}
.sug-t{font-size:0.82rem;font-weight:700;color:#bbb;margin-bottom:3px;}
.sug-d{font-size:0.71rem;color:#303030;line-height:1.4;}
.ib{display:inline-flex;align-items:center;gap:5px;font-size:0.62rem;font-weight:700;font-family:'JetBrains Mono',monospace;padding:2px 9px;border-radius:20px;margin-bottom:7px;letter-spacing:0.6px;}
.ib-code{background:#1a3050;color:#5a9fd4;border:1px solid #1e3a5e;}
.ib-data{background:#0d2218;color:#3aba78;border:1px solid #163a28;}
.ib-doc{background:#261806;color:#e0923a;border:1px solid #362210;}
.ib-chat{background:#141a24;color:#7a90a8;border:1px solid #1a2436;}
.ib-web{background:#0a1a12;color:#10a37f;border:1px solid #0f3024;}
.ib-math{background:#180a28;color:#d080f0;border:1px solid #2a1048;}
.ib-img{background:#180a18;color:#d070d0;border:1px solid #2a1028;}
.rag-panel{background:#0d0d0d;border:1px solid #10a37f20;border-left:3px solid #10a37f;border-radius:0 10px 10px 0;padding:12px 16px;margin:6px 0 10px;}
.rag-title{font-size:0.58rem;font-weight:700;letter-spacing:2px;text-transform:uppercase;color:#10a37f;margin-bottom:10px;font-family:'JetBrains Mono',monospace;}
.rag-row{display:flex;align-items:center;gap:10px;font-size:0.73rem;color:#2a2a2a;font-family:'JetBrains Mono',monospace;margin-bottom:7px;}
.rag-num{width:18px;height:18px;border-radius:50%;background:#141414;border:1px solid #222;display:flex;align-items:center;justify-content:center;font-size:0.6rem;color:#333;flex-shrink:0;font-weight:700;}
.rag-num.active{background:#10a37f15;border-color:#10a37f;color:#10a37f;animation:rp 1s infinite;}
.rag-num.done{background:#10a37f;border-color:#10a37f;color:#fff;}
.rag-lbl{flex:1;}.rag-lbl.active{color:#10a37f;}.rag-lbl.done{color:#555;}
.rag-badge{font-size:0.6rem;padding:1px 7px;border-radius:10px;flex-shrink:0;}
.rag-badge.ok{background:#0f2a18;color:#3aba78;border:1px solid #1a4028;}
.rag-badge.err{background:#2a1010;color:#a04040;border:1px solid #3a1818;}
/* Import chips inside RAG panel */
.rag-imports{display:flex;flex-wrap:wrap;gap:6px;margin-bottom:10px;padding-bottom:10px;border-bottom:1px solid #181818;}
.rag-import-chip{display:inline-flex;align-items:center;gap:6px;background:#111;border:1px solid #1e1e1e;border-radius:8px;padding:4px 8px 4px 10px;font-size:0.7rem;color:#888;font-family:'JetBrains Mono',monospace;}
.rag-import-chip-thumb{width:28px;height:28px;object-fit:cover;border-radius:4px;border:1px solid #222;}
.conf-row{display:flex;align-items:center;gap:10px;margin:8px 0 4px;}
.conf-lbl{font-size:0.64rem;color:#2a2a2a;font-family:'JetBrains Mono',monospace;flex-shrink:0;}
.conf-track{flex:1;height:3px;background:#161616;border-radius:3px;overflow:hidden;}
.conf-fill{height:100%;background:linear-gradient(90deg,#10a37f,#3aba78);border-radius:3px;}
.conf-pct{font-size:0.64rem;color:#10a37f;font-weight:700;font-family:'JetBrains Mono',monospace;flex-shrink:0;}
.src-wrap{margin-top:12px;padding-top:10px;border-top:1px solid #141414;}
.src-hdr{font-size:0.58rem;font-weight:700;letter-spacing:2px;text-transform:uppercase;color:#1e1e1e;margin-bottom:8px;font-family:'JetBrains Mono',monospace;}
.src-card{background:#0c0c0c;border:1px solid #161616;border-radius:8px;padding:8px 12px;margin-bottom:5px;display:flex;align-items:flex-start;gap:10px;}
.sc-n{font-size:0.65rem;color:#10a37f;font-weight:700;font-family:'JetBrains Mono',monospace;flex-shrink:0;padding-top:1px;}
.sc-t{font-size:0.77rem;color:#aaa;font-weight:500;display:block;line-height:1.3;}
.sc-u{font-size:0.65rem;color:#252525;display:block;margin-top:2px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;max-width:480px;}
.no-result-banner{background:#1a0a0a;border:1px solid #3a1a1a;border-radius:10px;padding:12px 16px;margin:6px 0 10px;font-size:0.8rem;color:#a04040;}
.feat-row{display:flex;flex-wrap:wrap;gap:7px;justify-content:center;margin-top:1.6rem;}
.feat-pill{font-size:0.67rem;color:#252525;padding:3px 12px;border:1px solid #141414;border-radius:20px;font-family:'JetBrains Mono',monospace;}

/* ── Alien Orb thinking animation ── */
.alien-orb-wrap{display:inline-flex;align-items:center;gap:14px;padding:6px 0;}
.alien-orb{width:40px;height:40px;border-radius:50%;background:#0c0c0c;border:1px solid #10a37f20;position:relative;flex-shrink:0;}
.orb-ring{position:absolute;border-radius:50%;border:1.2px solid #10a37f;top:50%;left:50%;transform-origin:0 0;}
.orb-ring-1{width:16px;height:16px;margin-left:-8px;margin-top:-8px;animation:orbSpin 2s linear infinite;opacity:0.9;}
.orb-ring-2{width:28px;height:28px;margin-left:-14px;margin-top:-14px;animation:orbSpin 3s linear infinite reverse;opacity:0.45;}
.orb-ring-3{width:38px;height:38px;margin-left:-19px;margin-top:-19px;animation:orbSpin 4.5s linear infinite;opacity:0.15;}
.orb-core{position:absolute;width:7px;height:7px;border-radius:50%;background:#10a37f;top:50%;left:50%;margin:-3.5px 0 0 -3.5px;animation:coreGlow 1.6s ease-in-out infinite;}
.orb-thinking-text{font-size:0.72rem;color:#10a37f;font-family:'JetBrains Mono',monospace;letter-spacing:0.5px;animation:textFade 1.6s ease-in-out infinite;}
@keyframes orbSpin{from{transform:rotate(0deg) scaleX(1.35);}to{transform:rotate(360deg) scaleX(1.35);}}
@keyframes coreGlow{0%,100%{box-shadow:0 0 0 0 #10a37f50;background:#10a37f;}50%{box-shadow:0 0 8px 3px #10a37f30;background:#3aba78;}}
@keyframes textFade{0%,100%{opacity:0.4;}50%{opacity:1;}}
@keyframes fadeUp{0%{opacity:0;transform:translateY(10px)}100%{opacity:1;transform:translateY(0)}}
@keyframes logoPulse{0%,100%{box-shadow:0 0 0 1px #10a37f28,0 0 20px #10a37f15}50%{box-shadow:0 0 0 1px #10a37f50,0 0 36px #10a37f28}}
@keyframes rp{0%,100%{opacity:1}50%{opacity:0.3}}
html, body {background:#0c0c0c!important;} [data-testid="stHeader"]{background:#0c0c0c!important;height:0!important;min-height:0!important;} [data-testid="stToolbar"]{display:none!important;} [data-testid="stDecoration"]{display:none!important;} [data-testid="stStatusWidget"]{display:none!important;} [data-testid="stAppViewBlockContainer"]{background:#0c0c0c!important;} [data-testid="stBottomBlockContainer"]{background:#0c0c0c!important;} [data-testid="stBottom"]{background:#0c0c0c!important;} .main{background:#0c0c0c!important;} section.main{background:#0c0c0c!important;}
</style>
""", unsafe_allow_html=True)

# ── SVG icon helpers ──────────────────────────────
def svg_icon(path_d, size=14, stroke="#888", fill="none", stroke_width="1.8"):
    return (f'<svg width="{size}" height="{size}" viewBox="0 0 24 24" fill="{fill}" '
            f'stroke="{stroke}" stroke-width="{stroke_width}" stroke-linecap="round" '
            f'stroke-linejoin="round" style="display:inline-block;vertical-align:middle;">'
            f'<path d="{path_d}"/></svg>')

ICON = {
    "thumbs_up":   "M14 9V5a3 3 0 0 0-3-3l-4 9v11h11.28a2 2 0 0 0 2-1.7l1.38-9a2 2 0 0 0-2-2.3H14z M7 22H4a2 2 0 0 1-2-2v-7a2 2 0 0 1 2-2h3",
    "thumbs_down": "M10 15v4a3 3 0 0 0 3 3l4-9V2H5.72a2 2 0 0 0-2 1.7l-1.38 9a2 2 0 0 0 2 2.3H10z M17 2h2.67A2.31 2.31 0 0 1 22 4v7a2.31 2.31 0 0 1-2.33 2H17",
    "refresh":     "M23 4v6h-6 M1 20v-6h6 M3.51 9a9 9 0 0 1 14.85-3.36L23 10 M1 14l4.64 4.36A9 9 0 0 0 20.49 15",
    "save":        "M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z M17 21v-8H7v8 M7 3v5h8",
    "upload":      "M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4 M17 8l-5-5-5 5 M12 3v12",
    "mic":         "M12 1a3 3 0 0 0-3 3v8a3 3 0 0 0 6 0V4a3 3 0 0 0-3-3z M19 10v2a7 7 0 0 1-14 0v-2 M12 19v4 M8 23h8",
    "x":           "M18 6L6 18 M6 6l12 12",
    "send":        "M22 2L11 13 M22 2L15 22 11 13 2 9 22 2",
    "search":      "M11 17a6 6 0 1 0 0-12 6 6 0 0 0 0 12z M21 21l-4.35-4.35",
    "image":       "M21 19V5a2 2 0 0 0-2-2H5a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2z M8.5 10a1.5 1.5 0 1 0 0-3 1.5 1.5 0 0 0 0 3z M21 15l-5-5L5 21",
    "file_text":   "M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z M14 2v6h6 M16 13H8 M16 17H8 M10 9H8",
    "bar_chart":   "M12 20V10 M18 20V4 M6 20v-4",
    "code":        "M16 18l6-6-6-6 M8 6l-6 6 6 6",
    "globe":       "M12 2a10 10 0 1 0 0 20 10 10 0 0 0 0-20z M2 12h20 M12 2a15.3 15.3 0 0 1 4 10 15.3 15.3 0 0 1-4 10 15.3 15.3 0 0 1-4-10 15.3 15.3 0 0 1 4-10z",
    "cpu":         "M9 4v3H5v3H2v2h3v3H2v2h3v3h4v3h2v-3h3v3h2v-3h3v-3h3v-2h-3v-3h3v-2h-3V7h-3V4h-2v3h-3V4H9z M9 9h6v6H9V9z",
    "warning":     "M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z M12 9v4 M12 17h.01",
    "paperclip":   "M21.44 11.05l-9.19 9.19a6 6 0 0 1-8.49-8.49l9.19-9.19a4 4 0 0 1 5.66 5.66l-9.2 9.19a2 2 0 0 1-2.83-2.83l8.49-8.48",
    "check":       "M20 6L9 17l-5-5",
    "download":    "M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4 M7 10l5 5 5-5 M12 15V3",
    "compass":     "M12 2a10 10 0 1 0 0 20 10 10 0 0 0 0-20z M16.24 7.76l-2.12 6.36-6.36 2.12 2.12-6.36 6.36-2.12z",
    "math":        "M3 12h18 M3 6h18 M3 18h18",
    "news":        "M4 22h16a2 2 0 0 0 2-2V4a2 2 0 0 0-2-2H8a2 2 0 0 0-2 2v16a4 4 0 0 1-4 4z M2 13.5h2 M4 4h12v4H4z",
    "trash":       "M3 6h18 M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6 M8 6V4a1 1 0 0 1 1-1h6a1 1 0 0 1 1 1v2",
    "panel":       "M3 3h18v18H3z M9 3v18",
}

def ico(name, size=14, color="#888"):
    d = ICON.get(name, "M12 12h.01")
    return (f'<svg width="{size}" height="{size}" viewBox="0 0 24 24" fill="none" '
            f'stroke="{color}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" '
            f'style="display:inline-block;vertical-align:middle;">{_paths(name, d)}</svg>')

def _paths(name, d):
    multi = {
        "thumbs_up":   ['M14 9V5a3 3 0 0 0-3-3l-4 9v11h11.28a2 2 0 0 0 2-1.7l1.38-9a2 2 0 0 0-2-2.3H14z',
                        'M7 22H4a2 2 0 0 1-2-2v-7a2 2 0 0 1 2-2h3'],
        "thumbs_down": ['M10 15v4a3 3 0 0 0 3 3l4-9V2H5.72a2 2 0 0 0-2 1.7l-1.38 9a2 2 0 0 0 2 2.3H10z',
                        'M17 2h2.67A2.31 2.31 0 0 1 22 4v7a2.31 2.31 0 0 1-2.33 2H17'],
        "refresh":     ['M23 4v6h-6', 'M1 20v-6h6',
                        'M3.51 9a9 9 0 0 1 14.85-3.36L23 10',
                        'M1 14l4.64 4.36A9 9 0 0 0 20.49 15'],
        "mic":         ['M12 1a3 3 0 0 0-3 3v8a3 3 0 0 0 6 0V4a3 3 0 0 0-3-3z',
                        'M19 10v2a7 7 0 0 1-14 0v-2',
                        'M12 19v4','M8 23h8'],
        "send":        ['M22 2L11 13','M22 2L15 22 11 13 2 9 22 2'],
        "save":        ['M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z',
                        'M17 21v-8H7v8','M7 3v5h8'],
        "image":       ['M21 19V5a2 2 0 0 0-2-2H5a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2z',
                        'M8.5 10a1.5 1.5 0 1 0 0-3 1.5 1.5 0 0 0 0 3z',
                        'M21 15l-5-5L5 21'],
        "file_text":   ['M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z',
                        'M14 2v6h6','M16 13H8','M16 17H8','M10 9H8'],
        "upload":      ['M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4',
                        'M17 8l-5-5-5 5','M12 3v12'],
        "warning":     ['M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z',
                        'M12 9v4','M12 17h.01'],
        "download":    ['M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4',
                        'M7 10l5 5 5-5','M12 15V3'],
        "check":       ['M20 6L9 17l-5-5'],
        "news":        ['M4 22h16a2 2 0 0 0 2-2V4a2 2 0 0 0-2-2H8a2 2 0 0 0-2 2v16a4 4 0 0 1-4 4z',
                        'M2 13.5h2','M4 4h12v4H4z'],
        "trash":       ['M3 6h18','M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6','M8 6V4a1 1 0 0 1 1-1h6a1 1 0 0 1 1 1v2'],
        "panel":       ['M3 3h18v18H3z','M9 3v18'],
    }
    paths = multi.get(name, [d])
    return "".join(f'<path d="{p}"/>' for p in paths)

def ico_html(name, size=14, color="#888"):
    d = ICON.get(name, "M12 12h.01")
    paths_str = _paths(name, d)
    return (f'<svg width="{size}" height="{size}" viewBox="0 0 24 24" fill="none" '
            f'stroke="{color}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" '
            f'style="display:inline-block;vertical-align:middle;flex-shrink:0;">{paths_str}</svg>')

# ── Avatar constants ──────────────────────────────
USER_AVATAR = (
    "data:image/svg+xml,"
    "<svg%20xmlns='http://www.w3.org/2000/svg'%20width='36'%20height='36'%20viewBox='0%200%2036%2036'>"
    "<rect%20width='36'%20height='36'%20rx='10'%20fill='%230f0f0f'/>"
    "<circle%20cx='18'%20cy='13'%20r='5.5'%20fill='none'%20stroke='%2310a37f'%20stroke-width='1.8'/>"
    "<path%20d='M6%2031%20Q7%2022%2018%2022%20Q29%2022%2030%2031'%20fill='none'%20stroke='%2310a37f'%20stroke-width='1.8'%20stroke-linecap='round'/>"
    "</svg>"
)

AI_AVATAR = (
    "data:image/svg+xml,"
    "<svg%20xmlns='http://www.w3.org/2000/svg'%20width='36'%20height='36'%20viewBox='0%200%2036%2036'>"
    "<rect%20width='36'%20height='36'%20rx='10'%20fill='%230f0f0f'/>"
    "<ellipse%20cx='18'%20cy='20'%20rx='10'%20ry='7.5'%20fill='none'%20stroke='%2310a37f'%20stroke-width='1.5'/>"
    "<path%20d='M8%2017%20Q10%2010%2018%208%20Q26%2010%2028%2017'%20fill='none'%20stroke='%2310a37f'%20stroke-width='1.5'/>"
    "<ellipse%20cx='13.5'%20cy='17'%20rx='2.8'%20ry='2'%20fill='%2310a37f'%20opacity='.95'/>"
    "<ellipse%20cx='13.5'%20cy='17'%20rx='1.3'%20ry='1'%20fill='%23000'/>"
    "<circle%20cx='14.2'%20cy='16.2'%20r='0.5'%20fill='%233aba78'/>"
    "<ellipse%20cx='22.5'%20cy='17'%20rx='2.8'%20ry='2'%20fill='%2310a37f'%20opacity='.95'/>"
    "<ellipse%20cx='22.5'%20cy='17'%20rx='1.3'%20ry='1'%20fill='%23000'/>"
    "<circle%20cx='23.2'%20cy='16.2'%20r='0.5'%20fill='%233aba78'/>"
    "<path%20d='M14%2023.5%20Q18%2026%2022%2023.5'%20fill='none'%20stroke='%2310a37f'%20stroke-width='1.3'%20stroke-linecap='round'/>"
    "</svg>"
)

ALIEN_ORB_HTML = """
<div class="alien-orb-wrap">
  <div class="alien-orb">
    <div class="orb-ring orb-ring-1"></div>
    <div class="orb-ring orb-ring-2"></div>
    <div class="orb-ring orb-ring-3"></div>
    <div class="orb-core"></div>
  </div>
  <span class="orb-thinking-text">Thinking...</span>
</div>
"""

# ── TTS ───────────────────────────────────────────
def browser_tts(text, rate=1.0, pitch=1.0):
    s = re.sub(r'```[\s\S]*?```', '', text)
    s = re.sub(r'[`*#_>\[\]|\\]', '', s)
    s = re.sub(r'\n+', ' ', s).strip()[:1200]
    s = s.replace("'", "\\'").replace('"', '\\"')
    return f"<script>(function(){{window.speechSynthesis.cancel();const u=new SpeechSynthesisUtterance('{s}');u.rate={rate};u.pitch={pitch};u.lang='en-US';const v=window.speechSynthesis.getVoices();const p=v.find(x=>x.name.includes('Google')||x.lang==='en-US');if(p)u.voice=p;window.speechSynthesis.speak(u);}})();</script>"

# ── Search layer ──────────────────────────────────
def _ddgs_text(query, n=6):
    if not DDG_OK: return []
    for attempt in range(3):
        try:
            time.sleep(attempt * 1.5)
            with DDGS() as d:
                results = list(d.text(query, max_results=n))
            if results:
                return [{"title":r.get("title",""),"body":r.get("body",""),"url":r.get("href",""),"source":"Web","date":""} for r in results]
        except Exception:
            pass
    return []

def _ddgs_news(query, n=5):
    if not DDG_OK: return []
    for attempt in range(3):
        try:
            time.sleep(attempt * 1.5)
            with DDGS() as d:
                results = list(d.news(query, max_results=n))
            if results:
                return [{"title":r.get("title",""),"body":r.get("body",r.get("excerpt","")),"url":r.get("url",""),"source":r.get("source","News"),"date":r.get("date","")} for r in results]
        except Exception:
            pass
    return []

def _wiki_search(query):
    results = []
    try:
        r = requests.get("https://en.wikipedia.org/w/api.php",
            params={"action":"opensearch","search":query,"limit":3,"format":"json","redirects":"resolve"},
            headers={"User-Agent":"RD-AI/4.0"}, timeout=7)
        if r.status_code != 200: return []
        data = r.json()
        for title, url in zip(data[1][:3], data[3][:3]):
            try:
                s = requests.get(
                    f"https://en.wikipedia.org/api/rest_v1/page/summary/{requests.utils.quote(title.replace(' ','_'))}",
                    headers={"User-Agent":"RD-AI/4.0"}, timeout=6)
                if s.status_code == 200:
                    d = s.json()
                    if d.get("extract"):
                        results.append({"title":d.get("title",title),"body":d["extract"][:600],"url":url,"source":"Wikipedia","date":""})
            except Exception:
                pass
    except Exception:
        pass
    return results

def _ddg_instant(query):
    try:
        r = requests.get("https://api.duckduckgo.com/",
            params={"q":query,"format":"json","no_html":"1","skip_disambig":"1"},
            headers={"User-Agent":"RD-AI/4.0"}, timeout=7)
        if r.status_code != 200: return []
        d = r.json()
        results = []
        if d.get("AbstractText"):
            results.append({"title":d.get("Heading",query),"body":d["AbstractText"],"url":d.get("AbstractURL",""),"source":d.get("AbstractSource","DuckDuckGo"),"date":""})
        if d.get("Answer"):
            results.append({"title":"Instant Answer","body":str(d["Answer"]),"url":"","source":"DuckDuckGo Instant","date":""})
        for rt in d.get("RelatedTopics",[])[:3]:
            if isinstance(rt,dict) and rt.get("Text"):
                results.append({"title":rt.get("Text","")[:80],"body":rt.get("Text",""),"url":rt.get("FirstURL",""),"source":"DuckDuckGo","date":""})
        return results
    except Exception:
        return []

def retrieve(query):
    mlog = {"ddgs_web":0,"ddgs_news":0,"wiki":0,"ddg_instant":0}
    web = _ddgs_text(query, 6)
    news = _ddgs_news(query, 5)
    wiki = _wiki_search(query)
    instant = _ddg_instant(query)
    mlog["ddgs_web"] = len(web)
    mlog["ddgs_news"] = len(news)
    mlog["wiki"] = len(wiki)
    mlog["ddg_instant"] = len(instant)
    all_r = instant + wiki + web + news
    seen, unique = set(), []
    for r in all_r:
        u = r.get("url","").strip()
        if u and u not in seen:
            seen.add(u); unique.append(r)
        elif not u and r.get("body"):
            unique.append(r)
    conf = 0
    if mlog["ddg_instant"] > 0: conf += 30
    if mlog["wiki"] > 0:        conf += 25
    if mlog["ddgs_web"] >= 3:   conf += 25
    if mlog["ddgs_news"] >= 2:  conf += 15
    if len(unique) >= 5:        conf += 5
    return unique[:10], min(conf, 97), mlog

def build_rag_context(sources, query):
    if not sources: return ""
    ts = now_ist().strftime("%Y-%m-%d %H:%M IST")
    ctx = f"[LIVE RETRIEVED DATA — {ts}]\n[Query: {query}]\n[{len(sources)} sources]\n\n"
    for i, r in enumerate(sources, 1):
        ctx += f"--- SOURCE {i} ({r.get('source','Web')}) ---\n"
        if r.get("title"): ctx += f"Title: {r['title']}\n"
        if r.get("body"):  ctx += f"Content: {r['body'][:500]}\n"
        if r.get("date"):  ctx += f"Date: {r['date']}\n"
        if r.get("url"):   ctx += f"URL: {r['url']}\n"
        ctx += "\n"
    ctx += "[INSTRUCTION] Answer ONLY from the above sources. If not found say: 'Live search did not return this. Based on training knowledge (may be outdated): ...'\n"
    return ctx

def needs_live_data(text):
    t = text.lower()
    return any(k in t for k in [
        "who is","who are","what is the current","current","latest","today",
        "right now","news","recent","2024","2025","2026","this year",
        "prime minister","president","minister","governor","chief minister",
        "cm of","pm of","ceo","founder","leader","winner","champion",
        "score","result","price","rate","stock","market","currency",
        "election","weather","temperature","population","founded","launched",
        "released","born","died","age of","when did","breaking","update",
        "who won","who lost","what happened","richest","latest",
    ])

# ── File readers ──────────────────────────────────
def read_pdf(f):
    if PDF_OK:
        try:
            r = PyPDF2.PdfReader(io.BytesIO(f.read()))
            text = "".join(p.extract_text() or "" for p in r.pages[:25])
            return f"[PDF: {f.name} — {len(r.pages)} pages]\n\n{text[:8000]}"
        except Exception as e: return f"[PDF error: {e}]"
    return f"[PDF: {f.name} — run: pip install PyPDF2]"

def read_docx(f):
    if DOCX_OK:
        try:
            doc = docx.Document(io.BytesIO(f.read()))
            text = "\n".join(p.text for p in doc.paragraphs if p.text.strip())
            tbls = ["\n".join(" | ".join(c.text.strip() for c in r.cells) for r in t.rows) for t in doc.tables]
            if tbls: text += "\n\n[Tables]\n" + "\n\n".join(tbls)
            return f"[DOCX: {f.name}]\n\n{text[:8000]}"
        except Exception as e: return f"[DOCX error: {e}]"
    return f"[DOCX: {f.name} — run: pip install python-docx]"

def read_csv(f):
    try:
        df = pd.read_csv(f)
        info = (f"CSV: {f.name} | {len(df)} rows x {len(df.columns)} cols\n"
                f"Columns: {', '.join(df.columns)}\nSample:\n{df.head(5).to_string()}\n"
                f"Stats:\n{df.describe().to_string()}")
        return info, df
    except Exception as e: return f"CSV error: {e}", None

def read_xlsx(f):
    try:
        xls = pd.ExcelFile(io.BytesIO(f.read()))
        parts = [f"Sheet '{s}':\n{xls.parse(s).head(5).to_string()}" for s in xls.sheet_names[:3]]
        return f"[XLSX: {f.name}]\n\n" + "\n\n".join(parts), xls.parse(xls.sheet_names[0])
    except Exception as e: return f"[XLSX error: {e}]", None

def read_text_file(f):
    raw = f.read()
    if f.name.endswith(".json"):
        try: return json.dumps(json.loads(raw), indent=2)[:6000]
        except Exception: pass
    try: return raw.decode("utf-8")[:6000]
    except Exception: return raw.decode("latin-1")[:6000]

# ── Groq client setup ─────────────────────────────
GROQ_KEY = st.secrets["GROQ_API_KEY"]
groq_client = Groq(api_key=GROQ_KEY)

TEXT_MODEL   = "llama-3.3-70b-versatile"
VISION_MODEL = "meta-llama/llama-4-scout-17b-16e-instruct"

# ── Database ──────────────────────────────────────
DB = "rd.db"

def init_db():
    c = sqlite3.connect(DB)
    c.execute("""CREATE TABLE IF NOT EXISTS chats(
        id INTEGER PRIMARY KEY,
        session TEXT,
        role TEXT,
        content TEXT,
        intent TEXT,
        ts TEXT
    )""")
    c.execute("""CREATE TABLE IF NOT EXISTS sessions(
        sid TEXT PRIMARY KEY,
        preview TEXT,
        created_ts TEXT,
        updated_ts TEXT,
        msg_count INTEGER DEFAULT 0
    )""")
    c.execute("CREATE INDEX IF NOT EXISTS idx_chats_session ON chats(session)")
    c.commit()
    c.close()

def db_save(session, role, content, intent="chat", preview=None):
    c = sqlite3.connect(DB)
    now_ts = now_ist().isoformat()
    c.execute("INSERT INTO chats VALUES(NULL,?,?,?,?,?)",
              (session, role, content, intent, now_ts))
    cur = c.execute("SELECT sid, msg_count FROM sessions WHERE sid=?", (session,))
    row = cur.fetchone()
    if row:
        cnt = row[1] + 1
        c.execute("UPDATE sessions SET updated_ts=?, msg_count=? WHERE sid=?",
                  (now_ts, cnt, session))
    else:
        pv = (preview or content)[:80]
        c.execute("INSERT INTO sessions VALUES(?,?,?,?,1)",
                  (session, pv, now_ts, now_ts))
    c.commit()
    c.close()

def db_delete_session(sid):
    """Delete a session and all its messages."""
    c = sqlite3.connect(DB)
    c.execute("DELETE FROM chats WHERE session=?", (sid,))
    c.execute("DELETE FROM sessions WHERE sid=?", (sid,))
    c.commit()
    c.close()
def cleanup_old_sessions(max_sessions=100):
    try:
        c = sqlite3.connect(DB)
        c.execute("""
            DELETE FROM chats WHERE session IN (
                SELECT sid FROM sessions 
                ORDER BY updated_ts DESC 
                LIMIT -1 OFFSET ?
            )
        """, (max_sessions,))
        c.execute("""
            DELETE FROM sessions WHERE sid NOT IN (
                SELECT sid FROM sessions 
                ORDER BY updated_ts DESC 
                LIMIT ?
            )
        """, (max_sessions,))
        c.commit()
        c.close()
    except Exception:
        pass   

def db_load_session(session):
    c = sqlite3.connect(DB)
    df = pd.read_sql(
        "SELECT role,content,intent,ts FROM chats WHERE session=? ORDER BY id",
        c, params=(session,))
    c.close()
    return df

def db_list_sessions(limit=50):
    try:
        c = sqlite3.connect(DB)
        df = pd.read_sql(
            "SELECT sid, preview, created_ts, updated_ts, msg_count "
            "FROM sessions ORDER BY updated_ts DESC LIMIT ?",
            c, params=(limit,))
        c.close()
        sessions = []
        for _, row in df.iterrows():
            ts_raw = row["updated_ts"] or row["created_ts"] or ""
            ts = ts_raw[:16].replace("T", " ") if ts_raw else "—"
            sessions.append({
                "sid":     row["sid"],
                "preview": row["preview"] or "—",
                "ts":      ts,
                "cnt":     int(row["msg_count"])
            })
        return sessions
    except Exception:
        return []

def db_load_session_messages(sid):
    try:
        c = sqlite3.connect(DB)
        rows = c.execute(
            "SELECT role, content, intent, ts FROM chats WHERE session=? ORDER BY id",
            (sid,)).fetchall()
        c.close()
        result = []
        for role, content, intent, ts in rows:
            result.append({
                "role": role,
                "content": content,
                "intent": intent or "chat",
                "ts": (ts or "")[:16]
            })
        return result
    except Exception:
        return []

init_db()
cleanup_old_sessions(100)

# ── Intent detection ──────────────────────────────
def detect_intent(text):
    t = text.lower()
    if needs_live_data(t): return "web"
    if any(k in t for k in ["calculate","solve","equation","math","integral","derivative","algebra","formula","percentage","probability","proof"]): return "math"
    if any(k in t for k in ["code","function","class","python","javascript","java","sql","html","css","debug","script","implement","algorithm","api","typescript","react","golang","rust","c++"]): return "code"
    if any(k in t for k in ["csv","excel","xlsx","dataset","analyze data","column","row","plot","chart","trend","metric"]): return "data"
    if any(k in t for k in ["pdf","docx","document","word","summarize","extract","read this","report","essay","invoice","contract"]): return "file"
    if any(k in t for k in ["image","picture","photo","screenshot","what do you see","describe","in this image","this photo","what's in"]): return "img"
    return "chat"

IBADGE = {
    "code": ("CODE",  "ib-code", "code"),
    "data": ("DATA",  "ib-data", "bar_chart"),
    "file": ("DOC",   "ib-doc",  "file_text"),
    "chat": ("CHAT",  "ib-chat", "compass"),
    "web":  ("LIVE",  "ib-web",  "globe"),
    "math": ("MATH",  "ib-math", "math"),
    "img":  ("IMAGE", "ib-img",  "image"),
}

def render_badge(intent):
    lbl, cls, icon_name = IBADGE.get(intent, ("CHAT","ib-chat","compass"))
    color_map = {
        "ib-code":"#5a9fd4","ib-data":"#3aba78","ib-doc":"#e0923a",
        "ib-chat":"#7a90a8","ib-web":"#10a37f","ib-math":"#d080f0","ib-img":"#d070d0"
    }
    c = color_map.get(cls, "#888")
    svg = ico_html(icon_name, size=11, color=c)
    return f'<span class="ib {cls}">{svg}&nbsp;{lbl}</span>'

def auto_memory(text, memories):
    for pat, label in [
        (r"my name is (\w+)","Name"),
        (r"i(?:'m| am) (?:a |an )?(.+?)(?:\.|,|$)","Role"),
        (r"i (?:use|prefer|code in|work with) (\w+)","Uses"),
        (r"i(?:'m| am) from (.+?)(?:\.|,|$)","From"),
    ]:
        m = re.search(pat, text, re.I)
        if m:
            fact = f"{label}: {m.group(1).strip()}"
            if fact not in memories: memories.append(fact)

# ── System prompt ─────────────────────────────────
def make_system(mode, memories, rag_ctx="", custom=""):
    if custom.strip(): return custom.strip()
    tone = {
        "Chat":        "Be warm, clear and conversational.",
        "Detailed":    "Give thorough step-by-step explanations with examples.",
        "Concise":     "Be concise — 2-4 sentences unless code is needed.",
        "Code Expert": "Write clean, production-quality, well-commented code. Always use fenced blocks with language tags.",
        "Creative":    "Be imaginative and expressive.",
        "Research":    "Respond like a senior research analyst: structured, cited, comprehensive.",
    }.get(mode,"")
    mem = (" [User context: "+" | ".join(memories[-5:])+"]") if memories else ""
    ist_str = now_ist().strftime("%A, %d %B %Y %H:%M IST")
    return (
        "You are RD AI, a premium multi-modal AI assistant.\n"
        "Built by Rahul Dominick, Data Science Graduate at JAIN UNIVERSITY Bangalore (born 1 August 2003) Coimbatore Tamil Nadu.\n\n"
        "CAPABILITIES: Live web RAG search · Image vision analysis · PDF/DOCX/XLSX/CSV processing · Code · Math · Research\n\n"
        "RULES:\n"
        "1. When [LIVE RETRIEVED DATA] is present — answer STRICTLY from that data, not training memory.\n"
        "2. When analyzing images — describe everything: objects, text, colors, layout, context, details.\n"
        "3. When processing documents — extract key info, summarize structure, answer questions accurately.\n"
        "4. Zero search results — say so clearly, then answer from training knowledge labeled as potentially outdated.\n"
        "5. Never hallucinate URLs, statistics, or facts not in the sources.\n"
        "6. If asked about your creator: Rahul Dominick, Data Science Graduate at JAIN UNIVERSITY Bangalore, born 1 August 2003 Coimbatore Tamil Nadu.\n\n"
        "OUTPUT: Markdown. Bold key facts. Code in fenced blocks with language tags. Direct answer first.\n\n"
        f"IST: {ist_str}\n{rag_ctx}{tone}{mem}"
    )

MAX_TOKENS = {"Chat":1200,"Detailed":2500,"Concise":400,"Code Expert":3000,"Creative":1500,"Research":3000}

# ── Core AI call ──────────────────────────────────
def ask_rd_text(messages, system_prompt, max_tokens=1200):
    groq_messages = [{"role":"system","content":system_prompt}]
    for m in messages[-16:]:
        if m["role"] in ("user","assistant"):
            groq_messages.append({"role":m["role"],"content":m["content"]})
    resp = groq_client.chat.completions.create(
        model=TEXT_MODEL, messages=groq_messages,
        max_tokens=max_tokens, temperature=0.2,
    )
    answer = resp.choices[0].message.content
    tokens = resp.usage.total_tokens if resp.usage else 0
    return answer, tokens

def ask_rd_vision(image_b64, image_mime, user_text, system_prompt, max_tokens=1200):
    messages = [
        {"role":"system","content":system_prompt},
        {"role":"user","content":[
            {"type":"image_url","image_url":{"url":f"data:{image_mime};base64,{image_b64}"}},
            {"type":"text","text":user_text if user_text.strip() else "Analyze and describe this image in full detail."}
        ]}
    ]
    resp = groq_client.chat.completions.create(
        model=VISION_MODEL, messages=messages,
        max_tokens=max_tokens, temperature=0.2,
    )
    answer = resp.choices[0].message.content
    tokens = resp.usage.total_tokens if resp.usage else 0
    return answer, tokens

# ── Session state init ─────────────────────────────
_sid = now_ist().strftime("%Y%m%d_%H%M%S")
for k, v in {
    "messages":[], "memories":[], "sid":_sid, "tokens":0,
    "df":None, "df_name":"", "mode":"Chat",
    "pending_img_b64":None, "pending_img_type":None, "pending_img_name":None,
    "pending_files_ctx":"",
    "pending_files_meta":[],
    "trigger":"", "search_count":0, "custom_persona":"",
    "_new_chat_requested": False,
    "_load_session_id": None,
    "_delete_session_id": None,
}.items():
    if k not in st.session_state:
        st.session_state[k] = v

# ── Handle signals ─────────────────────────────────
def _reset_chat():
    new_sid = now_ist().strftime("%Y%m%d_%H%M%S")
    for k in ["messages","tokens","df","pending_img_b64","pending_img_type",
              "pending_img_name","trigger","search_count","df_name",
              "pending_files_ctx","pending_files_meta"]:
        if k == "messages": st.session_state[k] = []
        elif k in ["tokens","search_count"]: st.session_state[k] = 0
        elif k in ["trigger","df_name","pending_files_ctx"]: st.session_state[k] = ""
        elif k == "pending_files_meta": st.session_state[k] = []
        else: st.session_state[k] = None
    st.session_state.sid = new_sid
    st.session_state._new_chat_requested = False

def _load_session(sid):
    msgs = db_load_session_messages(sid)
    if msgs:
        st.session_state.messages = msgs
        st.session_state.sid = sid
        st.session_state.tokens = 0
        st.session_state.search_count = 0
        st.session_state.df = None
        st.session_state.df_name = ""
        st.session_state.pending_img_b64 = None
        st.session_state.pending_img_type = None
        st.session_state.pending_img_name = None
        st.session_state.pending_files_ctx = ""
        st.session_state.pending_files_meta = []
    st.session_state._load_session_id = None

def _publish_sessions_to_js():
    sessions = db_list_sessions(50)
    sessions_json = json.dumps(sessions, ensure_ascii=False)
    cur_sid = st.session_state.sid
    script = f"""
    <script>
    (function(){{
      try {{
        window.parent.sessionStorage.setItem('rd_history', {json.dumps(sessions_json)});
        window.parent.sessionStorage.setItem('rd_cur_sid', {json.dumps(cur_sid)});
      }} catch(e) {{}}
    }})();
    </script>
    """
    st.components.v1.html(script, height=0)

# ── Left panel + Input bar HTML ────────────────────
INPUT_HTML = """
<style>
.rdw{position:fixed;bottom:0;left:50%;transform:translateX(-50%);width:100%;max-width:760px;background:rgba(12,12,12,0.99);backdrop-filter:blur(20px);padding:8px 18px 18px;border-top:1px solid #161616;z-index:999;}
.rd-chips{display:none;flex-wrap:wrap;gap:6px;padding:0 2px 8px;}
.rd-chips.has-files{display:flex;}
.rd-chip{display:inline-flex;align-items:center;gap:6px;background:#111;border:1px solid #1e1e1e;border-radius:8px;padding:4px 8px 4px 10px;font-size:0.7rem;color:#888;font-family:'JetBrains Mono',monospace;max-width:220px;}
.rd-chip-ico{flex-shrink:0;opacity:0.6;}
.rd-chip-name{overflow:hidden;text-overflow:ellipsis;white-space:nowrap;flex:1;}
.rd-chip-thumb{width:36px;height:36px;object-fit:cover;border-radius:5px;flex-shrink:0;border:1px solid #222;}
.rd-chip-x{width:18px;height:18px;border-radius:4px;border:none;background:transparent;color:#444;cursor:pointer;display:flex;align-items:center;justify-content:center;flex-shrink:0;padding:0;transition:color 0.15s;}
.rd-chip-x:hover{color:#10a37f;}
.rdb{display:flex;align-items:flex-end;background:#0f0f0f;border:1.5px solid #1c1c1c;border-radius:16px;padding:10px 10px 10px 18px;transition:border-color 0.2s;}
.rdb:focus-within{border-color:#10a37f;}
.rdta{flex:1;background:transparent;border:none;outline:none;color:#c8c8c8;font-family:'Space Grotesk',sans-serif;font-size:0.94rem;resize:none;min-height:26px;max-height:160px;line-height:1.6;padding:0;overflow-y:auto;}
.rdta::placeholder{color:#222;}
.rdbg{display:flex;align-items:center;gap:3px;padding-left:8px;}
.rdic{width:34px;height:34px;border-radius:10px;border:none;background:transparent;color:#333;cursor:pointer;display:flex;align-items:center;justify-content:center;transition:all 0.2s;}
.rdic:hover{background:#161616;color:#888;}
.rdic.on{background:rgba(16,163,127,0.1);color:#10a37f;}
.rdic svg{pointer-events:none;}
.rds{width:36px;height:36px;border-radius:12px;border:none;background:linear-gradient(135deg,#10a37f,#0a6e58);color:#fff;cursor:pointer;display:flex;align-items:center;justify-content:center;transition:all 0.2s;}
.rds:hover{transform:scale(1.07);}
.rd-foot{display:flex;align-items:center;justify-content:space-between;margin-top:7px;padding:0 2px;}
.rd-newchat{display:inline-flex;align-items:center;gap:5px;background:transparent;border:1px solid #1a1a1a;border-radius:8px;padding:3px 10px;font-size:0.67rem;color:#2a2a2a;font-family:'Space Grotesk',sans-serif;cursor:pointer;transition:all 0.2s;}
.rd-newchat:hover{border-color:#10a37f40;color:#10a37f;background:#10a37f08;}
.rd-hist-btn{display:inline-flex;align-items:center;gap:5px;background:transparent;border:1px solid #1a1a1a;border-radius:8px;padding:3px 10px;font-size:0.67rem;color:#2a2a2a;font-family:'Space Grotesk',sans-serif;cursor:pointer;transition:all 0.2s;}
.rd-hist-btn:hover{border-color:#10a37f40;color:#10a37f;background:#10a37f08;}
.rdh{font-size:0.6rem;color:#161616;}
.rdic-wrap{position:relative;}
.rdic-tip{position:absolute;bottom:42px;left:50%;transform:translateX(-50%);background:#0f0f0f;border:1px solid #10a37f30;border-radius:7px;padding:3px 9px;font-size:0.6rem;color:#10a37f;white-space:nowrap;font-family:'JetBrains Mono',monospace;pointer-events:none;opacity:0;transition:opacity 0.15s;}
.rdic-wrap:hover .rdic-tip{opacity:1;}
.rdp{position:fixed;bottom:100px;left:50%;transform:translateX(-50%);background:#0e0e0e;border:1px solid rgba(16,163,127,0.2);border-radius:14px;padding:12px 18px;display:none;align-items:center;gap:12px;z-index:1002;min-width:260px;}
.rdp.show{display:flex;}
.pdot{width:8px;height:8px;border-radius:50%;background:#10a37f;flex-shrink:0;animation:pp 1s infinite;}
@keyframes pp{0%,100%{transform:scale(1);opacity:1}50%{transform:scale(1.3);opacity:0.5}}
.ptxt{font-size:0.86rem;color:#c8c8c8;min-height:18px;}
.px{font-size:0.68rem;color:#222;cursor:pointer;text-decoration:underline;}
.rd-hdr{position:fixed;top:0;left:0;bottom:0;width:300px;background:#080808;border-right:1px solid #141414;z-index:2000;transform:translateX(-100%);transition:transform 0.25s cubic-bezier(.4,0,.2,1);display:flex;flex-direction:column;}
.rd-hdr.open{transform:translateX(0);}
.rd-hdr-head{display:flex;align-items:center;justify-content:space-between;padding:16px 18px 12px;border-bottom:1px solid #141414;}
.rd-hdr-title{font-size:0.82rem;font-weight:700;color:#c8c8c8;font-family:'Space Grotesk',sans-serif;}
.rd-hdr-close{width:28px;height:28px;border-radius:8px;border:none;background:transparent;color:#333;cursor:pointer;display:flex;align-items:center;justify-content:center;transition:all 0.15s;}
.rd-hdr-close:hover{background:#161616;color:#888;}
.rd-hdr-actions{display:flex;align-items:center;gap:6px;}
.rd-hdr-newchat{display:inline-flex;align-items:center;gap:4px;background:transparent;border:1px solid #1a1a1a;border-radius:7px;padding:3px 9px;font-size:0.62rem;color:#2a2a2a;cursor:pointer;transition:all 0.15s;font-family:'Space Grotesk',sans-serif;}
.rd-hdr-newchat:hover{border-color:#10a37f40;color:#10a37f;background:#10a37f08;}
.rd-hdr-body{flex:1;overflow-y:auto;padding:10px 12px;}
.rd-hdr-body::-webkit-scrollbar{width:2px;}
.rd-hdr-body::-webkit-scrollbar-thumb{background:#1a1a1a;border-radius:2px;}
.rd-session{border-radius:10px;padding:10px 12px;margin-bottom:4px;cursor:pointer;transition:background 0.15s;border:1px solid transparent;position:relative;}
.rd-session:hover{background:#0f0f0f;border-color:#1a1a1a;}
.rd-session:hover .rd-session-del{opacity:1;}
.rd-session.active{background:#0f0f0f;border-color:#10a37f25;}
.rd-session-preview{font-size:0.77rem;color:#888;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;margin-bottom:3px;padding-right:24px;}
.rd-session-meta{font-size:0.62rem;color:#252525;font-family:'JetBrains Mono',monospace;}
.rd-session-del{position:absolute;top:50%;right:10px;transform:translateY(-50%);width:22px;height:22px;border-radius:6px;border:none;background:transparent;color:#333;cursor:pointer;display:flex;align-items:center;justify-content:center;opacity:0;transition:all 0.15s;}
.rd-session-del:hover{background:#2a1010;color:#c05050;}
.rd-hdr-empty{text-align:center;padding:2rem 1rem;font-size:0.75rem;color:#222;font-family:'JetBrains Mono',monospace;}
.rd-overlay{position:fixed;inset:0;background:rgba(0,0,0,0.5);z-index:1999;display:none;}
.rd-overlay.open{display:block;}
#rdFileInput{display:none;}
</style>

<input type="file" id="rdFileInput" multiple accept=".png,.jpg,.jpeg,.webp,.gif,.bmp,.txt,.md,.py,.js,.ts,.jsx,.tsx,.html,.css,.sql,.java,.go,.rs,.json,.csv,.pdf,.docx,.xlsx"/>

<div class="rd-overlay" id="rdOverlay" onclick="closeHist()"></div>

<div class="rd-hdr" id="rdHdr">
  <div class="rd-hdr-head">
    <span class="rd-hdr-title">Chat History</span>
    <div class="rd-hdr-actions">
      <button class="rd-hdr-newchat" onclick="rdNewChat();closeHist();">
        <svg width="10" height="10" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><line x1="12" y1="5" x2="12" y2="19"/><line x1="5" y1="12" x2="19" y2="12"/></svg>
        New Chat
      </button>
      <button class="rd-hdr-close" onclick="closeHist()">
        <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>
      </button>
    </div>
  </div>
  <div class="rd-hdr-body" id="rdHdrBody">
    <div class="rd-hdr-empty">Loading history...</div>
  </div>
</div>

<div class="rdw">
  <div class="rd-chips" id="rdChips"></div>
  <div class="rdb">
    <textarea id="rta" class="rdta" placeholder="Ask anything — live facts, upload images, documents, code, math..." rows="1"
      oninput="rsz(this)" onkeydown="rky(event)"></textarea>
    <div class="rdbg">
      <div class="rdic-wrap">
        <button class="rdic" onclick="rdImport()" title="Attach file">
          <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">
            <path d="M21.44 11.05l-9.19 9.19a6 6 0 0 1-8.49-8.49l9.19-9.19a4 4 0 0 1 5.66 5.66l-9.2 9.19a2 2 0 0 1-2.83-2.83l8.49-8.48"/>
          </svg>
        </button>
        <span class="rdic-tip">Attach file</span>
      </div>
      <div class="rdic-wrap">
        <button class="rdic" id="rmic" onclick="rtog()" title="Voice input">
          <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">
            <path d="M12 1a3 3 0 0 0-3 3v8a3 3 0 0 0 6 0V4a3 3 0 0 0-3-3z"/>
            <path d="M19 10v2a7 7 0 0 1-14 0v-2"/>
            <line x1="12" y1="19" x2="12" y2="23"/><line x1="8" y1="23" x2="16" y2="23"/>
          </svg>
        </button>
        <span class="rdic-tip">Voice input</span>
      </div>
      <div class="rdic-wrap">
        <button class="rdic" onclick="rclr()" title="Clear text">
          <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">
            <line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/>
          </svg>
        </button>
        <span class="rdic-tip">Clear</span>
      </div>
      <button class="rds" onclick="rsnd()" title="Send">
        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">
          <line x1="22" y1="2" x2="11" y2="13"/>
          <polygon points="22 2 15 22 11 13 2 9 22 2" fill="currentColor" stroke="none"/>
        </svg>
      </button>
    </div>
  </div>
  <div class="rd-foot">
    <div style="display:flex;gap:6px;">
      <button class="rd-newchat" onclick="rdNewChat()">
        <svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><line x1="12" y1="5" x2="12" y2="19"/><line x1="5" y1="12" x2="19" y2="12"/></svg>
        New Chat
      </button>
      <button class="rd-hist-btn" onclick="openHist()">
        <svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><circle cx="12" cy="12" r="10"/><polyline points="12 6 12 12 16 14"/></svg>
        History
      </button>
    </div>
    <span class="rdh">Enter to send &nbsp;&middot;&nbsp; Shift+Enter new line</span>
  </div>
</div>

<div class="rdp" id="rdp">
  <div class="pdot"></div>
  <div style="flex:1;"><div style="font-size:0.68rem;color:#333;margin-bottom:2px;">Listening...</div><div class="ptxt" id="ptxt"></div></div>
  <div class="px" onclick="rstop()">cancel</div>
</div>

<script>
const SR=window.SpeechRecognition||window.webkitSpeechRecognition;
let rec=null,live=false;
function rtog(){if(live){rstop();return;}if(!SR){alert("Voice needs Chrome.");return;}rec=new SR();rec.continuous=false;rec.interimResults=true;rec.lang='en-US';rec.onstart=()=>{live=true;document.getElementById('rmic').classList.add('on');document.getElementById('rdp').classList.add('show');};rec.onresult=(e)=>{let f='',t='';for(let i=e.resultIndex;i<e.results.length;i++){if(e.results[i].isFinal)f+=e.results[i][0].transcript;else t+=e.results[i][0].transcript;}document.getElementById('ptxt').innerText=f||t;if(f){rstop();setTimeout(()=>rsub(f.trim()),200);}};rec.onerror=()=>{setTimeout(rstop,2000);};rec.onend=()=>{if(live)rstop();};rec.start();}
function rstop(){live=false;if(rec){try{rec.stop();}catch(e){}}document.getElementById('rmic').classList.remove('on');document.getElementById('rdp').classList.remove('show');}

function rsz(el){el.style.height='auto';el.style.height=Math.min(el.scrollHeight,160)+'px';}
function rclr(){document.getElementById('rta').value='';document.getElementById('rta').style.height='auto';}
function rky(e){if(e.key==='Enter'&&!e.shiftKey){e.preventDefault();rsnd();}}
function rsnd(){const v=document.getElementById('rta').value.trim();if(!v&&pendingFiles.length===0)return;rsub(v||'Analyze the attached file(s)');}

let pendingFiles=[];

function fileIconSvg(name){
  const ext=(name.split('.').pop()||'').toLowerCase();
  if(['png','jpg','jpeg','webp','gif','bmp'].includes(ext))
    return '<svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="#d070d0" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="2"/><circle cx="8.5" cy="8.5" r="1.5"/><polyline points="21 15 16 10 5 21"/></svg>';
  if(ext==='pdf')
    return '<svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="#e0923a" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/></svg>';
  if(['xlsx','csv','xls'].includes(ext))
    return '<svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="#3aba78" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="1"/><line x1="3" y1="9" x2="21" y2="9"/><line x1="3" y1="15" x2="21" y2="15"/><line x1="9" y1="3" x2="9" y2="21"/></svg>';
  return '<svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="#888" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/></svg>';
}

function isImageType(name){const ext=(name.split('.').pop()||'').toLowerCase();return['png','jpg','jpeg','webp','gif','bmp'].includes(ext);}

function renderChips(){
  const wrap=document.getElementById('rdChips');
  if(pendingFiles.length===0){wrap.innerHTML='';wrap.classList.remove('has-files');return;}
  wrap.classList.add('has-files');
  wrap.innerHTML=pendingFiles.map((f,i)=>{
    const thumbHtml=f.thumb
      ?`<img class="rd-chip-thumb" src="${f.thumb}" alt="${f.name}"/>`
      :`<span class="rd-chip-ico">${fileIconSvg(f.name)}</span>`;
    return `<div class="rd-chip">${thumbHtml}<span class="rd-chip-name">${f.name}</span><button class="rd-chip-x" onclick="removeChip(${i})"><svg width="9" height="9" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg></button></div>`;
  }).join('');
}

function removeChip(i){pendingFiles.splice(i,1);renderChips();}

function rdImport(){
  const fi=document.getElementById('rdFileInput');
  fi.value='';
  fi.onchange=function(){
    if(fi.files.length===0)return;
    let loaded=0;
    Array.from(fi.files).forEach(file=>{
      if(pendingFiles.find(p=>p.name===file.name&&p.size===file.size)){loaded++;if(loaded===fi.files.length)renderChips();return;}
      const reader=new FileReader();
      reader.onload=function(e){
        const b64=e.target.result.split(',')[1];
        const entry={name:file.name,type:file.type,b64:b64,size:file.size};
        if(isImageType(file.name))entry.thumb=e.target.result;
        pendingFiles.push(entry);loaded++;
        if(loaded===fi.files.length)renderChips();
      };
      reader.readAsDataURL(file);
    });
  };
  fi.click();
}

function rsub(txt){
  let payload=txt;
  if(pendingFiles.length>0){
    const fileData=pendingFiles.map(f=>({name:f.name,type:f.type,b64:f.b64}));
    payload='__RD_FILES__'+JSON.stringify(fileData)+'__RD_TEXT__'+txt;
  }
  const ci=window.parent.document.querySelector('[data-testid="stChatInput"] textarea');
  if(ci){const s=Object.getOwnPropertyDescriptor(window.HTMLTextAreaElement.prototype,'value').set;s.call(ci,payload);ci.dispatchEvent(new Event('input',{bubbles:true}));setTimeout(()=>ci.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',keyCode:13,bubbles:true})),80);}
  rclr();pendingFiles=[];renderChips();
}

function rdNewChat(){
  const ci=window.parent.document.querySelector('[data-testid="stChatInput"] textarea');
  if(ci){const s=Object.getOwnPropertyDescriptor(window.HTMLTextAreaElement.prototype,'value').set;s.call(ci,'__RD_NEW_CHAT__');ci.dispatchEvent(new Event('input',{bubbles:true}));setTimeout(()=>ci.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',keyCode:13,bubbles:true})),80);}
}

function openHist(){
  loadHistory();
  document.getElementById('rdHdr').classList.add('open');
  document.getElementById('rdOverlay').classList.add('open');
}
function closeHist(){
  document.getElementById('rdHdr').classList.remove('open');
  document.getElementById('rdOverlay').classList.remove('open');
}
function loadHistory(){
  const raw=window.parent.sessionStorage.getItem('rd_history');
  const body=document.getElementById('rdHdrBody');
  const curSid=window.parent.sessionStorage.getItem('rd_cur_sid')||'';
  if(!raw){body.innerHTML='<div class="rd-hdr-empty">No history yet.</div>';return;}
  let sessions=[];
  try{sessions=JSON.parse(JSON.parse(raw));}catch(e){try{sessions=JSON.parse(raw);}catch(e2){body.innerHTML='<div class="rd-hdr-empty">No history yet.</div>';return;}}
  if(!sessions||sessions.length===0){body.innerHTML='<div class="rd-hdr-empty">No history yet.</div>';return;}
  body.innerHTML=sessions.map(s=>
    `<div class="rd-session${s.sid===curSid?' active':''}" id="rdsess_${s.sid}">
      <div class="rd-session-preview" onclick="loadSess('${s.sid}')">${(s.preview||'').substring(0,70)}</div>
      <div class="rd-session-meta" onclick="loadSess('${s.sid}')">${s.ts} &nbsp;&middot;&nbsp; ${s.cnt} msgs</div>
      <button class="rd-session-del" onclick="deleteSess(event,'${s.sid}')">
        <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
          <polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6"/><path d="M14 11v6"/><path d="M9 6V4h6v2"/>
        </svg>
      </button>
    </div>`
  ).join('');
}
function loadSess(sid){
  closeHist();
  const ci=window.parent.document.querySelector('[data-testid="stChatInput"] textarea');
  if(ci){const s=Object.getOwnPropertyDescriptor(window.HTMLTextAreaElement.prototype,'value').set;s.call(ci,'__RD_LOAD_SESSION__'+sid);ci.dispatchEvent(new Event('input',{bubbles:true}));setTimeout(()=>ci.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',keyCode:13,bubbles:true})),80);}
}
function deleteSess(e,sid){
  e.stopPropagation();
  const el=document.getElementById('rdsess_'+sid);
  if(el){el.style.opacity='0.3';el.style.pointerEvents='none';}
  const ci=window.parent.document.querySelector('[data-testid="stChatInput"] textarea');
  if(ci){const s=Object.getOwnPropertyDescriptor(window.HTMLTextAreaElement.prototype,'value').set;s.call(ci,'__RD_DELETE_SESSION__'+sid);ci.dispatchEvent(new Event('input',{bubbles:true}));setTimeout(()=>ci.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',keyCode:13,bubbles:true})),80);}
}
</script>
"""


# ── Sidebar ───────────────────────────────────────
with st.sidebar:
    st.markdown("""
    <div style="padding:0.4rem 0 1.2rem;">
      <div style="display:flex;align-items:center;gap:10px;">
        <div style="width:40px;height:40px;background:linear-gradient(135deg,#10a37f,#064d3f);border-radius:12px;display:flex;flex-direction:column;align-items:center;justify-content:center;flex-shrink:0;">
          <span style="font-size:0.88rem;font-weight:800;color:#fff;line-height:1;">RD</span>
          <span style="font-size:0.28rem;color:rgba(255,255,255,0.45);letter-spacing:2px;text-transform:uppercase;">AI</span>
        </div>
        <div>
          <div style="font-weight:700;font-size:0.95rem;color:#c8c8c8;">RD AI</div>
          <div style="font-size:0.62rem;color:#10a37f;">by Rahul Dominick · Free</div>
        </div>
      </div>
    </div>""", unsafe_allow_html=True)

    st.markdown('<span class="sl">Response Mode</span>', unsafe_allow_html=True)
    st.session_state.mode = st.selectbox("",["Chat","Detailed","Concise","Code Expert","Creative","Research"],label_visibility="collapsed")

    st.markdown('<span class="sl">Live Search</span>', unsafe_allow_html=True)
    web_on = st.toggle("Enable live web search", value=True)
    if not DDG_OK:
        st.markdown(
            f'<div style="background:#1a0a0a;border:1px solid #3a1a1a;border-radius:8px;padding:8px 12px;font-size:0.72rem;color:#a04040;display:flex;align-items:center;gap:8px;">'
            f'{ico_html("warning",13,"#a04040")} Run: pip install ddgs</div>',
            unsafe_allow_html=True
        )

    st.markdown('<span class="sl">Voice Output</span>', unsafe_allow_html=True)
    read_aloud = st.toggle("Read replies aloud", value=False)
    tts_rate   = st.slider("Speed",  0.5, 2.0, 1.0, 0.1)
    tts_pitch  = st.slider("Pitch",  0.5, 2.0, 1.0, 0.1)

    st.markdown('<span class="sl">Quick Upload</span>', unsafe_allow_html=True)
    st.markdown(
        f'<div style="font-size:0.7rem;color:#333;margin-bottom:6px;">'
        f'Use the <b style="color:#555">📎 attach</b> button in the input bar below, or drop files here as backup.</div>',
        unsafe_allow_html=True
    )
    sidebar_uploads = st.file_uploader("",
        type=["png","jpg","jpeg","webp","gif","bmp",
              "txt","md","py","js","ts","jsx","tsx","html","css","sql","java","go","rs","json",
              "csv","pdf","docx","xlsx"],
        accept_multiple_files=True, label_visibility="collapsed",
        key="sidebar_uploader")

    st.markdown('<span class="sl">Custom Persona</span>', unsafe_allow_html=True)
    st.session_state.custom_persona = st.text_area("",placeholder="Override RD's personality...",
        height=60,label_visibility="collapsed",value=st.session_state.custom_persona)

    st.markdown('<span class="sl">Memory</span>', unsafe_allow_html=True)
    if st.session_state.memories:
        for m in st.session_state.memories: st.caption(f"· {m}")
        if st.button("Clear memory", use_container_width=True):
            st.session_state.memories=[]; st.rerun()
    else:
        st.caption("RD learns facts you share.")

    st.markdown('<span class="sl">Session</span>', unsafe_allow_html=True)
    with st.expander("History & Export"):
        try:
            h = db_load_session(st.session_state.sid)
            if not h.empty:
                st.caption(f"{len(h)} messages · Session: {st.session_state.sid}")
                st.download_button("Export CSV",data=h.to_csv(index=False),file_name=f"rd_{st.session_state.sid}.csv",mime="text/csv")
                txt="\n\n---\n\n".join(f"[{r['role'].upper()}]\n{r['content']}" for _,r in h.iterrows())
                st.download_button("Export TXT",data=txt,file_name=f"rd_{st.session_state.sid}.txt",mime="text/plain")
            else: st.caption("No messages yet.")
        except Exception: st.caption("—")

    st.divider()
    c1,c2,c3 = st.columns(3)
    c1.metric("Msgs",     len(st.session_state.messages))
    c2.metric("Tokens",   f"{st.session_state.tokens:,}")
    c3.metric("Searches", st.session_state.search_count)

    if st.button("🔄 New Chat", use_container_width=True):
        _reset_chat()
        st.rerun()

# ── Topbar ─────────────────────────────────────────
ist_str = fmt_ist()
st.markdown(f"""
<div class="topbar">
  <div class="tb-left" style="padding-left:44px;">
    <div class="tb-logo"><span class="tb-lt">RD</span><span class="tb-ls">AI</span></div>
    <span class="tb-name">RD AI</span>
    <span class="tb-chip">RAG + Vision · Free</span>
    <span class="tb-builder">by Rahul Dominick</span>
  </div>
  <div class="tb-right">
    <span class="tb-clock">{ist_str}</span>
    <span class="tb-dot"></span>
    <span style="font-size:0.67rem;color:#363636;">Online</span>
  </div>
</div>
<div class="top-gap"></div>
""", unsafe_allow_html=True)

# ── Welcome screen ─────────────────────────────────
if not st.session_state.messages:
    st.markdown("""
    <div class="wc">
      <div class="rd-logo-big"><span class="rl-big-t">RD</span><span class="rl-big-s">AI</span></div>
      <div class="wc-title">How can I help?</div>
      <div class="wc-sub">Live web search · Image vision · PDF/DOCX/Excel processing · Code · Math</div>
      <div class="flow-box">
        <div class="flow-step"><b>Query</b>your ask</div>
        <span class="flow-arr">&rarr;</span>
        <div class="flow-step"><b>DDGS</b>web+news</div>
        <span class="flow-arr">&rarr;</span>
        <div class="flow-step"><b>Wiki</b>facts</div>
        <span class="flow-arr">&rarr;</span>
        <div class="flow-step"><b>Vision</b>images</div>
        <span class="flow-arr">&rarr;</span>
        <div class="flow-step"><b>Groq</b>answer</div>
      </div>
    </div>
    """, unsafe_allow_html=True)

    cards = [
        ("search",   "Live facts",     "Current leaders, news, prices",       "Who is the current Prime Minister of India?"),
        ("code",     "Write code",     "Python, JS, SQL, React, any language", "Write a Python FastAPI server with JWT auth"),
        ("image",    "Analyze image",  "Upload any image — full AI analysis",  "Describe this image in detail"),
        ("file_text","Read document",  "PDF, DOCX, Excel — extract & summarize","Summarize the uploaded PDF and list key points"),
        ("math",     "Solve math",     "Equations, calculus, stats, proofs",   "Solve: integral of x squared times e to the x"),
        ("globe",    "World news",     "Real-time global headlines",           "What major news happened in India today?"),
    ]
    cols = st.columns(3)
    for i,(icon_name,title,desc,prompt) in enumerate(cards):
        with cols[i%3]:
            svg = ico_html(icon_name, size=20, color="#10a37f")
            st.markdown(
                f'<div class="sug"><span class="sug-ico">{svg}</span>'
                f'<div class="sug-t">{title}</div>'
                f'<div class="sug-d">{desc}</div></div>',
                unsafe_allow_html=True
            )
            if st.button(f"Try: {title}", key=f"sug_{i}", use_container_width=True):
                st.session_state.trigger=prompt; st.rerun()

    st.markdown("""
    <div class="feat-row">
      <span class="feat-pill">groq llama-3.3-70b</span><span class="feat-pill">llama-4 vision</span>
      <span class="feat-pill">ddgs web+news</span><span class="feat-pill">wikipedia</span>
      <span class="feat-pill">pdf · docx · xlsx · csv</span>
      <span class="feat-pill">free voice</span><span class="feat-pill">auto memory</span><span class="feat-pill">6 modes</span>
    </div>""", unsafe_allow_html=True)

# ── Chat history display ───────────────────────────
for msg in st.session_state.messages:
    with st.chat_message(msg["role"], avatar=USER_AVATAR if msg["role"] == "user" else AI_AVATAR):
        if msg["role"]=="assistant":
            st.markdown(render_badge(msg.get("intent","chat")), unsafe_allow_html=True)
        st.markdown(msg["content"])
        if msg.get("img_b64"):
            st.image(f"data:{msg.get('img_type','image/png')};base64,{msg['img_b64']}",
                     width=280, caption=msg.get("img_name",""))

# ── Publish sessions to JS + render input bar ──────
_publish_sessions_to_js()
st.components.v1.html(INPUT_HTML, height=160, scrolling=False)

# ── Hidden Streamlit chat input ──────────────────
user_text_raw = st.chat_input("Ask anything...")

if st.session_state.trigger and not user_text_raw:
    user_text_raw = st.session_state.trigger
    st.session_state.trigger = ""

if not user_text_raw:
    st.stop()

# ── Handle control signals ─────────────────────────
if user_text_raw == "__RD_NEW_CHAT__":
    _reset_chat()
    st.rerun()

if user_text_raw.startswith("__RD_LOAD_SESSION__"):
    sid_to_load = user_text_raw[len("__RD_LOAD_SESSION__"):]
    _load_session(sid_to_load)
    st.rerun()

if user_text_raw.startswith("__RD_DELETE_SESSION__"):
    sid_to_del = user_text_raw[len("__RD_DELETE_SESSION__"):]
    db_delete_session(sid_to_del)
    # If we just deleted the current session, reset
    if sid_to_del == st.session_state.sid:
        _reset_chat()
    st.rerun()

# ── Parse inline file payload ──────────────────────
inline_files = []
user_text = user_text_raw

if user_text_raw.startswith("__RD_FILES__"):
    try:
        marker = "__RD_TEXT__"
        files_part = user_text_raw[len("__RD_FILES__"):user_text_raw.index(marker)]
        text_part  = user_text_raw[user_text_raw.index(marker)+len(marker):]
        inline_files = json.loads(files_part)
        user_text = text_part
    except Exception:
        user_text = user_text_raw

# ── Process files ──────────────────────────────────
file_ctx = ""
active_img_b64  = None
active_img_type = None
active_img_name = None

def _process_file_bytes(raw_bytes, name, mime_type):
    global active_img_b64, active_img_type, active_img_name
    ext = name.lower().rsplit(".", 1)[-1]
    parts = []
    if mime_type.startswith("image/"):
        b64 = base64.standard_b64encode(raw_bytes).decode("utf-8")
        active_img_b64  = b64
        active_img_type = mime_type
        active_img_name = name
        parts.append(f"[Image uploaded: {name}]")
        st.image(f"data:{mime_type};base64,{b64}", width=280, caption=name)
    elif ext == "pdf":
        class _FakeFile:
            def __init__(self, b, n): self._b=b; self.name=n
            def read(self): return self._b
        parts.append(read_pdf(_FakeFile(raw_bytes, name)))
    elif ext == "docx":
        class _FakeFile:
            def __init__(self, b, n): self._b=b; self.name=n
            def read(self): return self._b
        parts.append(read_docx(_FakeFile(raw_bytes, name)))
    elif ext in ("xlsx","xls"):
        class _FakeFile:
            def __init__(self, b, n): self._b=b; self.name=n
            def read(self): return self._b
        content, df = read_xlsx(_FakeFile(raw_bytes, name))
        parts.append(content)
        if df is not None:
            st.session_state.df = df
            st.session_state.df_name = name
    elif ext == "csv":
        summary, df = read_csv(io.BytesIO(raw_bytes))
        summary = f"CSV: {name}\n{summary}" if isinstance(summary, str) else f"CSV: {name}"
        parts.append(summary)
        if df is not None:
            st.session_state.df = df
            st.session_state.df_name = name
    else:
        try:
            parts.append(f"[File: {name}]\n{raw_bytes.decode('utf-8')[:6000]}")
        except Exception:
            parts.append(f"[File: {name}]\n{raw_bytes.decode('latin-1')[:6000]}")
    return parts

collected_parts = []

if inline_files:
    for f in inline_files:
        try:
            raw = base64.b64decode(f["b64"])
            parts = _process_file_bytes(raw, f["name"], f.get("type","application/octet-stream"))
            collected_parts.extend(parts)
        except Exception as ex:
            collected_parts.append(f"[Error reading {f.get('name','?')}: {ex}]")

if sidebar_uploads:
    for uf in sidebar_uploads:
        raw = uf.read()
        parts = _process_file_bytes(raw, uf.name, uf.type or "application/octet-stream")
        collected_parts.extend(parts)

file_ctx = "\n\n".join(collected_parts)

all_file_names = [f["name"] for f in inline_files] + ([u.name for u in sidebar_uploads] if sidebar_uploads else [])
if all_file_names:
    names_str = "  ·  ".join(all_file_names)
    st.markdown(
        f'<div style="font-size:0.72rem;color:#333;display:flex;align-items:center;gap:6px;margin:4px 0;">'
        f'{ico_html("paperclip",12,"#333")} {names_str}</div>',
        unsafe_allow_html=True
    )

# ── Build full message + detect intent ────────────
now_dt = now_ist()
intent = detect_intent(user_text)
auto_memory(user_text, st.session_state.memories)

if active_img_b64:
    intent = "img"

full_msg = user_text
if file_ctx and not active_img_b64:
    full_msg += f"\n\n[Attached File Context]\n{file_ctx}"

user_meta = {
    "role":"user","content":full_msg,"ts":now_dt.isoformat()[:16],
    "img_b64": active_img_b64,
    "img_type": active_img_type,
    "img_name": active_img_name,
}
st.session_state.messages.append(user_meta)
db_save(st.session_state.sid, "user", full_msg, intent, preview=user_text[:80])

with st.chat_message("user", avatar=USER_AVATAR):
    st.markdown(user_text)
    if active_img_b64:
        st.image(f"data:{active_img_type};base64,{active_img_b64}", width=260, caption=active_img_name)
    elif all_file_names:
        for fname in all_file_names:
            st.markdown(
                f'<div style="font-size:0.72rem;color:#333;display:flex;align-items:center;gap:5px;">'
                f'{ico_html("paperclip",11,"#333")} {fname}</div>',
                unsafe_allow_html=True
            )

# ── RAG pipeline ───────────────────────────────────
rag_ctx = ""
sources = []
conf    = 0
mlog    = {}
do_search = web_on and (intent=="web" or needs_live_data(user_text))

# Build import chips HTML for the RAG panel
def _make_import_chips_html():
    if not all_file_names:
        return ""
    def file_chip_svg(name):
        ext = (name.rsplit(".",1)[-1] if "." in name else "").lower()
        if ext in ("png","jpg","jpeg","webp","gif","bmp"):
            return f'<svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="#d070d0" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="2"/><circle cx="8.5" cy="8.5" r="1.5"/><polyline points="21 15 16 10 5 21"/></svg>'
        if ext == "pdf":
            return f'<svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="#e0923a" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/></svg>'
        if ext in ("xlsx","csv","xls"):
            return f'<svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="#3aba78" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="1"/></svg>'
        return f'<svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="#888" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/></svg>'
    chips = ""
    for name in all_file_names:
        chips += (f'<div class="rag-import-chip">'
                  f'{file_chip_svg(name)}'
                  f'<span style="max-width:140px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">{name}</span>'
                  f'</div>')
    return f'<div class="rag-imports"><span style="font-size:0.58rem;font-weight:700;letter-spacing:2px;text-transform:uppercase;color:#10a37f;margin-right:6px;font-family:\'JetBrains Mono\',monospace;flex-shrink:0;">Imported</span>{chips}</div>'

import_chips_html = _make_import_chips_html()

if do_search:
    with st.chat_message("assistant", avatar=AI_AVATAR):
        sp = st.empty()
        sp.markdown(f"""
        <div class="rag-panel">
          <div class="rag-title">RAG Pipeline — Searching live sources</div>
          {import_chips_html}
          <div class="rag-row"><div class="rag-num active">1</div><span class="rag-lbl active">DDGS web search running...</span></div>
          <div class="rag-row"><div class="rag-num">2</div><span class="rag-lbl">DDGS news search</span></div>
          <div class="rag-row"><div class="rag-num">3</div><span class="rag-lbl">Wikipedia REST API</span></div>
          <div class="rag-row"><div class="rag-num">4</div><span class="rag-lbl">DDG Instant Answer</span></div>
          <div class="rag-row"><div class="rag-num">5</div><span class="rag-lbl">Build context + send to Groq</span></div>
        </div>""", unsafe_allow_html=True)

        sources, conf, mlog = retrieve(user_text)
        st.session_state.search_count += 1

        def badge(n): return "ok" if n>0 else "err"

        if sources:
            rag_ctx = build_rag_context(sources, user_text)
            sp.markdown(f"""
            <div class="rag-panel">
              <div class="rag-title">RAG Pipeline — Complete ({len(sources)} sources found)</div>
              {import_chips_html}
              <div class="rag-row"><div class="rag-num done">1</div><span class="rag-lbl done">DDGS Web — {mlog.get('ddgs_web',0)} results</span><span class="rag-badge {badge(mlog.get('ddgs_web',0))}">{mlog.get('ddgs_web',0)} hits</span></div>
              <div class="rag-row"><div class="rag-num done">2</div><span class="rag-lbl done">DDGS News — {mlog.get('ddgs_news',0)} results</span><span class="rag-badge {badge(mlog.get('ddgs_news',0))}">{mlog.get('ddgs_news',0)} hits</span></div>
              <div class="rag-row"><div class="rag-num done">3</div><span class="rag-lbl done">Wikipedia — {mlog.get('wiki',0)} results</span><span class="rag-badge {badge(mlog.get('wiki',0))}">{mlog.get('wiki',0)} hits</span></div>
              <div class="rag-row"><div class="rag-num done">4</div><span class="rag-lbl done">DDG Instant — {mlog.get('ddg_instant',0)} results</span><span class="rag-badge {badge(mlog.get('ddg_instant',0))}">{mlog.get('ddg_instant',0)} hits</span></div>
              <div class="rag-row"><div class="rag-num active">5</div><span class="rag-lbl active">Groq generating answer from live data...</span></div>
              <div class="conf-row">
                <span class="conf-lbl">Source confidence</span>
                <div class="conf-track"><div class="conf-fill" style="width:{conf}%;"></div></div>
                <span class="conf-pct">{conf}%</span>
              </div>
            </div>""", unsafe_allow_html=True)
        else:
            sp.markdown(f"""
            <div class="no-result-banner">
              <b>Live search returned 0 results.</b><br>
              Web: {mlog.get('ddgs_web',0)} · News: {mlog.get('ddgs_news',0)} · Wiki: {mlog.get('wiki',0)} · Instant: {mlog.get('ddg_instant',0)}<br>
              Groq will answer from training knowledge and label it as potentially outdated.
            </div>""", unsafe_allow_html=True)

# ── Build final message list for Groq ─────────────
system_prompt = make_system(st.session_state.mode, st.session_state.memories, rag_ctx, st.session_state.custom_persona)

final_messages = []
for i, m in enumerate(st.session_state.messages):
    if m["role"] == "system": continue
    if i == len(st.session_state.messages)-1 and rag_ctx and m["role"] == "user":
        final_messages.append({"role":"user","content":m["content"]+f"\n\n{rag_ctx}"})
    else:
        final_messages.append({"role":m["role"],"content":m["content"]})

max_tok = MAX_TOKENS.get(st.session_state.mode, 1200)

# ── Generate answer ────────────────────────────────
with st.chat_message("assistant", avatar=AI_AVATAR):
    st.markdown(render_badge(intent), unsafe_allow_html=True)

    # Show imported files in the answer panel too (if files, non-search path)
    if all_file_names and not do_search and import_chips_html:
        st.markdown(f"""
        <div class="rag-panel" style="margin-bottom:10px;">
          <div class="rag-title">Processing Imports</div>
          {import_chips_html}
          <div class="rag-row"><div class="rag-num active">→</div><span class="rag-lbl active">Sending to Groq for analysis...</span></div>
        </div>""", unsafe_allow_html=True)

    ph = st.empty()
    ph.markdown(ALIEN_ORB_HTML, unsafe_allow_html=True)

    try:
        if intent == "img" and active_img_b64:
            answer, tok = ask_rd_vision(active_img_b64, active_img_type, user_text, system_prompt, max_tok)
        else:
            answer, tok = ask_rd_text(final_messages, system_prompt, max_tok)
        st.session_state.tokens += tok

    except Exception:
        ph.empty()
        err = traceback.format_exc()
        if "401" in err or "authentication" in err.lower():
            st.markdown(
                f'<div class="no-result-banner">{ico_html("warning",13,"#a04040")} &nbsp;Invalid GROQ_API_KEY.</div>',
                unsafe_allow_html=True
            )
        elif "429" in err or "rate" in err.lower():
            st.markdown(
                f'<div style="background:#1a1200;border:1px solid #3a2800;border-radius:10px;padding:10px 14px;font-size:0.8rem;color:#a07030;">'
                f'{ico_html("warning",13,"#a07030")} &nbsp;Rate limit — wait and retry.</div>',
                unsafe_allow_html=True
            )
        else:
            st.error("API error:"); st.code(err)
        st.stop()

    ph.empty()
    st.markdown(answer)

    if sources:
        html='<div class="src-wrap"><div class="src-hdr">Retrieved Sources</div>'
        for i,r in enumerate(sources[:6],1):
            t=(r.get("title","") or "")[:80]; u=r.get("url",""); s=r.get("source","Web"); d=r.get("date","")
            if t or u:
                html+=(f'<div class="src-card"><span class="sc-n">{i}</span>'
                       f'<div style="flex:1;overflow:hidden;"><span class="sc-t">{t}</span>'
                       f'<span class="sc-u">{s}{" · "+d if d else ""} — {u}</span></div></div>')
        html+=(f'<div class="conf-row" style="margin-top:10px;"><span class="conf-lbl">Answer confidence</span>'
               f'<div class="conf-track"><div class="conf-fill" style="width:{conf}%;"></div></div>'
               f'<span class="conf-pct">{conf}%</span></div></div>')
        st.markdown(html, unsafe_allow_html=True)

    if read_aloud:
        st.components.v1.html(browser_tts(answer, tts_rate, tts_pitch), height=0)

    b1,b2,b3,b4,_ = st.columns([1,1,1,1,2])
    idx = len(st.session_state.messages)
    with b1:
        if st.button("Good", key=f"lk{idx}"): st.toast("Thanks!", icon=None)
    with b2:
        if st.button("Bad",  key=f"dk{idx}"): st.toast("Will improve!", icon=None)
    with b3:
        if st.button("Retry",key=f"re{idx}"):
            st.session_state.messages.pop(); st.rerun()
    with b4:
        st.download_button("Save", data=answer, file_name=f"rd_{now_dt.strftime('%H%M%S')}.txt", mime="text/plain", key=f"dl{idx}")

    model_used = VISION_MODEL if (intent=="img" and active_img_b64) else TEXT_MODEL
    st.caption(f"{tok:,} tokens · {len(sources)} sources · {now_dt.strftime('%H:%M IST')} · {model_used}")

# ── Save assistant reply ───────────────────────────
st.session_state.messages.append({
    "role":"assistant","content":answer,"intent":intent,"ts":now_dt.isoformat()[:16]
})
db_save(st.session_state.sid, "assistant", answer, intent)

# ── Clear pending ──────────────────────────────────
st.session_state.pending_img_b64  = None
st.session_state.pending_img_type = None
st.session_state.pending_img_name = None
st.session_state.pending_files_ctx   = ""
st.session_state.pending_files_meta  = []

# ── Data Explorer ──────────────────────────────────
if st.session_state.df is not None:
    with st.expander(f"Data Explorer — {st.session_state.df_name}", expanded=False):
        df = st.session_state.df
        c1,c2,c3,c4 = st.columns(4)
        c1.metric("Rows",    f"{len(df):,}")
        c2.metric("Columns", len(df.columns))
        c3.metric("Nulls",   int(df.isnull().sum().sum()))
        c4.metric("Size",    f"{df.memory_usage(deep=True).sum()//1024}KB")
        t1,t2,t3,t4 = st.tabs(["Preview","Chart","Filter","Ask AI"])
        with t1:
            st.dataframe(df.head(30), use_container_width=True)
        with t2:
            nums = df.select_dtypes(include="number").columns.tolist()
            if nums:
                col  = st.selectbox("Column", nums, key="cc")
                ctyp = st.radio("Chart", ["Bar","Line","Area"], horizontal=True, key="ct")
                {"Bar":st.bar_chart,"Line":st.line_chart,"Area":st.area_chart}[ctyp](df[col].dropna().head(60))
            else:
                st.caption("No numeric columns.")
        with t3:
            cf    = st.selectbox("Filter by", df.columns.tolist(), key="fc")
            picks = st.multiselect("Values", df[cf].dropna().unique()[:100].tolist(), key="fp")
            if picks:
                fdf = df[df[cf].isin(picks)]
                st.dataframe(fdf, use_container_width=True)
                st.download_button("Download filtered CSV", data=fdf.to_csv(index=False), file_name="filtered.csv", mime="text/csv")
        with t4:
            q = st.text_input("Ask about your data", placeholder="e.g. What is the average sales by region?", key="dq")
            if q and st.button("Analyze", key="da"):
                with st.spinner("Analyzing..."):
                    ctx=(f"Dataset: {st.session_state.df_name}\nColumns: {', '.join(df.columns)}\n"
                         f"Shape: {df.shape}\nStats:\n{df.describe().to_string()}\nSample:\n{df.head(5).to_string()}")
                    sys_p="You are a data analyst. Answer clearly with markdown. Cite column names."
                    msgs=[{"role":"user","content":f"Data:\n{ctx}\n\nQuestion: {q}"}]
                    try:
                        ans,_=ask_rd_text(msgs, sys_p, max_tokens=1200); st.markdown(ans)
                    except Exception as e: st.error(f"Failed: {e}")
