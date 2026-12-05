"""PROTECTOR вЂ” СЃС‚СѓРґРёСЏ СЂРµСЃС‚Р°РІСЂР°С†РёРё РґРёСЃРєРѕРІ Рё Р±РµСЂРµР¶РЅРѕРіРѕ С€РёРЅРѕРјРѕРЅС‚Р°Р¶Р°.

Streamlit-РїР°РЅРµР»СЊ РїСЂРёС‘РјС‰РёРєР°: AI-РєРѕРЅСЃСѓР»СЊС‚Р°РЅС‚, РєР°СЃСЃР° СЃ СЂР°СЃС‡С‘С‚РѕРј Р—Рџ,
Р¶СѓСЂРЅР°Р» РѕРїРµСЂР°С†РёР№ Рё СЃРёРЅС…СЂРѕРЅРёР·Р°С†РёСЏ РІРµРґРѕРјРѕСЃС‚Рё СЃ Excel РЅР° РЇРЅРґРµРєСЃ Р”РёСЃРєРµ.
"""
from __future__ import annotations

import json
import os
from datetime import date, datetime, timedelta
from typing import Any

import pandas as pd
import streamlit as st

from ai_consultant import AIConsultant, PriceBook
from bot_worker import BotWorker, send_test_notification
from config_manager import DEFAULT_CONFIG_PATH, DEFAULT_DB_PATH, ConfigManager
from database import (
    PAYMENT_METHODS,
    WORK_TYPES,
    Database,
    month_start_iso,
    salary_preview,
)
from excel_sync import ExcelFileLockedError, ExcelSync, ExcelSyncError
from updater import Updater

st.set_page_config(
    page_title="PROTECTOR вЂ” СЃС‚СѓРґРёСЏ РґРёСЃРєРѕРІ",
    page_icon="рџ›ћ",
    layout="wide",
    initial_sidebar_state="expanded",
)

CUSTOM_CSS = """
<style>
:root {
  --copper: #C9A66B;
  --copper-soft: rgba(201, 166, 107, .16);
  --ink: #0E1014;
  --panel: #161A20;
  --line: rgba(201, 166, 107, .22);
  --muted: #9A958B;
}
.stApp { background:
    radial-gradient(1200px 520px at 12% -10%, rgba(201,166,107,.10), transparent 60%),
    radial-gradient(900px 420px at 100% 0%, rgba(90,120,150,.10), transparent 55%),
    #0E1014; }
.block-container { padding-top: 1.6rem; padding-bottom: 4rem; max-width: 1500px; }
h1, h2, h3, h4 { letter-spacing: -0.02em; }
h1 { font-weight: 800; }
h2 { font-weight: 700; }
p, li, label, span { font-size: 0.98rem; }
.brand-bar {
  display: flex; align-items: center; justify-content: space-between;
  gap: 18px; flex-wrap: wrap;
  border: 1px solid var(--line); border-radius: 22px;
  padding: 22px 26px; margin-bottom: 18px;
  background: linear-gradient(120deg, rgba(22,26,32,.96), rgba(14,16,20,.86));
  box-shadow: 0 26px 60px -34px rgba(0,0,0,.95);
}
.brand-mark {
  font-size: 2.05rem; font-weight: 900; letter-spacing: .22em; line-height: 1;
  color: #F4EFE4;
}
.brand-mark span { color: var(--copper); }
.brand-sub { color: var(--muted); font-size: .9rem; margin-top: 8px; letter-spacing: .01em; }
.brand-meta { display: flex; gap: 22px; flex-wrap: wrap; }
.brand-meta div { color: #D8D2C6; font-size: .86rem; line-height: 1.5; }
.brand-meta b { display: block; color: var(--copper); font-size: .74rem;
  text-transform: uppercase; letter-spacing: .14em; margin-bottom: 3px; font-weight: 700; }
.chip {
  display: inline-flex; align-items: center; gap: 8px;
  border: 1px solid var(--line); border-radius: 999px;
  padding: 6px 14px; font-size: .8rem; color: #E7E1D4;
  background: var(--copper-soft);
}
.chip.warn { border-color: rgba(220,140,80,.45); background: rgba(220,140,80,.12); }
.chip.ok { border-color: rgba(90,180,140,.40); background: rgba(90,180,140,.12); }
.section-note { color: var(--muted); font-size: .92rem; margin: -6px 0 14px; }
[data-testid="stMetric"] {
  background: linear-gradient(160deg, rgba(24,28,35,.95), rgba(16,19,24,.9));
  border: 1px solid var(--line); border-radius: 18px; padding: 16px 18px;
}
[data-testid="stMetricValue"] { color: #F6F1E6; font-weight: 800; }
[data-testid="stMetricLabel"] { color: var(--muted); text-transform: uppercase;
  letter-spacing: .1em; font-size: .72rem !important; }
div[data-testid="stForm"], div[data-testid="stVerticalBlockBorderWrapper"] {
  border-radius: 20px;
}
.stButton > button, .stDownloadButton > button, .stFormSubmitButton > button {
  border-radius: 12px; font-weight: 600; min-height: 44px;
  border: 1px solid var(--line);
}
.stButton > button[kind="primary"], .stFormSubmitButton > button[kind="primary"] {
  background: linear-gradient(120deg, #D8B67A, #B98F4E);
  color: #14161A; border: none;
}
.stButton > button[kind="primary"]:hover { filter: brightness(1.06); }
[data-testid="stTabs"] [data-baseweb="tab"] {
  font-weight: 600; padding: 12px 6px;
}
[data-testid="stTabs"] [aria-selected="true"] { color: var(--copper) !important; }
[data-testid="stChatMessage"] {
  background: rgba(22,26,32,.72); border: 1px solid rgba(255,255,255,.05);
  border-radius: 18px; padding: 12px 14px;
}
.stTextInput input, .stNumberInput input, .stTextArea textarea, .stDateInput input {
  min-height: 44px; font-size: 1rem;
}
[data-testid="stSidebar"] { background: #0B0D11; border-right: 1px solid rgba(201,166,107,.16); }
.side-item { color: #C8C2B6; font-size: .86rem; line-height: 1.7; }
.side-item b { color: #F0EADC; }
.stage-title { font-weight: 700; color: var(--copper); letter-spacing: .02em; }
.total-line { display:flex; justify-content:space-between; padding: 10px 0;
  border-top: 1px dashed rgba(201,166,107,.3); color:#EDE7DA; font-size: .95rem; }
</style>
"""

st.markdown(CUSTOM_CSS, unsafe_allow_html=True)


# --------------------------------------------------------------------------- core
@st.cache_resource(show_spinner=False)
def load_core(db_path: str, config_path: str) -> tuple[ConfigManager, Database]:
    config = ConfigManager(config_path)
    db = Database(db_path)
    config.ensure_runtime_dirs()
    return config, db


@st.cache_resource(show_spinner=False)
def load_services(db_path: str, config_path: str) -> tuple[AIConsultant, BotWorker]:
    config, db = load_core(db_path, config_path)
    consultant = AIConsultant(db, config)
    worker = BotWorker(db, config, consultant)
    return consultant, worker


CONFIG_PATH = os.environ.get("PROTECTOR_CONFIG") or str(DEFAULT_CONFIG_PATH)
DB_PATH = os.environ.get("PROTECTOR_DB") or str(DEFAULT_DB_PATH)
config, db = load_core(DB_PATH, CONFIG_PATH)
consultant, bot = load_services(DB_PATH, CONFIG_PATH)

if "sync_message" not in st.session_state:
    st.session_state.sync_message = None
if "test_message" not in st.session_state:
    st.session_state.test_message = ""


def make_sync() -> ExcelSync:
    return ExcelSync(
        db,
        config.excel_path,
        backup_dir=config.backup_dir,
        backup_keep=config.backup_keep,
    )


def run_sync(quiet: bool = False) -> bool:
    try:
        result = make_sync().sync_all()
        st.session_state.sync_message = ("ok", f"Excel РѕР±РЅРѕРІР»С‘РЅ: {result.path} В· СЃС‚СЂРѕРє: {result.rows}")
        return True
    except ExcelFileLockedError as exc:
        st.session_state.sync_message = ("warn", str(exc))
    except ExcelSyncError as exc:
        st.session_state.sync_message = ("warn", f"РЎРёРЅС…СЂРѕРЅРёР·Р°С†РёСЏ РЅРµ РІС‹РїРѕР»РЅРµРЅР°: {exc}")
    except Exception as exc:  # noqa: BLE001 вЂ” РїРѕРєР°Р·С‹РІР°РµРј РїСЂРёС‡РёРЅСѓ РїСЂРёС‘РјС‰РёРєСѓ
        st.session_state.sync_message = ("warn", f"РћС€РёР±РєР° СЃРёРЅС…СЂРѕРЅРёР·Р°С†РёРё: {type(exc).__name__}: {exc}")
    return False


def show_sync_message() -> None:
    payload = st.session_state.get("sync_message")
    if not payload:
        return
    kind, text = payload
    if kind == "ok":
        st.success(text, icon="рџџў")
    else:
        st.warning(text, icon="рџџ ")


def money_ru(value: float) -> str:
    return f"{value:,.0f}".replace(",", " ") + " в‚Ѕ"


def parse_day(value: Any) -> date:
    if isinstance(value, date):
        return value
    return date.fromisoformat(str(value))


# ------------------------------------------------------------------- stages
def stage_keys(prefix: str) -> list[str]:
    return [f"{prefix}_count"] + [
        f"{prefix}_{field}_{index}"
        for index in range(5)
        for field in ("work", "master", "amount", "manual", "manual_amt", "note")
    ]


def reset_stages(prefix: str) -> None:
    for key in stage_keys(prefix):
        st.session_state.pop(key, None)


def init_stages(prefix: str, defaults: list[dict[str, Any]] | None, masters: list[dict[str, Any]]) -> None:
    defaults = defaults or []
    ss = st.session_state
    if f"{prefix}_count" not in ss:
        ss[f"{prefix}_count"] = max(1, min(5, len(defaults) or 1))
    fallback_master = masters[0]["name"] if masters else ""
    for index in range(5):
        item = defaults[index] if index < len(defaults) else {}
        ss.setdefault(f"{prefix}_work_{index}", item.get("work_type") or WORK_TYPES[0])
        ss.setdefault(f"{prefix}_master_{index}", item.get("master_name") or fallback_master)
        ss.setdefault(f"{prefix}_amount_{index}", float(item.get("stage_amount") or 0))
        ss.setdefault(f"{prefix}_manual_{index}", bool(item.get("manual_override")))
        if item.get("manual_override"):
            ss.setdefault(f"{prefix}_manual_amt_{index}", float(item.get("amount") or 0))
        ss.setdefault(f"{prefix}_note_{index}", item.get("note") or "")


def render_stages(
    prefix: str,
    masters: list[dict[str, Any]],
    defaults: list[dict[str, Any]] | None = None,
) -> list[dict[str, Any]]:
    init_stages(prefix, defaults, masters)
    ss = st.session_state
    master_names = [item["name"] for item in masters]
    by_name = {item["name"]: item for item in masters}

    control = st.columns([1, 1.1, 3.4])
    count = control[0].number_input(
        "Р­С‚Р°РїРѕРІ СЂР°Р±РѕС‚",
        min_value=1,
        max_value=5,
        step=1,
        key=f"{prefix}_count",
        help="РћРґРёРЅ Р·Р°РєР°Р· РјРѕР¶РµС‚ РІРєР»СЋС‡Р°С‚СЊ РґРѕ РїСЏС‚Рё СЌС‚Р°РїРѕРІ СЂР°Р·РЅС‹Рј РјР°СЃС‚РµСЂР°Рј",
    )
    control[1].markdown(
        f"<div class='chip' style='margin-top:1.9rem'>Р­С‚Р°РїРѕРІ: {int(count)}</div>",
        unsafe_allow_html=True,
    )

    head = st.columns([1.1, 2.2, 2.2, 1.6, 1.5])
    head[0].markdown("<span class='stage-title'>Р­С‚Р°Рї</span>", unsafe_allow_html=True)
    head[1].markdown("<span class='stage-title'>Р’РёРґ СЂР°Р±РѕС‚С‹</span>", unsafe_allow_html=True)
    head[2].markdown("<span class='stage-title'>РњР°СЃС‚РµСЂ</span>", unsafe_allow_html=True)
    head[3].markdown("<span class='stage-title'>РЎСѓРјРјР° СЌС‚Р°РїР°, в‚Ѕ</span>", unsafe_allow_html=True)
    head[4].markdown("<span class='stage-title'>Р—Рџ РјР°СЃС‚РµСЂР°</span>", unsafe_allow_html=True)

    stages: list[dict[str, Any]] = []
    for index in range(int(count)):
        cols = st.columns([1.1, 2.2, 2.2, 1.6, 1.5])
        cols[0].markdown(f"**{index + 1}**")
        work_type = cols[1].selectbox(
            "Р’РёРґ СЂР°Р±РѕС‚С‹",
            WORK_TYPES,
            key=f"{prefix}_work_{index}",
            label_visibility="collapsed",
        )
        options = list(master_names)
        current_master = ss.get(f"{prefix}_master_{index}") or ""
        if current_master and current_master not in options:
            options.append(current_master)
        if not options:
            cols[2].warning("Р”РѕР±Р°РІСЊС‚Рµ РјР°СЃС‚РµСЂР° РІ СЃРїСЂР°РІРѕС‡РЅРёРєРµ")
            master_name = ""
        else:
            if current_master not in options:
                ss[f"{prefix}_master_{index}"] = options[0]
            master_name = cols[2].selectbox(
                "РњР°СЃС‚РµСЂ",
                options,
                key=f"{prefix}_master_{index}",
                label_visibility="collapsed",
            )
        stage_amount = cols[3].number_input(
            "РЎСѓРјРјР° СЌС‚Р°РїР°",
            min_value=0.0,
            step=100.0,
            format="%.2f",
            key=f"{prefix}_amount_{index}",
            label_visibility="collapsed",
        )
        master = by_name.get(master_name)
        salary_type = master["salary_type"] if master else "percent"
        salary_rate = float(master["salary_value"]) if master else 0.0
        auto_salary = salary_preview(salary_type, salary_rate, stage_amount)
        with cols[4]:
            manual = st.checkbox(
                "Р’СЂСѓС‡РЅСѓСЋ",
                key=f"{prefix}_manual_{index}",
                help="РџРѕРїСЂР°РІРёС‚СЊ СЃСѓРјРјСѓ Р—Рџ РјР°СЃС‚РµСЂСѓ РІСЂСѓС‡РЅСѓСЋ",
            )
            if manual:
                if f"{prefix}_manual_amt_{index}" not in ss:
                    ss[f"{prefix}_manual_amt_{index}"] = float(auto_salary)
                manual_amount = st.number_input(
                    "Р—Рџ",
                    min_value=0.0,
                    step=100.0,
                    format="%.2f",
                    key=f"{prefix}_manual_amt_{index}",
                    label_visibility="collapsed",
                )
                salary_amount = float(manual_amount)
            else:
                salary_amount = auto_salary
                st.markdown(f"**{money_ru(auto_salary)}**")
        note = ss.get(f"{prefix}_note_{index}", "")
        stages.append(
            {
                "work_type": work_type,
                "master_name": master_name,
                "master_id": int(master["id"]) if master else None,
                "stage_amount": float(stage_amount),
                "salary_type": salary_type,
                "salary_rate": salary_rate,
                "amount": float(salary_amount),
                "manual_override": bool(manual),
                "note": note,
            }
        )
    return stages


def stage_totals(stages: list[dict[str, Any]]) -> tuple[float, float]:
    return (
        sum(item["stage_amount"] for item in stages),
        sum(item["amount"] for item in stages),
    )


# -------------------------------------------------------------------- sidebar
stats = db.dashboard_stats()
with st.sidebar:
    st.markdown("### рџ›ћ PROTECTOR")
    st.caption("РЎС‚СѓРґРёСЏ СЂРµСЃС‚Р°РІСЂР°С†РёРё РґРёСЃРєРѕРІ Рё Р±РµСЂРµР¶РЅРѕРіРѕ С€РёРЅРѕРјРѕРЅС‚Р°Р¶Р°")
    if stats["sync_dirty"]:
        st.markdown("<span class='chip warn'>в—Џ Excel Р¶РґС‘С‚ СЃРёРЅС…СЂРѕРЅРёР·Р°С†РёРё</span>", unsafe_allow_html=True)
    else:
        st.markdown("<span class='chip ok'>в—Џ Excel СЃРёРЅС…СЂРѕРЅРёР·РёСЂРѕРІР°РЅ</span>", unsafe_allow_html=True)
    if stats["sync_at"]:
        st.caption(f"РџРѕСЃР»РµРґРЅСЏСЏ Р·Р°РїРёСЃСЊ: {datetime.fromisoformat(stats['sync_at']).strftime('%d.%m %H:%M')}")
    if st.button("рџ”„ РЎРёРЅС…СЂРѕРЅРёР·РёСЂРѕРІР°С‚СЊ Excel", width="stretch", type="primary"):
        run_sync()
        st.rerun()

    st.divider()
    st.metric("РџСЂРёС…РѕРґ СЃРµРіРѕРґРЅСЏ", money_ru(stats["today_income"]), f"{stats['today_operations']} РѕРїРµСЂР°С†РёР№")
    st.metric("РџСЂРёС…РѕРґ Р·Р° РјРµСЃСЏС†", money_ru(stats["month_income"]), f"Р—Рџ: {money_ru(stats['month_salary'])}")
    st.metric("РћСЃС‚Р°С‘С‚СЃСЏ СЃС‚СѓРґРёРё", money_ru(stats["month_margin"]))

    st.divider()
    st.markdown("**Р¤РѕРЅРѕРІС‹Р№ Р±РѕС‚**")
    bot_status = bot.status()
    st.markdown(
        f"<div class='side-item'>Telegram: <b>{bot_status['telegram']}</b><br>"
        f"РђРІРёС‚Рѕ: <b>{bot_status['avito']}</b><br>"
        f"Р’Рљ: <b>{bot_status['vk']}</b><br>"
        f"РћР±СЂР°Р±РѕС‚Р°РЅРѕ: <b>{bot_status['telegram_handled']}</b></div>",
        unsafe_allow_html=True,
    )
    if st.button("в–¶пёЏ Р—Р°РїСѓСЃС‚РёС‚СЊ Р±РѕС‚Р°", width="stretch"):
        started = bot.start()
        st.toast(f"РљР°РЅР°Р»С‹: {started}")
    if bot_status.get("telegram_error"):
        st.caption(f"вљ пёЏ {bot_status['telegram_error'][:120]}")

    st.divider()
    st.markdown(
        f"<div class='side-item'><b>РњСЏСЃРѕРєРѕРјР±РёРЅР°С‚СЃРєРёР№ РїСЂРѕРµР·Рґ, 14Рє1</b><br>"
        f"Р§РµР±РѕРєСЃР°СЂС‹ В· 8 (8352) 59-07-99<br>Р“Р°СЂР°РЅС‚РёСЏ 2 РіРѕРґР°</div>",
        unsafe_allow_html=True,
    )
    st.caption(f"Excel: {config.excel_path}")

# ---------------------------------------------------------------------- header
st.markdown(
    """
<div class="brand-bar">
  <div>
    <div class="brand-mark">PROTE<span>CTOR</span></div>
    <div class="brand-sub">РЎС‚СѓРґРёСЏ СЂРµСЃС‚Р°РІСЂР°С†РёРё РґРёСЃРєРѕРІ Рё Р±РµСЂРµР¶РЅРѕРіРѕ С€РёРЅРѕРјРѕРЅС‚Р°Р¶Р° В· Р§РµР±РѕРєСЃР°СЂС‹</div>
  </div>
  <div class="brand-meta">
    <div><b>РђРґСЂРµСЃ</b>РњСЏСЃРѕРєРѕРјР±РёРЅР°С‚СЃРєРёР№ РїСЂРѕРµР·Рґ, 14Рє1</div>
    <div><b>РўРµР»РµС„РѕРЅ</b>8 (8352) 59-07-99</div>
    <div><b>Р“Р°СЂР°РЅС‚РёСЏ</b>2 РіРѕРґР° РЅР° СЂР°Р±РѕС‚С‹</div>
  </div>
</div>
""",
    unsafe_allow_html=True,
)

tab_chat, tab_cash, tab_journal, tab_settings = st.tabs(
    [
        "рџ’¬ AI-РљРѕРЅСЃСѓР»СЊС‚Р°РЅС‚ РєР»РёРµРЅС‚РѕРІ (РўРµСЃС‚ Рё Р§Р°С‚С‹)",
        "рџ’° РљР°СЃСЃР°: РџСЂРёС…РѕРґ Рё СЂР°СЃС‡С‘С‚ Р—Рџ",
        "рџ“Љ Р–СѓСЂРЅР°Р» РѕРїРµСЂР°С†РёР№ Рё Р—Рџ РјР°СЃС‚РµСЂРѕРІ",
        "вљ™пёЏ РЎРїСЂР°РІРѕС‡РЅРёРєРё, РџСЂР°Р№СЃ Рё РћР±РЅРѕРІР»РµРЅРёРµ",
    ]
)

masters_all = db.list_masters()
masters_active = [item for item in masters_all if item["active"]] or masters_all
price_book = PriceBook(db)

# ==========================================================================
# 1. AI-РљРћРќРЎРЈР›Р¬РўРђРќРў
# ==========================================================================
with tab_chat:
    left, right = st.columns([0.32, 0.68], gap="large")
    with left:
        st.subheader("Р”РёР°Р»РѕРіРё")
        if st.button("вћ• РќРѕРІС‹Р№ РґРёР°Р»РѕРі", width="stretch", type="primary"):
            st.session_state.chat_session = db.create_chat_session(channel="web")
            st.rerun()
        sessions = db.list_chat_sessions()
        if not sessions:
            st.caption("РџРѕРєР° РЅРµС‚ РґРёР°Р»РѕРіРѕРІ. РќР°РїРёС€РёС‚Рµ РїРµСЂРІРѕРµ СЃРѕРѕР±С‰РµРЅРёРµ вЂ” РєР»РёРµРЅС‚ РїРѕСЏРІРёС‚СЃСЏ РІ СЃРїРёСЃРєРµ.")
        for session in sessions:
            label = f"{session['title'][:34]} В· {session['messages']}"
            active = st.session_state.get("chat_session") == session["id"]
            if st.button(
                ("в—Џ " if active else "") + label,
                key=f"sess_{session['id']}",
                width="stretch",
            ):
                st.session_state.chat_session = session["id"]
                st.rerun()
            st.caption(f"{session['channel']} В· {session['updated_at'][:16].replace('T', ' ')}")

        st.divider()
        st.markdown("**Р‘С‹СЃС‚СЂС‹Рµ РІРѕРїСЂРѕСЃС‹ РґР»СЏ С‚РµСЃС‚Р°**")
        samples = [
            "РЎРєРѕР»СЊРєРѕ СЃС‚РѕРёС‚ РїРѕРєСЂР°СЃРєР° R19 РІ РѕСЂРёРіРёРЅР°Р»?",
            "Р•СЃС‚СЊ Р·Р°РґРёСЂС‹ РЅР° R17, С‡С‚Рѕ РїРѕСЃРѕРІРµС‚СѓРµС‚Рµ?",
            "РќСѓР¶РµРЅ С€РёРЅРѕРјРѕРЅС‚Р°Р¶ РЅР° РєСЂРѕСЃСЃРѕРІРµСЂ R18",
        ]
        for sample in samples:
            if st.button(sample, key=f"sample_{abs(hash(sample))}", width="stretch"):
                st.session_state.test_message = sample
                st.rerun()
        st.caption(
            f"Р РµР¶РёРј: {'рџџў live В· ' + str(config.get('ai.active_provider')) if consultant.is_live else 'рџџЎ РґРµРјРѕ (РєР»СЋС‡ AI РЅРµ Р·Р°РґР°РЅ)'}"
        )

    with right:
        st.subheader("РџРµСЂРµРїРёСЃРєР° СЃ РєР»РёРµРЅС‚РѕРј")
        st.markdown(
            "<div class='section-note'>РљРѕРЅСЃСѓР»СЊС‚Р°РЅС‚ Р·РЅР°РµС‚ Р°РєС‚СѓР°Р»СЊРЅС‹Р№ РїСЂР°Р№СЃ РёР· Р±Р°Р·С‹, "
            "СѓС‚РѕС‡РЅСЏРµС‚ СЂР°РґРёСѓСЃ Рё СЃРѕСЃС‚РѕСЏРЅРёРµ РґРёСЃРєРѕРІ, СЃРѕС…СЂР°РЅСЏРµС‚ Р·Р°СЏРІРєСѓ Рё РѕС‚РїСЂР°РІР»СЏРµС‚ РµС‘ РІ Telegram.</div>",
            unsafe_allow_html=True,
        )
        if not st.session_state.get("chat_session"):
            st.session_state.chat_session = db.create_chat_session(channel="web")
        session_id = st.session_state.chat_session
        messages = db.get_chat_messages(session_id)
        chat_box = st.container(height=460, border=True)
        with chat_box:
            if not messages:
                st.chat_message("assistant").markdown(
                    "Р—РґСЂР°РІСЃС‚РІСѓР№С‚Рµ! Р­С‚Рѕ PROTECTOR вЂ” РІРµСЂРЅС‘Рј РґРёСЃРєР°Рј Р·Р°РІРѕРґСЃРєРѕР№ РІРёРґ. "
                    "РџРѕРґСЃРєР°Р¶РёС‚Рµ СЂР°РґРёСѓСЃ Рё С‡С‚Рѕ РЅСѓР¶РЅРѕ СЃРґРµР»Р°С‚СЊ: РїРѕРєСЂР°СЃРєР°, РїСЂРѕС‚РѕС‡РєР°, РїСЂР°РІРєР° РёР»Рё С€РёРЅРѕРјРѕРЅС‚Р°Р¶?"
                )
            for message in messages:
                with st.chat_message(message["role"]):
                    st.markdown(message["content"])
        prompt = st.chat_input("РЎРѕРѕР±С‰РµРЅРёРµ РєР»РёРµРЅС‚Р°вЂ¦")
        if st.session_state.test_message:
            prompt = st.session_state.test_message
            st.session_state.test_message = ""
        if prompt:
            db.add_chat_message(session_id, "user", prompt)
            history = db.chat_history_for_ai(session_id, limit=16)
            if history and history[-1]["content"] == prompt:
                history = history[:-1]
            with st.spinner("РџСЂРёС‘РјС‰РёРє РїРµС‡Р°С‚Р°РµС‚вЂ¦"):
                reply = consultant.answer(history, prompt)
            db.add_chat_message(session_id, "assistant", reply.text)
            if reply.booking:
                booking_id = db.add_booking(
                    session_id=session_id,
                    name=str(reply.booking.get("name") or ""),
                    phone=str(reply.booking.get("phone") or ""),
                    car=str(reply.booking.get("car") or ""),
                    radius=str(reply.booking.get("radius") or ""),
                    service=str(reply.booking.get("service") or ""),
                    preferred_date=str(reply.booking.get("preferred_date") or ""),
                    comment=str(reply.booking.get("comment") or ""),
                )
                ok, error = bot.notify(reply.booking, booking_id)
                st.session_state.last_booking = (booking_id, ok, error)
            if reply.error:
                st.session_state.last_ai_error = reply.error
            st.rerun()

        if st.session_state.get("last_booking"):
            booking_id, ok, error = st.session_state.last_booking
            if ok:
                st.success(f"Р—Р°СЏРІРєР° в„–{booking_id} СЃРѕС…СЂР°РЅРµРЅР° Рё РѕС‚РїСЂР°РІР»РµРЅР° РІ Telegram.", icon="вњ…")
            else:
                st.info(
                    f"Р—Р°СЏРІРєР° в„–{booking_id} СЃРѕС…СЂР°РЅРµРЅР° Р»РѕРєР°Р»СЊРЅРѕ. РЈРІРµРґРѕРјР»РµРЅРёРµ РЅРµ РѕС‚РїСЂР°РІР»РµРЅРѕ: {error}",
                    icon="рџ“ќ",
                )
        if st.session_state.get("last_ai_error"):
            st.caption(f"AI-С€Р»СЋР· РЅРµРґРѕСЃС‚СѓРїРµРЅ, РѕС‚РІРµС‚РёР» РІСЃС‚СЂРѕРµРЅРЅС‹Р№ СЃС†РµРЅР°СЂРёР№: {st.session_state.last_ai_error}")

        with st.expander("рџ§Є РџР°СЂР°РјРµС‚СЂС‹ AI-С€Р»СЋР·Р°"):
            st.write(
                {
                    "РџСЂРѕРІР°Р№РґРµСЂ": config.get("ai.active_provider"),
                    "Base URL": config.provider().get("base_url"),
                    "РњРѕРґРµР»СЊ": config.provider().get("model"),
                    "РўРµРјРїРµСЂР°С‚СѓСЂР°": config.get("ai.temperature"),
                    "РљР»СЋС‡ Р·Р°РґР°РЅ": consultant.is_live,
                }
            )
            st.caption("РљР»СЋС‡Рё Рё РјРѕРґРµР»Рё РјРµРЅСЏСЋС‚СЃСЏ РІРѕ РІРєР»Р°РґРєРµ В«вљ™пёЏ РЎРїСЂР°РІРѕС‡РЅРёРєРё, РџСЂР°Р№СЃ Рё РћР±РЅРѕРІР»РµРЅРёРµВ».")

        with st.expander("рџ†• РџРѕСЃР»РµРґРЅРёРµ Р·Р°СЏРІРєРё"):
            bookings = db.list_bookings(limit=8)
            if not bookings:
                st.caption("РџРѕРєР° РЅРµС‚ Р·Р°СЏРІРѕРє РёР· С‡Р°С‚Р°.")
            for item in bookings:
                status = "вњ… СѓРІРµРґРѕРјР»РµРЅРѕ" if item["notified"] else "рџ“ќ Р»РѕРєР°Р»СЊРЅРѕ"
                st.markdown(
                    f"**в„–{item['id']} В· {item['name'] or 'Р±РµР· РёРјРµРЅРё'}** В· {item['phone'] or 'вЂ”'}  \n"
                    f"{item['service']} {item['radius']} В· {item['created_at'][:16].replace('T', ' ')} В· {status}"
                )

# ==========================================================================
# 2. РљРђРЎРЎРђ
# ==========================================================================
with tab_cash:
    st.subheader("РџСЂРёС…РѕРґ РѕС‚ РєР»РёРµРЅС‚Р°")
    st.markdown(
        "<div class='section-note'>Р—Р°РїРѕР»РЅРёС‚Рµ РґР°РЅРЅС‹Рµ Р·Р°РєР°Р·Р°, СЂР°СЃРїСЂРµРґРµР»РёС‚Рµ СЂР°Р±РѕС‚С‹ РїРѕ РјР°СЃС‚РµСЂР°Рј вЂ” "
        "Р—Рџ РїРѕСЃС‡РёС‚Р°РµС‚СЃСЏ Р°РІС‚РѕРјР°С‚РёС‡РµСЃРєРё РїРѕ СЃС‚Р°РІРєРµ РёР· СЃРїСЂР°РІРѕС‡РЅРёРєР°. РЎСѓРјРјСѓ РјРѕР¶РЅРѕ РїРѕРїСЂР°РІРёС‚СЊ РІСЂСѓС‡РЅСѓСЋ.</div>",
        unsafe_allow_html=True,
    )
    cash_left, cash_right = st.columns([0.58, 0.42], gap="large")
    with cash_left:
        with st.container(border=True):
            row1 = st.columns([1, 1.2])
            cash_date = row1[0].date_input("Р”Р°С‚Р° РѕРїРµСЂР°С†РёРё", value=date.today(), key="cash_date")
            payment = row1[1].selectbox("РЎРїРѕСЃРѕР± РѕРїР»Р°С‚С‹", PAYMENT_METHODS, key="cash_payment")
            row2 = st.columns([1, 1])
            client = row2[0].text_input("РљР»РёРµРЅС‚", placeholder="РЎРµСЂРіРµР№", key="cash_client")
            car = row2[1].text_input("РђРІС‚РѕРјРѕР±РёР»СЊ", placeholder="Suzuki Vitara, R19", key="cash_car")
            order_description = st.text_input(
                "РћРїРёСЃР°РЅРёРµ Р·Р°РєР°Р·Р°",
                placeholder="Р”РёСЃРєРё R19, Р°РІСЃС‚СЂРёР№СЃРєРѕРµ СЃРµСЂРµР±СЂРѕ, СЂРµРјРѕРЅС‚ СЃРєРѕР»Р°",
                key="cash_order",
            )
            row3 = st.columns([1, 1.4])
            amount = row3[0].number_input(
                "РЎСѓРјРјР° РїСЂРёС…РѕРґР°, в‚Ѕ",
                min_value=0.0,
                step=500.0,
                format="%.2f",
                key="cash_amount",
            )
            comment = row3[1].text_input(
                "РљРѕРјРјРµРЅС‚Р°СЂРёР№ РїСЂРёС‘РјС‰РёРєР°", placeholder="РџСЂРµРґРѕРїР»Р°С‚Р° 50%", key="cash_comment"
            )

    with cash_right:
        with st.container(border=True):
            st.markdown("**Р Р°Р±РѕС‚С‹ РїРѕ РјР°СЃС‚РµСЂР°Рј**")
            st.caption(
                "РЎСѓРјРјР° СЌС‚Р°РїР° вЂ” Р±Р°Р·Р° РґР»СЏ РїСЂРѕС†РµРЅС‚Р°. РљРЅРѕРїРєРё РЅРёР¶Рµ Р±С‹СЃС‚СЂРѕ СЂР°Р·РЅРµСЃСѓС‚ "
                "РїСЂРёС…РѕРґ РїРѕ СЌС‚Р°РїР°Рј, РґР°Р»СЊС€Рµ РїРѕРїСЂР°РІСЊС‚Рµ РІСЂСѓС‡РЅСѓСЋ."
            )
            top = st.columns(2)
            if top[0].button("вљ–пёЏ РџРѕСЂРѕРІРЅСѓ", width="stretch"):
                share = round(float(amount) / max(1, int(st.session_state.get("cash_count", 1))), 2)
                for index in range(5):
                    st.session_state[f"cash_amount_{index}"] = share if index < int(
                        st.session_state.get("cash_count", 1)
                    ) else 0.0
                st.rerun()
            if top[1].button("рџЋЇ Р’СЃС‘ РЅР° 1-Р№ СЌС‚Р°Рї", width="stretch"):
                for index in range(5):
                    st.session_state[f"cash_amount_{index}"] = float(amount) if index == 0 else 0.0
                st.rerun()
            st.caption(
                "Р—Рџ СЃС‡РёС‚Р°РµС‚СЃСЏ РїРѕ СЃС‚Р°РІРєРµ РјР°СЃС‚РµСЂР° РёР· СЃРїСЂР°РІРѕС‡РЅРёРєР°: РїСЂРѕС†РµРЅС‚ РѕС‚ СЃСѓРјРјС‹ СЌС‚Р°РїР° "
                "РёР»Рё С„РёРєСЃРёСЂРѕРІР°РЅРЅР°СЏ СЃСѓРјРјР° Р·Р° СЌС‚Р°Рї."
            )

    st.markdown("##### Р Р°СЃРїСЂРµРґРµР»РµРЅРёРµ СЂР°Р±РѕС‚")
    stages = render_stages("cash", masters_active)
    stage_sum, salary_sum = stage_totals(stages)
    rest = float(amount) - salary_sum
    st.markdown(
        f"<div class='total-line'><span>РЎСѓРјРјР° РїСЂРёС…РѕРґР°</span><b>{money_ru(float(amount))}</b></div>"
        f"<div class='total-line'><span>Р Р°СЃРїСЂРµРґРµР»РµРЅРѕ РїРѕ СЌС‚Р°РїР°Рј</span><b>{money_ru(stage_sum)}</b></div>"
        f"<div class='total-line'><span>Р—Рџ РјР°СЃС‚РµСЂР°Рј</span><b>{money_ru(salary_sum)}</b></div>"
        f"<div class='total-line'><span>РћСЃС‚Р°С‘С‚СЃСЏ СЃС‚СѓРґРёРё</span><b>{money_ru(rest)}</b></div>",
        unsafe_allow_html=True,
    )
    if stage_sum > float(amount) + 0.01:
        st.info("РЎСѓРјРјР° СЌС‚Р°РїРѕРІ Р±РѕР»СЊС€Рµ РїСЂРёС…РѕРґР° вЂ” РїСЂРѕРІРµСЂСЊС‚Рµ СЂР°СЃРїСЂРµРґРµР»РµРЅРёРµ. РЎРѕС…СЂР°РЅРёС‚СЊ РІСЃС‘ СЂР°РІРЅРѕ РјРѕР¶РЅРѕ.")
    if stage_sum <= 0.01 and float(amount) > 0:
        st.warning("РЎСѓРјРјС‹ СЌС‚Р°РїРѕРІ СЂР°РІРЅС‹ РЅСѓР»СЋ: РїСЂРѕС†РµРЅС‚РЅР°СЏ Р—Рџ Р±СѓРґРµС‚ РЅСѓР»РµРІРѕР№. РќР°Р¶РјРёС‚Рµ В«Р’СЃС‘ РЅР° 1-Р№В».")

    action = st.columns([1.1, 1, 1.2])
    save_clicked = action[0].button(
        "вњ… РџСЂРѕРІРµСЃС‚Рё РїСЂРёС…РѕРґ Рё Р·Р°РїРёСЃР°С‚СЊ РІ С‚Р°Р±Р»РёС†Сѓ",
        type="primary",
        width="stretch",
    )
    sync_only = action[1].button("рџ”„ РўРѕР»СЊРєРѕ Excel", width="stretch")
    if action[2].button("рџ§№ РћС‡РёСЃС‚РёС‚СЊ С„РѕСЂРјСѓ", width="stretch"):
        for key in list(st.session_state.keys()):
            if key.startswith("cash_"):
                st.session_state.pop(key, None)
        st.rerun()

    if sync_only:
        if run_sync():
            st.rerun()
    if save_clicked:
        try:
            if not client.strip():
                raise ValueError("РЈРєР°Р¶РёС‚Рµ РєР»РёРµРЅС‚Р°")
            if float(amount) <= 0:
                raise ValueError("РЎСѓРјРјР° РїСЂРёС…РѕРґР° РґРѕР»Р¶РЅР° Р±С‹С‚СЊ Р±РѕР»СЊС€Рµ РЅСѓР»СЏ")
            for index, stage in enumerate(stages):
                if not stage["master_name"]:
                    raise ValueError(f"Р”Р»СЏ СЌС‚Р°РїР° {index + 1} РЅРµ РІС‹Р±СЂР°РЅ РјР°СЃС‚РµСЂ")
            operation = db.create_operation(
                date=cash_date,
                client=client,
                car=car,
                order_description=order_description,
                amount=float(amount),
                payment_method=payment,
                comment=comment,
                stages=stages,
            )
            st.session_state.last_operation = operation["operation_id"]
            synced = run_sync()
            for key in list(st.session_state.keys()):
                if key.startswith("cash_"):
                    st.session_state.pop(key, None)
            st.session_state.flash = (
                f"РћРїРµСЂР°С†РёСЏ {operation['operation_id']} РїСЂРѕРІРµРґРµРЅР°. "
                + ("Excel РѕР±РЅРѕРІР»С‘РЅ." if synced else "Excel РѕР±РЅРѕРІРёС‚СЃСЏ РїРѕСЃР»Рµ Р·Р°РєСЂС‹С‚РёСЏ С„Р°Р№Р»Р° РІ Excel.")
            )
            st.rerun()
        except (ValueError, KeyError) as exc:
            st.error(f"РќРµ СѓРґР°Р»РѕСЃСЊ СЃРѕС…СЂР°РЅРёС‚СЊ: {exc}")
        except Exception as exc:  # noqa: BLE001
            st.error(f"РћС€РёР±РєР° Р±Р°Р·С‹ РґР°РЅРЅС‹С…: {type(exc).__name__}: {exc}")

# ==========================================================================
# 3. Р–РЈР РќРђР›
# ==========================================================================
with tab_journal:
    st.subheader("Р–СѓСЂРЅР°Р» РѕРїРµСЂР°С†РёР№ Рё Р·Р°СЂРїР»Р°С‚")
    presets = {
        "РЎРµРіРѕРґРЅСЏ": (date.today(), date.today()),
        "7 РґРЅРµР№": (date.today() - timedelta(days=6), date.today()),
        "РўРµРєСѓС‰РёР№ РјРµСЃСЏС†": (date.fromisoformat(month_start_iso()), date.today()),
        "РџСЂРѕС€Р»С‹Р№ РјРµСЃСЏС†": (
            (date.today().replace(day=1) - timedelta(days=1)).replace(day=1),
            date.today().replace(day=1) - timedelta(days=1),
        ),
        "РЎРІРѕРё РґР°С‚С‹": None,
    }
    filter_row = st.columns([1.3, 1.2, 1.2, 1.8])
    preset = filter_row[0].selectbox("РџРµСЂРёРѕРґ", list(presets), index=2, key="journal_preset")
    if presets[preset] is None:
        start_date = filter_row[1].date_input(
            "РЎ", value=date.fromisoformat(month_start_iso()), key="journal_start"
        )
        end_date = filter_row[2].date_input("РџРѕ", value=date.today(), key="journal_end")
    else:
        start_date, end_date = presets[preset]
        filter_row[1].date_input("РЎ", value=start_date, key="journal_start_view", disabled=True)
        filter_row[2].date_input("РџРѕ", value=end_date, key="journal_end_view", disabled=True)
    search = filter_row[3].text_input(
        "РџРѕРёСЃРє РїРѕ РєР»РёРµРЅС‚Сѓ, Р°РІС‚Рѕ РёР»Рё РЅРѕРјРµСЂСѓ", placeholder="РЎРµСЂРіРµР№, Suzuki, OP-", key="journal_search"
    )

    summary = db.summary(start_date, end_date)
    metric_cols = st.columns(4)
    metric_cols[0].metric("РџСЂРёС…РѕРґ", money_ru(summary["income_total"]), f"{summary['operations']} РѕРїРµСЂР°С†РёР№")
    metric_cols[1].metric("РќР°С‡РёСЃР»РµРЅРѕ Р—Рџ", money_ru(summary["salary_total"]), f"{summary['salary_entries']} РЅР°С‡РёСЃР»РµРЅРёР№")
    metric_cols[2].metric("РњР°СЂР¶Р°", money_ru(summary["margin"]))
    metric_cols[3].metric("РЎСЂРµРґРЅРёР№ С‡РµРє", money_ru(summary["average_check"]))

    chart_cols = st.columns(2)
    with chart_cols[0]:
        st.markdown("**РџРѕ СЃРїРѕСЃРѕР±Р°Рј РѕРїР»Р°С‚С‹**")
        if summary["by_payment"]:
            payment_df = pd.DataFrame(
                [
                    {
                        "РЎРїРѕСЃРѕР±": item["payment_method"],
                        "РЎСѓРјРјР°": float(item["total"]),
                        "РћРїРµСЂР°С†РёР№": item["operations"],
                    }
                    for item in summary["by_payment"]
                ]
            )
            st.dataframe(
                payment_df,
                width="stretch",
                hide_index=True,
                column_config={"РЎСѓРјРјР°": st.column_config.NumberColumn(format="%d в‚Ѕ")},
            )
        else:
            st.caption("РќРµС‚ РїСЂРёС…РѕРґРѕРІ Р·Р° РїРµСЂРёРѕРґ.")
    with chart_cols[1]:
        st.markdown("**Р—Рџ РїРѕ РјР°СЃС‚РµСЂР°Рј**")
        if summary["by_master"]:
            master_df = pd.DataFrame(
                [
                    {"РњР°СЃС‚РµСЂ": item["master_name"], "Р—Рџ": float(item["total"]), "РќР°С‡РёСЃР»РµРЅРёР№": item["entries"]}
                    for item in summary["by_master"]
                ]
            )
            st.dataframe(
                master_df,
                width="stretch",
                hide_index=True,
                column_config={"Р—Рџ": st.column_config.NumberColumn(format="%d в‚Ѕ")},
            )
        else:
            st.caption("РќРµС‚ РЅР°С‡РёСЃР»РµРЅРёР№ Р·Р° РїРµСЂРёРѕРґ.")

    st.divider()
    operations = db.list_operations(start_date, end_date, search=search)
    st.markdown(f"**РћРїРµСЂР°С†РёРё Р·Р° РїРµСЂРёРѕРґ: {len(operations)}**")
    if not operations:
        st.info("Р—Р° РІС‹Р±СЂР°РЅРЅС‹Р№ РїРµСЂРёРѕРґ РѕРїРµСЂР°С†РёР№ РЅРµС‚. РџСЂРѕРІРµРґРёС‚Рµ РїСЂРёС…РѕРґ РІРѕ РІРєР»Р°РґРєРµ В«РљР°СЃСЃР°В».")

    for operation in operations:
        salary_total = sum(float(item["amount"]) for item in operation["salaries"])
        title = (
            f"{operation['date'][8:10]}.{operation['date'][5:7]} В· {operation['client']} В· "
            f"{money_ru(float(operation['amount']))} В· Р—Рџ {money_ru(salary_total)} В· {operation['operation_id']}"
        )
        with st.expander(title):
            info_cols = st.columns([1, 1, 1, 1])
            info_cols[0].markdown(f"**РљР»РёРµРЅС‚**  \n{operation['client']}")
            info_cols[1].markdown(f"**РђРІС‚РѕРјРѕР±РёР»СЊ**  \n{operation['car'] or 'вЂ”'}")
            info_cols[2].markdown(f"**РћРїР»Р°С‚Р°**  \n{operation['payment_method']}")
            info_cols[3].markdown(f"**РљРѕРјРјРµРЅС‚Р°СЂРёР№**  \n{operation['comment'] or 'вЂ”'}")
            st.caption(operation["order_description"])

            edit_key = f"edit_{operation['operation_id']}"
            if st.session_state.get("journal_edit") == operation["operation_id"]:
                with st.container(border=True):
                    st.markdown("#### Р РµРґР°РєС‚РёСЂРѕРІР°РЅРёРµ РѕРїРµСЂР°С†РёРё")
                    edit_cols = st.columns([1, 1, 1])
                    new_date = edit_cols[0].date_input(
                        "Р”Р°С‚Р°", value=parse_day(operation["date"]), key=f"{edit_key}_date"
                    )
                    new_payment = edit_cols[1].selectbox(
                        "РЎРїРѕСЃРѕР± РѕРїР»Р°С‚С‹",
                        PAYMENT_METHODS,
                        index=PAYMENT_METHODS.index(operation["payment_method"])
                        if operation["payment_method"] in PAYMENT_METHODS
                        else 0,
                        key=f"{edit_key}_payment",
                    )
                    new_amount = edit_cols[2].number_input(
                        "РЎСѓРјРјР°, в‚Ѕ",
                        min_value=0.0,
                        step=500.0,
                        format="%.2f",
                        value=float(operation["amount"]),
                        key=f"{edit_key}_amount",
                    )
                    name_cols = st.columns(2)
                    new_client = name_cols[0].text_input(
                        "РљР»РёРµРЅС‚", value=operation["client"], key=f"{edit_key}_client"
                    )
                    new_car = name_cols[1].text_input(
                        "РђРІС‚РѕРјРѕР±РёР»СЊ", value=operation["car"], key=f"{edit_key}_car"
                    )
                    new_order = st.text_input(
                        "РћРїРёСЃР°РЅРёРµ Р·Р°РєР°Р·Р°",
                        value=operation["order_description"],
                        key=f"{edit_key}_order",
                    )
                    new_comment = st.text_input(
                        "РљРѕРјРјРµРЅС‚Р°СЂРёР№", value=operation["comment"], key=f"{edit_key}_comment"
                    )
                    edit_stages = render_stages(
                        edit_key, masters_active, defaults=operation["salaries"]
                    )
                    edit_sum, edit_salary = stage_totals(edit_stages)
                    st.caption(
                        f"Р­С‚Р°РїРѕРІ: {len(edit_stages)} В· СЂР°СЃРїСЂРµРґРµР»РµРЅРѕ {money_ru(edit_sum)} В· "
                        f"Р—Рџ {money_ru(edit_salary)}"
                    )
                    buttons = st.columns([1, 1, 1, 1])
                    if buttons[0].button(
                        "рџ’ѕ РЎРѕС…СЂР°РЅРёС‚СЊ", type="primary", key=f"{edit_key}_save", width="stretch"
                    ):
                        try:
                            db.update_operation(
                                operation["operation_id"],
                                date=new_date,
                                client=new_client,
                                car=new_car,
                                order_description=new_order,
                                amount=float(new_amount),
                                payment_method=new_payment,
                                comment=new_comment,
                                stages=edit_stages,
                            )
                            reset_stages(edit_key)
                            st.session_state.journal_edit = None
                            st.session_state.flash = (
                                f"РћРїРµСЂР°С†РёСЏ {operation['operation_id']} РѕР±РЅРѕРІР»РµРЅР°, Excel РїРµСЂРµР·Р°РїРёСЃР°РЅ."
                                if run_sync()
                                else f"РћРїРµСЂР°С†РёСЏ {operation['operation_id']} РѕР±РЅРѕРІР»РµРЅР°. Excel Р¶РґС‘С‚ СЃРёРЅС…СЂРѕРЅРёР·Р°С†РёРё."
                            )
                            st.rerun()
                        except Exception as exc:  # noqa: BLE001
                            st.error(f"РќРµ СЃРѕС…СЂР°РЅРёР»РѕСЃСЊ: {type(exc).__name__}: {exc}")
                    if buttons[1].button("в†©пёЏ РћС‚РјРµРЅР°", key=f"{edit_key}_cancel", width="stretch"):
                        reset_stages(edit_key)
                        st.session_state.journal_edit = None
                        st.rerun()
                    if buttons[2].button(
                        "рџ—‘ РЈРґР°Р»РёС‚СЊ РѕРїРµСЂР°С†РёСЋ", key=f"{edit_key}_delete", width="stretch"
                    ):
                        db.delete_operation(operation["operation_id"])
                        reset_stages(edit_key)
                        st.session_state.journal_edit = None
                        st.session_state.flash = (
                            f"РћРїРµСЂР°С†РёСЏ {operation['operation_id']} СѓРґР°Р»РµРЅР°, Excel РїРµСЂРµР·Р°РїРёСЃР°РЅ."
                            if run_sync()
                            else f"РћРїРµСЂР°С†РёСЏ {operation['operation_id']} СѓРґР°Р»РµРЅР°. Excel Р¶РґС‘С‚ СЃРёРЅС…СЂРѕРЅРёР·Р°С†РёРё."
                        )
                        st.rerun()
            else:
                if operation["salaries"]:
                    stage_df = pd.DataFrame(
                        [
                            {
                                "Р’РёРґ СЂР°Р±РѕС‚С‹": item["work_type"],
                                "РњР°СЃС‚РµСЂ": item["master_name"],
                                "Р‘Р°Р·Р°, в‚Ѕ": float(item["stage_amount"]),
                                "РЎС‚Р°РІРєР°": (
                                    f"{float(item['salary_rate']):g}%"
                                    if item["salary_type"] == "percent"
                                    else f"С„РёРєСЃ {money_ru(float(item['salary_rate']))}"
                                ),
                                "Р—Рџ, в‚Ѕ": float(item["amount"]),
                                "Р’СЂСѓС‡РЅСѓСЋ": "РґР°" if item["manual_override"] else "",
                            }
                            for item in operation["salaries"]
                        ]
                    )
                    st.dataframe(
                        stage_df,
                        width="stretch",
                        hide_index=True,
                        column_config={
                            "Р‘Р°Р·Р°, в‚Ѕ": st.column_config.NumberColumn(format="%d в‚Ѕ"),
                            "Р—Рџ, в‚Ѕ": st.column_config.NumberColumn(format="%d в‚Ѕ"),
                        },
                    )
                else:
                    st.caption("РќРµС‚ РЅР°С‡РёСЃР»РµРЅРёР№ Р—Рџ РїРѕ СЌС‚РѕР№ РѕРїРµСЂР°С†РёРё.")
                action_cols = st.columns([1, 1, 3])
                if action_cols[0].button(
                    "вњЏпёЏ Р РµРґР°РєС‚РёСЂРѕРІР°С‚СЊ", key=f"open_{operation['operation_id']}", width="stretch"
                ):
                    reset_stages(edit_key)
                    st.session_state.journal_edit = operation["operation_id"]
                    st.rerun()
                if action_cols[1].button(
                    "рџ—‘ РЈРґР°Р»РёС‚СЊ", key=f"del_{operation['operation_id']}", width="stretch"
                ):
                    db.delete_operation(operation["operation_id"])
                    synced = run_sync()
                    st.session_state.flash = (
                        f"РћРїРµСЂР°С†РёСЏ {operation['operation_id']} СѓРґР°Р»РµРЅР°. "
                        + ("Excel РїРµСЂРµР·Р°РїРёСЃР°РЅ." if synced else "Excel Р¶РґС‘С‚ СЃРёРЅС…СЂРѕРЅРёР·Р°С†РёРё.")
                    )
                    st.rerun()

# ==========================================================================
# 4. РЎРџР РђР’РћР§РќРРљР
# ==========================================================================
with tab_settings:
    price_tab, masters_tab, settings_tab, excel_tab, update_tab = st.tabs(
        ["рџ’µ РџСЂР°Р№СЃ-Р»РёСЃС‚", "рџ‘Ґ РњР°СЃС‚РµСЂР° Рё Р—Рџ", "рџ”‘ РќР°СЃС‚СЂРѕР№РєРё Рё AI", "рџ“Ѓ Excel Рё СЂРµР·РµСЂРІРЅС‹Рµ РєРѕРїРёРё", "в¬†пёЏ РћР±РЅРѕРІР»РµРЅРёРµ"]
    )

    # ---------------------------------------------------------------- price
    with price_tab:
        st.subheader("РџСЂР°Р№СЃ-Р»РёСЃС‚ СЃС‚СѓРґРёРё")
        st.markdown(
            "<div class='section-note'>Р­С‚РѕС‚ РїСЂР°Р№СЃ вЂ” РµРґРёРЅСЃС‚РІРµРЅРЅС‹Р№ РёСЃС‚РѕС‡РЅРёРє С†РµРЅ Рё РґР»СЏ РёРЅС‚РµСЂС„РµР№СЃР°, Рё РґР»СЏ AI. "
            "РР·РјРµРЅРёС‚Рµ С†РµРЅСѓ Рё СЃРѕС…СЂР°РЅРёС‚Рµ: РєРѕРЅСЃСѓР»СЊС‚Р°РЅС‚ СЃСЂР°Р·Сѓ РЅР°С‡РЅС‘С‚ РЅР°Р·С‹РІР°С‚СЊ РЅРѕРІС‹Рµ С†РёС„СЂС‹.</div>",
            unsafe_allow_html=True,
        )
        categories = ["Р’СЃРµ РєР°С‚РµРіРѕСЂРёРё"] + db.price_categories()
        view = st.columns([1.2, 1.6, 1.2])
        selected_category = view[0].selectbox("РљР°С‚РµРіРѕСЂРёСЏ", categories, key="price_cat")
        price_search = view[1].text_input("РџРѕРёСЃРє РїРѕ СѓСЃР»СѓРіРµ РёР»Рё СЂР°Р·РјРµСЂСѓ", key="price_search")
        st.caption(f"РЎС‚СЂРѕРє РІ РїСЂР°Р№СЃРµ: {len(db.list_price_items())}")

        rows = db.list_price_items(
            None if selected_category == "Р’СЃРµ РєР°С‚РµРіРѕСЂРёРё" else selected_category,
            price_search or None,
        )
        price_df = pd.DataFrame(
            [
                {
                    "id": item["id"],
                    "РљР°С‚РµРіРѕСЂРёСЏ": item["category"],
                    "РЈСЃР»СѓРіР°": item["service"],
                    "Р’Р°СЂРёР°РЅС‚": item["variant"],
                    "Р Р°Р·РјРµСЂ": item["size"],
                    "Р¦РµРЅР°, в‚Ѕ": float(item["price"]),
                    "РџСЂРёРїРёСЃРєР°": item["price_note"],
                    "РћРїРёСЃР°РЅРёРµ": item["description"],
                    "Р•Рґ.": item["unit"],
                }
                for item in rows
            ]
        )
        if price_df.empty:
            st.info("РќРёС‡РµРіРѕ РЅРµ РЅР°Р№РґРµРЅРѕ вЂ” РёР·РјРµРЅРёС‚Рµ С„РёР»СЊС‚СЂ РёР»Рё РґРѕР±Р°РІСЊС‚Рµ СѓСЃР»СѓРіСѓ РЅРёР¶Рµ.")
        edited = st.data_editor(
            price_df,
            width="stretch",
            hide_index=True,
            num_rows="dynamic",
            key="price_editor",
            disabled=["id"],
            column_config={
                "id": st.column_config.NumberColumn("ID", width="small"),
                "Р¦РµРЅР°, в‚Ѕ": st.column_config.NumberColumn(format="%d в‚Ѕ", min_value=0, step=50),
                "РћРїРёСЃР°РЅРёРµ": st.column_config.TextColumn(width="large"),
            },
            height=520,
        )
        save_cols = st.columns([1.1, 1.1, 2.4])
        if save_cols[0].button("рџ’ѕ РЎРѕС…СЂР°РЅРёС‚СЊ РїСЂР°Р№СЃ", type="primary", width="stretch"):
            original_ids = {int(item["id"]) for item in rows}
            kept_ids: set[int] = set()
            added = updated = 0
            try:
                for _, row in edited.iterrows():
                    raw_id = row.get("id")
                    is_new = pd.isna(raw_id)
                    values = {
                        "category": str(row.get("РљР°С‚РµРіРѕСЂРёСЏ") or "").strip(),
                        "service": str(row.get("РЈСЃР»СѓРіР°") or "").strip(),
                        "variant": str(row.get("Р’Р°СЂРёР°РЅС‚") or "").strip() or "вЂ”",
                        "size": str(row.get("Р Р°Р·РјРµСЂ") or "").strip(),
                        "price": float(row.get("Р¦РµРЅР°, в‚Ѕ") or 0),
                        "price_note": str(row.get("РџСЂРёРїРёСЃРєР°") or "").strip(),
                        "description": str(row.get("РћРїРёСЃР°РЅРёРµ") or "").strip(),
                        "unit": str(row.get("Р•Рґ.") or "").strip(),
                    }
                    if not values["service"] or not values["category"]:
                        continue
                    if is_new:
                        db.add_price_item(**values)
                        added += 1
                    else:
                        item_id = int(raw_id)
                        kept_ids.add(item_id)
                        db.update_price_item(item_id, **values)
                        updated += 1
                removed = 0
                for item_id in original_ids - kept_ids:
                    db.delete_price_item(item_id)
                    removed += 1
                st.session_state.flash = f"РџСЂР°Р№СЃ СЃРѕС…СЂР°РЅС‘РЅ: +{added}, РёР·РјРµРЅРµРЅРѕ {updated}, СѓРґР°Р»РµРЅРѕ {removed}."
                st.rerun()
            except Exception as exc:  # noqa: BLE001
                st.error(f"РќРµ СѓРґР°Р»РѕСЃСЊ СЃРѕС…СЂР°РЅРёС‚СЊ РїСЂР°Р№СЃ: {type(exc).__name__}: {exc}")
        if save_cols[1].button("в†©пёЏ РћС‚РјРµРЅРёС‚СЊ РїСЂР°РІРєРё", width="stretch"):
            st.rerun()
        with st.expander("вћ• Р”РѕР±Р°РІРёС‚СЊ СѓСЃР»СѓРіСѓ РІСЂСѓС‡РЅСѓСЋ"):
            with st.form("add_price_form", clear_on_submit=True):
                form_cols = st.columns(2)
                new_category = form_cols[0].text_input("РљР°С‚РµРіРѕСЂРёСЏ", placeholder="Р”РѕРї. СѓСЃР»СѓРіРё")
                new_service = form_cols[0].text_input("РЈСЃР»СѓРіР°", placeholder="РџРѕР»РёСЂРѕРІРєР° РґРёСЃРєРѕРІ")
                new_variant = form_cols[0].text_input("Р’Р°СЂРёР°РЅС‚", placeholder="РЎС‚Р°РЅРґР°СЂС‚")
                new_size = form_cols[1].text_input("Р Р°Р·РјРµСЂ", placeholder="R19")
                new_price = form_cols[1].number_input("Р¦РµРЅР°, в‚Ѕ", min_value=0.0, step=100.0)
                new_unit = form_cols[1].text_input("Р•РґРёРЅРёС†Р°", placeholder="РєРѕРјРїР»РµРєС‚")
                new_note = st.text_input("РџСЂРёРїРёСЃРєР° Рє С†РµРЅРµ", placeholder="РѕС‚")
                new_description = st.text_area("РћРїРёСЃР°РЅРёРµ", height=80)
                if st.form_submit_button("Р”РѕР±Р°РІРёС‚СЊ РІ РїСЂР°Р№СЃ", type="primary"):
                    try:
                        db.add_price_item(
                            new_category,
                            new_service,
                            new_variant,
                            new_size,
                            new_price,
                            new_note,
                            new_description,
                            new_unit,
                        )
                        st.session_state.flash = "РЈСЃР»СѓРіР° РґРѕР±Р°РІР»РµРЅР° РІ РїСЂР°Р№СЃ."
                        st.rerun()
                    except Exception as exc:  # noqa: BLE001
                        st.error(f"РќРµ РґРѕР±Р°РІР»РµРЅРѕ: {exc}")

    # -------------------------------------------------------------- masters
    with masters_tab:
        st.subheader("РњР°СЃС‚РµСЂР° Рё СЃС‚Р°РІРєРё Р—Рџ")
        st.caption(
            "РџСЂРѕС†РµРЅС‚ СЃС‡РёС‚Р°РµС‚СЃСЏ РѕС‚ СЃСѓРјРјС‹ СЌС‚Р°РїР°, С„РёРєСЃРёСЂРѕРІР°РЅРЅР°СЏ СЃС‚Р°РІРєР° РЅР°С‡РёСЃР»СЏРµС‚СЃСЏ Р·Р° СЌС‚Р°Рї С†РµР»РёРєРѕРј. "
            "РњР°СЃС‚РµСЂР°, Сѓ РєРѕС‚РѕСЂРѕРіРѕ СѓР¶Рµ РµСЃС‚СЊ РЅР°С‡РёСЃР»РµРЅРёСЏ, РЅРµР»СЊР·СЏ СѓРґР°Р»РёС‚СЊ вЂ” С‚РѕР»СЊРєРѕ РѕС‚РєР»СЋС‡РёС‚СЊ."
        )
        masters_df = pd.DataFrame(
            [
                {
                    "id": item["id"],
                    "РРјСЏ": item["name"],
                    "РЎРїРµС†РёР°Р»РёР·Р°С†РёСЏ": item["specialization"],
                    "РўРёРї СЃС‚Р°РІРєРё": "percent" if item["salary_type"] == "percent" else "fixed",
                    "РЎС‚Р°РІРєР°": float(item["salary_value"]),
                    "РђРєС‚РёРІРµРЅ": bool(item["active"]),
                }
                for item in masters_all
            ]
        )
        edited_masters = st.data_editor(
            masters_df,
            width="stretch",
            hide_index=True,
            num_rows="dynamic",
            key="masters_editor",
            disabled=["id"],
            column_config={
                "id": st.column_config.NumberColumn("ID", width="small"),
                "РўРёРї СЃС‚Р°РІРєРё": st.column_config.SelectboxColumn(
                    "РўРёРї СЃС‚Р°РІРєРё", options=["percent", "fixed"], required=True
                ),
                "РЎС‚Р°РІРєР°": st.column_config.NumberColumn(
                    "РЎС‚Р°РІРєР° (% РёР»Рё в‚Ѕ)", min_value=0.0, step=1.0, format="%.1f"
                ),
                "РђРєС‚РёРІРµРЅ": st.column_config.CheckboxColumn("РђРєС‚РёРІРµРЅ"),
            },
        )
        master_actions = st.columns([1.1, 1.1, 2.4])
        if master_actions[0].button("рџ’ѕ РЎРѕС…СЂР°РЅРёС‚СЊ РјР°СЃС‚РµСЂРѕРІ", type="primary", width="stretch"):
            original_ids = {int(item["id"]) for item in masters_all}
            kept: set[int] = set()
            added = updated = removed = 0
            try:
                for _, row in edited_masters.iterrows():
                    name = str(row.get("РРјСЏ") or "").strip()
                    if not name:
                        continue
                    salary_type = str(row.get("РўРёРї СЃС‚Р°РІРєРё") or "percent").strip().lower()
                    if salary_type not in {"percent", "fixed"}:
                        salary_type = "percent"
                    values = {
                        "name": name,
                        "specialization": str(row.get("РЎРїРµС†РёР°Р»РёР·Р°С†РёСЏ") or "").strip(),
                        "salary_type": salary_type,
                        "salary_value": float(row.get("РЎС‚Р°РІРєР°") or 0),
                        "active": bool(row.get("РђРєС‚РёРІРµРЅ", True)),
                    }
                    if pd.isna(row.get("id")):
                        db.add_master(
                            values["name"],
                            values["specialization"],
                            values["salary_type"],
                            values["salary_value"],
                        )
                        added += 1
                    else:
                        master_id = int(row["id"])
                        kept.add(master_id)
                        db.update_master(master_id, **values)
                        updated += 1
                for master_id in original_ids - kept:
                    if db.delete_master(master_id):
                        removed += 1
                st.session_state.flash = (
                    f"РњР°СЃС‚РµСЂР° СЃРѕС…СЂР°РЅРµРЅС‹: +{added}, РёР·РјРµРЅРµРЅРѕ {updated}, СѓРґР°Р»РµРЅРѕ {removed}. "
                    "РћС‚РєР»СЋС‡С‘РЅРЅС‹Рµ РѕСЃС‚Р°Р»РёСЃСЊ РІ РёСЃС‚РѕСЂРёРё РЅР°С‡РёСЃР»РµРЅРёР№."
                )
                st.rerun()
            except Exception as exc:  # noqa: BLE001
                st.error(f"РќРµ СѓРґР°Р»РѕСЃСЊ СЃРѕС…СЂР°РЅРёС‚СЊ: {type(exc).__name__}: {exc}")
        if master_actions[1].button("в†©пёЏ РћС‚РјРµРЅРёС‚СЊ", width="stretch"):
            st.rerun()

        st.divider()
        st.markdown("**Р‘С‹СЃС‚СЂРѕРµ РґРѕР±Р°РІР»РµРЅРёРµ РјР°СЃС‚РµСЂР°**")
        with st.form("quick_master", clear_on_submit=True):
            q_cols = st.columns([1.4, 1.4, 1, 1])
            q_name = q_cols[0].text_input("РРјСЏ")
            q_spec = q_cols[1].text_input("РЎРїРµС†РёР°Р»РёР·Р°С†РёСЏ", placeholder="РџРѕРєСЂР°СЃРєР°")
            q_type = q_cols[2].selectbox("РўРёРї СЃС‚Р°РІРєРё", ["percent", "fixed"])
            q_value = q_cols[3].number_input("РЎС‚Р°РІРєР°", min_value=0.0, step=1.0)
            if st.form_submit_button("Р”РѕР±Р°РІРёС‚СЊ РјР°СЃС‚РµСЂР°", type="primary"):
                try:
                    db.add_master(q_name, q_spec, q_type, q_value)
                    st.session_state.flash = f"РњР°СЃС‚РµСЂ {q_name} РґРѕР±Р°РІР»РµРЅ."
                    st.rerun()
                except Exception as exc:  # noqa: BLE001
                    st.error(f"РќРµ РґРѕР±Р°РІР»РµРЅРѕ: {exc}")

    # ------------------------------------------------------------- settings
    with settings_tab:
        st.subheader("РќР°СЃС‚СЂРѕР№РєРё СЃС‚СѓРґРёРё Рё AI-С€Р»СЋР·Р°")
        with st.form("settings_form"):
            studio = config.get("studio", {})
            st.markdown("**РЎС‚СѓРґРёСЏ**")
            s_cols = st.columns(2)
            s_name = s_cols[0].text_input("РќР°Р·РІР°РЅРёРµ", value=studio.get("name", "PROTECTOR"))
            s_city = s_cols[1].text_input("Р“РѕСЂРѕРґ", value=studio.get("city", "Р§РµР±РѕРєСЃР°СЂС‹"))
            s_address = s_cols[0].text_input(
                "РђРґСЂРµСЃ", value=studio.get("address", "РњСЏСЃРѕРєРѕРјР±РёРЅР°С‚СЃРєРёР№ РїСЂРѕРµР·Рґ, 14Рє1")
            )
            s_phone = s_cols[1].text_input("РўРµР»РµС„РѕРЅ", value=studio.get("phone", "8 (8352) 59-07-99"))
            s_hours = s_cols[0].text_input(
                "Р“СЂР°С„РёРє", value=studio.get("work_hours", "Р•Р¶РµРґРЅРµРІРЅРѕ, 09:00вЂ“20:00")
            )
            s_warranty = s_cols[1].text_input("Р“Р°СЂР°РЅС‚РёСЏ", value=studio.get("warranty", "2 РіРѕРґР°"))

            st.markdown("**AI-РїСЂРѕРІР°Р№РґРµСЂС‹**")
            providers = config.get("ai.providers", {})
            active_provider = st.selectbox(
                "РђРєС‚РёРІРЅС‹Р№ С€Р»СЋР·",
                list(providers),
                index=list(providers).index(config.get("ai.active_provider", "aitunnel"))
                if config.get("ai.active_provider") in providers
                else 0,
                format_func=lambda name: f"{name} В· {providers[name].get('base_url')}",
            )
            provider_inputs: dict[str, dict[str, Any]] = {}
            for name, provider in providers.items():
                with st.expander(f"{provider.get('title', name)} вЂ” {provider.get('base_url')}"):
                    p_cols = st.columns([1.3, 1.1])
                    api_key = p_cols[0].text_input(
                        "API-РєР»СЋС‡",
                        value=str(provider.get("api_key", "")),
                        type="password",
                        key=f"key_{name}",
                    )
                    model = p_cols[1].text_input(
                        "РњРѕРґРµР»СЊ", value=str(provider.get("model", "")), key=f"model_{name}"
                    )
                    base_url = p_cols[0].text_input(
                        "Base URL", value=str(provider.get("base_url", "")), key=f"url_{name}"
                    )
                    enabled = p_cols[1].checkbox(
                        "Р’РєР»СЋС‡С‘РЅ", value=bool(provider.get("enabled", True)), key=f"enabled_{name}"
                    )
                    provider_inputs[name] = {
                        "title": provider.get("title", name),
                        "base_url": base_url,
                        "api_key": api_key,
                        "model": model,
                        "enabled": enabled,
                    }
            t_cols = st.columns(2)
            temperature = t_cols[0].slider(
                "РўРµРјРїРµСЂР°С‚СѓСЂР°", 0.0, 1.0, float(config.get("ai.temperature", 0.35)), 0.05
            )
            max_tokens = t_cols[1].number_input(
                "РњР°РєСЃРёРјСѓРј С‚РѕРєРµРЅРѕРІ", 256, 4000, int(config.get("ai.max_tokens", 1200)), 64
            )

            st.markdown("**РЈРІРµРґРѕРјР»РµРЅРёСЏ Рё РєР°РЅР°Р»С‹**")
            n_cols = st.columns(2)
            tg_token = n_cols[0].text_input(
                "Telegram bot token",
                value=str(config.get("telegram.bot_token", "")),
                type="password",
            )
            tg_chat = n_cols[1].text_input(
                "Telegram chat_id", value=str(config.get("telegram.admin_chat_id", ""))
            )
            avito_id = n_cols[0].text_input(
                "РђРІРёС‚Рѕ client_id", value=str(config.get("avito.client_id", ""))
            )
            avito_secret = n_cols[1].text_input(
                "РђРІРёС‚Рѕ client_secret",
                value=str(config.get("avito.client_secret", "")),
                type="password",
            )
            avito_token = n_cols[0].text_input(
                "РђРІРёС‚Рѕ access_token",
                value=str(config.get("avito.access_token", "")),
                type="password",
            )
            vk_token = n_cols[1].text_input(
                "Р’Рљ С‚РѕРєРµРЅ РіСЂСѓРїРїС‹",
                value=str(config.get("vk.access_token", "")),
                type="password",
            )
            vk_group = n_cols[0].text_input("Р’Рљ group_id", value=str(config.get("vk.group_id", "")))
            vk_admin = n_cols[1].text_input(
                "Р’Рљ admin_user_id", value=str(config.get("vk.admin_user_id", ""))
            )

            st.markdown("**Excel Рё РѕР±РЅРѕРІР»РµРЅРёРµ**")
            e_cols = st.columns([2, 1])
            excel_path = e_cols[0].text_input(
                "РџСѓС‚СЊ Рє Excel РЅР° РЇРЅРґРµРєСЃ Р”РёСЃРєРµ", value=str(config.get("excel_path", ""))
            )
            update_url = e_cols[1].text_input(
                "URL РѕР±РЅРѕРІР»РµРЅРёСЏ (latest.json)", value=str(config.get("update_url", ""))
            )

            if st.form_submit_button("рџ’ѕ РЎРѕС…СЂР°РЅРёС‚СЊ РЅР°СЃС‚СЂРѕР№РєРё", type="primary"):
                try:
                    payload = {
                        "studio.name": s_name,
                        "studio.city": s_city,
                        "studio.address": s_address,
                        "studio.phone": s_phone,
                        "studio.work_hours": s_hours,
                        "studio.warranty": s_warranty,
                        "ai.active_provider": active_provider,
                        "ai.temperature": float(temperature),
                        "ai.max_tokens": int(max_tokens),
                        "ai.providers": provider_inputs,
                        "telegram.bot_token": tg_token,
                        "telegram.admin_chat_id": tg_chat,
                        "avito.client_id": avito_id,
                        "avito.client_secret": avito_secret,
                        "avito.access_token": avito_token,
                        "vk.access_token": vk_token,
                        "vk.group_id": vk_group,
                        "vk.admin_user_id": vk_admin,
                        "excel_path": excel_path,
                        "update_url": update_url,
                    }
                    for dotted, value in payload.items():
                        config.set(dotted, value)
                    config.save()
                    load_core.clear()
                    load_services.clear()
                    st.session_state.flash = "РќР°СЃС‚СЂРѕР№РєРё СЃРѕС…СЂР°РЅРµРЅС‹."
                    st.rerun()
                except Exception as exc:  # noqa: BLE001
                    st.error(f"РќРµ СЃРѕС…СЂР°РЅРµРЅРѕ: {type(exc).__name__}: {exc}")

        st.divider()
        st.markdown("**РџСЂРѕРІРµСЂРєР° Telegram**")
        t_cols = st.columns([1, 3])
        if t_cols[0].button("РћС‚РїСЂР°РІРёС‚СЊ С‚РµСЃС‚", width="stretch"):
            ok, error = send_test_notification(db, config)
            if ok:
                st.success("РўРµСЃС‚РѕРІРѕРµ СЃРѕРѕР±С‰РµРЅРёРµ РѕС‚РїСЂР°РІР»РµРЅРѕ.")
            else:
                st.warning(f"РќРµ РѕС‚РїСЂР°РІР»РµРЅРѕ: {error}")

        with st.expander("рџ“‹ РўРµРєСѓС‰РёР№ config.json (Р±РµР· СЃРµРєСЂРµС‚РѕРІ)"):
            safe = config.all()
            for name, provider in (safe.get("ai", {}).get("providers") or {}).items():
                if provider.get("api_key"):
                    provider["api_key"] = "***"
            for key in ("telegram", "avito", "vk"):
                node = safe.get(key) or {}
                for field in ("bot_token", "client_secret", "access_token"):
                    if node.get(field):
                        node[field] = "***"
            st.code(json.dumps(safe, ensure_ascii=False, indent=2), language="json")

    # ---------------------------------------------------------------- excel
    with excel_tab:
        st.subheader("Excel-РІРµРґРѕРјРѕСЃС‚СЊ РЅР° РЇРЅРґРµРєСЃ Р”РёСЃРєРµ")
        excel_path = config.excel_path
        exists = excel_path.exists()
        info_cols = st.columns([1.6, 1, 1])
        info_cols[0].markdown(f"**РџСѓС‚СЊ**  \n`{excel_path}`")
        info_cols[1].markdown(
            f"**Р¤Р°Р№Р»**  \n{'СЃСѓС‰РµСЃС‚РІСѓРµС‚' if exists else 'РµС‰С‘ РЅРµ СЃРѕР·РґР°РЅ'}\n\n"
            f"{excel_path.stat().st_size // 1024 if exists else 0} РљР‘"
        )
        sync_state = db.get_sync_state()
        info_cols[2].markdown(
            f"**РЎРёРЅС…СЂРѕРЅРёР·Р°С†РёСЏ**  \n{'РѕР¶РёРґР°РµС‚' if sync_state['dirty'] else 'Р°РєС‚СѓР°Р»СЊРЅР°'}\n\n"
            f"{(sync_state['last_sync_at'] or 'вЂ”')[:16].replace('T', ' ')}"
        )
        if sync_state.get("last_error"):
            st.warning(sync_state["last_error"])

        excel_actions = st.columns([1.1, 1.1, 1.4])
        if excel_actions[0].button("рџ”„ РџРµСЂРµР·Р°РїРёСЃР°С‚СЊ Excel", type="primary", width="stretch"):
            if run_sync():
                st.rerun()
        data = make_sync().read_bytes()
        excel_actions[1].download_button(
            "в¬‡пёЏ РЎРєР°С‡Р°С‚СЊ .xlsx",
            data=data or b"",
            file_name=excel_path.name or "protector.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
            disabled=not data,
        )
        if excel_actions[2].button("рџ“‚ РћС‚РєСЂС‹С‚СЊ РїР°РїРєСѓ", width="stretch"):
            try:
                import os

                os.startfile(str(excel_path.parent))  # noqa: S606 вЂ” Windows-РїСЂРёС‘РјС‰РёРє
            except Exception as exc:  # noqa: BLE001
                st.caption(f"РќРµ СѓРґР°Р»РѕСЃСЊ РѕС‚РєСЂС‹С‚СЊ РїР°РїРєСѓ: {exc}")

        st.caption(
            "Р¤Р°Р№Р» РїРµСЂРµСЃРѕР±РёСЂР°РµС‚СЃСЏ РёР· SQLite С†РµР»РёРєРѕРј: Р»РёСЃС‚С‹ В«Р’РµРґРѕРјРѕСЃС‚СЊВ», В«РџСЂРёС…РѕРґС‹В», В«Р—РџВ», В«РЎРІРѕРґРєР°В». "
            "РџРµСЂРµРґ Р·Р°РїРёСЃСЊСЋ СЃРѕР·РґР°С‘С‚СЃСЏ СЂРµР·РµСЂРІРЅР°СЏ РєРѕРїРёСЏ, РѕС‚РєСЂС‹С‚С‹Р№ РІ Excel С„Р°Р№Р» РЅРµ РїРµСЂРµР·Р°РїРёСЃС‹РІР°РµС‚СЃСЏ."
        )
        backups = sorted(
            config.backup_dir.glob("*.xlsx"), key=lambda item: item.stat().st_mtime, reverse=True
        )[:12]
        if backups:
            st.markdown("**Р РµР·РµСЂРІРЅС‹Рµ РєРѕРїРёРё**")
            st.dataframe(
                pd.DataFrame(
                    [
                        {
                            "Р¤Р°Р№Р»": item.name,
                            "РР·РјРµРЅС‘РЅ": datetime.fromtimestamp(item.stat().st_mtime).strftime(
                                "%d.%m.%Y %H:%M"
                            ),
                            "РљР‘": item.stat().st_size // 1024,
                        }
                        for item in backups
                    ]
                ),
                width="stretch",
                hide_index=True,
            )
        else:
            st.caption("Р РµР·РµСЂРІРЅС‹С… РєРѕРїРёР№ РїРѕРєР° РЅРµС‚ вЂ” РѕРЅРё РїРѕСЏРІСЏС‚СЃСЏ РїСЂРё РїРµСЂРІРѕР№ Р·Р°РїРёСЃРё.")

    # --------------------------------------------------------------- update
    with update_tab:
        st.subheader("РћР±РЅРѕРІР»РµРЅРёРµ РїСЂРёР»РѕР¶РµРЅРёСЏ")
        st.caption(
            "РџСЂРёР»РѕР¶РµРЅРёРµ РїСЂРѕРІРµСЂСЏРµС‚ РјР°РЅРёС„РµСЃС‚ РїРѕ update_url, СЃРєР°С‡РёРІР°РµС‚ ZIP СЃ РЅРѕРІРѕР№ РІРµСЂСЃРёРµР№ Рё "
            "Р±РµСЂРµР¶РЅРѕ СЂР°СЃРїР°РєРѕРІС‹РІР°РµС‚ РµРіРѕ РїРѕРІРµСЂС… РєРѕРґР°. config.json, Р±Р°Р·Р° Рё Excel РЅРµ Р·Р°С‚СЂР°РіРёРІР°СЋС‚СЃСЏ."
        )
        updater = Updater(config)
        u_cols = st.columns([1.2, 1.2, 2])
        st.markdown(
            f"<div class='chip'>РўРµРєСѓС‰Р°СЏ РІРµСЂСЃРёСЏ: {updater.current_version}</div>",
            unsafe_allow_html=True,
        )
        st.write("")
        if u_cols[0].button("рџ”Ќ РџСЂРѕРІРµСЂРёС‚СЊ РѕР±РЅРѕРІР»РµРЅРёРµ", type="primary", width="stretch"):
            st.session_state.update_info = updater.check().as_dict()
        if u_cols[1].button("рџ”„ РћР±РЅРѕРІРёС‚СЊ СЃРµР№С‡Р°СЃ", width="stretch"):
            try:
                info = updater.check()
                st.session_state.update_info = info.as_dict()
                if not info.available or not info.url:
                    st.info("РќРѕРІС‹С… РІРµСЂСЃРёР№ РЅРµС‚.")
                else:
                    archive = updater.download(info.url)
                    result = updater.apply(archive)
                    st.success(
                        f"РћР±РЅРѕРІР»РµРЅРёРµ {info.latest} СѓСЃС‚Р°РЅРѕРІР»РµРЅРѕ. Р¤Р°Р№Р»РѕРІ: {result['files']}, "
                        f"СЂРµР·РµСЂРІРЅР°СЏ РєРѕРїРёСЏ: {result['backup_dir']}. {updater.restart_hint()}"
                    )
                    st.session_state.flash = f"РћР±РЅРѕРІР»РµРЅРёРµ {info.latest} СѓСЃС‚Р°РЅРѕРІР»РµРЅРѕ. РџРµСЂРµР·Р°РїСѓСЃС‚РёС‚Рµ РїСЂРёР»РѕР¶РµРЅРёРµ."
            except Exception as exc:  # noqa: BLE001
                st.error(f"РћР±РЅРѕРІР»РµРЅРёРµ РЅРµ СѓСЃС‚Р°РЅРѕРІР»РµРЅРѕ: {type(exc).__name__}: {exc}")

        info_payload = st.session_state.get("update_info")
        if info_payload:
            if info_payload.get("error"):
                st.warning(info_payload["error"])
            elif info_payload.get("available"):
                st.success(
                    f"Р”РѕСЃС‚СѓРїРЅР° РІРµСЂСЃРёСЏ {info_payload['latest']} (СѓСЃС‚Р°РЅРѕРІР»РµРЅР° {info_payload['current']})."
                )
                if info_payload.get("notes"):
                    st.markdown(info_payload["notes"])
            else:
                st.info(f"РЈСЃС‚Р°РЅРѕРІР»РµРЅР° РїРѕСЃР»РµРґРЅСЏСЏ РІРµСЂСЃРёСЏ {info_payload['current']}.")

        with st.expander("рџ›  Р¤РѕСЂРјР°С‚ РјР°РЅРёС„РµСЃС‚Р° latest.json"):
            st.code(
                json.dumps(
                    {
                        "version": "1.1.0",
                        "url": "https://example.com/protector-1.1.0.zip",
                        "sha256": "РЅРµРѕР±СЏР·Р°С‚РµР»СЊРЅРѕ",
                        "notes": "Р§С‚Рѕ РЅРѕРІРѕРіРѕ",
                        "published_at": "2026-12-01",
                    },
                    ensure_ascii=False,
                    indent=2,
                ),
                language="json",
            )

if st.session_state.get("flash"):
    st.toast(st.session_state.pop("flash"))

