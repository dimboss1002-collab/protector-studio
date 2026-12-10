"""PROTECTOR — студия реставрации дисков и бережного шиномонтажа.

Streamlit-панель приёмщика: AI-консультант, касса с расчётом ЗП,
журнал операций и синхронизация ведомости с Excel на Яндекс Диске.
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
    page_title="PROTECTOR — студия дисков",
    page_icon="🛞",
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
        st.session_state.sync_message = ("ok", f"Excel обновлён: {result.path} · строк: {result.rows}")
        return True
    except ExcelFileLockedError as exc:
        st.session_state.sync_message = ("warn", str(exc))
    except ExcelSyncError as exc:
        st.session_state.sync_message = ("warn", f"Синхронизация не выполнена: {exc}")
    except Exception as exc:  # noqa: BLE001 — показываем причину приёмщику
        st.session_state.sync_message = ("warn", f"Ошибка синхронизации: {type(exc).__name__}: {exc}")
    return False


def show_sync_message() -> None:
    payload = st.session_state.get("sync_message")
    if not payload:
        return
    kind, text = payload
    if kind == "ok":
        st.success(text, icon="🟢")
    else:
        st.warning(text, icon="🟠")


def money_ru(value: float) -> str:
    return f"{value:,.0f}".replace(",", " ") + " ₽"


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
        "Этапов работ",
        min_value=1,
        max_value=5,
        step=1,
        key=f"{prefix}_count",
        help="Один заказ может включать до пяти этапов разным мастерам",
    )
    control[1].markdown(
        f"<div class='chip' style='margin-top:1.9rem'>Этапов: {int(count)}</div>",
        unsafe_allow_html=True,
    )

    head = st.columns([1.1, 2.2, 2.2, 1.6, 1.5])
    head[0].markdown("<span class='stage-title'>Этап</span>", unsafe_allow_html=True)
    head[1].markdown("<span class='stage-title'>Вид работы</span>", unsafe_allow_html=True)
    head[2].markdown("<span class='stage-title'>Мастер</span>", unsafe_allow_html=True)
    head[3].markdown("<span class='stage-title'>Сумма этапа, ₽</span>", unsafe_allow_html=True)
    head[4].markdown("<span class='stage-title'>ЗП мастера</span>", unsafe_allow_html=True)

    stages: list[dict[str, Any]] = []
    for index in range(int(count)):
        cols = st.columns([1.1, 2.2, 2.2, 1.6, 1.5])
        cols[0].markdown(f"**{index + 1}**")
        work_type = cols[1].selectbox(
            "Вид работы",
            WORK_TYPES,
            key=f"{prefix}_work_{index}",
            label_visibility="collapsed",
        )
        options = list(master_names)
        current_master = ss.get(f"{prefix}_master_{index}") or ""
        if current_master and current_master not in options:
            options.append(current_master)
        if not options:
            cols[2].warning("Добавьте мастера в справочнике")
            master_name = ""
        else:
            if current_master not in options:
                ss[f"{prefix}_master_{index}"] = options[0]
            master_name = cols[2].selectbox(
                "Мастер",
                options,
                key=f"{prefix}_master_{index}",
                label_visibility="collapsed",
            )
        stage_amount = cols[3].number_input(
            "Сумма этапа",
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
                "Вручную",
                key=f"{prefix}_manual_{index}",
                help="Поправить сумму ЗП мастеру вручную",
            )
            if manual:
                if f"{prefix}_manual_amt_{index}" not in ss:
                    ss[f"{prefix}_manual_amt_{index}"] = float(auto_salary)
                manual_amount = st.number_input(
                    "ЗП",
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
    st.markdown("### 🛞 PROTECTOR")
    st.caption("Студия реставрации дисков и бережного шиномонтажа")
    if stats["sync_dirty"]:
        st.markdown("<span class='chip warn'>● Excel ждёт синхронизации</span>", unsafe_allow_html=True)
    else:
        st.markdown("<span class='chip ok'>● Excel синхронизирован</span>", unsafe_allow_html=True)
    if stats["sync_at"]:
        st.caption(f"Последняя запись: {datetime.fromisoformat(stats['sync_at']).strftime('%d.%m %H:%M')}")
    if st.button("🔄 Синхронизировать Excel", width="stretch", type="primary"):
        run_sync()
        st.rerun()

    st.divider()
    st.metric("Приход сегодня", money_ru(stats["today_income"]), f"{stats['today_operations']} операций")
    st.metric("Приход за месяц", money_ru(stats["month_income"]), f"ЗП: {money_ru(stats['month_salary'])}")
    st.metric("Остаётся студии", money_ru(stats["month_margin"]))

    st.divider()
    st.markdown("**Фоновый бот**")
    bot_status = bot.status()
    st.markdown(
        f"<div class='side-item'>Telegram: <b>{bot_status['telegram']}</b><br>"
        f"Авито: <b>{bot_status['avito']}</b><br>"
        f"ВК: <b>{bot_status['vk']}</b><br>"
        f"Обработано: <b>{bot_status['telegram_handled']}</b></div>",
        unsafe_allow_html=True,
    )
    if st.button("▶️ Запустить бота", width="stretch"):
        started = bot.start()
        st.toast(f"Каналы: {started}")
    if bot_status.get("telegram_error"):
        st.caption(f"⚠️ {bot_status['telegram_error'][:120]}")

    st.divider()
    st.markdown(
        f"<div class='side-item'><b>Мясокомбинатский проезд, 14к1</b><br>"
        f"Чебоксары · 8 (8352) 59-07-99<br>Гарантия 2 года</div>",
        unsafe_allow_html=True,
    )
    st.caption(f"Excel: {config.excel_path}")

# ---------------------------------------------------------------------- header
st.markdown(
    """
<div class="brand-bar">
  <div>
    <div class="brand-mark">PROTE<span>CTOR</span></div>
    <div class="brand-sub">Студия реставрации дисков и бережного шиномонтажа · Чебоксары</div>
  </div>
  <div class="brand-meta">
    <div><b>Адрес</b>Мясокомбинатский проезд, 14к1</div>
    <div><b>Телефон</b>8 (8352) 59-07-99</div>
    <div><b>Гарантия</b>2 года на работы</div>
  </div>
</div>
""",
    unsafe_allow_html=True,
)

tab_chat, tab_cash, tab_journal, tab_settings = st.tabs(
    [
        "💬 AI-Консультант клиентов (Тест и Чаты)",
        "💰 Касса: Приход и расчёт ЗП",
        "📊 Журнал операций и ЗП мастеров",
        "⚙️ Справочники, Прайс и Обновление",
    ]
)

masters_all = db.list_masters()
masters_active = [item for item in masters_all if item["active"]] or masters_all
price_book = PriceBook(db)

# ==========================================================================
# 1. AI-КОНСУЛЬТАНТ
# ==========================================================================
with tab_chat:
    left, right = st.columns([0.32, 0.68], gap="large")
    with left:
        st.subheader("Диалоги")
        if st.button("➕ Новый диалог", width="stretch", type="primary"):
            st.session_state.chat_session = db.create_chat_session(channel="web")
            st.rerun()
        sessions = db.list_chat_sessions()
        if not sessions:
            st.caption("Пока нет диалогов. Напишите первое сообщение — клиент появится в списке.")
        for session in sessions:
            label = f"{session['title'][:34]} · {session['messages']}"
            active = st.session_state.get("chat_session") == session["id"]
            if st.button(
                ("● " if active else "") + label,
                key=f"sess_{session['id']}",
                width="stretch",
            ):
                st.session_state.chat_session = session["id"]
                st.rerun()
            st.caption(f"{session['channel']} · {session['updated_at'][:16].replace('T', ' ')}")

        st.divider()
        st.markdown("**Быстрые вопросы для теста**")
        samples = [
            "Сколько стоит покраска R19 в оригинал?",
            "Есть задиры на R17, что посоветуете?",
            "Нужен шиномонтаж на кроссовер R18",
        ]
        for sample in samples:
            if st.button(sample, key=f"sample_{abs(hash(sample))}", width="stretch"):
                st.session_state.test_message = sample
                st.rerun()
        st.caption(
            f"Режим: {'🟢 live · ' + str(config.get('ai.active_provider')) if consultant.is_live else '🟡 демо (ключ AI не задан)'}"
        )

    with right:
        st.subheader("Переписка с клиентом")
        st.markdown(
            "<div class='section-note'>Консультант знает актуальный прайс из базы, "
            "уточняет радиус и состояние дисков, сохраняет заявку и отправляет её в Telegram.</div>",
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
                    "Здравствуйте! Это PROTECTOR — вернём дискам заводской вид. "
                    "Подскажите радиус и что нужно сделать: покраска, проточка, правка или шиномонтаж?"
                )
            for message in messages:
                with st.chat_message(message["role"]):
                    st.markdown(message["content"])
        prompt = st.chat_input("Сообщение клиента…")
        if st.session_state.test_message:
            prompt = st.session_state.test_message
            st.session_state.test_message = ""
        if prompt:
            db.add_chat_message(session_id, "user", prompt)
            history = db.chat_history_for_ai(session_id, limit=16)
            if history and history[-1]["content"] == prompt:
                history = history[:-1]
            with st.spinner("Приёмщик печатает…"):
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
                st.success(f"Заявка №{booking_id} сохранена и отправлена в Telegram.", icon="✅")
            else:
                st.info(
                    f"Заявка №{booking_id} сохранена локально. Уведомление не отправлено: {error}",
                    icon="📝",
                )
        if st.session_state.get("last_ai_error"):
            st.caption(f"AI-шлюз недоступен, ответил встроенный сценарий: {st.session_state.last_ai_error}")

        with st.expander("🧪 Параметры AI-шлюза"):
            st.write(
                {
                    "Провайдер": config.get("ai.active_provider"),
                    "Base URL": config.provider().get("base_url"),
                    "Модель": config.provider().get("model"),
                    "Температура": config.get("ai.temperature"),
                    "Ключ задан": consultant.is_live,
                }
            )
            st.caption("Ключи и модели меняются во вкладке «⚙️ Справочники, Прайс и Обновление».")

        with st.expander("🆕 Последние заявки"):
            bookings = db.list_bookings(limit=8)
            if not bookings:
                st.caption("Пока нет заявок из чата.")
            for item in bookings:
                status = "✅ уведомлено" if item["notified"] else "📝 локально"
                st.markdown(
                    f"**№{item['id']} · {item['name'] or 'без имени'}** · {item['phone'] or '—'}  \n"
                    f"{item['service']} {item['radius']} · {item['created_at'][:16].replace('T', ' ')} · {status}"
                )

# ==========================================================================
# 2. КАССА
# ==========================================================================
with tab_cash:
    st.subheader("Приход от клиента")
    st.markdown(
        "<div class='section-note'>Заполните данные заказа, распределите работы по мастерам — "
        "ЗП посчитается автоматически по ставке из справочника. Сумму можно поправить вручную.</div>",
        unsafe_allow_html=True,
    )
    cash_left, cash_right = st.columns([0.58, 0.42], gap="large")
    with cash_left:
        with st.container(border=True):
            row1 = st.columns([1, 1.2])
            cash_date = row1[0].date_input("Дата операции", value=date.today(), key="cash_date")
            payment = row1[1].selectbox("Способ оплаты", PAYMENT_METHODS, key="cash_payment")
            row2 = st.columns([1, 1])
            client = row2[0].text_input("Клиент", placeholder="Сергей", key="cash_client")
            car = row2[1].text_input("Автомобиль", placeholder="Suzuki Vitara, R19", key="cash_car")
            order_description = st.text_input(
                "Описание заказа",
                placeholder="Диски R19, австрийское серебро, ремонт скола",
                key="cash_order",
            )
            row3 = st.columns([1, 1.4])
            amount = row3[0].number_input(
                "Сумма прихода, ₽",
                min_value=0.0,
                step=500.0,
                format="%.2f",
                key="cash_amount",
            )
            comment = row3[1].text_input(
                "Комментарий приёмщика", placeholder="Предоплата 50%", key="cash_comment"
            )

    with cash_right:
        with st.container(border=True):
            st.markdown("**Работы по мастерам**")
            st.caption(
                "Сумма этапа — база для процента. Кнопки ниже быстро разнесут "
                "приход по этапам, дальше поправьте вручную."
            )
            top = st.columns(2)
            if top[0].button("⚖️ Поровну", width="stretch"):
                share = round(float(amount) / max(1, int(st.session_state.get("cash_count", 1))), 2)
                for index in range(5):
                    st.session_state[f"cash_amount_{index}"] = share if index < int(
                        st.session_state.get("cash_count", 1)
                    ) else 0.0
                st.rerun()
            if top[1].button("🎯 Всё на 1-й этап", width="stretch"):
                for index in range(5):
                    st.session_state[f"cash_amount_{index}"] = float(amount) if index == 0 else 0.0
                st.rerun()
            st.caption(
                "ЗП считается по ставке мастера из справочника: процент от суммы этапа "
                "или фиксированная сумма за этап."
            )

    st.markdown("##### Распределение работ")
    stages = render_stages("cash", masters_active)
    stage_sum, salary_sum = stage_totals(stages)
    rest = float(amount) - salary_sum
    st.markdown(
        f"<div class='total-line'><span>Сумма прихода</span><b>{money_ru(float(amount))}</b></div>"
        f"<div class='total-line'><span>Распределено по этапам</span><b>{money_ru(stage_sum)}</b></div>"
        f"<div class='total-line'><span>ЗП мастерам</span><b>{money_ru(salary_sum)}</b></div>"
        f"<div class='total-line'><span>Остаётся студии</span><b>{money_ru(rest)}</b></div>",
        unsafe_allow_html=True,
    )
    if stage_sum > float(amount) + 0.01:
        st.info("Сумма этапов больше прихода — проверьте распределение. Сохранить всё равно можно.")
    if stage_sum <= 0.01 and float(amount) > 0:
        st.warning("Суммы этапов равны нулю: процентная ЗП будет нулевой. Нажмите «Всё на 1-й».")

    action = st.columns([1.1, 1, 1.2])
    save_clicked = action[0].button(
        "Провести приход и записать в таблицу",
        type="primary",
        width="stretch",
    )
    sync_only = action[1].button("🔄 Только Excel", width="stretch")
    if action[2].button("🧹 Очистить форму", width="stretch"):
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
                raise ValueError("Укажите клиента")
            if float(amount) <= 0:
                raise ValueError("Сумма прихода должна быть больше нуля")
            for index, stage in enumerate(stages):
                if not stage["master_name"]:
                    raise ValueError(f"Для этапа {index + 1} не выбран мастер")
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
                f"Операция {operation['operation_id']} проведена. "
                + ("Excel обновлён." if synced else "Excel обновится после закрытия файла в Excel.")
            )
            st.rerun()
        except (ValueError, KeyError) as exc:
            st.error(f"Не удалось сохранить: {exc}")
        except Exception as exc:  # noqa: BLE001
            st.error(f"Ошибка базы данных: {type(exc).__name__}: {exc}")

# ==========================================================================
# 3. ЖУРНАЛ
# ==========================================================================
with tab_journal:
    st.subheader("Журнал операций и зарплат")
    presets = {
        "Сегодня": (date.today(), date.today()),
        "7 дней": (date.today() - timedelta(days=6), date.today()),
        "Текущий месяц": (date.fromisoformat(month_start_iso()), date.today()),
        "Прошлый месяц": (
            (date.today().replace(day=1) - timedelta(days=1)).replace(day=1),
            date.today().replace(day=1) - timedelta(days=1),
        ),
        "Свои даты": None,
    }
    filter_row = st.columns([1.3, 1.2, 1.2, 1.8])
    preset = filter_row[0].selectbox("Период", list(presets), index=2, key="journal_preset")
    if presets[preset] is None:
        start_date = filter_row[1].date_input(
            "С", value=date.fromisoformat(month_start_iso()), key="journal_start"
        )
        end_date = filter_row[2].date_input("По", value=date.today(), key="journal_end")
    else:
        start_date, end_date = presets[preset]
        filter_row[1].date_input("С", value=start_date, key="journal_start_view", disabled=True)
        filter_row[2].date_input("По", value=end_date, key="journal_end_view", disabled=True)
    search = filter_row[3].text_input(
        "Поиск по клиенту, авто или номеру", placeholder="Сергей, Suzuki, OP-", key="journal_search"
    )

    summary = db.summary(start_date, end_date)
    metric_cols = st.columns(4)
    metric_cols[0].metric("Приход", money_ru(summary["income_total"]), f"{summary['operations']} операций")
    metric_cols[1].metric("Начислено ЗП", money_ru(summary["salary_total"]), f"{summary['salary_entries']} начислений")
    metric_cols[2].metric("Маржа", money_ru(summary["margin"]))
    metric_cols[3].metric("Средний чек", money_ru(summary["average_check"]))

    chart_cols = st.columns(2)
    with chart_cols[0]:
        st.markdown("**По способам оплаты**")
        if summary["by_payment"]:
            payment_df = pd.DataFrame(
                [
                    {
                        "Способ": item["payment_method"],
                        "Сумма": float(item["total"]),
                        "Операций": item["operations"],
                    }
                    for item in summary["by_payment"]
                ]
            )
            st.dataframe(
                payment_df,
                width="stretch",
                hide_index=True,
                column_config={"Сумма": st.column_config.NumberColumn(format="%d ₽")},
            )
        else:
            st.caption("Нет приходов за период.")
    with chart_cols[1]:
        st.markdown("**ЗП по мастерам**")
        if summary["by_master"]:
            master_df = pd.DataFrame(
                [
                    {"Мастер": item["master_name"], "ЗП": float(item["total"]), "Начислений": item["entries"]}
                    for item in summary["by_master"]
                ]
            )
            st.dataframe(
                master_df,
                width="stretch",
                hide_index=True,
                column_config={"ЗП": st.column_config.NumberColumn(format="%d ₽")},
            )
        else:
            st.caption("Нет начислений за период.")

    st.divider()
    operations = db.list_operations(start_date, end_date, search=search)
    st.markdown(f"**Операции за период: {len(operations)}**")
    if not operations:
        st.info("За выбранный период операций нет. Проведите приход во вкладке «Касса».")

    for operation in operations:
        salary_total = sum(float(item["amount"]) for item in operation["salaries"])
        title = (
            f"{operation['date'][8:10]}.{operation['date'][5:7]} · {operation['client']} · "
            f"{money_ru(float(operation['amount']))} · ЗП {money_ru(salary_total)} · {operation['operation_id']}"
        )
        with st.expander(title):
            info_cols = st.columns([1, 1, 1, 1])
            info_cols[0].markdown(f"**Клиент**  \n{operation['client']}")
            info_cols[1].markdown(f"**Автомобиль**  \n{operation['car'] or '—'}")
            info_cols[2].markdown(f"**Оплата**  \n{operation['payment_method']}")
            info_cols[3].markdown(f"**Комментарий**  \n{operation['comment'] or '—'}")
            st.caption(operation["order_description"])

            edit_key = f"edit_{operation['operation_id']}"
            if st.session_state.get("journal_edit") == operation["operation_id"]:
                with st.container(border=True):
                    st.markdown("#### Редактирование операции")
                    edit_cols = st.columns([1, 1, 1])
                    new_date = edit_cols[0].date_input(
                        "Дата", value=parse_day(operation["date"]), key=f"{edit_key}_date"
                    )
                    new_payment = edit_cols[1].selectbox(
                        "Способ оплаты",
                        PAYMENT_METHODS,
                        index=PAYMENT_METHODS.index(operation["payment_method"])
                        if operation["payment_method"] in PAYMENT_METHODS
                        else 0,
                        key=f"{edit_key}_payment",
                    )
                    new_amount = edit_cols[2].number_input(
                        "Сумма, ₽",
                        min_value=0.0,
                        step=500.0,
                        format="%.2f",
                        value=float(operation["amount"]),
                        key=f"{edit_key}_amount",
                    )
                    name_cols = st.columns(2)
                    new_client = name_cols[0].text_input(
                        "Клиент", value=operation["client"], key=f"{edit_key}_client"
                    )
                    new_car = name_cols[1].text_input(
                        "Автомобиль", value=operation["car"], key=f"{edit_key}_car"
                    )
                    new_order = st.text_input(
                        "Описание заказа",
                        value=operation["order_description"],
                        key=f"{edit_key}_order",
                    )
                    new_comment = st.text_input(
                        "Комментарий", value=operation["comment"], key=f"{edit_key}_comment"
                    )
                    edit_stages = render_stages(
                        edit_key, masters_active, defaults=operation["salaries"]
                    )
                    edit_sum, edit_salary = stage_totals(edit_stages)
                    st.caption(
                        f"Этапов: {len(edit_stages)} · распределено {money_ru(edit_sum)} · "
                        f"ЗП {money_ru(edit_salary)}"
                    )
                    buttons = st.columns([1, 1, 1, 1])
                    if buttons[0].button(
                        "💾 Сохранить", type="primary", key=f"{edit_key}_save", width="stretch"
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
                                f"Операция {operation['operation_id']} обновлена, Excel перезаписан."
                                if run_sync()
                                else f"Операция {operation['operation_id']} обновлена. Excel ждёт синхронизации."
                            )
                            st.rerun()
                        except Exception as exc:  # noqa: BLE001
                            st.error(f"Не сохранилось: {type(exc).__name__}: {exc}")
                    if buttons[1].button("↩️ Отмена", key=f"{edit_key}_cancel", width="stretch"):
                        reset_stages(edit_key)
                        st.session_state.journal_edit = None
                        st.rerun()
                    if buttons[2].button(
                        "🗑 Удалить операцию", key=f"{edit_key}_delete", width="stretch"
                    ):
                        db.delete_operation(operation["operation_id"])
                        reset_stages(edit_key)
                        st.session_state.journal_edit = None
                        st.session_state.flash = (
                            f"Операция {operation['operation_id']} удалена, Excel перезаписан."
                            if run_sync()
                            else f"Операция {operation['operation_id']} удалена. Excel ждёт синхронизации."
                        )
                        st.rerun()
            else:
                if operation["salaries"]:
                    stage_df = pd.DataFrame(
                        [
                            {
                                "Вид работы": item["work_type"],
                                "Мастер": item["master_name"],
                                "База, ₽": float(item["stage_amount"]),
                                "Ставка": (
                                    f"{float(item['salary_rate']):g}%"
                                    if item["salary_type"] == "percent"
                                    else f"фикс {money_ru(float(item['salary_rate']))}"
                                ),
                                "ЗП, ₽": float(item["amount"]),
                                "Вручную": "да" if item["manual_override"] else "",
                            }
                            for item in operation["salaries"]
                        ]
                    )
                    st.dataframe(
                        stage_df,
                        width="stretch",
                        hide_index=True,
                        column_config={
                            "База, ₽": st.column_config.NumberColumn(format="%d ₽"),
                            "ЗП, ₽": st.column_config.NumberColumn(format="%d ₽"),
                        },
                    )
                else:
                    st.caption("Нет начислений ЗП по этой операции.")
                action_cols = st.columns([1, 1, 3])
                if action_cols[0].button(
                    "✏️ Редактировать", key=f"open_{operation['operation_id']}", width="stretch"
                ):
                    reset_stages(edit_key)
                    st.session_state.journal_edit = operation["operation_id"]
                    st.rerun()
                if action_cols[1].button(
                    "🗑 Удалить", key=f"del_{operation['operation_id']}", width="stretch"
                ):
                    db.delete_operation(operation["operation_id"])
                    synced = run_sync()
                    st.session_state.flash = (
                        f"Операция {operation['operation_id']} удалена. "
                        + ("Excel перезаписан." if synced else "Excel ждёт синхронизации.")
                    )
                    st.rerun()

# ==========================================================================
# 4. СПРАВОЧНИКИ
# ==========================================================================
with tab_settings:
    price_tab, masters_tab, settings_tab, excel_tab, update_tab = st.tabs(
        ["💵 Прайс-лист", "👥 Мастера и ЗП", "🔑 Настройки и AI", "📁 Excel и резервные копии", "⬆️ Обновление"]
    )

    # ---------------------------------------------------------------- price
    with price_tab:
        st.subheader("Прайс-лист студии")
        st.markdown(
            "<div class='section-note'>Этот прайс — единственный источник цен и для интерфейса, и для AI. "
            "Измените цену и сохраните: консультант сразу начнёт называть новые цифры.</div>",
            unsafe_allow_html=True,
        )
        categories = ["Все категории"] + db.price_categories()
        view = st.columns([1.2, 1.6, 1.2])
        selected_category = view[0].selectbox("Категория", categories, key="price_cat")
        price_search = view[1].text_input("Поиск по услуге или размеру", key="price_search")
        st.caption(f"Строк в прайсе: {len(db.list_price_items())}")

        rows = db.list_price_items(
            None if selected_category == "Все категории" else selected_category,
            price_search or None,
        )
        price_df = pd.DataFrame(
            [
                {
                    "id": item["id"],
                    "Категория": item["category"],
                    "Услуга": item["service"],
                    "Вариант": item["variant"],
                    "Размер": item["size"],
                    "Цена, ₽": float(item["price"]),
                    "Приписка": item["price_note"],
                    "Описание": item["description"],
                    "Ед.": item["unit"],
                }
                for item in rows
            ]
        )
        if price_df.empty:
            st.info("Ничего не найдено — измените фильтр или добавьте услугу ниже.")
        edited = st.data_editor(
            price_df,
            width="stretch",
            hide_index=True,
            num_rows="dynamic",
            key="price_editor",
            disabled=["id"],
            column_config={
                "id": st.column_config.NumberColumn("ID", width="small"),
                "Цена, ₽": st.column_config.NumberColumn(format="%d ₽", min_value=0, step=50),
                "Описание": st.column_config.TextColumn(width="large"),
            },
            height=520,
        )
        save_cols = st.columns([1.1, 1.1, 2.4])
        if save_cols[0].button("💾 Сохранить прайс", type="primary", width="stretch"):
            original_ids = {int(item["id"]) for item in rows}
            kept_ids: set[int] = set()
            added = updated = 0
            try:
                for _, row in edited.iterrows():
                    raw_id = row.get("id")
                    is_new = pd.isna(raw_id)
                    values = {
                        "category": str(row.get("Категория") or "").strip(),
                        "service": str(row.get("Услуга") or "").strip(),
                        "variant": str(row.get("Вариант") or "").strip() or "—",
                        "size": str(row.get("Размер") or "").strip(),
                        "price": float(row.get("Цена, ₽") or 0),
                        "price_note": str(row.get("Приписка") or "").strip(),
                        "description": str(row.get("Описание") or "").strip(),
                        "unit": str(row.get("Ед.") or "").strip(),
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
                st.session_state.flash = f"Прайс сохранён: +{added}, изменено {updated}, удалено {removed}."
                st.rerun()
            except Exception as exc:  # noqa: BLE001
                st.error(f"Не удалось сохранить прайс: {type(exc).__name__}: {exc}")
        if save_cols[1].button("↩️ Отменить правки", width="stretch"):
            st.rerun()
        with st.expander("➕ Добавить услугу вручную"):
            with st.form("add_price_form", clear_on_submit=True):
                form_cols = st.columns(2)
                new_category = form_cols[0].text_input("Категория", placeholder="Доп. услуги")
                new_service = form_cols[0].text_input("Услуга", placeholder="Полировка дисков")
                new_variant = form_cols[0].text_input("Вариант", placeholder="Стандарт")
                new_size = form_cols[1].text_input("Размер", placeholder="R19")
                new_price = form_cols[1].number_input("Цена, ₽", min_value=0.0, step=100.0)
                new_unit = form_cols[1].text_input("Единица", placeholder="комплект")
                new_note = st.text_input("Приписка к цене", placeholder="от")
                new_description = st.text_area("Описание", height=80)
                if st.form_submit_button("Добавить в прайс", type="primary"):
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
                        st.session_state.flash = "Услуга добавлена в прайс."
                        st.rerun()
                    except Exception as exc:  # noqa: BLE001
                        st.error(f"Не добавлено: {exc}")

    # -------------------------------------------------------------- masters
    with masters_tab:
        st.subheader("Мастера и ставки ЗП")
        st.caption(
            "Процент считается от суммы этапа, фиксированная ставка начисляется за этап целиком. "
            "Мастера, у которого уже есть начисления, нельзя удалить — только отключить."
        )
        masters_df = pd.DataFrame(
            [
                {
                    "id": item["id"],
                    "Имя": item["name"],
                    "Специализация": item["specialization"],
                    "Тип ставки": "percent" if item["salary_type"] == "percent" else "fixed",
                    "Ставка": float(item["salary_value"]),
                    "Активен": bool(item["active"]),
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
                "Тип ставки": st.column_config.SelectboxColumn(
                    "Тип ставки", options=["percent", "fixed"], required=True
                ),
                "Ставка": st.column_config.NumberColumn(
                    "Ставка (% или ₽)", min_value=0.0, step=1.0, format="%.1f"
                ),
                "Активен": st.column_config.CheckboxColumn("Активен"),
            },
        )
        master_actions = st.columns([1.1, 1.1, 2.4])
        if master_actions[0].button("💾 Сохранить мастеров", type="primary", width="stretch"):
            original_ids = {int(item["id"]) for item in masters_all}
            kept: set[int] = set()
            added = updated = removed = 0
            try:
                for _, row in edited_masters.iterrows():
                    name = str(row.get("Имя") or "").strip()
                    if not name:
                        continue
                    salary_type = str(row.get("Тип ставки") or "percent").strip().lower()
                    if salary_type not in {"percent", "fixed"}:
                        salary_type = "percent"
                    values = {
                        "name": name,
                        "specialization": str(row.get("Специализация") or "").strip(),
                        "salary_type": salary_type,
                        "salary_value": float(row.get("Ставка") or 0),
                        "active": bool(row.get("Активен", True)),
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
                    f"Мастера сохранены: +{added}, изменено {updated}, удалено {removed}. "
                    "Отключённые остались в истории начислений."
                )
                st.rerun()
            except Exception as exc:  # noqa: BLE001
                st.error(f"Не удалось сохранить: {type(exc).__name__}: {exc}")
        if master_actions[1].button("↩️ Отменить", width="stretch"):
            st.rerun()

        st.divider()
        st.markdown("**Быстрое добавление мастера**")
        with st.form("quick_master", clear_on_submit=True):
            q_cols = st.columns([1.4, 1.4, 1, 1])
            q_name = q_cols[0].text_input("Имя")
            q_spec = q_cols[1].text_input("Специализация", placeholder="Покраска")
            q_type = q_cols[2].selectbox("Тип ставки", ["percent", "fixed"])
            q_value = q_cols[3].number_input("Ставка", min_value=0.0, step=1.0)
            if st.form_submit_button("Добавить мастера", type="primary"):
                try:
                    db.add_master(q_name, q_spec, q_type, q_value)
                    st.session_state.flash = f"Мастер {q_name} добавлен."
                    st.rerun()
                except Exception as exc:  # noqa: BLE001
                    st.error(f"Не добавлено: {exc}")

    # ------------------------------------------------------------- settings
    with settings_tab:
        st.subheader("Настройки студии и AI-шлюза")
        with st.form("settings_form"):
            studio = config.get("studio", {})
            st.markdown("**Студия**")
            s_cols = st.columns(2)
            s_name = s_cols[0].text_input("Название", value=studio.get("name", "PROTECTOR"))
            s_city = s_cols[1].text_input("Город", value=studio.get("city", "Чебоксары"))
            s_address = s_cols[0].text_input(
                "Адрес", value=studio.get("address", "Мясокомбинатский проезд, 14к1")
            )
            s_phone = s_cols[1].text_input("Телефон", value=studio.get("phone", "8 (8352) 59-07-99"))
            s_hours = s_cols[0].text_input(
                "График", value=studio.get("work_hours", "Ежедневно, 09:00–20:00")
            )
            s_warranty = s_cols[1].text_input("Гарантия", value=studio.get("warranty", "2 года"))

            st.markdown("**AI-провайдеры**")
            providers = config.get("ai.providers", {})
            active_provider = st.selectbox(
                "Активный шлюз",
                list(providers),
                index=list(providers).index(config.get("ai.active_provider", "aitunnel"))
                if config.get("ai.active_provider") in providers
                else 0,
                format_func=lambda name: f"{name} · {providers[name].get('base_url')}",
            )
            provider_inputs: dict[str, dict[str, Any]] = {}
            for name, provider in providers.items():
                with st.expander(f"{provider.get('title', name)} — {provider.get('base_url')}"):
                    p_cols = st.columns([1.3, 1.1])
                    api_key = p_cols[0].text_input(
                        "API-ключ",
                        value=str(provider.get("api_key", "")),
                        type="password",
                        key=f"key_{name}",
                    )
                    model = p_cols[1].text_input(
                        "Модель", value=str(provider.get("model", "")), key=f"model_{name}"
                    )
                    base_url = p_cols[0].text_input(
                        "Base URL", value=str(provider.get("base_url", "")), key=f"url_{name}"
                    )
                    enabled = p_cols[1].checkbox(
                        "Включён", value=bool(provider.get("enabled", True)), key=f"enabled_{name}"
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
                "Температура", 0.0, 1.0, float(config.get("ai.temperature", 0.35)), 0.05
            )
            max_tokens = t_cols[1].number_input(
                "Максимум токенов", 256, 4000, int(config.get("ai.max_tokens", 1200)), 64
            )

            st.markdown("**Уведомления и каналы**")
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
                "Авито client_id", value=str(config.get("avito.client_id", ""))
            )
            avito_secret = n_cols[1].text_input(
                "Авито client_secret",
                value=str(config.get("avito.client_secret", "")),
                type="password",
            )
            avito_token = n_cols[0].text_input(
                "Авито access_token",
                value=str(config.get("avito.access_token", "")),
                type="password",
            )
            vk_token = n_cols[1].text_input(
                "ВК токен группы",
                value=str(config.get("vk.access_token", "")),
                type="password",
            )
            vk_group = n_cols[0].text_input("ВК group_id", value=str(config.get("vk.group_id", "")))
            vk_admin = n_cols[1].text_input(
                "ВК admin_user_id", value=str(config.get("vk.admin_user_id", ""))
            )

            st.markdown("**Excel и обновление**")
            e_cols = st.columns([2, 1])
            excel_path = e_cols[0].text_input(
                "Путь к Excel на Яндекс Диске", value=str(config.get("excel_path", ""))
            )
            update_url = e_cols[1].text_input(
                "URL обновления (latest.json)", value=str(config.get("update_url", ""))
            )

            if st.form_submit_button("💾 Сохранить настройки", type="primary"):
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
                    st.session_state.flash = "Настройки сохранены."
                    st.rerun()
                except Exception as exc:  # noqa: BLE001
                    st.error(f"Не сохранено: {type(exc).__name__}: {exc}")

        st.divider()
        st.markdown("**Проверка Telegram**")
        t_cols = st.columns([1, 3])
        if t_cols[0].button("Отправить тест", width="stretch"):
            ok, error = send_test_notification(db, config)
            if ok:
                st.success("Тестовое сообщение отправлено.")
            else:
                st.warning(f"Не отправлено: {error}")

        with st.expander("📋 Текущий config.json (без секретов)"):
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
        st.subheader("Excel-ведомость на Яндекс Диске")
        excel_path = config.excel_path
        exists = excel_path.exists()
        info_cols = st.columns([1.6, 1, 1])
        info_cols[0].markdown(f"**Путь**  \n`{excel_path}`")
        info_cols[1].markdown(
            f"**Файл**  \n{'существует' if exists else 'ещё не создан'}\n\n"
            f"{excel_path.stat().st_size // 1024 if exists else 0} КБ"
        )
        sync_state = db.get_sync_state()
        info_cols[2].markdown(
            f"**Синхронизация**  \n{'ожидает' if sync_state['dirty'] else 'актуальна'}\n\n"
            f"{(sync_state['last_sync_at'] or '—')[:16].replace('T', ' ')}"
        )
        if sync_state.get("last_error"):
            st.warning(sync_state["last_error"])

        excel_actions = st.columns([1.1, 1.1, 1.4])
        if excel_actions[0].button("🔄 Перезаписать Excel", type="primary", width="stretch"):
            if run_sync():
                st.rerun()
        data = make_sync().read_bytes()
        excel_actions[1].download_button(
            "⬇️ Скачать .xlsx",
            data=data or b"",
            file_name=excel_path.name or "protector.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
            disabled=not data,
        )
        if excel_actions[2].button("📂 Открыть папку", width="stretch"):
            try:
                import os

                os.startfile(str(excel_path.parent))  # noqa: S606 — Windows-приёмщик
            except Exception as exc:  # noqa: BLE001
                st.caption(f"Не удалось открыть папку: {exc}")

        st.caption(
            "Файл пересобирается из SQLite целиком: листы «Ведомость», «Приходы», «ЗП», «Сводка». "
            "Перед записью создаётся резервная копия, открытый в Excel файл не перезаписывается."
        )
        backups = sorted(
            config.backup_dir.glob("*.xlsx"), key=lambda item: item.stat().st_mtime, reverse=True
        )[:12]
        if backups:
            st.markdown("**Резервные копии**")
            st.dataframe(
                pd.DataFrame(
                    [
                        {
                            "Файл": item.name,
                            "Изменён": datetime.fromtimestamp(item.stat().st_mtime).strftime(
                                "%d.%m.%Y %H:%M"
                            ),
                            "КБ": item.stat().st_size // 1024,
                        }
                        for item in backups
                    ]
                ),
                width="stretch",
                hide_index=True,
            )
        else:
            st.caption("Резервных копий пока нет — они появятся при первой записи.")

    # --------------------------------------------------------------- update
    with update_tab:
        st.subheader("Обновление приложения")
        st.caption(
            "Приложение проверяет манифест по update_url, скачивает ZIP с новой версией и "
            "бережно распаковывает его поверх кода. config.json, база и Excel не затрагиваются."
        )
        updater = Updater(config)
        u_cols = st.columns([1.2, 1.2, 2])
        st.markdown(
            f"<div class='chip'>Текущая версия: {updater.current_version}</div>",
            unsafe_allow_html=True,
        )
        st.write("")
        if u_cols[0].button("🔍 Проверить обновление", type="primary", width="stretch"):
            st.session_state.update_info = updater.check().as_dict()
        if u_cols[1].button("🔄 Обновить сейчас", width="stretch"):
            try:
                info = updater.check()
                st.session_state.update_info = info.as_dict()
                if not info.available or not info.url:
                    st.info("Новых версий нет.")
                else:
                    archive = updater.download(info.url)
                    result = updater.apply(archive)
                    st.success(
                        f"Обновление {info.latest} установлено. Файлов: {result['files']}, "
                        f"резервная копия: {result['backup_dir']}. {updater.restart_hint()}"
                    )
                    st.session_state.flash = f"Обновление {info.latest} установлено. Перезапустите приложение."
            except Exception as exc:  # noqa: BLE001
                st.error(f"Обновление не установлено: {type(exc).__name__}: {exc}")

        info_payload = st.session_state.get("update_info")
        if info_payload:
            if info_payload.get("error"):
                st.warning(info_payload["error"])
            elif info_payload.get("available"):
                st.success(
                    f"Доступна версия {info_payload['latest']} (установлена {info_payload['current']})."
                )
                if info_payload.get("notes"):
                    st.markdown(info_payload["notes"])
            else:
                st.info(f"Установлена последняя версия {info_payload['current']}.")

        with st.expander("🛠 Формат манифеста latest.json"):
            st.code(
                json.dumps(
                    {
                        "version": "1.1.0",
                        "url": "https://example.com/protector-1.1.0.zip",
                        "sha256": "необязательно",
                        "notes": "Что нового",
                        "published_at": "2026-12-01",
                    },
                    ensure_ascii=False,
                    indent=2,
                ),
                language="json",
            )

if st.session_state.get("flash"):
    st.toast(st.session_state.pop("flash"))

