"""PROTECTOR Kassa v2 — Streamlit-приложение для учёта приходов и расчёта ЗП.

НОВОЕ:
 * Вкладка Касса: заказ из услуг с красивыми карточками позиций
 * Вкладка Журнал: расчёт ЗП по периодам с детализацией по мастерам
 * Вкладка Справочники: полное управление услугами, мастерами и настройками Нейрозала
 * SQLite-кэш для мгновенной отрисовки без тормозов Яндекс Диска
 * Поддержка как тестовой, так и боевой копии Excel
 * st.form для блокировки перезагрузок при вводе данных
"""
from __future__ import annotations

from datetime import date, datetime, timedelta
from pathlib import Path
import json
import sys

import pandas as pd
import streamlit as st

from excel_sync import ExcelBook, ExcelFileLockedError
from updater import UPDATE_URL, APP_VERSION, Updater
import catalog as cat

APP_DIR = Path(__file__).resolve().parent
PROJECT_DIR = APP_DIR
PAY_METHODS = ["наличные", "по РС/терминал", "по карте СБ", "в кредит/рассрочку"]
EXPENSE_CATEGORIES = [
    "Аванс сотруднику",
    "Расходники / краска / химия",
    "Хознужды / инструмент",
    "Возврат клиенту",
    "Прочий расход",
]

SVCMETHOD_OPTS = ["manual", "percent", "fixed"]
SVCMETHOD_LABEL = {"manual": "Ручной ввод", "percent": "% от суммы", "fixed": "Фикс. сумма ₽"}
EMPMETHOD_OPTS = ["none", "percent", "fixed"]
EMPMETHOD_LABEL = {"none": "Правило услуги", "percent": "% от суммы", "fixed": "Фикс. сумма ₽"}


def get_workbook_path() -> Path:
    cfg = cat._read_config()
    ef = cfg.get("excel_file") or "sample_studio.xlsx"
    p = Path(ef).expanduser()
    return p if p.is_absolute() else APP_DIR / p


def get_book() -> ExcelBook:
    book = st.session_state.get("book")
    target = get_workbook_path()
    if book is None or str(book.path) != str(target):
        book = ExcelBook(target)
        st.session_state["book"] = book
    return book


def pick_sheet(book: ExcelBook, key: str) -> str:
    sheets = book.sheets()
    try:
        default = book.default_sheet()
    except Exception:  # noqa: BLE001
        default = sheets[0]
    index = sheets.index(default) if default in sheets else 0
    return st.selectbox("Лист ведомости", list(sheets), index=index, key=key)


def fmt_money(value: float) -> str:
    v = float(value or 0)
    return f"{v:,.0f}".replace(",", " ") + " ₽"


def get_date_column(df: pd.DataFrame) -> str | None:
    """Безопасно находит колонку с датой. Поддерживает 'Дата', 'дата', Unnamed: 0 и первую колонку с датами."""
    # Прямой поиск по названиям
    for col in df.columns:
        if isinstance(col, str) and col.lower() in ('дата', 'date'):
            return col
    
    # Если есть Unnamed: 0 и она содержит даты — используем её
    if 'Unnamed: 0' in df.columns:
        try:
            test = pd.to_datetime(df['Unnamed: 0'], errors='coerce')
            if test.notna().sum() > 0:
                return 'Unnamed: 0'
        except (ValueError, TypeError):
            pass
    
    # Проверяем первую колонку
    if len(df.columns) > 0:
        first_col = df.columns[0]
        try:
            test = pd.to_datetime(df[first_col], errors='coerce')
            if test.notna().sum() > 0:
                return first_col
        except (ValueError, TypeError):
            pass
    
    # Ищем колонку с датами по типу
    for col in df.columns:
        try:
            test = pd.to_datetime(df[col], errors='coerce')
            if test.notna().sum() > 0:
                return col
        except (ValueError, TypeError):
            pass
    
    return None


# ------------------------------------------------------------------ справочники
def _catalog_to_dfs(catalog: dict) -> tuple[pd.DataFrame, pd.DataFrame]:
    cols = ["Название", "Метод", "Значение", "Активна"]
    services = catalog.get("services", [])
    srv_df = pd.DataFrame(
        [{"Название": s.get("name", ""),
          "Метод": SVCMETHOD_LABEL.get(s.get("zp_method") or "manual", "Ручной ввод"),
          "Значение": float(s.get("zp_value") or 0),
          "Активна": bool(s.get("active", True))} for s in services],
        columns=cols,
    )
    emp_df = pd.DataFrame(
        [{"Имя": e.get("name", ""),
          "Метод": EMPMETHOD_LABEL.get(e.get("zp_method") or "none", "Правило услуги"),
          "Значение": float(e.get("zp_value") or 0),
          "Активен": bool(e.get("active", True))} for e in catalog.get("employees", [])],
        columns=["Имя", "Метод", "Значение", "Активен"],
    )
    return srv_df, emp_df


_SVC_INV = {v: k for k, v in SVCMETHOD_LABEL.items()}
_EMP_INV = {v: k for k, v in EMPMETHOD_LABEL.items()}


def _dfs_to_catalog(srv_df: pd.DataFrame, emp_df: pd.DataFrame) -> dict:
    services = []
    for _, r in srv_df.iterrows():
        name = str(r.get("Название") or "").strip()
        if name:
            services.append({
                "name": name,
                "zp_method": _SVC_INV.get(str(r.get("Метод") or ""), "manual"),
                "zp_value": float(r.get("Значение") or 0),
                "active": bool(r.get("Активна")),
            })
    employees = []
    for _, r in emp_df.iterrows():
        name = str(r.get("Имя") or "").strip()
        if name:
            employees.append({
                "name": name,
                "zp_method": _EMP_INV.get(str(r.get("Метод") or ""), "none"),
                "zp_value": float(r.get("Значение") or 0),
                "active": bool(r.get("Активен")),
            })
    return {"services": services, "employees": employees}


# ================================================================ UI: КАССА (ЧАСТЬ 2)
def tab_cassa(book: ExcelBook, catalog: dict) -> None:
    """Касса: заказ из услуг с назначением мастеров."""
    st.header("💰 Касса: Приход, Расход и ЗП")
    
    sheet = pick_sheet(book, "sheet_cassa")
    service_names = [s.get("name") for s in catalog.get("services", []) if s.get("active")]
    employee_names = [e.get("name") for e in catalog.get("employees", []) if e.get("active")]

    # Режим: Приход или Расход
    mode = st.radio("Тип операции", ["Приход по заказу", "Расход / Аванс"], horizontal=True, key="op_mode")

    if mode == "Приход по заказу":
        _tab_cassa_income(book, sheet, service_names, employee_names, catalog)
    else:
        _tab_cassa_expense(book, sheet, employee_names, catalog)


def _tab_cassa_income(book: ExcelBook, sheet: str, service_names: list[str],
                       employee_names: list[str], catalog: dict) -> None:
    """Приход: заказ из услуг с расчётом ЗП."""
    st.subheader("📥 Приход по заказу")

    if not service_names:
        st.warning("В справочнике нет активных услуг. Добавьте на вкладке «Справочники».")
        return

    # Инициализируем состояние позиций ВНЕ формы
    if "income_positions" not in st.session_state:
        st.session_state["income_positions"] = [{
            "service": "",
            "amount": 0.0,
            "masters": [("", 0.0), ("", 0.0), ("", 0.0)]
        }]

    # === УПРАВЛЕНИЕ ПОЗИЦИЯМИ (вне формы, с callbacks) ===
    st.subheader("📋 Позиции заказа")
    st.caption("Вводите услуги, суммы и мастеров. Кнопки добавления/удаления работают без потери данных.")
    
    def add_position():
        st.session_state["income_positions"].append({
            "service": "",
            "amount": 0.0,
            "masters": [("", 0.0), ("", 0.0), ("", 0.0)]
        })
    
    def remove_last_position():
        if len(st.session_state["income_positions"]) > 1:
            st.session_state["income_positions"].pop()
    
    btn_col1, btn_col2 = st.columns(2)
    btn_col1.button("➕ Добавить ещё услугу", on_click=add_position, width="stretch")
    btn_col2.button("🗑️ Удалить последнюю услугу", on_click=remove_last_position, width="stretch")

    st.divider()

    # === ФОРМА с позициями и кнопкой отправки ===
    with st.form("income_form", clear_on_submit=True):
        col1, col2 = st.columns([2, 2])
        op_date = col1.date_input("Дата операции", date.today())
        payment = col2.selectbox("Способ оплаты", PAY_METHODS, key="form_payment")
        
        description = st.text_input(
            "Пояснение / заказ (клиент, диски, авто)",
            placeholder="Диски R16 Андрей (черный глянец)",
            key="form_desc"
        )

        st.divider()

        # Рендерим карточки позиций
        total_income = 0.0
        total_zp = 0.0
        positions = st.session_state.get("income_positions", [])

        for pos_idx, pos in enumerate(positions):
            with st.container(border=True):
                st.markdown(f"**📦 Позиция {pos_idx + 1}**")
                
                # Верхняя строка: услуга и сумма
                service_col, amount_col = st.columns([2, 1], vertical_alignment="top")
                
                with service_col:
                    service = st.selectbox(
                        "Услуга",
                        service_names,
                        index=service_names.index(pos["service"]) if pos["service"] in service_names else 0,
                        key=f"inc_service_{pos_idx}",
                        label_visibility="collapsed",
                    )
                
                with amount_col:
                    amount = st.number_input(
                        "Сумма, ₽",
                        min_value=0.0,
                        value=pos["amount"],
                        step=100.0,
                        key=f"inc_amount_{pos_idx}",
                        label_visibility="collapsed",
                    )
                
                total_income += amount
                
                # Блок исполнителей: 3 колонки, каждая Мастер + ЗП
                st.markdown("**👷 Исполнители (ЗП мастеров)**")
                col1, col2, col3 = st.columns(3, gap="small")
                
                new_masters = []
                for master_idx, col in enumerate([col1, col2, col3]):
                    with col:
                        label = "Мастер 1" if master_idx == 0 else ("Мастер 2" if master_idx == 1 else "Мастер 3 (опц.)")
                        master_name = st.selectbox(
                            label,
                            [""] + employee_names,
                            index=1 if (pos["masters"][master_idx][0] in employee_names and master_idx == 0) else 
                                  (employee_names.index(pos["masters"][master_idx][0]) + 1 if pos["masters"][master_idx][0] in employee_names else 0),
                            key=f"inc_master_{pos_idx}_{master_idx}",
                        )
                        
                        zp_amount = st.number_input(
                            "ЗП, ₽",
                            min_value=0.0,
                            value=pos["masters"][master_idx][1],
                            step=50.0,
                            key=f"inc_zp_{pos_idx}_{master_idx}",
                        )
                        total_zp += zp_amount
                        new_masters.append((master_name, zp_amount))
                
                positions[pos_idx]["service"] = service
                positions[pos_idx]["amount"] = amount
                positions[pos_idx]["masters"] = new_masters

        st.divider()
        
        # Сводка
        credit = 0.0
        if "кредит" in payment.lower():
            credit = st.number_input("Сумма в кредит / рассрочку, ₽", min_value=0.0, value=total_income, step=500.0)
        
        margin = total_income - total_zp - credit

        c1, c2, c3 = st.columns(3)
        c1.metric("Сумма прихода", fmt_money(total_income))
        c2.metric("Итого ЗП", fmt_money(total_zp))
        c3.metric("Осталось (маржа)", fmt_money(margin), delta_color="normal")
        
        if credit > 0:
            st.caption(f"В кредит оформлено: {fmt_money(credit)}")

        st.divider()
        
        # Кнопка отправки формы
        submit = st.form_submit_button("✅ Провести приход", type="primary", width="stretch")
        
        if submit:
            rows = [p for p in positions if p["amount"] > 0]
            if not rows:
                st.error("Добавьте хотя бы одну позицию с суммой > 0")
                st.stop()
            
            ops = []
            for idx, pos in enumerate(rows):
                srv = pos["service"]
                amt = pos["amount"]
                
                # Собираем мастеров с ненулевой ЗП
                salaries = {}
                for master_name, zp_amt in pos["masters"]:
                    if master_name and zp_amt > 0:
                        salaries[master_name] = zp_amt
                
                ops.append({
                    "date": op_date,
                    "payment": payment,
                    "amount": amt,
                    "credit": credit if idx == 0 else 0.0,
                    "category": srv,
                    "desc": description,
                    "salaries": salaries,
                })
            
            try:
                res = book.append_many(ops, sheet)
                flash_msg = f"✅ Приход зафиксирован: {description} — {fmt_money(total_income)} ({payment})"
                st.session_state["flash_success"] = flash_msg
                st.session_state["income_positions"] = []
                st.session_state.pop("income_form", None)
                st.success(flash_msg)
                st.toast(f"✓ Записано {len(res.get('rows', []))} позиций · резервная копия сохранена", icon="✅")
                st.rerun()
            except ExcelFileLockedError:
                st.error("❌ Файл открыт в Excel. Закройте и повторите.")
            except Exception as e:
                st.error(f"❌ Ошибка: {e}")


def _tab_cassa_expense(book: ExcelBook, sheet: str, employee_names: list[str], catalog: dict) -> None:
    """Расход / Аванс мастеру."""
    st.subheader("📤 Расход и Авансы")

    with st.form("expense_form", clear_on_submit=True):
        col1, col2 = st.columns([2, 2])
        op_date = col1.date_input("Дата", date.today())
        exp_category = col2.selectbox("Категория расхода", EXPENSE_CATEGORIES, key="exp_cat")

        # Если аванс — выбираем мастера
        if "Аванс" in exp_category:
            employee = st.selectbox("Мастер", employee_names, key="exp_emp")
            exp_desc = f"Аванс {employee}"
        else:
            exp_desc = st.text_input("Комментарий к расходу", placeholder="Краска, инструмент и т.п.")
            employee = None

        col3, col4 = st.columns([2, 2])
        exp_amount = col3.number_input("Сумма расхода, ₽", min_value=0.0, step=500.0)
        exp_method = col4.selectbox("Способ списания", ["наличные", "по РС/терминал", "по карте СБ"], key="exp_method")

        submit = st.form_submit_button("✅ Провести расход", type="primary", width="stretch")
        
        if submit:
            if exp_amount <= 0:
                st.error("Сумма должна быть больше 0")
                st.stop()
            
            payment = f"расход ({exp_method})"
            
            try:
                res = book.append({
                    "date": op_date,
                    "payment": payment,
                    "amount": exp_amount,
                    "credit": 0.0,
                    "category": exp_category,
                    "desc": exp_desc,
                    "salaries": {},
                }, sheet)
                flash_msg = f"✅ Расход зафиксирован: {exp_desc} — {fmt_money(exp_amount)}"
                st.session_state["flash_success"] = flash_msg
                st.session_state.pop("expense_form", None)
                st.success(flash_msg)
                st.toast(f"✓ Операция проведена · строка {res.get('row')}", icon="✅")
                st.rerun()
            except ExcelFileLockedError:
                st.error("❌ Файл открыт в Excel. Закройте и повторите.")
            except Exception as e:
                st.error(f"❌ Ошибка: {e}")


# ================================================================ UI: ЖУРНАЛ И АНАЛИТИКА (ЧАСТЬ 3)
def tab_journal(book: ExcelBook) -> None:
    """Журнал операций и аналитика ЗП по периодам."""
    st.header("📊 Журнал и Аналитика")
    sheet = pick_sheet(book, "sheet_journal")
    
    # Кнопка принудительного обновления данных из Excel
    if st.button("🔄 Обновить данные из Excel", help="Пересинхронизирует кэш с актуальным файлом Excel"):
        try:
            from cache_manager import rebuild_cache_from_excel, CacheDB
            cache_path = book.path.parent / "data" / "cache.db"
            db = CacheDB(cache_path)
            rebuild_cache_from_excel(book.path, db, sheet)
            st.success("✓ Данные обновлены из Excel")
            st.rerun()
        except Exception as e:
            st.error(f"Ошибка обновления кэша: {e}")
    
    ops = book.read(sheet, use_cache=True)

    if not ops:
        st.info("В этом листе пока нет операций.")
        return

    # Фильтр по периодам
    st.subheader("Выбор периода")
    period_mode = st.radio("Быстрые фильтры", [
        "Сегодня", "Вчера", "Текущая неделя", "Прошлая неделя",
        "Текущий месяц", "Произвольный период"
    ], horizontal=True)

    today = date.today()
    if period_mode == "Сегодня":
        date_from, date_to = today, today
    elif period_mode == "Вчера":
        yesterday = today - timedelta(days=1)
        date_from, date_to = yesterday, yesterday
    elif period_mode == "Текущая неделя":
        date_from = today - timedelta(days=today.weekday())
        date_to = today
    elif period_mode == "Прошлая неделя":
        date_from = today - timedelta(days=today.weekday() + 7)
        date_to = date_from + timedelta(days=6)
    elif period_mode == "Текущий месяц":
        date_from = today.replace(day=1)
        date_to = today
    else:
        col1, col2 = st.columns(2)
        date_from = col1.date_input("Дата ОТ", today - timedelta(days=30))
        date_to = col2.date_input("Дата ДО", today)

    filtered_ops = [o for o in ops if date_from <= o.get("date") <= date_to]

    # Сводка кассы
    st.subheader("Сводка кассы за период")
    income_total = sum(o.get("income_total", 0) for o in filtered_ops)
    expense_total = sum(o.get("expense_total", 0) for o in filtered_ops)
    credit_total = sum(o.get("credit", 0) for o in filtered_ops)
    salary_total = sum(o.get("salary_total", 0) for o in filtered_ops)

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("💵 Приход", fmt_money(income_total))
    c2.metric("📤 Расход", fmt_money(expense_total))
    c3.metric("💳 В кредит", fmt_money(credit_total))
    c4.metric("👥 ЗП выплачено", fmt_money(salary_total))

    # Таблица журнала
    st.subheader("Операции")
    if filtered_ops:
        df = pd.DataFrame([
            {
                "Дата": o.get("date"),
                "Приход ₽": o.get("income_total", 0),
                "Расход ₽": o.get("expense_total", 0),
                "Кредит ₽": o.get("credit", 0),
                "Категория": o.get("category", ""),
                "Пояснение": o.get("desc", ""),
                "ЗП ₽": o.get("salary_total", 0),
                "Мастера": ", ".join(f"{k}:{fmt_money(v)}" for k, v in o.get("salaries", {}).items()),
            }
            for o in filtered_ops
        ])
        df["Дата"] = pd.to_datetime(df["Дата"])
        df = df.sort_values("Дата", ascending=False)
        st.dataframe(df, width="stretch", hide_index=True)
    else:
        st.info("В выбранном периоде нет операций.")

    # Расчёт ЗП по мастерам
    st.divider()
    st.subheader("📋 Расчёт ЗП мастеров за период")

    # Собираем ЗП по мастерам
    emp_zp: dict[str, float] = {}
    for o in filtered_ops:
        for name, amount in o.get("salaries", {}).items():
            emp_zp[name] = emp_zp.get(name, 0.0) + amount

    if emp_zp:
        # Таблица по мастерам
        emp_rows = []
        for name, zp_earned in sorted(emp_zp.items()):
            # Считаем авансы этого мастера за период (регистронезависимый поиск)
            # Поддерживаем два формата:
            # 1. Категория = "Аванс сотруднику", desc содержит имя мастера
            # 2. Категория = имя мастера (старый формат)
            name_lower = name.lower()
            advances = sum(
                o.get("expense_total", 0)
                for o in filtered_ops
                if (
                    # Новый формат: категория содержит "аванс"
                    ("аванс" in o.get("category", "").lower() 
                     and name_lower in o.get("desc", "").lower())
                    # Старый формат: категория = имя мастера
                    or (name_lower in o.get("category", "").lower()
                        and o.get("expense_total", 0) > 0)
                )
            )
            to_pay = zp_earned - advances
            emp_rows.append({
                "Мастер": name,
                "Начислено ₽": zp_earned,
                "Авансы ₽": advances,
                "К выплате ₽": to_pay,
            })

        emp_df = pd.DataFrame(emp_rows)
        st.dataframe(emp_df, width="stretch", hide_index=True)

        # Кнопка экспорта: UTF-8 с BOM (utf-8-sig) + разделитель ";" —
        # российский Excel открывает русские имена и заголовки без кракозябр.
        if st.button("📥 Экспортировать в CSV"):
            csv = emp_df.to_csv(index=False, sep=";", encoding="utf-8-sig").encode("utf-8-sig")
            st.download_button(
                label="Скачать расчётный лист",
                data=csv,
                file_name=f"zp_raschet_{date_from}_{date_to}.csv",
                mime="text/csv; charset=utf-8",
            )
    else:
        st.info("В выбранном периоде нет ЗП.")


# ================================================================ UI: СПРАВОЧНИКИ И НАСТРОЙКИ (ЧАСТЬ 4)
def tab_settings(book: ExcelBook, catalog: dict) -> None:
    """Справочники, настройки и конфиг Нейрозала."""
    st.header("⚙️ Справочники и Настройки")

    if "cat_work" not in st.session_state:
        st.session_state["cat_work"] = catalog
    work = st.session_state["cat_work"]
    srv_df, emp_df = _catalog_to_dfs(work)

    # Вкладки внутри настроек
    sub1, sub2, sub3, sub4 = st.tabs([
        "🛠️ Услуги",
        "👷 Мастера",
        "🔑 Подключения",
        "🔄 Обновление",
    ])

    with sub1:
        st.subheader("Справочник услуг")
        st.caption("Метод ЗП: «% от суммы» — процент; «Фикс. сумма ₽» — фиксированная ставка; «Ручной ввод» — не автоматизировано.")
        
        srv_df = st.data_editor(
            srv_df,
            column_config={
                "Название": st.column_config.TextColumn("Услуга", required=True),
                "Метод": st.column_config.SelectboxColumn("Метод ЗП", options=list(SVCMETHOD_LABEL.values())),
                "Значение": st.column_config.NumberColumn("%, либо ₽", min_value=0.0, step=1.0),
                "Активна": st.column_config.CheckboxColumn("Активна"),
            },
            num_rows="dynamic",
            hide_index=True,
            width="stretch",
            key="srv_editor",
        )
        
        c1, c2 = st.columns(2)
        if c1.button("🧹 Объединить опечатки", width="stretch"):
            work = _dfs_to_catalog(srv_df, emp_df)
            work = cat.apply_merge_to_catalog(work)
            st.session_state["cat_work"] = work
            st.success("✓ Дубли объединены (покраска/поркаска, димет/диимет и т.п.)")
            st.rerun()

    with sub2:
        st.subheader("Справочник мастеров")
        st.caption("«Правило услуги» = ставка берётся из услуги. Деактивация скрывает из выбора, не трогая историю.")
        
        emp_df = st.data_editor(
            emp_df,
            column_config={
                "Имя": st.column_config.TextColumn("Мастер", required=True),
                "Метод": st.column_config.SelectboxColumn("Ставка ЗП", options=list(EMPMETHOD_LABEL.values())),
                "Значение": st.column_config.NumberColumn("%, либо ₽", min_value=0.0, step=1.0),
                "Активен": st.column_config.CheckboxColumn("Активен"),
            },
            num_rows="dynamic",
            hide_index=True,
            width="stretch",
            key="emp_editor",
        )

    with sub3:
        st.subheader("Подключения")
        
        cfg = cat._read_config()
        
        st.write("**Excel-файл ведомости**")
        excel_path = st.text_input(
            "Путь к файлу (абсолютный или относительный от папки приложения)",
            value=cfg.get("excel_file") or "sample_studio.xlsx",
            key="excel_path_input"
        )
        
        col1, col2 = st.columns(2)
        if col1.button("🔍 Проверить подключение", key="test_excel"):
            test_path = Path(excel_path).expanduser()
            if not test_path.is_absolute():
                test_path = APP_DIR / test_path
            if test_path.exists():
                st.success(f"✓ Файл найден: {test_path}")
            else:
                st.error(f"❌ Файл не найден: {test_path}")
        
        if col2.button("💾 Сохранить путь", key="save_excel_path"):
            cfg["excel_file"] = excel_path
            cat.save_config(cfg)
            st.success(f"✓ Путь сохранён: {excel_path}")
            st.rerun()

        st.divider()
        st.write("**Нейрозал (API для Telegram- и Авито-бота)**")

        NEURO_MODELS = ["DeepSeek-V4.1-Flash-1017", "DeepSeek-V4.1-Chat"]

        neuro_api_key = st.text_input(
            "API ключ Нейрозала",
            value=cfg.get("neuro_api_key") or "",
            type="password",
            placeholder="sk-...",
            key="neuro_key_input"
        )

        neuro_base_url = st.text_input(
            "Адрес API Нейрозала",
            value=cfg.get("neuro_base_url") or "https://api.neurozal.ru/v1",
            key="neuro_url_input"
        )

        saved_model = cfg.get("neuro_model") or NEURO_MODELS[0]
        if saved_model.lower() in ("deepseek-v4.1-flash", "deepseek-v4.1-flash-1017"):
            saved_model = NEURO_MODELS[0]
        neuro_model = st.selectbox(
            "Модель LLM",
            NEURO_MODELS,
            index=NEURO_MODELS.index(saved_model) if saved_model in NEURO_MODELS else 0,
            key="neuro_model_select"
        )

        if st.button("💾 Сохранить ключ Нейрозала", key="save_neuro"):
            cfg["neuro_api_key"] = neuro_api_key.strip()
            cfg["neuro_model"] = neuro_model
            cfg["neuro_base_url"] = neuro_base_url.strip()
            cat.save_config(cfg)
            # Дублируем в Telegram-бот, чтобы он подхватил ключ без перезапуска
            tg_config_path = PROJECT_DIR.parent / "tg_bot" / "telegram_calc_config.json"
            try:
                tg_cfg = json.loads(tg_config_path.read_text(encoding="utf-8")) if tg_config_path.exists() else {}
                tg_cfg["llm_base_url"] = cfg["neuro_base_url"]
                tg_cfg["llm_api_key"] = cfg["neuro_api_key"]
                tg_cfg["llm_model"] = neuro_model
                tg_config_path.write_text(json.dumps(tg_cfg, ensure_ascii=False, indent=2), encoding="utf-8")
            except Exception as e:
                st.warning(f"⚠️ telegram_calc_config.json не обновлён: {e}")
            st.success(f"✓ Ключ сохранён. Модель: {neuro_model}")
        
        st.divider()
        st.write("**Telegram ID менеджеров и владельца**")
        st.caption("Укажите через запятую ID пользователей Telegram, которые могут пользоваться ботом и получать уведомления с Авито.")
        
        tg_ids = st.text_input(
            "Telegram ID (через запятую)",
            value=cfg.get("telegram_ids") or "",
            placeholder="123456789, 987654321",
            key="tg_ids_input"
        )
        
        if st.button("💾 Сохранить Telegram ID", key="save_tg_ids"):
            cfg["telegram_ids"] = tg_ids.strip()
            cat.save_config(cfg)
            
            # Также записываем в tg_bot/telegram_calc_config.json
            tg_config_path = PROJECT_DIR.parent / "tg_bot" / "telegram_calc_config.json"
            try:
                if tg_config_path.exists():
                    with open(tg_config_path, "r", encoding="utf-8") as f:
                        tg_cfg = json.load(f)
                else:
                    tg_cfg = {}
                
                # Преобразуем строку ID в список чисел
                ids_list = [int(x.strip()) for x in tg_ids.split(",") if x.strip().isdigit()]
                tg_cfg["allowed_chat_ids"] = ids_list
                
                with open(tg_config_path, "w", encoding="utf-8") as f:
                    json.dump(tg_cfg, f, ensure_ascii=False, indent=2)
                
                st.success(f"✓ Telegram ID сохранены: {', '.join(map(str, ids_list))}")
            except Exception as e:
                st.warning(f"⚠️ Не удалось обновить telegram_calc_config.json: {e}")

    with sub4:
        st.subheader("Обновление приложения")
        st.markdown(f"Версия: **{APP_VERSION}** · раздача: [GitHub]({UPDATE_URL})")
        
        updater = Updater(APP_DIR)
        if st.button("Проверить обновления", key="check_updates"):
            with st.spinner("Проверяю…"):
                info = updater.check()
            if info.error:
                st.error(info.error)
            elif info.available:
                st.warning(f"Доступна версия {info.latest}")
                if info.notes:
                    st.info(info.notes)
            else:
                st.success("✓ Установлена актуальная версия")

    st.divider()
    st.write("**Применить изменения справочников**")
    if st.button("💾 Сохранить все справочники", type="primary", width="stretch"):
        work = _dfs_to_catalog(srv_df, emp_df)
        cat.save_catalog(work)
        st.session_state["catalog"] = work
        st.success("✓ Справочники обновлены и применены")
        st.rerun()


# ================================================================ UI: ПЕСОЧНИЦА АВИТО
def _load_avito_generate():
    """Лениво импортирует generate_avito_reply из корневого avito_daemon.py."""
    root = str(APP_DIR.parent)
    if root not in sys.path:
        sys.path.insert(0, root)
    from avito_daemon import generate_avito_reply, load_config  # noqa: PLC0415
    return generate_avito_reply, load_config


def tab_avito_sandbox() -> None:
    """Песочница Авито: тестовый диалог с тем же generate_avito_reply, что и в боте."""
    st.header("🧪 Песочница Авито")
    st.caption(
        "Тот же generate_avito_reply, что использует бот. Диалог хранится только в этой сессии, "
        "браузер Авито не открывается."
    )

    if "sandbox_history" not in st.session_state:
        st.session_state["sandbox_history"] = []
    history: list[dict] = st.session_state["sandbox_history"]

    top1, top2 = st.columns([3, 1])
    top1.markdown(f"**Сообщений в диалоге:** {len(history)}")
    if top2.button("🗑️ Очистить диалог", width="stretch"):
        st.session_state["sandbox_history"] = []
        st.rerun()

    for msg in history:
        role = "user" if msg.get("role") == "user" else "assistant"
        with st.chat_message(role):
            st.write(msg.get("content", ""))

    prompt = st.chat_input("Сообщение клиента… (например: «Здравствуйте, сколько стоит покраска дисков R16?»)")
    if prompt:
        history.append({"role": "user", "content": prompt})
        try:
            with st.spinner("Нейрозал печатает ответ…"):
                generate_avito_reply, load_config = _load_avito_generate()
                reply = generate_avito_reply(history, load_config())
        except Exception as e:  # noqa: BLE001
            reply = f"⚠️ Ошибка генерации: {e}"
        history.append({"role": "assistant", "content": reply})
        st.session_state["sandbox_history"] = history
        st.rerun()


def main() -> None:
    st.set_page_config(page_title="PROTECTOR Kassa v2", page_icon="💰", layout="wide")
    
    # Показ flash-уведомлений вверху после rerun
    if "flash_success" in st.session_state:
        st.success(st.session_state.pop("flash_success"))
    
    book = get_book()
    try:
        book.ensure()
    except Exception as exc:  # noqa: BLE001
        st.error(f"Не удалось подготовить файл ведомости: {exc}")
        return

    catalog = st.session_state.get("catalog") or cat.get_catalog(book)

    st.title("💰 PROTECTOR Kassa v2")
    st.caption("Мясокомбинатский пр., 14к1 · 8 (8352) 59-07-99 · гарантия 2 года")

    tab1, tab2, tab3, tab4, tab5 = st.tabs([
        "💰 Касса",
        "📊 Журнал и Аналитика",
        "⚙️ Справочники",
        "🧪 Песочница Авито",
        "ℹ️ О приложении",
    ])

    with tab1:
        tab_cassa(book, catalog)
    with tab2:
        tab_journal(book)
    with tab3:
        tab_settings(book, catalog)
    with tab4:
        tab_avito_sandbox()
    with tab5:
        st.markdown(f"""
        ## PROTECTOR Kassa v2
        
        **Новые возможности:**
        - 🚀 SQLite-кэш для мгновенной работы (даже с Яндекс Диска)
        - 💰 Динамические заказы из услуг с расчётом ЗП
        - 👷 Назначение мастеров на услуги (по ролям: покраска, пескоструй и т.п.)
        - 📊 Аналитика ЗП по периодам с расчётом авансов
        - 📋 Расчётные листы и экспорт в CSV
        - ⚙️ Полное управление услугами, мастерами и настройками
        - 🤖 Интеграция с Нейрозалом для Авито-бота
        - ⚡ Красивые карточки позиций вместо тормозной таблицы
        - 🔒 Блокировка перезагрузок при вводе (st.form)
        
        **Быстрые клавиши:**
        - Вкладка 1 (К): Касса и приход
        - Вкладка 2 (Ж): Журнал и аналитика
        - Вкладка 3 (С): Справочники и настройки
        
        **Версия:** {APP_VERSION}
        """)


if __name__ == "__main__":
    main()
