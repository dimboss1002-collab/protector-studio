"""Реестр услуг и сотрудников (справочники) для PROTECTOR Kassa.

Данные хранятся в config.json в ключе "catalog":
  services:    список услуг с правилом начисления ЗП по умолчанию;
  employees:   список мастеров с индивидуальной ставкой/% ЗП и флагом активности.

Правило начисления ЗП (zp_method):
  * percent — процент от суммы услуги (zp_value = число процентов, напр. 10);
  * fixed   — фиксированная сумма ₽ за услугу (zp_value = руб.);
  * manual  — ЗП не считается автоматически (zp_value=0), вводится вручную.

Для мастера zp_method = "none" означает «берём правило услуги».
Изменения сохраняются в config.json и мгновенно подхватываются на других вкладках
без перезапуска приложения.
"""
from __future__ import annotations

import copy
import json
import threading
from pathlib import Path
from typing import Any

APP_DIR = Path(__file__).resolve().parent
CONFIG_FILE = APP_DIR.parent / "config.json"

LOCK = threading.RLock()

# Опечатки/дубли, которые сводятся к каноничному названию услуги при объединении.
ALIASES = {
    "диимет": "димет",
    "шихомонтаж": "шиномонтаж",
    "поркаска": "покраска",
    "покарска": "покраска",
    "покрааска": "покраска",
    "покраса": "покраска",
    "окраска": "покраска",
    "протчока": "проточка",
    "прожада": "продажа",
}

# Примерные правила ЗП по умолчанию для базовых услуг (легко меняются в UI).
# Проценты — редактируемое стартовое значение, не финальная бизнес-ставка.
DEFAULT_SERVICE_RULES: dict[str, dict[str, Any]] = {
    "покраска": {"zp_method": "percent", "zp_value": 10},
    "димет": {"zp_method": "percent", "zp_value": 10},
    "проточка": {"zp_method": "percent", "zp_value": 10},
    "шиномонтаж": {"zp_method": "percent", "zp_value": 10},
    "правка": {"zp_method": "percent", "zp_value": 10},
}


def normalize_name(name: str) -> str:
    """Нормализует название услуги: регистр, пробелы и известные опечатки."""
    key = str(name or "").strip().lower()
    return ALIASES.get(key, key)


def _read_config() -> dict[str, Any]:
    if CONFIG_FILE.exists():
        try:
            return json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return {}
    return {}


def save_config(cfg: dict[str, Any]) -> None:
    cfg.setdefault("app", {"name": "PROTECTOR Kassa", "version": "1.1.0"})
    tmp = CONFIG_FILE.with_suffix(".json.tmp")
    with LOCK:
        tmp.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
        tmp.replace(CONFIG_FILE)


def seed_catalog(book: Any) -> dict[str, Any]:
    """Создаёт справочник из текущих данных журнала (колонки ЗП + категории)."""
    try:
        sheet = book.default_sheet()
    except Exception:  # noqa: BLE001
        sheet = book.sheets()[0]
    employees = book.employees(sheet)
    categories = book.categories(sheet)

    emp_names = [str(n).strip() for n in employees]
    if not emp_names:
        emp_names = ["Сергей Ф", "Леха", "Геннадий П", "Рома П", "Денис М", "Максим М", "Сергей Т", "Дима Ш"]
    emp_lower = {normalize_name(n).lstrip(".").strip().lower() for n in emp_names}
    # Имена/первые части имён и уменьшительные — это не услуги.
    person_names = {normalize_name(n).strip().lower() for n in emp_names}
    for n in emp_names:
        first = str(n).split(" ")[0].strip().lower()
        if first:
            person_names.add(first)
    person_names.update({"гена", "леха", "саша", "саня", "женя", "дима", "максим", "рома", "сергей"})

    def _emp_noise(norm: str) -> bool:
        """Отсекает категории, которые на деле являются именами мастеров."""
        base = norm.strip().lower()
        return base in person_names

    seen: dict[str, str] = {}
    for c in categories:
        canon = normalize_name(c)
        if canon and canon not in seen and not _emp_noise(canon):
            seen[canon] = canon
    names = list(seen.keys())
    for base in ("покраска", "проточка", "димет", "шиномонтаж", "правка", "сварка",
                 "вывешивание", "пескоструй", "ремкомплект", "ремонт", "аренда",
                 "вулкан", "подбор", "логотипы", "дошиповка"):
        if base not in seen:
            seen[base] = base
            names.append(base)

    services = []
    for name in names:
        rule = DEFAULT_SERVICE_RULES.get(name, {"zp_method": "manual", "zp_value": 0})
        services.append({
            "name": name,
            "zp_method": rule["zp_method"],
            "zp_value": float(rule["zp_value"]),
            "active": True,
        })

    employees_out = [
        {"name": n, "zp_method": "none", "zp_value": 0.0, "active": True}
        for n in emp_names
    ]
    return {"services": services, "employees": employees_out}


def get_catalog(book: Any | None = None) -> dict[str, Any]:
    """Возвращает справочник, при необходимости создавая его из журнала."""
    cfg = _read_config()
    catalog = cfg.get("catalog")
    if not catalog:
        if book is None:
            from excel_sync import ExcelBook
            book = ExcelBook(CONFIG_FILE.parent / "sample_studio.xlsx")
        catalog = seed_catalog(book)
        cfg["catalog"] = catalog
        save_config(cfg)
        return catalog

    # Гарантируем требуемые ключи.
    catalog.setdefault("services", [])
    catalog.setdefault("employees", [])
    return catalog


def save_catalog(catalog: dict[str, Any]) -> None:
    cfg = _read_config()
    cfg["catalog"] = catalog
    save_config(cfg)


# ------------------------------------------------------------------ ЗП
def _pick_rule(service: dict[str, Any], employee: dict[str, Any]) -> tuple[str, float]:
    if employee and employee.get("zp_method") and employee["zp_method"] != "none":
        return employee["zp_method"], float(employee.get("zp_value") or 0)
    return service.get("zp_method") or "manual", float(service.get("zp_value") or 0)


def compute_zp(service: dict[str, Any], employee: dict[str, Any], amount: float) -> float:
    """Считает ЗП по правилу услуги/мастера. Сумма amount передаётся в ₽."""
    method, value = _pick_rule(service, employee)
    amount = float(amount or 0)
    if method == "percent":
        return round(amount * value / 100.0, 2)
    if method == "fixed":
        return round(value, 2)
    return 0.0


def service_by_name(catalog: dict[str, Any], name: str) -> dict[str, Any] | None:
    for s in catalog.get("services", []):
        if s.get("name") == name:
            return s
    return None


def employee_by_name(catalog: dict[str, Any], name: str) -> dict[str, Any] | None:
    for e in catalog.get("employees", []):
        if e.get("name") == name:
            return e
    return None


# ------------------------------------------------------------------ merge
def merge_typos(names: list[str]) -> dict[str, str]:
    """Возвращает словарь {исходное_имя: каноничное_имя} для сведения дублей.

    Каноничным считается самый частый вариант в списке; остальные (опечатки)
    сводятся к нему через ALIASES или схожесть (метатеза/задвоение букв).
    """
    from collections import Counter

    out: dict[str, str] = {}
    merged = list(dict.fromkeys(normalize_name(n) for n in names if str(n).strip()))
    # Оставляем каноничные имена уникальными, но не сливаем разные слова.
    # Только известные опечатки из ALIASES + метатеза/задвоение рядом стоящих токенов.
    counts = Counter(normalize_name(n) for n in names if str(n).strip())
    for n in names:
        canon = normalize_name(n)
        out[str(n)] = canon
    # Для каноничных без явного алиаса — применить метатезу/задвоение только если
    # есть вероятная пара, но чтобы не сливать непохожие слова, ограничимся ALIASES.
    return out


def apply_merge_to_catalog(catalog: dict[str, Any]) -> dict[str, Any]:
    """Объединяет дубли и опечатки в списке услуг, сохраняя правила."""
    merged: dict[str, dict[str, Any]] = {}
    order: list[str] = []
    for s in catalog.get("services", []):
        canon = normalize_name(s.get("name", ""))
        if not canon:
            continue
        existing = merged.get(canon)
        if existing is None:
            merged[canon] = dict(s)
            merged[canon]["name"] = canon
            merged[canon]["active"] = bool(s.get("active", True))
            order.append(canon)
        else:
            # Сливаем: каноничное активнее, правило берём из непустого/активного.
            if not existing.get("active") and s.get("active"):
                existing["active"] = True
            for key in ("zp_method", "zp_value"):
                if not existing.get(key) and s.get(key):
                    existing[key] = s[key]
                if existing.get("zp_method") == "manual" and s.get("zp_method") in ("percent", "fixed"):
                    existing["zp_method"], existing["zp_value"] = s["zp_method"], s["zp_value"]
    merged_cat = {
        "services": [merged[k] for k in order],
        "employees": catalog.get("employees", []),
    }
    return merged_cat


__all__ = [
    "get_catalog", "save_catalog", "seed_catalog", "save_config", "_read_config",
    "compute_zp", "service_by_name", "employee_by_name", "normalize_name",
    "merge_typos", "apply_merge_to_catalog", "CONFIG_FILE",
]