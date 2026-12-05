"""Финальная проверка: Касса читает правильный файл и видит сегодняшние операции"""
from datetime import date
from pathlib import Path
import sys
sys.path.insert(0, '.')

# Читаем config
import json
cfg = json.loads(open('config.json').read())
excel_file = cfg.get('excel_file', 'sample_studio.xlsx')
print(f"Файл из config.json: {excel_file}")

from excel_sync import ExcelBook
p = Path(excel_file).expanduser()
if not p.is_absolute():
    p = Path('.') / p
print(f"Полный путь: {p.resolve()}")
print(f"Файл существует: {p.exists()}")

book = ExcelBook(p)
ops = book.read()
today = date.today()
today_ops = [o for o in ops if o.get('date') == today]
print(f"\nОпераций всего: {len(ops)}")
print(f"Операций за {today}: {len(today_ops)}")
for o in today_ops:
    inc = o.get('income_total', 0)
    cat = o.get('category', '')
    desc = o.get('desc', '')
    print(f"  Дата: {o.get('date')} | Приход: {inc} ₽ | Категория: {cat} | Описание: {desc[:40]}")

total = sum(o.get('income_total', 0) for o in today_ops)
print(f"\nИТОГО за сегодня: {total:,.0f} ₽".replace(',', ' '))
