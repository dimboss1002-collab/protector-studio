"""Проверка фильтра произвольного периода"""
from datetime import date, timedelta
from pathlib import Path
import sys
sys.path.insert(0, '.')

from excel_sync import ExcelBook

book = ExcelBook('sample_studio.xlsx')
ops = book.read()

# Тестируем период: вчера - 10 дней назад
today = date.today()
date_from = today - timedelta(days=10)
date_to = today - timedelta(days=1)

filtered_ops = [o for o in ops if date_from <= o.get('date') <= date_to]
print(f"Период: {date_from} → {date_to}")
print(f"Операций в периоде: {len(filtered_ops)}")

total = sum(o.get('income_total', 0) for o in filtered_ops)
print(f"Приход в периоде: {total:,.0f} ₽".replace(',', ' '))

# Проверяем, что вчера есть операции
yesterday = today - timedelta(days=1)
yesterday_ops = [o for o in ops if o.get('date') == yesterday]
print(f"\nОпераций за вчера: {len(yesterday_ops)}")
for o in yesterday_ops:
    print(f"  {o.get('date')} | {o.get('income_total')} ₽ | {o.get('category')}")
