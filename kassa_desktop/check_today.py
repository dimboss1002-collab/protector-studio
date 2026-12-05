"""Проверка операций за сегодня"""
from excel_sync import ExcelBook
from datetime import date

book = ExcelBook('sample_studio.xlsx')
ops = book.read()
today = date.today()
today_ops = [o for o in ops if o.get('date') == today]

print(f'Операции за {today} в sample_studio.xlsx:')
for o in today_ops:
    print(f'  Строка {o.get("row")} | Дата: {o.get("date")} | Приход: {o.get("income_total")} ₽ | Категория: {o.get("category")} | Описание: {o.get("desc")}')
