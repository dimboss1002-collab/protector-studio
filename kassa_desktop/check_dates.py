"""Скрипт для проверки формата дат в Excel и SQLite"""
from datetime import date
from pathlib import Path
from excel_sync import ExcelBook

# Проверка test_kassa.xlsx
print("=== test_kassa.xlsx ===")
book = ExcelBook("test_kassa.xlsx")
ops = book.read()
if ops:
    print(f"Всего операций: {len(ops)}")
    print("\nПоследние 5 операций:")
    for op in ops[-5:]:
        op_date = op.get("date")
        print(f"  Дата: {op_date} | Тип: {type(op_date).__name__} | Приход: {op.get('income_total')} ₽ | Категория: {op.get('category')}")
else:
    print("Операций нет")

# Проверка sample_studio.xlsx
print("\n=== sample_studio.xlsx ===")
book2 = ExcelBook("sample_studio.xlsx")
ops2 = book2.read()
if ops2:
    print(f"Всего операций: {len(ops2)}")
    print("\nПоследние 5 операций:")
    for op in ops2[-5:]:
        op_date = op.get("date")
        print(f"  Дата: {op_date} | Тип: {type(op_date).__name__} | Приход: {op.get('income_total')} ₽ | Категория: {op.get('category')}")
else:
    print("Операций нет")

# Проверка фильтра "Сегодня"
print("\n=== Проверка фильтра 'Сегодня' ===")
today = date.today()
print(f"Сегодняшняя дата (date.today()): {today} | Тип: {type(today).__name__}")

filtered_ops = [o for o in ops if o.get("date") == today]
print(f"Операций за сегодня в test_kassa.xlsx: {len(filtered_ops)}")

filtered_ops2 = [o for o in ops2 if o.get("date") == today]
print(f"Операций за сегодня в sample_studio.xlsx: {len(filtered_ops2)}")

# Проверка SQLite кэша
print("\n=== Проверка SQLite кэша ===")
cache_path = Path("data/cache.db")
if cache_path.exists():
    print(f"Кэш найден: {cache_path}")
    try:
        from cache_manager import get_cached_operations
        cached_ops = get_cached_operations(Path("test_kassa.xlsx"), cache_path, book.default_sheet())
        print(f"Кэшированных операций: {len(cached_ops)}")
        if cached_ops:
            print("Последняя кэшированная операция:")
            last_op = cached_ops[-1]
            print(f"  Дата: {last_op.get('date')} | Тип: {type(last_op.get('date')).__name__} | Приход: {last_op.get('income_total')} ₽")
    except Exception as e:
        print(f"Ошибка при чтении кэша: {e}")
else:
    print("Кэш не найден")
