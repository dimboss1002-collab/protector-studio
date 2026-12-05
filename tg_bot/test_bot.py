#!/usr/bin/env python
"""Простой тест запуска бота с логированием"""
import sys
import time
import os

# Перенаправляем вывод
sys.stdout = sys.stderr

print("[TEST] Python запущен", flush=True)
print(f"[TEST] Рабочая папка: {os.getcwd()}", flush=True)

try:
    import requests
    print(f"[OK] requests импортирован: {requests.__version__}", flush=True)
except Exception as e:
    print(f"[ERROR] requests не импортирован: {e}", flush=True)
    sys.exit(1)

# Пытаемся загрузить конфиг
import json
cfg_path = "telegram_calc_config.json"
print(f"[TEST] Ищу конфиг: {cfg_path}", flush=True)
if os.path.exists(cfg_path):
    try:
        cfg = json.loads(open(cfg_path).read())
        token = cfg.get("telegram_calc_token", "")
        print(f"[OK] Token загружен: {token[:20]}...", flush=True)
        
        # Тестируем getUpdates
        print(f"[TEST] Попытка getUpdates...", flush=True)
        resp = requests.post(
            f"https://api.telegram.org/bot{token}/getUpdates",
            json={"offset": 0, "timeout": 1},
            timeout=10
        )
        result = resp.json()
        if result.get("ok"):
            print(f"[OK] getUpdates успешно: {len(result.get('result', []))} обновлений", flush=True)
        else:
            print(f"[ERROR] getUpdates ошибка: {result}", flush=True)
    except Exception as e:
        print(f"[ERROR] Exception: {e}", flush=True)
        import traceback
        traceback.print_exc(file=sys.stderr)
else:
    print(f"[ERROR] Конфиг не найден!", flush=True)

print("[TEST] Тест завершён", flush=True)
