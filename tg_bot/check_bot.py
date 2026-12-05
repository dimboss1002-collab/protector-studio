"""Тест getUpdates Telegram-бота"""
import json
import requests

cfg = json.loads(open('telegram_calc_config.json').read())
token = cfg['telegram_calc_token']

# Получаем обновления
r = requests.post(
    f'https://api.telegram.org/bot{token}/getUpdates',
    json={'offset': 0, 'limit': 5, 'timeout': 2},
    timeout=15
)
result = r.json()
print(f"getUpdates: ok={result.get('ok')}, updates={len(result.get('result', []))}")

# Проверяем информацию о боте
bot_info = requests.post(f'https://api.telegram.org/bot{token}/getMe', timeout=10).json()
if bot_info.get('ok'):
    b = bot_info['result']
    print(f"Бот: @{b.get('username')} ({b.get('first_name')})")
    print("Бот отвечает! Статус: РАБОТАЕТ")
else:
    print(f"Ошибка: {bot_info}")
