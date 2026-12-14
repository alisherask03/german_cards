"""Пересылает новые регистрации из бота владельцу в Telegram.

Когда человек нажимает «Отправить номер и начать», Telegram присылает боту
сообщение с контактом (имя, телефон, user_id). Скрипт забирает такие
сообщения через getUpdates и отправляет владельцу карточку регистрации.
"""
import datetime
import json
import os
import sys
import urllib.parse
import urllib.request

TOKEN = os.environ.get("BOT_TOKEN", "").strip()
ADMIN = os.environ.get("ADMIN_CHAT_ID", "").strip()
TZ = datetime.timezone(datetime.timedelta(hours=5))  # Ташкент


def api(method, **params):
    data = urllib.parse.urlencode(params).encode()
    req = urllib.request.Request(f"https://api.telegram.org/bot{TOKEN}/{method}", data=data)
    with urllib.request.urlopen(req, timeout=30) as r:
        body = json.load(r)
    if not body.get("ok"):
        raise RuntimeError(f"{method}: {body.get('description')}")
    return body["result"]


def main():
    if not TOKEN or not ADMIN:
        print("Нет BOT_TOKEN — добавь секрет BOT_TOKEN в настройках репозитория.")
        sys.exit(1)
    if api("getWebhookInfo").get("url"):
        print("У бота настроен webhook — getUpdates недоступен. Ничего не делаю.")
        sys.exit(1)
    updates = api("getUpdates", timeout=0, allowed_updates=json.dumps(["message"]))
    last, sent = None, 0
    for u in updates:
        last = u["update_id"]
        m = u.get("message") or {}
        c, f = m.get("contact"), m.get("from") or {}
        if not c or c.get("user_id") != f.get("id"):
            continue
        name = " ".join(x for x in (c.get("first_name"), c.get("last_name")) if x) or "—"
        phone = c.get("phone_number", "")
        if phone and not phone.startswith("+"):
            phone = "+" + phone
        user = "@" + f["username"] if f.get("username") else "без юзернейма"
        when = datetime.datetime.fromtimestamp(m.get("date", 0), TZ).strftime("%d.%m.%Y %H:%M")
        api("sendMessage", chat_id=ADMIN, text=(
            "🆕 Новая регистрация в «Немецких карточках»\n"
            f"👤 Имя: {name}\n📱 Телефон: {phone}\n💬 Telegram: {user}\n"
            f"🆔 ID: {f.get('id')}\n🕒 {when}"))
        sent += 1
    if last is not None:
        api("getUpdates", offset=last + 1, timeout=0)  # отметить как обработанные
    print(f"Обновлений: {len(updates)}, отправлено регистраций: {sent}")


if __name__ == "__main__":
    main()
