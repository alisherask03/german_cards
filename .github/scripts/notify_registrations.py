"""База подписчиков бота «Немецкие карточки» — видит только владелец.

Когда человек в приложении нажимает «Отправить номер и начать», Telegram
присылает боту сообщение с контактом. Этот скрипт (запускается GitHub
каждые 5 минут):
  1. забирает новые контакты через getUpdates;
  2. присылает владельцу сообщение «🆕 Новая регистрация»;
  3. обновляет файл «Подписчики.xlsx», закреплённый в чате владельца с ботом
     (файл и есть база: скрипт читает его, дописывает новых и закрепляет снова);
  4. отвечает владельцу на команду /subs сводкой по базе.
Никто, кроме владельца (ADMIN_CHAT_ID), базу не получает.
"""
import datetime
import io
import json
import os
import sys
import urllib.parse
import urllib.request
import uuid

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

TOKEN = os.environ.get("BOT_TOKEN", "").strip()
ADMIN = os.environ.get("ADMIN_CHAT_ID", "").strip()
TZ = datetime.timezone(datetime.timedelta(hours=5))  # Ташкент
DB_NAME = "Подписчики.xlsx"
HEAD = ["№", "Имя", "Телефон", "Telegram", "ID", "Дата регистрации"]
API = f"https://api.telegram.org/bot{TOKEN}"


def api(method, **params):
    data = urllib.parse.urlencode(params).encode()
    with urllib.request.urlopen(urllib.request.Request(f"{API}/{method}", data=data), timeout=30) as r:
        body = json.load(r)
    if not body.get("ok"):
        raise RuntimeError(f"{method}: {body.get('description')}")
    return body["result"]


def try_api(method, **params):
    try:
        return api(method, **params)
    except Exception as e:  # noqa: BLE001
        print(f"(пропущено) {e}")
        return None


def send_document(filename, content, caption):
    boundary = uuid.uuid4().hex
    parts = []
    for k, v in (("chat_id", ADMIN), ("caption", caption), ("disable_notification", "true")):
        parts.append(f'--{boundary}\r\nContent-Disposition: form-data; name="{k}"\r\n\r\n{v}\r\n'.encode())
    fn = urllib.parse.quote(filename)
    parts.append(
        f'--{boundary}\r\nContent-Disposition: form-data; name="document"; filename="subscribers.xlsx"; '
        f"filename*=UTF-8''{fn}\r\nContent-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\r\n\r\n".encode()
        + content + b"\r\n")
    parts.append(f"--{boundary}--\r\n".encode())
    req = urllib.request.Request(f"{API}/sendDocument", data=b"".join(parts),
                                 headers={"Content-Type": f"multipart/form-data; boundary={boundary}"})
    with urllib.request.urlopen(req, timeout=60) as r:
        body = json.load(r)
    if not body.get("ok"):
        raise RuntimeError(f"sendDocument: {body.get('description')}")
    return body["result"]


def load_db():
    """Читает базу из закреплённого файла в чате владельца."""
    pm = (api("getChat", chat_id=ADMIN).get("pinned_message")) or {}
    doc = pm.get("document") or {}
    if not doc.get("file_name", "").startswith(("Подписчики", "subscribers")):
        return {}, None
    path = api("getFile", file_id=doc["file_id"])["file_path"]
    with urllib.request.urlopen(f"https://api.telegram.org/file/bot{TOKEN}/{path}", timeout=60) as r:
        wb = openpyxl.load_workbook(io.BytesIO(r.read()))
    db = {}
    for row in wb.active.iter_rows(min_row=2, values_only=True):
        if row and len(row) >= 6 and row[4]:
            db[str(row[4])] = {"name": row[1] or "", "phone": row[2] or "", "user": row[3] or "",
                               "id": str(row[4]), "date": row[5] or ""}
    return db, pm.get("message_id")


def save_db(db, old_mid):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Подписчики"
    ws.append(HEAD)
    rows = sorted(db.values(), key=lambda r: r["date"])
    for i, r in enumerate(rows, 1):
        ws.append([i, r["name"], r["phone"], r["user"], r["id"], r["date"]])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="C8102E")
        c.alignment = Alignment(horizontal="center")
    for col, w in zip("ABCDEF", (5, 26, 18, 22, 14, 18)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    buf = io.BytesIO()
    wb.save(buf)
    now = datetime.datetime.now(TZ).strftime("%d.%m.%Y %H:%M")
    msg = send_document(DB_NAME, buf.getvalue(),
                        f"📋 База подписчиков: {len(rows)} чел.\nОбновлено: {now}\n\nОткрой файл — там имя, телефон, Telegram и дата регистрации каждого.")
    try_api("pinChatMessage", chat_id=ADMIN, message_id=msg["message_id"], disable_notification="true")
    if old_mid:
        try_api("unpinChatMessage", chat_id=ADMIN, message_id=old_mid)
        try_api("deleteMessage", chat_id=ADMIN, message_id=old_mid)


def summary(db):
    if not db:
        return "👥 Пока нет ни одного подписчика."
    rows = sorted(db.values(), key=lambda r: r["date"], reverse=True)
    lines = [f"👥 Всего подписчиков: {len(rows)}", "", "Последние:"]
    for r in rows[:25]:
        lines.append(f"• {r['name']} — {r['phone']} — {r['user']} ({r['date']})")
    if len(rows) > 25:
        lines.append(f"…и ещё {len(rows) - 25}.")
    lines += ["", "📋 Полный список — в файле, закреплённом вверху этого чата."]
    return "\n".join(lines)[:4000]


def main():
    if not TOKEN or not ADMIN:
        print("Нет BOT_TOKEN — добавь секрет BOT_TOKEN в настройках репозитория.")
        sys.exit(1)
    if api("getWebhookInfo").get("url"):
        print("У бота настроен webhook — getUpdates недоступен.")
        sys.exit(1)
    # команда /subs видна в меню только владельцу
    try_api("setMyCommands", scope=json.dumps({"type": "chat", "chat_id": int(ADMIN)}),
            commands=json.dumps([{"command": "subs", "description": "📋 База подписчиков (только для тебя)"}]))

    updates = api("getUpdates", timeout=0, allowed_updates=json.dumps(["message"]))
    new, asked, last = [], False, None
    for u in updates:
        last = u["update_id"]
        m = u.get("message") or {}
        f = m.get("from") or {}
        c = m.get("contact")
        if c and c.get("user_id") == f.get("id"):
            phone = c.get("phone_number", "")
            new.append({
                "name": " ".join(x for x in (c.get("first_name"), c.get("last_name")) if x) or "—",
                "phone": phone if phone.startswith("+") else "+" + phone,
                "user": "@" + f["username"] if f.get("username") else "без юзернейма",
                "id": str(f.get("id")),
                "date": datetime.datetime.fromtimestamp(m.get("date", 0), TZ).strftime("%d.%m.%Y %H:%M"),
            })
        elif str(f.get("id")) == ADMIN and (m.get("text") or "").strip().lower() in ("/subs", "/база", "база", "подписчики"):
            asked = True

    if new or asked:
        db, old_mid = load_db()
        changed = False
        for r in new:
            first_time = r["id"] not in db
            if first_time:
                db[r["id"]] = r
            else:
                db[r["id"]].update({k: r[k] for k in ("name", "phone", "user")})
            changed = True
            if first_time:
                api("sendMessage", chat_id=ADMIN, text=(
                    f"🆕 Новая регистрация (всего: {len(db)})\n"
                    f"👤 Имя: {r['name']}\n📱 Телефон: {r['phone']}\n💬 Telegram: {r['user']}\n"
                    f"🆔 ID: {r['id']}\n🕒 {r['date']}"))
        if changed or (asked and db and not old_mid):
            save_db(db, old_mid)
        if asked:
            api("sendMessage", chat_id=ADMIN, text=summary(db))

    if last is not None:
        api("getUpdates", offset=last + 1, timeout=0)
    print(f"Обновлений: {len(updates)}, новых регистраций: {len(new)}, запрос базы: {asked}")


if __name__ == "__main__":
    main()
