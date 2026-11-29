"""GigaChat API: «вопрос → вызовы инструментов → ответ» на тех же инструментах и данных, что lm.py.

Использование: giga.py ПРОГОНОВ МОДЕЛЬ [НОМЕРА_ВОПРОСОВ через запятую, с нуля].
Окружение: GIGACHAT_CREDENTIALS — ключ авторизации (Base64) из личного кабинета; GIGACHAT_SCOPE — по умолчанию
GIGACHAT_API_PERS; GIGA_CA — PEM с корневым сертификатом Минцифры; GIGA_BASE — https://api.giga.chat для третьего
поколения (по умолчанию https://gigachat.devices.sberbank.ru/api); GIGA_TOOLS — инструменты через запятую.
"""
import json
import os
import ssl
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import uuid

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import common
import data

MODEL = sys.argv[2] if len(sys.argv) > 2 else "GigaChat-3-Pro"
BASE = os.environ.get("GIGA_BASE", "https://gigachat.devices.sberbank.ru/api")
CTX = ssl.create_default_context(cafile=os.environ.get("GIGA_CA")) if os.environ.get("GIGA_CA") else ssl.create_default_context()
ONLY = os.environ.get("GIGA_TOOLS", "").split(",") if os.environ.get("GIGA_TOOLS") else None
# В именах функций ГигаЧата точек нет: read.analytics.get_debtors → read__analytics__get_debtors.
FUNCS = [
    {"name": t["name"].replace(".", "__"), "description": t["description"], "parameters": t["inputSchema"]}
    for t in data.load_tools()
    if ONLY is None or t["name"] in ONLY
]
TOKEN = {"value": None, "at": 0.0}


def bearer():
    # Токен живёт 30 минут.
    if time.time() - TOKEN["at"] > 1500:
        request = urllib.request.Request(
            "https://ngw.devices.sberbank.ru:9443/api/v2/oauth",
            urllib.parse.urlencode({"scope": os.environ.get("GIGACHAT_SCOPE", "GIGACHAT_API_PERS")}).encode(),
            {"Authorization": "Basic " + os.environ["GIGACHAT_CREDENTIALS"], "RqUID": str(uuid.uuid4()),
             "Content-Type": "application/x-www-form-urlencoded", "Accept": "application/json"},
        )
        TOKEN.update(value=json.load(urllib.request.urlopen(request, context=CTX, timeout=30))["access_token"], at=time.time())
    return TOKEN["value"]


def api(messages):
    body = {"model": MODEL, "messages": messages, "functions": FUNCS, "function_call": "auto", "temperature": 0.1, "max_tokens": 3000}
    request = urllib.request.Request(BASE + "/v1/chat/completions", json.dumps(body, ensure_ascii=False).encode(),
                                     {"Content-Type": "application/json", "Authorization": "Bearer " + bearer()})
    try:
        return json.load(urllib.request.urlopen(request, context=CTX, timeout=300))
    except urllib.error.HTTPError as e:
        raise RuntimeError(f"HTTP {e.code}: {e.read().decode()[:300]}")


def ask(question):
    messages = [{"role": "system", "content": data.SYSTEM}, {"role": "user", "content": question}]
    started, called = time.time(), []
    for _ in range(8):
        message = api(messages)["choices"][0]["message"]
        call = message.get("function_call")
        if not call:
            return {"sec": round(time.time() - started, 1), "tools": called, "answer": message.get("content") or ""}
        args = call.get("arguments") or {}
        if isinstance(args, str):
            args = json.loads(args or "{}")
        name = call["name"].replace("__", ".")
        called.append(name)
        assistant = {"role": "assistant", "content": message.get("content") or "", "function_call": {"name": call["name"], "arguments": args}}
        if message.get("functions_state_id"):
            assistant["functions_state_id"] = message["functions_state_id"]
        messages.append(assistant)
        messages.append({"role": "function", "name": call["name"], "content": data.text(name, args)})
    return {"sec": round(time.time() - started, 1), "tools": called, "answer": "", "error": "больше 8 шагов"}


if __name__ == "__main__":
    only = [int(x) for x in sys.argv[3].split(",")] if len(sys.argv) > 3 else None
    for run in range(int(sys.argv[1])):
        for number, (question, facts) in enumerate(data.QUESTIONS):
            if only is not None and number not in only:
                continue
            row = ask(question)
            row.update(who="gigachat", model=MODEL, run=run, q=number, ok=data.has(row["answer"], facts))
            common.record(row)
            print(run, number, row["sec"], row["ok"], row["tools"], row.get("error", ""), flush=True)
