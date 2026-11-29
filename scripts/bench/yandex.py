"""Yandex AI Studio (OpenAI-совместимый chat/completions с tools): тот же цикл и данные, что lm.py.

Использование: yandex.py ПРОГОНОВ МОДЕЛЬ [НОМЕРА_ВОПРОСОВ через запятую, с нуля], МОДЕЛЬ — короткое имя из списка
моделей ключа (aliceai-llm, yandexgpt-5.1…). Окружение: YC_API_KEY — API-ключ сервисного аккаунта; YA_TOOLS —
инструменты через запятую. Каталог (folder ID) берётся из полного имени модели в /v1/models.
"""
import json
import os
import sys
import time
import urllib.error
import urllib.request

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import common
import data

BASE = "https://ai.api.cloud.yandex.net/v1"
HEADERS = {"Content-Type": "application/json", "Authorization": "Api-Key " + os.environ["YC_API_KEY"]}
ONLY = os.environ["YA_TOOLS"].split(",") if os.environ.get("YA_TOOLS") else None
# Точки в именах функций заменены: read.analytics.get_debtors → read__analytics__get_debtors.
TOOLS = [
    {"type": "function", "function": {"name": t["name"].replace(".", "__"), "description": t["description"], "parameters": t["inputSchema"]}}
    for t in data.load_tools()
    if ONLY is None or t["name"] in ONLY
]
SHORT = sys.argv[2] if len(sys.argv) > 2 else "yandexgpt-5.1"


def model_uri():
    listing = json.load(urllib.request.urlopen(urllib.request.Request(BASE + "/models", headers=HEADERS), timeout=30))
    uris = {m["id"].split("/", 3)[-1].removesuffix("/latest"): m["id"] for m in listing["data"]}
    return uris[SHORT]


MODEL = model_uri() if __name__ == "__main__" else None


def api(messages):
    body = {"model": MODEL, "messages": messages, "tools": TOOLS, "temperature": 0.1, "max_tokens": 3000}
    request = urllib.request.Request(BASE + "/chat/completions", json.dumps(body, ensure_ascii=False).encode(), HEADERS)
    try:
        return json.load(urllib.request.urlopen(request, timeout=300))
    except urllib.error.HTTPError as e:
        raise RuntimeError(f"HTTP {e.code}: {e.read().decode()[:300]}")


def ask(question):
    messages = [{"role": "system", "content": data.SYSTEM}, {"role": "user", "content": question}]
    started, called = time.time(), []
    for _ in range(8):
        message = api(messages)["choices"][0]["message"]
        calls = message.get("tool_calls") or []
        if not calls:
            return {"sec": round(time.time() - started, 1), "tools": called, "answer": message.get("content") or ""}
        messages.append({"role": "assistant", "content": message.get("content") or "", "tool_calls": calls})
        for call in calls:
            name = call["function"]["name"].replace("__", ".")
            called.append(name)
            args = call["function"].get("arguments") or "{}"
            messages.append({"role": "tool", "tool_call_id": call["id"], "content": data.text(name, json.loads(args) if isinstance(args, str) else args)})
    return {"sec": round(time.time() - started, 1), "tools": called, "answer": "", "error": "больше 8 шагов"}


if __name__ == "__main__":
    only = [int(x) for x in sys.argv[3].split(",")] if len(sys.argv) > 3 else None
    for run in range(int(sys.argv[1])):
        for number, (question, facts) in enumerate(data.QUESTIONS):
            if only is not None and number not in only:
                continue
            row = ask(question)
            row.update(who="yandex", model=SHORT, run=run, q=number, ok=data.has(row["answer"], facts))
            common.record(row)
            print(run, number, row["sec"], row["ok"], row["tools"], row.get("error", ""), flush=True)
