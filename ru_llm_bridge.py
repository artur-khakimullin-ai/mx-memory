import uuid
import urllib3
import requests
from typing import List, Dict, Any

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

def _build_strict_context(hits: List[Dict[str, Any]]) -> str:
    lines = []
    for i, h in enumerate(hits, 1):
        cond = f" | Условие: {h['condition_if']}" if h.get("condition_if") else ""
        exc = f" | Исключение: {h['exception_unless']}" if h.get("exception_unless") else ""
        lines.append(f"[{i}] Документ «{h.get('doc_name', 'Регламент')}» ({h['modality']}): {h['source']}{cond}{exc}")
    return "\n".join(lines)

def ask_russian_llm(provider: str, question: str, hits: List[Dict[str, Any]], api_key: str = "", folder_id: str = "") -> str:
    if not hits:
        return "В базе знаний MX-Memory по данному запросу не найдено проверенных норм. Ответ без опоры на документы заблокирован."
    ctx = _build_strict_context(hits)
    sys_prompt = (
        "Ты строгий корпоративный аналитик. Отвечай ТОЛЬКО на основе переданных фактов из базы MX-Memory. "
        "Обязательно указывай название документа и все условия/исключения. Запрещено додумывать информацию."
    )
    user_msg = f"Проверенные факты из базы:\n{ctx}\n\nВопрос сотрудника: {question}"

    if provider == "Локальный синтез MXPro (без ключа API)" or not api_key.strip():
        summary = "\n".join(f"• {h['subject']} — {h['predicate']} — {h['object']} (Источник: «{h.get('doc_name', 'Регламент')}»)" for h in hits[:5])
        return f"Сводный ответ по проверенным нормам контура:\n{summary}"

    try:
        if provider == "GigaChat (Сбер API)":
            auth_r = requests.post(
                "https://sberbank.ru",
                headers={"Content-Type": "application/x-www-form-urlencoded", "Accept": "application/json", "RqUID": str(uuid.uuid4()), "Authorization": f"Basic {api_key.strip()}"},
                data={"scope": "GIGACHAT_API_PERS"}, verify=False, timeout=15
            )
            token = auth_r.json().get("access_token", "")
            chat_r = requests.post(
                "https://sberbank.ru",
                headers={"Content-Type": "application/json", "Authorization": f"Bearer {token}"},
                json={"model": "GigaChat", "temperature": 0.1, "messages": [{"role": "system", "content": sys_prompt}, {"role": "user", "content": user_msg}]},
                verify=False, timeout=20
            )
            return chat_r.json()["choices"][0]["message"]["content"]

        if provider == "YandexGPT (Yandex Cloud)":
            y_r = requests.post(
                "https://yandex.net",
                headers={"Content-Type": "application/json", "Authorization": f"Api-Key {api_key.strip()}"},
                json={"modelUri": f"gpt://{folder_id.strip()}/yandexgpt-lite/latest", "completionOptions": {"stream": False, "temperature": 0.1}, "messages": [{"role": "system", "text": sys_prompt}, {"role": "user", "text": user_msg}]},
                timeout=20
            )
            return y_r.json()["result"]["alternatives"][0]["message"]["text"]
    except Exception as e:
        return f"Ошибка подключения к API нейросети: {e}"
    return "Выберите провайдера нейросети."
