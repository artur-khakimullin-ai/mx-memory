import json
import hashlib
from datetime import datetime
import streamlit as st
from docx import Document
from mx_memory import MXMemory
from ru_llm_bridge import ask_russian_llm

st.set_page_config(page_title="MX-Memory • Детерминированная память на CPU", layout="wide")

st.markdown("""
<style>
  :root { --background-color: #FAF9F5 !important; --secondary-background-color: #FFFFFF !important; --text-color: #141413 !important; }
  html, body, .stApp, [data-testid="stAppViewContainer"], [data-testid="stHeader"] {
    background-color: #FAF9F5 !important; color: #141413 !important;
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif !important;
  }
  p, span, label, div, h1, h2, h3, li, td, th, button, input, textarea {
    color: #141413; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif !important;
  }
  textarea, input, select, [data-baseweb="input"] input, [data-baseweb="textarea"] textarea, [data-baseweb="select"] > div {
    background-color: #FFFFFF !important; color: #141413 !important; border: 1px solid #D5D2C8 !important; border-radius: 10px !important; -webkit-text-fill-color: #141413 !important; font-size: 13.5px !important;
  }
  [data-baseweb="base-input"] { background-color: #FFFFFF !important; }
  div[data-testid="stExpander"] summary { background-color: #FFFFFF !important; border: 1px solid #E5E2D9 !important; border-left: 4px solid #D97757 !important; border-radius: 10px !important; font-weight: 700 !important; font-size: 14px !important; }
  button[data-baseweb="tab"] p { font-size: 13.5px !important; font-weight: 700 !important; letter-spacing: 0 !important; }
  [data-testid="stMetricValue"] { font-size: 24px !important; font-weight: 800 !important; color: #141413 !important; }
  [data-testid="stMetricLabel"] p { font-size: 12.5px !important; color: #5E5D59 !important; font-weight: 600 !important; }
  footer, #MainMenu, [data-testid="stDecoration"] { visibility: hidden; height: 0; }
  .mx-card { background: #FFFFFF !important; border: 1px solid #E5E2D9; border-radius: 12px; padding: 14px 18px; margin-bottom: 10px; }
  .mx-head { border-left: 4px solid #D97757; }
  .mx-title { font-size: 19px; font-weight: 700; margin: 0; }
  .mx-sub { font-size: 13px; color: #5E5D59 !important; margin-top: 4px; }
  .mx-tag { display: inline-block; font-size: 11px; font-weight: 700; padding: 2px 8px; border-radius: 6px; background: #FDF2EE !important; color: #D97757 !important; border: 1px solid #F3D9B8; }
  div.stButton > button[kind="primary"] { background-color: #D97757 !important; border: none !important; color: #FFFFFF !important; border-radius: 10px !important; font-weight: 700 !important; font-size: 13.5px !important; }
  div.stButton > button[kind="primary"] p { color: #FFFFFF !important; }
  div.stButton > button[kind="secondary"] { background-color: #FFFFFF !important; border: 1px solid #D5D2C8 !important; border-radius: 10px !important; font-weight: 600 !important; font-size: 13px !important; }
  .mx-tbl { width: 100%; border-collapse: collapse; font-size: 13px; line-height: 1.45; background: #FFFFFF; margin-top: 8px; }
  .mx-tbl th { background: #F2F0E9; text-align: left; padding: 10px 12px; border: 1px solid #E5E2D9; font-weight: 700; }
  .mx-tbl td { padding: 9px 12px; border: 1px solid #E5E2D9; vertical-align: top; }
</style>
""", unsafe_allow_html=True)

@st.cache_resource
def get_engine():
    return MXMemory("mx_memory_v3.db")

mem = get_engine()
def read_doc_file(f):
    if not f:
        return ""
    if f.name.lower().endswith(".docx"):
        doc = Document(f)
        return "\n".join(p.text for p in doc.paragraphs if p.text.strip())
    return f.read().decode("utf-8", errors="ignore")

st.markdown("""
<div class="mx-card mx-head">
  <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px;">
    <h1 class="mx-title">MX-Memory Engine (MXPro 5.0 Core)</h1>
    <span class="mx-tag">CPU-ONLY • МОРФОЛОГИЯ MXPRO • 1С • GIGACHAT / YANDEXGPT</span>
  </div>
  <div class="mx-sub">Детерминированная корпоративная память, аудит регламентов и компилятор квинтуплетов без GPU и галлюцинаций LLM.</div>
</div>
""", unsafe_allow_html=True)

with st.expander("Инструкция по применению и сравнение с западными аналогами", expanded=False):
    st.markdown("""
    **Как работать с сервисом за 4 шага:**
    1. **Выберите контур и права доступа** (филиал/отдел и роль: *Руководитель / Центр*, *Сотрудник филиала* или *Аудитор*).
    2. **Загрузите пакет документов** на первой вкладке (вручную или сразу несколько файлов `.docx` / `.txt`). Движок на CPU разложит тексты на квинтуплеты с условиями (`IF`) и исключениями (`UNLESS`).
    3. **Найдите нужный документ по тематике или спросите российскую нейросеть** на второй вкладке — GigaChat или YandexGPT ответят строго по проверенным нормам вашей базы.
    4. **Выгрузите реестр в 1С или распечатайте протокол** на третьей вкладке с вводом кода уполномоченного лица.
    """)
    st.markdown("""
    <table class="mx-tbl">
      <thead>
        <tr>
          <th style="width:22%;">Критерий</th>
          <th style="width:36%;">Западные аналоги (Mem0, Letta)</th>
          <th style="width:42%;">MX-Memory Engine (MXPro 5.0 Core)</th>
        </tr>
      </thead>
      <tbody>
        <tr><td><b>Железо и затраты</b></td><td>Требуют постоянных вызовов дорогих LLM и серверных видеокарт (GPU).</td><td><b>100% на обычных процессорах (CPU).</b> Нулевой расход токенов LLM при индексации.</td></tr>
        <tr><td><b>Точность на условиях</b></td><td>Пересказывают текст нейросетью и часто теряют исключения («кроме госконтрактов»).</td><td><b>Строгие квинтуплеты с логикой:</b> Субъект — Предикат — Объект + Условие (IF) + Исключение (UNLESS).</td></tr>
        <tr><td><b>Поиск противоречий</b></td><td>Требуют повторных вызовов нейросети; старые версии часто стираются.</td><td><b>Кросс-верификация MX-Audit:</b> мгновенно выявляет конфликты между филиалами и сохраняет архив.</td></tr>
        <tr><td><b>Интеграция и РФ</b></td><td>Зарубежные облака, нет русской морфологии и обмена с 1С.</td><td><b>Морфологическое ядро MXPro, обмен с 1С (Windows-1251),</b> GigaChat/YandexGPT и печать PDF/Word.</td></tr>
      </tbody>
    </table>
    """, unsafe_allow_html=True)

with st.expander("Корпоративный чат филиалов и отделов (разграничение прав доступа)", expanded=False):
    c_role1, c_role2, c_role3 = st.columns(3)
    with c_role1:
        access_role = st.selectbox("Полномочия доступа:", ["Руководитель / Центр (все филиалы)", "Сотрудник филиала (свой отдел)", "Аудитор (только чтение)"])
    with c_role2:
        branch_name = st.selectbox("Филиал / Подразделение:", ["Головной офис (Центр)", "Филиал Урал (Уфа)", "Филиал Сибирь", "Юридический департамент", "Бухгалтерия и 1С"])
    with c_role3:
        staff_name = st.text_input("ФИО / Должность:", value="Начальник отдела")

    is_admin_role = access_role.startswith("Руководитель")
    is_readonly = access_role.startswith("Аудитор")
    msgs = mem.get_chat_msgs(branch=branch_name, is_admin=is_admin_role)
    for m in msgs[-10:]:
        dir_badge = " • ОБЩАЯ ДИРЕКТИВА ЦЕНТРА" if m["is_directive"] else ""
        st.markdown(f"<div style='background:#FFF; border:1px solid #E5E2D9; border-left:3px solid #D97757; border-radius:8px; padding:8px 12px; margin-bottom:6px; font-size:13px;'><div style='font-size:11.5px; color:#5E5D59;'><b>{m['author']}</b> ({m['branch']}) • {m['created_at']}<b style='color:#D97757;'>{dir_badge}</b></div><div>{m['message']}</div></div>", unsafe_allow_html=True)

    if not is_readonly:
        ch_in1, ch_in2 = st.columns([4, 1])
        with ch_in1:
            chat_txt = st.text_input("Сообщение для филиала или распоряжение:", key="corp_chat_input")
        with ch_in2:
            is_dir = st.checkbox("Всем филиалам", disabled=not is_admin_role)
        b_ch1, b_ch2 = st.columns(2)
        with b_ch1:
            if st.button("Отправить в чат", use_container_width=True) and chat_txt.strip():
                mem.add_chat_msg(branch_name, staff_name, access_role.split(" (")[0], chat_txt, is_directive=is_dir)
                st.rerun()
        with b_ch2:
            if st.button("Отправить и записать как регламент", type="primary", use_container_width=True) and chat_txt.strip():
                mem.add_chat_msg(branch_name, staff_name, access_role.split(" (")[0], chat_txt, is_directive=is_dir)
                mem.add(chat_txt, user_id=branch_name, doc_name=f"Директива_{branch_name}")
                st.rerun()
col_u1, col_u2 = st.columns([2, 3])
with col_u1:
    user_id = st.text_input("Активный контур памяти:", value=branch_name)
with col_u2:
    st.markdown("<div style='padding-top:28px; font-size:13px; color:#5E5D59;'>Изолированная база регламентов контура с автоматическим контролем противоречий MX-Audit.</div>", unsafe_allow_html=True)

tab1, tab2, tab3 = st.tabs([
    "1. Запись регламентов и Word / TXT",
    "2. Поиск документов и нейросети РФ",
    "3. Отчёт руководству, 1С и печать"
])

with tab1:
    sample_txt = (
        "Поставщик вправе приостановить отгрузку товара, если задержка оплаты превышает 10 рабочих дней, за исключением государственных контрактов.\n"
        "Заказчик обязан подписать акт сдачи-приемки в течение 5 рабочих дней."
    )
    c_in1, c_in2 = st.columns([3, 2])
    with c_in1:
        doc_title_in = st.text_input("Название документа при ручном вводе:", value="Регламент_поставки_2026.docx")
        in_text = st.text_area("Текст договора, приказа или регламента:", value=sample_txt, height=130)
    with c_in2:
        up_files = st.file_uploader("Пакетная загрузка документов (.docx / .txt, до 5 МБ):", type=["docx", "txt"], accept_multiple_files=True)
        if up_files:
            st.success(f"Выбрано файлов для обработки: {len(up_files)}")

    if st.button("Скомпилировать в квинтуплеты (CPU)", type="primary"):
        res = []
        if up_files:
            for f in up_files:
                txt_f = read_doc_file(f)
                if txt_f.strip():
                    res.extend(mem.add(txt_f, user_id=user_id, doc_name=f.name))
        elif in_text.strip():
            res = mem.add(in_text, user_id=user_id, doc_name=doc_title_in.strip() or "Ручной ввод")
        if not res:
            st.warning("Введите текст или выберите файлы для обработки.")
        else:
            st.success(f"Скомпилировано узлов на CPU: {len(res)} (расход токенов LLM: 0)")
            for item in res[:25]:
                st.markdown(f"""
                <div class="mx-card">
                  <div style="display:flex; justify-content:space-between; margin-bottom:6px; flex-wrap:wrap; gap:6px;">
                    <b>{item['subject']} → {item['predicate']} → {item['object']}</b>
                    <span class="mx-tag">{item['doc_name']} • {item['modality']}</span>
                  </div>
                  <div style="font-size:13px; color:#5E5D59;">
                    Условие (IF): <b>{item['condition_if'] or 'нет'}</b> • Исключение (UNLESS): <b>{item['exception_unless'] or 'нет'}</b>
                  </div>
                </div>
                """, unsafe_allow_html=True)
                with st.popover("Скопировать контрольный код"):
                    st.code(item["sha256"], language=None)
                if item["archived"]:
                    st.warning(f"Выявлено противоречие с документом «{item['archived'][0].get('old_doc', 'архив')}» (прежняя норма переведена в архив).")
with tab2:
    s_c1, s_c2, s_c3 = st.columns([3, 2, 2])
    with s_c1:
        q_str = st.text_input("Тематика или суть вопроса (без названия файла):", placeholder="Например: отгрузка товара или сроки подписания акта")
    with s_c2:
        must_w = st.text_input("Обязательные слова (через пробел):", placeholder="Например: госконтракт дней")
    with s_c3:
        cond_flt = st.selectbox("Фильтр условий и норм:", ["Все", "Только с условиями (IF)", "Только с исключениями (UNLESS)", "ОБЯЗАННОСТЬ", "ПРАВО", "ЗАПРЕТ"])

    with st.expander("Подключить российскую нейросеть (GigaChat / YandexGPT) для ответа по базе", expanded=False):
        llm_c1, llm_c2, llm_c3 = st.columns(3)
        with llm_c1:
            ru_provider = st.selectbox("Модель нейросети РФ:", ["Локальный синтез MXPro (без ключа API)", "GigaChat (Сбер API)", "YandexGPT (Yandex Cloud)"])
        with llm_c2:
            ru_api_key = st.text_input("API-ключ (Authorization Key / Api-Key):", type="password")
        with llm_c3:
            ru_folder = st.text_input("Folder ID (только для YandexGPT):", placeholder="b1g...")

    if st.button("Найти документы и сформировать ответ", type="primary"):
        hits = mem.search(q_str, user_id=user_id, must_words=must_w, cond_filter=cond_flt)
        if not hits:
            st.info("Документов по заданной тематике и условиям не найдено.")
        else:
            found_docs = list(dict.fromkeys(h["doc_name"] for h in hits))
            st.success(f"Найдено в документах ({len(found_docs)}): {', '.join(found_docs)}")
            llm_ans = ask_russian_llm(ru_provider, q_str or must_w, hits, api_key=ru_api_key, folder_id=ru_folder)
            st.markdown(f"<div class='mx-card mx-head'><b>Ответ аналитика ({ru_provider}):</b><div style='margin-top:6px; font-size:13.5px; line-height:1.45;'>{llm_ans}</div></div>", unsafe_allow_html=True)
            for h in hits:
                st.markdown(f"""
                <div class="mx-card">
                  <div style="display:flex; justify-content:space-between; margin-bottom:4px; flex-wrap:wrap; gap:6px;">
                    <b>Документ: {h['doc_name']}</b>
                    <span class="mx-tag">{h['modality']}</span>
                  </div>
                  <div style="font-size:13.5px; font-weight:700; margin-bottom:4px;">{h['subject']} — {h['predicate']} — {h['object']}</div>
                  <div style="font-size:13px; margin-bottom:4px;">Цитата: «{h['source']}»</div>
                  <div style="font-size:12.5px; color:#5E5D59;">Условие (IF): <b>{h['condition_if'] or '—'}</b> | Исключение (UNLESS): <b>{h['exception_unless'] or '—'}</b></div>
                </div>
                """, unsafe_allow_html=True)
                with st.popover("Скопировать контрольный код"):
                    st.code(h["sha256"], language=None)

with tab3:
    hist = mem.history(user_id=user_id)
    active_cnt = sum(1 for r in hist if r["status"] == "ACTIVE")
    arch_cnt = sum(1 for r in hist if r["status"] == "ARCHIVED")
    clean_idx = round((active_cnt / len(hist)) * 100, 1) if hist else 100.0

    st.subheader("1. Сводный управленческий отчёт для руководства")
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Всего норм в контуре", len(hist))
    m2.metric("Действующих (ACTIVE)", active_cnt)
    m3.metric("Устаревших (ARCHIVED)", arch_cnt)
    m4.metric("Индекс согласованности", f"{clean_idx}%")

    st.divider()
    st.subheader("2. Прямой обмен с 1С:Бухгалтерией и 1С:Документооборотом")
    c_1c1, c_1c2, c_1c3 = st.columns(3)
    with c_1c1:
        st.download_button("Выгрузить в 1С (.csv Windows-1251)", data=mem.export_1c_csv(user_id=user_id), file_name=f"1C_Export_{user_id}.csv", mime="text/csv", use_container_width=True)
    with c_1c2:
        st.download_button("Выгрузить в API / JSON (.json)", data=json.dumps(hist, ensure_ascii=False, indent=2), file_name=f"MX_Memory_{user_id}.json", mime="application/json", use_container_width=True)
    with c_1c3:
        up_1c = st.file_uploader("Загрузить реестр из 1С (.csv):", type=["csv"], label_visibility="collapsed")
        if up_1c:
            imp_n = mem.import_1c_csv(up_1c.read(), user_id=user_id)
            st.success(f"Загружено из 1С: {imp_n} записей.")

    st.divider()
    st.subheader("3. Официальная печать протокола с кодом уполномоченного лица")
    p_col1, p_col2 = st.columns(2)
    with p_col1:
        auth_code = st.text_input("Код уполномоченного лица (ЭЦП / Табельный код):", value="AUTH-2026-8491", type="password")
    with p_col2:
        signer_fio = st.text_input("ФИО и должность ответственного лица:", value=staff_name)

    if not auth_code.strip():
        st.warning("Введите код уполномоченного лица, чтобы сформировать протокол.")
    else:
        auth_sig = hashlib.sha256(f"{auth_code}:{user_id}:{len(hist)}".encode("utf-8")).hexdigest()[:16].upper()
        now_str = datetime.now().strftime("%d.%m.%Y %H:%M")
        rows_html = "".join(f"<tr><td>{r['id']}</td><td>{r['doc_name']}</td><td>{r['subject']}</td><td>{r['predicate']}</td><td>{r['object']}</td><td>{r['modality']}</td><td>{r['status']}</td></tr>" for r in hist[:50])
        protocol_html = f"<!DOCTYPE html><html lang='ru'><head><meta charset='UTF-8'><title>Протокол MX-Memory</title><style>body{{font-family:Arial,sans-serif;color:#141413;padding:24px;}}table{{width:100%;border-collapse:collapse;font-size:12px;margin-top:14px;}}th,td{{border:1px solid #999;padding:6px 8px;text-align:left;}}th{{background:#F2F0E9;}}.btn{{padding:10px 18px;background:#D97757;color:#FFF;border:none;border-radius:6px;font-weight:bold;cursor:pointer;margin-bottom:16px;}}@media print{{.btn{{display:none;}}}}</style></head><body><button class='btn' onclick='window.print()'>Печать / Сохранить как PDF</button><h2>ОФИЦИАЛЬНЫЙ ПРОТОКОЛ АУДИТА РЕГЛАМЕНТОВ (MX-MEMORY)</h2><p><b>Контур:</b> {user_id} | <b>Дата:</b> {now_str}</p><p><b>Уполномоченное лицо:</b> {signer_fio} | <b>Код верификации:</b> <code>{auth_sig}</code></p><p><b>Сводка:</b> Всего: {len(hist)} • Активных: {active_cnt} • Конфликтов/Архив: {arch_cnt} • Согласованность: {clean_idx}%</p><table><thead><tr><th>ID</th><th>Документ</th><th>Субъект</th><th>Предикат</th><th>Объект</th><th>Модальность</th><th>Статус</th></tr></thead><tbody>{rows_html}</tbody></table><p style='margin-top:24px;'>Подпись: ______________________ / {signer_fio} /</p></body></html>"

        dl1, dl2 = st.columns(2)
        with dl1:
            st.download_button("Открыть и распечатать / Сохранить в PDF (.html)", data=protocol_html.encode("utf-8"), file_name=f"Protocol_PDF_{user_id}.html", mime="text/html", type="primary", use_container_width=True)
        with dl2:
            st.download_button("Скачать протокол для Microsoft Word (.doc)", data=protocol_html.encode("utf-8"), file_name=f"Protocol_Word_{user_id}.doc", mime="application/msword", use_container_width=True)

    if hist:
        st.divider()
        st.subheader("4. Реестр скомпилированных норм контура")
        clean_rows = [{"№": r["id"], "Документ": r["doc_name"], "Субъект": r["subject"], "Предикат": r["predicate"], "Объект": r["object"], "Тип нормы": r["modality"], "Статус": "Действует" if r["status"] == "ACTIVE" else "В архиве"} for r in hist]
        st.dataframe(clean_rows, use_container_width=True, hide_index=True)
        sel_id = st.selectbox("Скопировать криптографический отпечаток (SHA-256) для строки №:", [r["id"] for r in hist])
        sel_hash = next((r["sha256"] for r in hist if r["id"] == sel_id), "")
        st.code(sel_hash, language=None)
