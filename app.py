import json
import hashlib
from datetime import datetime
import streamlit as st
from docx import Document
from mx_memory import MXMemory

st.set_page_config(page_title="MX-Memory • Детерминированная память на CPU", layout="wide")

st.markdown("""
<style>
  :root { --background-color: #FAF9F5 !important; --secondary-background-color: #FFFFFF !important; --text-color: #141413 !important; }
  html, body, .stApp, [data-testid="stAppViewContainer"], [data-testid="stHeader"] { background-color: #FAF9F5 !important; color: #141413 !important; }
  p, span, label, div, h1, h2, h3, li, td, th { color: #141413; }
  textarea, input, select, [data-baseweb="input"] input, [data-baseweb="textarea"] textarea, [data-baseweb="select"] > div {
    background-color: #FFFFFF !important; color: #141413 !important; border: 1px solid #D5D2C8 !important; border-radius: 10px !important; -webkit-text-fill-color: #141413 !important;
  }
  [data-baseweb="base-input"] { background-color: #FFFFFF !important; }
  div[data-testid="stExpander"] summary { background-color: #FFFFFF !important; border: 1px solid #E5E2D9 !important; border-left: 4px solid #D97757 !important; border-radius: 10px !important; font-weight: 700 !important; color: #141413 !important; }
  footer, #MainMenu, [data-testid="stDecoration"] { visibility: hidden; height: 0; }
  .mx-card { background: #FFFFFF !important; border: 1px solid #E5E2D9; border-radius: 14px; padding: 16px 20px; margin-bottom: 12px; color: #141413 !important; }
  .mx-head { border-left: 4px solid #D97757; }
  .mx-title { font-size: 20px; font-weight: 700; color: #141413 !important; margin: 0; }
  .mx-sub { font-size: 13.5px; color: #5E5D59 !important; margin-top: 4px; }
  .mx-tag { display: inline-block; font-size: 11px; font-weight: 700; padding: 2px 8px; border-radius: 6px; background: #FDF2EE !important; color: #D97757 !important; border: 1px solid #F3D9B8; }
  div.stButton > button[kind="primary"] { background-color: #D97757 !important; border: none !important; color: #FFFFFF !important; border-radius: 10px !important; font-weight: 700 !important; padding: 10px 18px !important; }
  div.stButton > button[kind="primary"] p { color: #FFFFFF !important; }
  div.stButton > button[kind="secondary"] { background-color: #FFFFFF !important; border: 1px solid #D5D2C8 !important; color: #141413 !important; border-radius: 10px !important; font-weight: 600 !important; }
  .mx-tbl { width: 100%; border-collapse: collapse; font-size: 13px; background: #FFFFFF; margin-top: 8px; }
  .mx-tbl th { background: #F2F0E9; text-align: left; padding: 9px 10px; border: 1px solid #E5E2D9; font-weight: 700; }
  .mx-tbl td { padding: 8px 10px; border: 1px solid #E5E2D9; vertical-align: top; }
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
    <span class="mx-tag">CPU-ONLY • МОРФОЛОГИЯ • SHA-256 • 1С</span>
  </div>
  <div class="mx-sub">Детерминированная корпоративная память, аудит регламентов и компилятор квинтуплетов без GPU и галлюцинаций LLM.</div>
</div>
""", unsafe_allow_html=True)

with st.expander("Инструкция по применению и сравнение с западными аналогами (Mem0 / Letta)", expanded=False):
    st.markdown("""
    **Как работать с сервисом за 4 шага:**
    1. **Выберите контур и права доступа** ниже (филиал/отдел и роль: *Руководитель / Центр* или *Сотрудник филиала*).
    2. **Загрузите регламент или договор** на вкладке «01. Запись регламентов» (вручную или файлом `.docx` / `.txt`). Система на CPU без нейросетей разложит текст на квинтуплеты с условиями (`IF`) и исключениями (`UNLESS`).
    3. **Проверьте противоречия и выполните поиск** на вкладке «02. Детерминированный поиск» (система понимает любые падежи и автоматически отправляет в архив устаревшие нормы).
    4. **Обменяйтесь данными с 1С и распечатайте отчёт** на вкладке «03. Управленческий отчёт, 1С и печать (PDF / Word)» с указанием кода уполномоченного лица.
    """)
    st.markdown("""
    <table class="mx-tbl">
      <thead>
        <tr>
          <th style="width:22%;">Критерий</th>
          <th style="width:36%;">Западные аналоги (Mem0, Letta, Hindsight)</th>
          <th style="width:42%;">MX-Memory Engine (MXPro 5.0 Core)</th>
        </tr>
      </thead>
      <tbody>
        <tr><td><b>Железо и затраты</b></td><td>Требуют постоянных вызовов дорогих LLM и серверных видеокарт (GPU).</td><td><b>100% на обычных процессорах (CPU).</b> Нулевой расход токенов LLM и видеокарт.</td></tr>
        <tr><td><b>Точность на условиях</b></td><td>Пересказывают текст нейросетью и часто теряют исключения («кроме госконтрактов»).</td><td><b>Строгие квинтуплеты с логикой:</b> Субъект — Предикат — Объект + Условие (IF) + Исключение (UNLESS).</td></tr>
        <tr><td><b>Поиск противоречий</b></td><td>Требуют повторных вызовов нейросети; старые версии часто стираются.</td><td><b>Автоматическая архивация (Тест Белла):</b> мгновенно выявляет конфликты между филиалами.</td></tr>
        <tr><td><b>Интеграция и РФ</b></td><td>Зарубежные облака, нет русской морфологии и выгрузки в 1С.</td><td><b>Снятие омографов (pymorphy3), обмен с 1С (Windows-1251),</b> SHA-256 и печать в PDF/Word.</td></tr>
      </tbody>
    </table>
    """, unsafe_allow_html=True)
with st.expander("Корпоративный чат филиалов и отделов (с разграничением прав доступа)", expanded=False):
    c_role1, c_role2, c_role3 = st.columns([2, 2, 2])
    with c_role1:
        access_role = st.selectbox("Полномочия доступа:", [
            "Руководитель / Центр (видит все филиалы)",
            "Сотрудник филиала (свой отдел + приказы центра)",
            "Аудитор / Служба безопасности (только чтение)"
        ])
    with c_role2:
        branch_name = st.selectbox("Филиал / Подразделение:", [
            "Головной офис (Центр)", "Филиал Урал (Уфа)", "Филиал Сибирь", "Юридический департамент", "Бухгалтерия и 1С"
        ])
    with c_role3:
        staff_name = st.text_input("ФИО / Должность сотрудника:", value="Начальник отдела")

    is_admin_role = access_role.startswith("Руководитель")
    is_readonly = access_role.startswith("Аудитор")
    msgs = mem.get_chat_msgs(branch=branch_name, is_admin=is_admin_role)

    if not msgs:
        st.caption("Сообщений в выбранном контуре доступа пока нет.")
    else:
        for m in msgs[-12:]:
            dir_badge = " • ОБЩАЯ ДИРЕКТИВА ЦЕНТРА" if m["is_directive"] else ""
            st.markdown(f"""
            <div style="background:#FFFFFF; border:1px solid #E5E2D9; border-left:3px solid {'#D97757' if m['is_directive'] else '#8E8C86'}; border-radius:8px; padding:8px 12px; margin-bottom:6px; font-size:13px;">
              <div style="font-size:11px; color:#5E5D59;"><b>{m['author']}</b> ({m['branch']} • {m['role']}) • {m['created_at']}<span style="color:#D97757; font-weight:700;">{dir_badge}</span></div>
              <div style="margin-top:3px; color:#141413;">{m['message']}</div>
            </div>
            """, unsafe_allow_html=True)

    if not is_readonly:
        ch_in1, ch_in2 = st.columns([4, 1])
        with ch_in1:
            chat_txt = st.text_input("Сообщение для филиала или распоряжение:", key="corp_chat_input", placeholder="Введите сообщение или норму регламента...")
        with ch_in2:
            is_dir = st.checkbox("Директива всем", disabled=not is_admin_role)
        b_ch1, b_ch2 = st.columns(2)
        with b_ch1:
            if st.button("Отправить в чат", use_container_width=True):
                if chat_txt.strip():
                    mem.add_chat_msg(branch_name, staff_name, access_role.split(" (")[0], chat_txt, is_directive=is_dir)
                    st.rerun()
        with b_ch2:
            if st.button("Отправить и записать в память как регламент", type="primary", use_container_width=True):
                if chat_txt.strip():
                    mem.add_chat_msg(branch_name, staff_name, access_role.split(" (")[0], chat_txt, is_directive=is_dir)
                    mem.add(chat_txt, user_id=branch_name)
                    st.rerun()

col_u1, col_u2 = st.columns([2, 3])
with col_u1:
    user_id = st.text_input("Активный контур памяти (user_id):", value=branch_name)
with col_u2:
    st.markdown("<div style='padding-top:28px; font-size:13px; color:#5E5D59;'>Изолированная база регламентов контура с подписью SHA-256 и контролем противоречий.</div>", unsafe_allow_html=True)
tab1, tab2, tab3 = st.tabs([
    "01. Запись регламентов и Word/TXT",
    "02. Детерминированный поиск по смыслу",
    "03. Управленческий отчёт, 1С и печать (PDF / Word)"
])

with tab1:
    sample_txt = (
        "Поставщик вправе приостановить отгрузку товара, если задержка оплаты превышает 10 рабочих дней, за исключением государственных контрактов.\n"
        "Заказчик обязан подписать акт сдачи-приемки в течение 5 рабочих дней."
    )
    c_in1, c_in2 = st.columns([3, 2])
    with c_in1:
        doc_title_in = st.text_input("Название регламента / приказа (при ручном вводе):", value="Регламент_поставки_2026.docx")
        in_text = st.text_area("Текст договора, приказа или регламента:", value=sample_txt, height=130)
    with c_in2:
        up_files = st.file_uploader("Пакетная загрузка документов (.docx / .txt, до 5 МБ):", type=["docx", "txt"], accept_multiple_files=True)
        if up_files:
            st.success(f"Выбрано документов для индексации: {len(up_files)}")

    if st.button("Скомпилировать документы в память (CPU)", type="primary"):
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
                    <span class="mx-tag">{item['doc_name']} • {item['modality']} • {item['bell_status']}</span>
                  </div>
                  <div style="font-size:12.5px; color:#5E5D59;">
                    Условие (IF): <b>{item['condition_if'] or 'нет'}</b> • Исключение (UNLESS): <b>{item['exception_unless'] or 'нет'}</b> • SHA-256: <code>{item['sha256'][:14]}...</code>
                  </div>
                </div>
                """, unsafe_allow_html=True)
                if item["archived"]:
                    st.warning(f"Обнаружено противоречие с документом «{item['archived'][0].get('old_doc', 'архив')}» (ID: {item['archived'][0]['archived_id']}).")

with tab2:
    s_c1, s_c2, s_c3 = st.columns([3, 2, 2])
    with s_c1:
        q_str = st.text_input("Тематика или суть вопроса (без знания названия файла):", placeholder="Например: отгрузка товара или сроки подписания акта")
    with s_c2:
        must_w = st.text_input("Обязательные слова (через пробел):", placeholder="Например: госконтракт дней")
    with s_c3:
        cond_flt = st.selectbox("Фильтр условий и норм:", ["Все", "Только с условиями (IF)", "Только с исключениями (UNLESS)", "ОБЯЗАННОСТЬ", "ПРАВО", "ЗАПРЕТ"])
    if st.button("Найти документ и проверенные нормы", type="primary"):
        hits = mem.search(q_str, user_id=user_id, must_words=must_w, cond_filter=cond_flt)
        if not hits:
            st.info("Документов по заданной тематике и условиям не найдено.")
        else:
            found_docs = list(dict.fromkeys(h["doc_name"] for h in hits))
            st.success(f"Найдено в документах ({len(found_docs)}): {', '.join(found_docs)}")
            for h in hits:
                st.markdown(f"""
                <div class="mx-card">
                  <div style="display:flex; justify-content:space-between; margin-bottom:4px; flex-wrap:wrap; gap:6px;">
                    <b>Документ: {h['doc_name']}</b>
                    <span class="mx-tag">{h['modality']} • SHA-256: {h['sha256'][:12]}</span>
                  </div>
                  <div style="font-size:13.5px; font-weight:700; color:#141413; margin-bottom:4px;">{h['subject']} — {h['predicate']} — {h['object']}</div>
                  <div style="font-size:13px; color:#141413; margin-bottom:4px;">Цитата: «{h['source']}»</div>
                  <div style="font-size:12px; color:#5E5D59;">Условие (IF): <b>{h['condition_if'] or '—'}</b> | Исключение (UNLESS): <b>{h['exception_unless'] or '—'}</b></div>
                </div>
                """, unsafe_allow_html=True)


with tab3:
    hist = mem.history(user_id=user_id)
    active_cnt = sum(1 for r in hist if r["status"] == "ACTIVE")
    arch_cnt = sum(1 for r in hist if r["status"] == "ARCHIVED")
    clean_idx = round((active_cnt / len(hist)) * 100, 1) if hist else 100.0

    st.subheader("1. Сводный управленческий отчёт для руководства")
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Всего норм в контуре", len(hist))
    m2.metric("Действующих (ACTIVE)", active_cnt)
    m3.metric("Устаревших / Конфликтов", arch_cnt)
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
        rows_html = "".join(f"<tr><td>{r['id']}</td><td>{r['subject']}</td><td>{r['predicate']}</td><td>{r['object']}</td><td>{r['modality']}</td><td>{r['status']}</td><td>{r['sha256'][:12]}</td></tr>" for r in hist[:50])
        protocol_html = f"<!DOCTYPE html><html lang='ru'><head><meta charset='UTF-8'><title>Протокол MX-Memory</title><style>body{{font-family:Arial,sans-serif;color:#141413;padding:24px;}}table{{width:100%;border-collapse:collapse;font-size:12px;margin-top:14px;}}th,td{{border:1px solid #999;padding:6px 8px;text-align:left;}}th{{background:#F2F0E9;}}.btn{{padding:10px 18px;background:#D97757;color:#FFF;border:none;border-radius:6px;font-weight:bold;cursor:pointer;margin-bottom:16px;}}@media print{{.btn{{display:none;}}}}</style></head><body><button class='btn' onclick='window.print()'>Печать / Сохранить как PDF</button><h2>ОФИЦИАЛЬНЫЙ ПРОТОКОЛ ДЕТЕРМИНИРОВАННОГО АУДИТА РЕГЛАМЕНТОВ (MX-MEMORY)</h2><p><b>Контур:</b> {user_id} | <b>Дата:</b> {now_str}</p><p><b>Уполномоченное лицо:</b> {signer_fio} | <b>Код верификации:</b> <code>{auth_sig}</code></p><p><b>Сводка:</b> Всего: {len(hist)} • Активных: {active_cnt} • Конфликтов/Архив: {arch_cnt} • Согласованность: {clean_idx}%</p><table><thead><tr><th>ID</th><th>Субъект</th><th>Предикат</th><th>Объект</th><th>Модальность</th><th>Статус</th><th>SHA-256</th></tr></thead><tbody>{rows_html}</tbody></table><p style='margin-top:24px;'>Подпись: ______________________ / {signer_fio} /</p></body></html>"

        dl1, dl2 = st.columns(2)
        with dl1:
            st.download_button("Открыть и распечатать / Сохранить в PDF (.html)", data=protocol_html.encode("utf-8"), file_name=f"Protocol_PDF_{user_id}.html", mime="text/html", type="primary", use_container_width=True)
        with dl2:
            st.download_button("Скачать протокол для Microsoft Word (.doc)", data=protocol_html.encode("utf-8"), file_name=f"Protocol_Word_{user_id}.doc", mime="application/msword", use_container_width=True)

    if hist:
        st.divider()
        st.dataframe(hist, use_container_width=True)
