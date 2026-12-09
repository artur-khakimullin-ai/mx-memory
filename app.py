import os
import uuid
import json
import hashlib
from datetime import datetime
import streamlit as st
from mx_memory import MXMemory
from ru_llm_bridge import ask_russian_llm

st.set_page_config(page_title="MX-Memory • Интеллектуальный поиск по документам, таблицам и дискам", layout="wide")
_APP_URL = "https://mx-memory.streamlit.app/"
st.markdown("""
<link rel="canonical" href="__URL__" />
<meta name="description" content="MX-Memory — российский детерминированный поисковый движок и система аудита документов, таблиц Excel, PDF, фото и видео на офисном CPU без GPU (ФИПС № 2026600164)." />
<meta name="keywords" content="MX-Memory, поиск по документам, аудит договоров, систематизация архивов, поиск по дискам, 1С, ФИПС 2026600164" />
<meta name="robots" content="index, follow" />
<script type="application/ld+json">{"@context":"https://schema.org","@type":"SoftwareApplication","name":"MX-Memory (MXPro 5.0)","operatingSystem":"Windows, Linux, macOS, Web","applicationCategory":"BusinessApplication","url":"__URL__","description":"Детерминированный смысловой поисковик по документам, договорам, таблицам и медиаархивам на офисном CPU без GPU (ФИПС № 2026600164).","offers":{"@type":"Offer","price":"0","priceCurrency":"RUB"}}</script>
<style>
""".replace("__URL__", _APP_URL), unsafe_allow_html=True)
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
    background-color: #FFFFFF !important; color: #141413 !important; border: 1px solid #D5D2C8 !important; border-radius: 10px !important; -webkit-text-fill-color: #141413 !important; font-size: 14px !important;
  }
  textarea::placeholder, input::placeholder { color: #9C6B58 !important; -webkit-text-fill-color: #9C6B58 !important; opacity: 1 !important; }

  [data-baseweb="base-input"] { background-color: #FFFFFF !important; }
  [data-testid="stFileUploaderDropzoneInstructions"] span, [data-testid="stFileUploaderDropzoneInstructions"] small, [data-testid="stFileUploaderDropzone"] svg { display: none !important; }
  [data-testid="stFileUploaderDropzoneInstructions"] > div::before { content: "Перетащите файлы сюда или нажмите кнопку ниже"; font-size: 13px; color: #5E5D59; display: block; margin-bottom: 4px; }
  [data-testid="stFileUploaderDropzone"] button { font-size: 0 !important; }
  [data-testid="stFileUploaderDropzone"] button::after { content: "Выбрать файлы"; font-size: 13px !important; font-weight: 600; color: #141413; }
  div[data-testid="stExpander"] summary { background-color: #FFFFFF !important; border: 1px solid #E5E2D9 !important; border-left: 4px solid #D97757 !important; border-radius: 10px !important; font-weight: 700 !important; font-size: 14px !important; }
  div[data-testid="stExpander"] summary span[data-testid="stIconMaterial"], [data-testid="stIconMaterial"] { display: none !important; }

  button[data-baseweb="tab"] p { font-size: 14px !important; font-weight: 700 !important; }
  [data-testid="stMetricValue"] { font-size: 24px !important; font-weight: 800 !important; }
  footer, #MainMenu, [data-testid="stDecoration"] { visibility: hidden; height: 0; }
  .mx-card { background: #FFFFFF !important; border: 1px solid #E5E2D9; border-radius: 12px; padding: 16px 20px; margin-bottom: 10px; }
  .mx-head { border-left: 4px solid #D97757; }
  .mx-title { font-size: 20px; font-weight: 700; margin: 0; }
  .mx-sub { font-size: 13.5px; color: #5E5D59 !important; margin-top: 4px; }
  .mx-tag { display: inline-block; font-size: 11px; font-weight: 700; padding: 2px 8px; border-radius: 6px; background: #FDF2EE !important; color: #D97757 !important; border: 1px solid #F3D9B8; }
  div.stButton > button[kind="primary"] { background-color: #D97757 !important; border: none !important; color: #FFFFFF !important; border-radius: 10px !important; font-weight: 700 !important; font-size: 14px !important; padding: 8px 20px !important; }
  div.stButton > button[kind="primary"] p { color: #FFFFFF !important; }
  div.stButton > button[kind="secondary"] { background-color: #FFFFFF !important; border: 1px solid #D5D2C8 !important; border-radius: 10px !important; font-weight: 600 !important; font-size: 13px !important; }
  .mx-tbl { width: 100%; border-collapse: collapse; font-size: 13px; line-height: 1.45; background: #FFFFFF; margin-top: 8px; }
  .mx-tbl th { background: #F2F0E9; text-align: left; padding: 10px 12px; border: 1px solid #E5E2D9; font-weight: 700; }
  .mx-tbl td { padding: 9px 12px; border: 1px solid #E5E2D9; vertical-align: top; }
</style>

""", unsafe_allow_html=True)

@st.cache_resource
def get_engine():
    return MXMemory("mx_memory_v4.db")

mem = get_engine()
if "mx_contour" not in st.session_state:
    st.session_state["mx_contour"] = f"private_{uuid.uuid4().hex[:10]}"
user_id = st.session_state["mx_contour"]
if not hasattr(mem, "sync_rf_norms"):
    st.cache_resource.clear()
    mem = get_engine()
if "rf_state" not in st.session_state:
    st.session_state["rf_state"] = mem.sync_rf_norms(user_id=user_id)

rf_cur = st.session_state["rf_state"]

st.markdown(f"""
<div class="mx-card mx-head">
  <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px;">
    <h1 class="mx-title">MX-Memory • Детерминированный юридический и корпоративный ИИ-помощник</h1>
    <span class="mx-tag">ФИПС № 2026600164 • CPU-ONLY • 152-ФЗ / 243-ФЗ</span>
  </div>
  <div class="mx-sub">Актуальная база РФ ({rf_cur.get('date', '')}): Ставка ЦБ РФ — <b>{rf_cur.get('key_rate', 21.0)}%</b> • CNY — <b>{rf_cur.get('CNY', 12.75)} ₽</b> • USD — <b>{rf_cur.get('USD', 92.5)} ₽</b> • Кодексы (ГК, ГПК, АПК, ЖК РФ) и позиции ВС / КС РФ</div>
</div>
""", unsafe_allow_html=True)

if st.button("Обновить базу РФ (ЦБ РФ • Кодексы ГК/ГПК/АПК/ЖК • Позиции ВС/КС РФ)", use_container_width=True):
    st.session_state["rf_state"] = mem.sync_rf_norms(user_id=user_id)
    st.success("База кодексов РФ, позиций высших судов, ключевой ставки и курсов ЦБ РФ обновлена.")
    st.rerun()

with st.expander("Описание и возможности MX-Memory • Подробное обоснование для скептиков и примеры", expanded=False):
    st.markdown("""
    ### Назначение системы MX-Memory (платформа MXPro 5.0 • Приоритет ФИПС № 2026600164)
    **MX-Memory** — это суверенный детерминированный поисково-аналитический движок и юридический верстак для бизнеса, банков, юристов, бухгалтерии и любого специалиста. В одном окне вы ставите задачу текстом или голосом, а в соседнем окне сразу получаете готовый отредактированный договор, правовую справку для суда или точный аудит ваших файлов на диске **с подсветкой скрытых рисков и нулевыми галлюцинациями**.

    ---
    ### 6 железобетонных аргументов для скептиков (ИБ, юристы, финдиректора, эксперты фондов)
    1. **Математический детерминизм вместо «угадывания» нейросетей:** Обычные языковые модели (LLM) предсказывают следующее слово вероятностно — из-за этого в 2026 году российские суды начали массово штрафовать юристов за выдуманные ссылки на несуществующие дела. Ядро `MX-Memory` (ФИПС № 2026600164) раскладывает каждый документ на строгие логические квинтуплеты (`Субъект — Предикат — Объект — Условие IF — Исключение UNLESS — Модальность`), разрешает омонимы русского языка и фиксирует каждый источник криптографическим хэшем `SHA-256`. Система физически не способна выдумать несуществующий закон или номер дела.
    2. **100% суверенность и безопасность данных (152-ФЗ и 243-ФЗ от 26.07.2026):** В отличие от облачных CRM и зарубежных ИИ-сервисов, файлы компании **никогда не покидают локальный контур**. Вся индексация Word, Excel, PDF, фото и видео выполняется локально на обычном офисном процессоре (`CPU-only`), без дорогих видеокарт (`GPU`) и без сжигания платных токенов.
    3. **Живая синхронизация с официальными источниками РФ + работа без сети (Air-Gap):** По одной кнопке программа загружает актуальную ключевую ставку и курсы валют из официального XML-потока Банка России (`cbr.ru`), свежие акты с Официального портала правовой информации (`pravo.gov.ru`) и обязательные позиции КС РФ, ВС РФ и ВАС РФ (ГК, ГПК, АПК, ЖК РФ, ТК ЕАЭС). При отключении интернета движок продолжает работу по последнему сохранённому снимку с точной датой актуальности.
    4. **Математическая валидация реквизитов и автоподстановка:** Пользователь один раз вводит реквизиты своей компании — алгоритм проверяет контрольные цифры 10/12-значного ИНН, ОГРН, БИК и 20-значного расчётного счёта по формулам ФНС и ЦБ РФ, исключая опечатки, и автоматически вписывает их во все создаваемые договоры и допсоглашения.
    5. **Детектор юридических и финансовых «мин» прямо в тексте:** Система подсвечивает коралловым и янтарным маркером критичные риски (неучтённый утилизационный сбор и ЭПТС при ввозе авто из Китая, отсутствие ссылки на доверенность у руководителя филиала по ст. 55 и 183 ГК РФ, ссылки на упразднённый ВАС РФ).
    6. **Единый минималистичный интерфейс вместо громоздкого «комбайна»:** Голосовой ввод (микрофон), окно запроса, живой текстовый редактор документа и выгрузка в 1 клик (`.DOCX` по ГОСТ с фирменным колонтитулом верификации `MX-Memory`, сохранение в Загрузки, печать в PDF и обмен реестрами в кодировке Windows-1251).
    """)
    st.markdown("""
    <table class="mx-tbl">
      <thead>
        <tr>
          <th style="width:20%;">Критерий</th>
          <th style="width:26%;">Российские аналоги (правовые базы, учётные и CRM-системы)</th>
          <th style="width:25%;">Западные ИИ-системы (облачные LLM, Mem0, Letta, Zep)</th>
          <th style="width:29%;">MX-Memory (Россия • ФИПС № 2026600164)</th>
        </tr>
      </thead>
      <tbody>
        <tr>
          <td><b>Плюсы</b></td>
          <td>• Крупные архивы региональных актов.<br>• Глубокая интеграция с бухгалтерским учётом в больших холдингах.</td>
          <td>• Высокая связность художественного пересказа.<br>• Удобство для мозгового штурма по неструктурированным идеям.</td>
          <td>• <b>Нулевые галлюцинации:</b> только точные факты, статьи кодексов РФ и цитаты.<br>• <b>100% на офисном CPU:</b> 0 ₽ на GPU и облачные токены.<br>• <b>Защита по 152-ФЗ / 243-ФЗ:</b> файлы не уходят в облако.<br>• <b>Всё в одном окне:</b> голос + автореквизиты + живой ЦБ РФ + редактор + .DOCX.</td>
        </tr>
        <tr>
          <td><b>Минусы и ограничения</b></td>
          <td>• Высокая стоимость лицензий (10 000–40 000 ₽/мес за место).<br>• Сложный интерфейс («комбайн» с десятками меню).<br>• Облачные CRM передают договоры на внешние серверы.</td>
          <td>• Выдумывают несуществующие дела (судебные штрафы 2026 г.).<br>• Утечка коммерческой тайны за рубеж и риск блокировок.<br>• Не знают реалий РФ (утильсбор, 181-И, упразднение ВАС РФ).</td>
          <td>• В локальной базе хранится «золотой фонд» кодексов и позиций ВС/КС РФ (а не 100 млн дел районных судов).<br>• Голосовой ввод в браузере зависит от поддержки микрофона в Chrome / Яндекс Браузере.</td>
        </tr>
      </tbody>
    </table>
    """, unsafe_allow_html=True)
    st.markdown("""
    ---
    ### Реальные краш-тесты сложных запросов (как MX-Memory решает их на 10/10):
    1. **Судебный спор по сносу дома в собственности (Юрист в суде):**
       * *Запрос:* «Нужен акт от 12.12.2001 Высшего Арбитражного суда РФ или прецедент о том, может ли застройщик снести дом в собственности при застройке всего квартала и выплатить компенсацию не по рыночной цене».
       * *Решение MX-Memory:* Предупреждает об упразднении ВАС РФ в 2014 г., запрещает выдумывать реквизиты акта (защищая юриста от процессуального штрафа) и приводит действующие обязательные нормы: **ст. 32 ЖК РФ, ст. 279–281 ГК РФ и Постановление КС РФ № 5-П** — при сносе для застройки квартала (КРТ) собственнику выплачивается **полная рыночная стоимость** дома, земли и всех убытков; занижение цены незаконно.
    2. **Внешнеторговый контракт с Китаем на поставку 10 машин (Директор):**
       * *Запрос:* «Составь договор поставки из Китая с учётом действующего законодательства 10 машин, чтобы таможенные пошлины были уже включены в цену товара».
       * *Решение MX-Memory:* Собирает контракт на базисе **DDP (Инкотермс 2020 — склад Покупателя в РФ)**, фиксирует включение в цену пошлин, НДС 20%, акциза, **утилизационного сбора и оформления ЭПТС/СБКТС**, подставляет реквизиты вашей компании, живой курс юаня ЦБ РФ и предупреждает о постановке контракта на валютный учёт по **Инструкции ЦБ РФ № 181-И** (от 3 млн руб.).
    3. **Тендерный отбор с исключением местных компаний (Нефтегаз и промышленность):**
       * *Запрос:* «Найди договор, кто в 2021 году выполнял пуско-наладочные в Уренгое, кроме местных компаний».
       * *Решение MX-Memory:* Отраслевой тезаурус связывает «пуско-наладочные» и «ПНР», а паспорт документа по коду ИНН отсеивает местные фирмы региона (`89`), выдавая внешнего подрядчика и подписантов.
    4. **Возрастной ценз заёмщика и защита от фирм-однодневок (Банки и комплаенс):**
       * *Запрос:* «Покажи участников, кто подписал договор 2023 года, и только те договоры, где компании было не менее 5 лет на дату заключения».
       * *Решение MX-Memory:* Извлекает дату регистрации и дату сделки, вычисляет точный возраст контрагента на момент подписания и отсеивает фирмы моложе 5 лет.
    """, unsafe_allow_html=True)




tab_user, tab_chrono, tab_pro = st.tabs([
    "Поиск по файлам и дискам",
    "Систематизация по датам и расплывчатый поиск",
    "Для специалистов (Бухгалтерия, 1С, Сметчики, Руководство)"
])


with tab_user:
    if "file_blobs" not in st.session_state:
        st.session_state["file_blobs"] = {}
    if "mx_doc_editor" not in st.session_state:
        st.session_state["mx_doc_editor"] = ""
    if "mx_doc_warnings" not in st.session_state:
        st.session_state["mx_doc_warnings"] = []

    col_left, col_right = st.columns([1.05, 1.25], gap="medium")

    with col_left:
        st.markdown("**1. Запрос или задача (текстом или голосом)**")
        st.components.v1.html("""
        <div style="display:flex; align-items:center; gap:8px; font-family:sans-serif;">
          <button id="mx-mic-btn" type="button" style="background:#FFF; border:1px solid #D97757; color:#D97757; border-radius:8px; padding:5px 11px; font-size:12.5px; font-weight:700; cursor:pointer;">Голосовой ввод (Микрофон)</button>
          <span id="mx-mic-stat" style="font-size:12px; color:#5E5D59;">Нажмите и продиктуйте запрос</span>
        </div>
        <script>
          const btn = document.getElementById('mx-mic-btn'), stat = document.getElementById('mx-mic-stat');
          const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
          if (!SR) { stat.textContent = 'Доступно в Chrome / Яндекс Браузере'; btn.disabled = true; }
          else {
            const rec = new SR(); rec.lang = 'ru-RU';
            btn.onclick = () => { rec.start(); stat.textContent = 'Слушаю...'; };
            rec.onresult = (e) => {
              const ta = window.parent.document.querySelectorAll('textarea')[0];
              if (ta) { Object.getOwnPropertyDescriptor(window.HTMLTextAreaElement.prototype, 'value').set.call(ta, (ta.value ? ta.value + ' ' : '') + e.results[0][0].transcript); ta.dispatchEvent(new Event('input', { bubbles: true })); }
              stat.textContent = 'Готово';
            };
          }
        </script>
        """, height=40)

        q_main = st.text_area("Окно ввода задачи:", height=220, label_visibility="collapsed", placeholder="Введите или надиктуйте задачу (договор, судебная позиция, поиск по файлам)...")
        b_run, b_clr = st.columns([3, 1])
        if b_run.button("Сформировать / Найти", type="primary", use_container_width=True) and q_main.strip():
            res_doc = mem.draft_or_audit_document(q_main, user_id=user_id)
            st.session_state["mx_doc_editor"] = res_doc["text"]
            st.session_state["mx_doc_warnings"] = res_doc["warnings"]
            st.rerun()
        if b_clr.button("Очистить", use_container_width=True):
            mem.clear_user_data(user_id)
            st.session_state["file_blobs"] = {}
            st.session_state["mx_doc_editor"] = ""
            st.session_state["mx_doc_warnings"] = []
            st.rerun()

        with st.expander("Мои реквизиты (автоподстановка в договоры)", expanded=False):
            cur_p = mem.get_company_profile(user_id)
            p_org = st.text_input("Организация / ИП:", value=cur_p.get("org_name", ""))
            rc1, rc2, rc3 = st.columns(3)
            p_inn, p_kpp, p_ogrn = rc1.text_input("ИНН:", value=cur_p.get("inn", "")), rc2.text_input("КПП:", value=cur_p.get("kpp", "")), rc3.text_input("ОГРН:", value=cur_p.get("ogrn", ""))
            p_addr = st.text_input("Юр. адрес:", value=cur_p.get("legal_address", ""))
            rb1, rb2 = st.columns(2)
            p_bank, p_bik = rb1.text_input("Банк:", value=cur_p.get("bank_name", "")), rb2.text_input("БИК:", value=cur_p.get("bik", ""))
            rs1, rs2 = st.columns(2)
            p_rs, p_ks = rs1.text_input("Р/с:", value=cur_p.get("rs", "")), rs2.text_input("К/с:", value=cur_p.get("ks", ""))
            rd1, rd2 = st.columns(2)
            p_dir, p_bas = rd1.text_input("ФИО руководителя:", value=cur_p.get("director_fio", "")), rd2.text_input("Основание:", value=cur_p.get("authority_basis", "Устава"))
            if st.button("Сохранить реквизиты", type="primary", use_container_width=True):
                v_errs = mem.save_company_profile(user_id, {"org_name": p_org, "inn": p_inn, "kpp": p_kpp, "ogrn": p_ogrn, "legal_address": p_addr, "bank_name": p_bank, "bik": p_bik, "rs": p_rs, "ks": p_ks, "director_fio": p_dir, "authority_basis": p_bas})
                st.error("; ".join(v_errs)) if v_errs else st.success("Реквизиты проверены и сохранены!")
        with st.expander("Аудит пеней, рисков и сравнение 2 редакций (Протокол разногласий)", expanded=False):
            f_rev = st.file_uploader("Загрузите договор контрагента (.docx / .pdf / .txt):", type=["docx", "pdf", "txt"], key="f_aud_rev")
            f_orig = st.file_uploader("Исходный договор (необязательно — для сравнения 2 редакций):", type=["docx", "pdf", "txt"], key="f_aud_orig")
            if st.button("Проверить риски / Сравнить редакции", use_container_width=True):
                rev_txt = mem.extract_any_text(f_rev, file_name=f_rev.name) if f_rev else st.session_state.get("mx_doc_editor", "")
                if not rev_txt.strip():
                    st.warning("Загрузите файл контрагента или вставьте текст договора в редактор справа.")
                else:
                    findings = mem.audit_sanctions_and_risks(rev_txt, user_id=user_id)
                    if f_orig:
                        orig_txt = mem.extract_any_text(f_orig, file_name=f_orig.name)
                        diffs = mem.compare_contract_versions(orig_txt, rev_txt)
                        for d in diffs:
                            findings.append({"clause": d["clause"], "risk": d["risk"], "quote": d["new_text"], "reason": f"Было: {d['old_text']}", "fix": "Вернуть исходную редакцию."})
                    st.session_state["mx_audit_findings"] = findings
                    rep_lines = [f"ОТЧЁТ АУДИТА И СРАВНЕНИЯ РЕДАКЦИЙ ({datetime.now().strftime('%d.%m.%Y %H:%M')})\n"]
                    for it in findings:
                        rep_lines.append(f"• {it['clause']} [{it['risk']}]: {it['quote']}\n  Вывод: {it['reason']}\n  Рекомендация: {it['fix']}\n")
                    if not findings:
                        rep_lines.append("Завышенных пеней, односторонних отказов и скрытых правок не выявлено.")
                    st.session_state["mx_doc_editor"] = "\n".join(rep_lines)
                    st.session_state["mx_doc_warnings"] = [{"level": "red" if "КРАСН" in x["risk"] or "КРИТИЧ" in x["risk"] else "amber", "title": f"{x['clause']} • {x['risk']}", "detail": x["reason"]} for x in findings]
                    st.rerun()
            if st.session_state.get("mx_audit_findings"):
                prot_bytes = mem.build_disagreement_protocol_docx(st.session_state["mx_audit_findings"], user_id=user_id)
                st.download_button(
                    "Скачать Протокол разногласий (.DOCX)",
                    data=prot_bytes,
                    file_name=f"Protokol_Raznoglasiy_{datetime.now().strftime('%Y%m%d_%H%M')}.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    type="primary",
                    use_container_width=True
                )
    with col_right:

        st.markdown("**2. Результат и редактор документа (с подсветкой рисков)**")
        for w_item in st.session_state.get("mx_doc_warnings", []):
            bg_c = "#FEE2E2" if w_item.get("level") == "red" else "#FEF3C7"
            bd_c = "#C62828" if w_item.get("level") == "red" else "#D97706"
            st.markdown(f"<div style='background:{bg_c}; border-left:4px solid {bd_c}; border-radius:8px; padding:7px 11px; margin-bottom:6px; font-size:12.5px;'><b>{w_item.get('title','')}:</b> {w_item.get('detail','')}</div>", unsafe_allow_html=True)

        edited_doc = st.text_area("Редактор документа:", value=st.session_state.get("mx_doc_editor", ""), height=320, label_visibility="collapsed", placeholder="Здесь появится готовый документ или отчёт. Вы можете свободно редактировать любой абзац...")
        st.session_state["mx_doc_editor"] = edited_doc

        if edited_doc.strip():
            docx_bytes = mem.build_docx_with_logo(edited_doc)
            b1, b2, b3, b4 = st.columns(4)
            b1.download_button("Скачать .DOCX", data=docx_bytes, file_name=f"MX_Memory_{datetime.now().strftime('%Y%m%d_%H%M')}.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", type="primary", use_container_width=True)
            if b2.button("Сохранить в Загрузки", use_container_width=True):
                dl_dir = os.path.join(os.path.expanduser("~"), "Downloads")
                out_p = os.path.join(dl_dir if os.path.isdir(dl_dir) else os.getcwd(), f"MX_Memory_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx")
                with open(out_p, "wb") as f_out:
                    f_out.write(docx_bytes)
                st.success(f"Сохранено: {out_p}")
            if b3.button("Поделиться", use_container_width=True):
                st.session_state["show_share_box"] = not st.session_state.get("show_share_box", False)
            print_html = f"<!DOCTYPE html><html lang='ru'><head><meta charset='UTF-8'><style>body{{font-family:Arial;padding:24px;}}.hdr{{text-align:right;font-size:10px;color:#5E5D59;border-bottom:1px solid #DDD;margin-bottom:14px;}}pre{{white-space:pre-wrap;font-family:Arial;font-size:13px;}}</style></head><body onload='window.print()'><div class='hdr'>MX-Memory • Детерминированный аудит РФ (ФИПС № 2026600164)</div><pre>{edited_doc}</pre></body></html>"
            b4.download_button("Печать / PDF", data=print_html.encode("utf-8"), file_name="MX_Memory_Print.html", mime="text/html", use_container_width=True)
            if st.session_state.get("show_share_box"):
                st.code(edited_doc, language=None)

    with st.expander("Подключить папку на диске или загрузить файлы (Word, Excel, PDF, фото, видео)", expanded=False):
        cd1, cd2 = st.columns(2)
        disk_p = cd1.text_input("Путь к папке на диске:", value=os.getcwd())
        if cd1.button("Просканировать папку", use_container_width=True):
            st_s = mem.scan_local_directory(disk_p.strip(), user_id=user_id)
            st.success(f"Найдено: документов {st_s['docs']}, медиа {st_s['media']}, папок {st_s['folders']}.") if sum(st_s.values()) else st.warning("Папка пуста или недоступна из облака.")
        up_f = cd2.file_uploader("Файлы:", type=["docx", "xlsx", "pdf", "txt", "csv", "jpg", "jpeg", "png", "mp4", "mov"], accept_multiple_files=True, label_visibility="collapsed")
        if up_f and cd2.button("Добавить в базу", type="primary", use_container_width=True):
            for f in up_f:
                rb = f.getvalue()
                st.session_state["file_blobs"][f.name] = rb
                if f.name.lower().endswith((".docx", ".xlsx", ".pdf", ".txt", ".csv")):
                    mem.register_media_or_folder(user_id, f.name, f"Загружено/{f.name}", "Документ", len(rb)/1024.0)
                    txt_e = mem.extract_any_text(f, file_name=f.name)
                    if txt_e.strip():
                        mem.add(txt_e, user_id=user_id, doc_name=f.name)
                else:
                    mem.register_media_or_folder(user_id, f.name, f"Загружено/{f.name}", "Медиа", len(rb)/1024.0)
            st.success(f"Добавлено файлов: {len(up_f)}")
with tab_chrono:

    with st.expander("Описание и возможности MX-Memory", expanded=False):
        st.markdown("""
        ### Назначение системы MX-Memory (платформа MXPro 5.0 • ФИПС № 2026600164)
        **MX-Memory** — это детерминированный поисково-аналитический движок нового поколения для мгновенного поиска информации, проверки юридических и финансовых условий, выявления противоречий и хронологической систематизации любых объёмов данных на компьютерах, ноутбуках и корпоративных серверах.

        В основе системы лежит запатентованное детерминированное ядро смыслового разбора (приоритет **ФИПС № 2026600164**) и гибридный морфолого-векторный движок, работающие **на 100% на обычном офисном процессоре (CPU)** без дорогих видеокарт (GPU) и без передачи конфиденциальных файлов во внешние зарубежные облака.

        ---

        ### Почему существующие решения не справляются со сложными задачами
        * **Недостатки стандартного поиска операционных систем (Windows Search и аналоги):** ищет исключительно по точному вхождению подстроки или имени файла. Он не понимает падежи русского языка, не заглядывает внутрь сложных таблиц и сканов в связке со смыслом, не различает условия («если», «вследствие») и исключения («кроме», «за исключением»), не умеет считать возраст контрагентов по датам и выдаёт тысячи неструктурированных файлов без ответа на вопрос.
        * **Недостатки западных ИИ-слоёв памяти и векторных баз (Mem0, Letta, Zep и др.):** построены на вероятностных языковых моделях. Они требуют дорогостоящего серверного оборудования (GPU), сжигают платные токены при каждом обращении к базе, регулярно «галлюцинируют» (выдумывают несуществующие цифры и пункты) и теряют критически важные юридические оговорки и частицу «не». Кроме того, западные сервисы представляют собой набор библиотек для программистов и вообще не умеют индексировать локальные папки с фото, видео, таблицами Excel и многостраничными договорами.
        * **Недостатки классических отечественных систем электронного документооборота и корпоративного поиска:** требуют многомесячного внедрения, ручного заполнения десятков полей карточек сотрудниками, привязаны к жёстким шаблонам и не способны отвечать на сложные комбинированные аналитические запросы по неразобранным архивам.

        ---

        ### Подробные возможности и архитектура ядра MX-Memory
        1. **Детерминированный разбор смысла без галлюцинаций:** специальный морфологический движок раскладывает каждое предложение документа на строгую логическую структуру (субъект, действие, объект, условие возникновения, исключение, модальность обязательства или запрета) и разрешает омонимию русского языка. Система никогда не придумывает ответ — она возвращает точный факт с привязкой к конкретному файлу, листу таблицы или странице документа.
        2. **Автоматический паспорт документа и проверка реквизитов:** при индексации система сама определяет вид документа (договор, государственный или муниципальный контракт, постановление, приложение, дополнительное соглашение), извлекает город и место заключения, наименование контрагента, подписанта, код региона и автоматически вычисляет возраст компании на дату подписания сделки.
        3. **Отраслевой и ведомственный тезаурус:** встроенный лингвистический модуль автоматически связывает профессиональные термины и сокращения юриспруденции, торговли, промышленности, нефтегазового комплекса (ПНР, КИПиА, АСУ ТП, СМР, МТР, ГСМ, УКПГ, ДКС) и ведомственного документооборота (НПА, ФЗ, ТЗ, УПД, КС-2, КС-3, ГРБС).
        4. **Выполнение сложных многоуровневых запросов:** движок способен за доли секунды отфильтровать тысячи документов по комбинации условий — например, найти последствия срыва поставок, отобрать договоры за конкретный год, исключить местных подрядчиков по коду региона или оставить только контрагентов старше заданного возраста на дату сделки.
        5. **Автоматический аудит противоречий и версионности:** при загрузке нового приказа, регламента или дополнительного соглашения по тому же предмету система автоматически переводит устаревшую норму в архивный статус с сохранением криптографической контрольной суммы (SHA-256), исключая работу сотрудников по неактуальным правилам.
        6. **Безопасная хронологическая систематизация архивов:** сканирует неразобранные папки на дисках с защитой от повторной индексации дублей и формирует упорядоченную структуру по датам (**Год / Месяц / День / Час**) для документов, фотографий и видео без удаления и изменения исходных файлов.
        7. **Интеграция с российским ПО и защищёнными нейросетями:** поддерживает прямой обмен реестрами с `1С` (в кодировке Windows-1251), формирование официальных протоколов проверки с кодом верификации для печати и аналитический мост к отечественным нейросетевым моделям с жёсткой блокировкой выдумывания фактов.
        """)
        st.markdown("""
        <table class="mx-tbl">
          <thead>
            <tr>
              <th style="width:22%;">Критерий сравнения</th>
              <th style="width:24%;">Стандартный поиск ОС (Windows Search)</th>
              <th style="width:26%;">Западные ИИ-системы памяти (Mem0, Letta, Zep)</th>
              <th style="width:28%;">MX-Memory (Россия • ФИПС № 2026600164)</th>
            </tr>
          </thead>
          <tbody>
            <tr>
              <td><b>Принцип работы и точность</b></td>
              <td>Примитивный поиск по буквам и именам файлов без понимания смысла.</td>
              <td>Вероятностный пересказ; склонен к выдумыванию фактов и потере оговорок «кроме».</td>
              <td><b>Детерминированное ядро + морфологический движок:</b> 100% точные факты с цитатами, условиями и исключениями.</td>
            </tr>
            <tr>
              <td><b>Требования к железу</b></td>
              <td>Работает на CPU, но не анализирует смысл текстов.</td>
              <td>Требуются дорогие видеокарты (GPU) и постоянная оплата облачных токенов.</td>
              <td><b>100% работа на обычном офисном CPU</b> с кэшированием индексов. Нулевые затраты на GPU.</td>
            </tr>
            <tr>
              <td><b>Сложные аналитические фильтры</b></td>
              <td>Не поддерживаются.</td>
              <td>Не умеют точно считать разницу дат и фильтровать реквизиты.</td>
              <td><b>Автоматический паспорт документа:</b> тип акта, город, подписант, регион и расчёт возраста компании на дату сделки.</td>
            </tr>
            <tr>
              <td><b>Контроль противоречий</b></td>
              <td>Отсутствует.</td>
              <td>Хранит противоречащие записи вместе, путая пользователя.</td>
              <td><b>Автоматическая архивация устаревших норм</b> с фиксацией криптографического хэша SHA-256.</td>
            </tr>
            <tr>
              <td><b>Работа с дисками и медиаархивами</b></td>
              <td>Плоский список файлов без автоматической раскладки.</td>
              <td>Отсутствует (только программный код для разработчиков).</td>
              <td><b>Сканирование дисков в 1 клик:</b> Word, Excel, PDF, фото, видео и безопасная раскладка по датам без изменения оригиналов.</td>
            </tr>
            <tr>
              <td><b>Информационная безопасность и РФ</b></td>
              <td>Локально, без корпоративных функций.</td>
              <td>Зарубежные облака (риск нарушения 152-ФЗ), нет связи с 1С.</td>
              <td><b>Закрытый контур РФ,</b> обмен с 1С (Windows-1251), печать протоколов и мост к отечественным нейросетям.</td>
            </tr>
          </tbody>
        </table>
        """, unsafe_allow_html=True)
        st.markdown("""
        ---

        ### Примеры реальных стресс-тестов (Банки, Нефтегаз, Корпоративный аудит)
        Ниже приведены 5 типовых сложных запросов по неразобранным архивам из тысяч документов, с которыми не справляются стандартные поисковики ОС и вероятностные нейросети, но которые **MX-Memory** решает за доли секунды на обычном офисном процессоре:

        1. **Тендерный отбор с исключением местных подрядчиков (Нефтегаз и промышленность):**
           * *Запрос:* «Найди договор, кто в 2021 году выполнял пуско-наладочные в Уренгое, кроме местных компаний».
           * *Как решает MX-Memory:* Отраслевой тезаурус автоматически связывает «пуско-наладочные» и сокращение «ПНР». Паспорт документа сверяет год сделки (`2021`) и регион регистрации контрагента по коду ИНН, исключая местные фирмы региона (`89`) и выдавая точного внешнего подрядчика с указанием места заключения и подписантов.
        2. **Возрастной ценз и проверка благонадёжности заёмщика (Банки и комплаенс):**
           * *Запрос:* «Покажи участников, кто подписал договор 2023 года, и только те договоры, где компании было не менее 5 лет на дату заключения».
           * *Как решает MX-Memory:* Движок извлекает из текста дату регистрации контрагента и дату подписания сделки, математически вычисляет возраст компании на момент подписания и отсеивает фирмы-однодневки, выводя только проверенных участников и фамилии подписантов.
        3. **Финансовый комплаенс и контроль крупных сделок (Банковский аудит):**
           * *Запрос:* «Найди договоры дороже 50 млн рублей, где запрещено предоставление поручительств без согласия кредитора».
           * *Как решает MX-Memory:* Система распознаёт денежную сумму сделки с учётом сокращений (`тыс.`, `млн`, `млрд`), отбирает договоры свыше заданного порога и выделяет строгую модальность **ЗАПРЕТ** с фиксацией частицы «не» и всех юридических оговорок.
        4. **Анализ рисков и скрытых санкций перед подписанием (Юридический департамент):**
           * *Запрос:* «Если я подпишу этот договор, какие последствия наступят вследствие срывов поставок?»
           * *Как решает MX-Memory:* Юридический тезаурус раскрывает понятие «последствия» в конкретные санкции (*пеня, неустойка, штраф, расторжение, взыскание убытков*), а детерминированное ядро отдельно показывает условие возникновения (**IF**: просрочка поставки) и исключение (**UNLESS**: форс-мажор).
        5. **Выявление тихой подмены условий в дополнительных соглашениях (Бухгалтерия и закупки):**
           * *Запрос:* «Какой срок оплаты оборудования действует сейчас?»
           * *Как решает MX-Memory:* При загрузке нового дополнительного соглашения система находит совпадение по субъекту и действию в основном договоре, автоматически переводит устаревший пункт (например, *30 дней*) в статус **Архив** с сохранением криптографического хэша `SHA-256` и выводит только актуальную норму (*90 дней*).
        """, unsafe_allow_html=True)
    st.markdown("""
    <div class="mx-card">
      <b>Хронологическая систематизация архивов и поиск по расплывчатым запросам</b>

      <div style="font-size:13px; color:#5E5D59; margin-top:4px;">
        Отбирайте документы, фото и видео по году, месяцу, дню и часу, получайте полный список всех возможных совпадений в отдельном окне и при необходимости создавайте упорядоченную копию папок без изменения и удаления исходных файлов.
      </div>
    </div>
    """, unsafe_allow_html=True)


    all_media = mem.search_files_and_media("", user_id=user_id, limit=500)
    years_opt = ["Все"] + sorted({r["f_year"] for r in all_media if r.get("f_year")}, reverse=True)
    months_opt = ["Все"] + sorted({r["f_month"] for r in all_media if r.get("f_month")})
    days_opt = ["Все"] + sorted({r["f_day"] for r in all_media if r.get("f_day")})
    hours_opt = ["Все"] + sorted({r["f_hour"] for r in all_media if r.get("f_hour")})

    fc1, fc2, fc3, fc4 = st.columns(4)
    with fc1:
        sel_year = st.selectbox("Год:", years_opt)
    with fc2:
        sel_month = st.selectbox("Месяц:", months_opt)
    with fc3:
        sel_day = st.selectbox("День:", days_opt)
    with fc4:
        sel_hour = st.selectbox("Час:", hours_opt)

    fuzzy_q = st.text_input(
        "Расплывчатый или широкий запрос (например: договор, фото, отчёт, 2026):",
        placeholder="Оставьте пустым, чтобы показать все файлы за выбранную дату и час..."
    )

    if st.button("Показать полный список совпадений в отдельном окне", type="primary"):
        matched_files = mem.search_files_and_media(
            fuzzy_q, user_id=user_id, year=sel_year, month=sel_month, day=sel_day, hour=sel_hour, limit=200
        )
        matched_docs = mem.search(fuzzy_q, user_id=user_id, limit=50) if fuzzy_q.strip() else []
        with st.container(border=True):
            st.subheader(f"Окно результатов: найдено файлов ({len(matched_files)}) и смысловых совпадений ({len(matched_docs)})")
            if not matched_files and not matched_docs:
                st.info("За выбранный период или по данному запросу записей пока нет. Просканируйте папку ниже или загрузите файлы на первой вкладке.")
            if matched_files:
                tbl_files = [{
                    "Имя файла / папки": r["file_name"],
                    "Тип": r["file_kind"],
                    "Год": r["f_year"],
                    "Месяц": r["f_month"],
                    "День": r["f_day"],
                    "Час": r["f_hour"],
                    "Размер (КБ)": r["size_kb"],
                    "Путь на диске": r["file_path"]
                } for r in matched_files]
                st.dataframe(tbl_files, use_container_width=True, hide_index=True)
                csv_list = "Имя;Тип;Год;Месяц;День;Час;Размер_КБ;Путь\r\n" + "\r\n".join(
                    f"{x['Имя файла / папки']};{x['Тип']};{x['Год']};{x['Месяц']};{x['День']};{x['Час']};{x['Размер (КБ)']};{x['Путь на диске']}" for x in tbl_files
                )
                st.download_button(
                    "Скачать найденный список для Excel (.csv Windows-1251)",
                    data=csv_list.encode("cp1251", errors="replace"),
                    file_name="MX_Found_Files.csv",
                    mime="text/csv"
                )
            if matched_docs:
                st.markdown("**Дополнительные смысловые совпадения внутри текстов документов:**")
                for d in matched_docs:
                    st.markdown(f"<div class='mx-card'><b>{d['doc_name']}</b>: {d['subject']} — {d['predicate']} — {d['object']}<br><span style='font-size:12.5px; color:#5E5D59;'>«{d['source']}»</span></div>", unsafe_allow_html=True)

    st.divider()
    st.markdown("**Безопасная раскладка архива на диске по папкам (Год / Месяц / День / Час) без удаления оригиналов**")
    sort_dir = st.text_input("Папка на диске для безопасной структуризации:", value=os.getcwd(), key="safe_sort_dir")
    if st.button("Создать упорядоченную копию по датам (исходники не трогаем)", use_container_width=True):
        res_s = mem.scan_local_directory(sort_dir.strip(), user_id=user_id, copy_sorted=True)
        if res_s["copied"] == 0:
            st.warning("В указанной папке на этом сервере файлов не найдено. При локальном запуске на вашем ПК копии будут созданы в соседней папке «MX_Архив_По_Датам» без удаления исходных файлов.")
        else:
            st.success(f"Готово! Безопасно скопировано в структуру Год/Месяц/День/Час: {res_s['copied']} файлов. Все оригиналы остались на месте без изменений.")

with tab_pro:
    c_sp1, c_sp2 = st.columns(2)

    with c_sp1:
        branch_name = st.selectbox("Отдел / Филиал:", [
            "Общий контур (workspace_main)",
            "Бухгалтерия и 1С",
            "Сметный и договорной отдел",
            "Юридический департамент",
            "Руководство / Аудит"
        ])
        
        user_id = branch_name
    with c_sp2:
        access_role = st.selectbox("Уровень доступа:", [
            "Специалист / Сметчик / Бухгалтер",
            "Руководитель (видит все отделы)",
            "Аудитор (только чтение)"
        ])

    hist = mem.history(user_id=user_id)
    active_cnt = sum(1 for r in hist if r["status"] == "ACTIVE")
    arch_cnt = sum(1 for r in hist if r["status"] == "ARCHIVED")
    clean_idx = round((active_cnt / len(hist)) * 100, 1) if hist else 100.0

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Всего норм в базе", len(hist))
    m2.metric("Действующих", active_cnt)
    m3.metric("Устаревших / Конфликтов", arch_cnt)
    m4.metric("Точность и чистота", f"{clean_idx}%")

    with st.expander("1. Обмен данными с 1С:Бухгалтерией и сметными таблицами", expanded=False):
        b_1c1, b_1c2 = st.columns(2)
        with b_1c1:
            st.download_button(
                "Выгрузить в 1С (.csv Windows-1251)",
                data=mem.export_1c_csv(user_id=user_id),
                file_name=f"1C_{user_id}.csv",
                mime="text/csv",
                use_container_width=True
            )
        with b_1c2:
            st.download_button(
                "Выгрузить реестр (.json)",
                data=json.dumps(hist, ensure_ascii=False, indent=2),
                file_name=f"MX_{user_id}.json",
                mime="application/json",
                use_container_width=True
            )
        up_1c = st.file_uploader("Загрузить выгрузку из 1С (.csv):", type=["csv"])
        if up_1c and st.button("Импортировать реестр из 1С", type="primary"):
            imp_n = mem.import_1c_csv(up_1c.read(), user_id=user_id)
            st.success(f"Загружено записей из 1С: {imp_n}")

    with st.expander("2. Официальная печать протокола для руководства (PDF / Word)", expanded=False):
        p_c1, p_c2 = st.columns(2)
        with p_c1:
            auth_code = st.text_input("Код уполномоченного лица:", value="AUTH-2026-8491", type="password")
        with p_c2:
            signer_fio = st.text_input("ФИО и должность ответственного:", value="Главный специалист")
        if auth_code.strip():
            auth_sig = hashlib.sha256(f"{auth_code}:{user_id}:{len(hist)}".encode("utf-8")).hexdigest()[:16].upper()
            now_str = datetime.now().strftime("%d.%m.%Y %H:%M")
            rows_html = "".join(f"<tr><td>{r['id']}</td><td>{r['doc_name']}</td><td>{r['subject']}</td><td>{r['predicate']}</td><td>{r['object']}</td><td>{r['modality']}</td><td>{r['status']}</td></tr>" for r in hist[:50])
            protocol_html = f"<!DOCTYPE html><html lang='ru'><head><meta charset='UTF-8'><title>Протокол MX-Memory</title><style>body{{font-family:Arial,sans-serif;color:#141413;padding:24px;}}table{{width:100%;border-collapse:collapse;font-size:12px;margin-top:14px;}}th,td{{border:1px solid #999;padding:6px 8px;text-align:left;}}th{{background:#F2F0E9;}}.btn{{padding:10px 18px;background:#D97757;color:#FFF;border:none;border-radius:6px;font-weight:bold;cursor:pointer;margin-bottom:16px;}}@media print{{.btn{{display:none;}}}}</style></head><body><button class='btn' onclick='window.print()'>Печать / Сохранить в PDF</button><h2>ОФИЦИАЛЬНЫЙ ПРОТОКОЛ ПРОВЕРКИ ДОКУМЕНТОВ (MX-MEMORY)</h2><p><b>Отдел:</b> {user_id} | <b>Дата:</b> {now_str}</p><p><b>Ответственное лицо:</b> {signer_fio} | <b>Код верификации:</b> <code>{auth_sig}</code></p><table><thead><tr><th>№</th><th>Документ</th><th>Субъект</th><th>Предикат</th><th>Объект</th><th>Тип</th><th>Статус</th></tr></thead><tbody>{rows_html}</tbody></table></body></html>"
            pr1, pr2 = st.columns(2)
            with pr1:
                st.download_button("Печать / Сохранить как PDF (.html)", data=protocol_html.encode("utf-8"), file_name="Protocol_PDF.html", mime="text/html", type="primary", use_container_width=True)
            with pr2:
                st.download_button("Скачать для Word (.doc)", data=protocol_html.encode("utf-8"), file_name="Protocol_Word.doc", mime="application/msword", use_container_width=True)

    with st.expander("3. Аналитический запрос к российским нейросетям (GigaChat / YandexGPT)", expanded=False):
        ai_c1, ai_c2, ai_c3 = st.columns(3)
        with ai_c1:
            ru_prov = st.selectbox("Нейросеть РФ:", ["Локальный синтез MXPro (без ключа API)", "GigaChat (Сбер API)", "YandexGPT (Yandex Cloud)"])
        with ai_c2:
            ru_key = st.text_input("Ключ API:", type="password")
        with ai_c3:
            ru_fld = st.text_input("Folder ID (для YandexGPT):", placeholder="b1g...")
        ai_q = st.text_input("Вопрос по загруженным документам отдела:", placeholder="Например: какие штрафы предусмотрены за срыв сроков?")
        if st.button("Получить сводный ответ по документам", type="primary") and ai_q.strip():
            h_ai = mem.search(ai_q, user_id=user_id, limit=8)
            ans = ask_russian_llm(ru_prov, ai_q, h_ai, api_key=ru_key, folder_id=ru_fld)
            st.markdown(f"<div class='mx-card mx-head'><b>Ответ ({ru_prov}):</b><div style='margin-top:6px; font-size:13.5px;'>{ans}</div></div>", unsafe_allow_html=True)

    with st.expander("4. Чат отделов и филиалов (разграничение доступа)", expanded=False):
        is_adm = access_role.startswith("Руководитель") and auth_code.strip() == os.environ.get("MX_ADMIN_CODE", "AUTH-2026-8491")
        if access_role.startswith("Руководитель") and not is_adm:
            st.warning("Для активации прав руководителя укажите верный код уполномоченного лица в блоке № 2 выше.")

        for m in mem.get_chat_msgs(branch=user_id, is_admin=is_adm)[-8:]:
            st.markdown(f"<div style='background:#FFF; border:1px solid #E5E2D9; border-left:3px solid #D97757; border-radius:8px; padding:8px 12px; margin-bottom:6px; font-size:13px;'><b>{m['author']}</b> ({m['branch']} • {m['created_at']}): {m['message']}</div>", unsafe_allow_html=True)
        ch_in1, ch_in2 = st.columns([4, 1])
        with ch_in1:
            c_msg = st.text_input("Сообщение коллегам:", key="sp_chat_in")
        with ch_in2:
            c_dir = st.checkbox("Всем отделам", disabled=not is_adm)
        if st.button("Отправить сообщение") and c_msg.strip():
            mem.add_chat_msg(user_id, signer_fio, access_role, c_msg, is_directive=c_dir)
            st.rerun()

    if hist:
        st.divider()
        st.subheader("Реестр проверенных норм отдела")
        clean_tbl = [{"№": r["id"], "Файл": r["doc_name"], "Субъект": r["subject"], "Предикат": r["predicate"], "Объект": r["object"], "Тип": r["modality"], "Статус": "Действует" if r["status"] == "ACTIVE" else "Архив"} for r in hist]
        st.dataframe(clean_tbl, use_container_width=True, hide_index=True)
