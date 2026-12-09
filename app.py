import os
import uuid 
import json
import hashlib
from datetime import datetime
import streamlit as st
from mx_memory import MXMemory
from ru_llm_bridge import ask_russian_llm

st.set_page_config(page_title="MX-Memory • Детерминированный аудит договоров, ТЗ и поиск по дискам РФ", layout="wide")
_APP_URL = "https://" + "mx-memory.streamlit.app/"
_SEO_DESC = "MX-Memory (ФИПС № 2026600164) — суверенная система детерминированного аудита договоров, сравнения двух редакций ТЗ, генерации Протокола разногласий в DOCX и поиска по дискам на офисном CPU без GPU и нейросетей."
st.markdown("""
<link rel="canonical" href="__URL__" />
<meta name="description" content="__DESC__" />
<meta name="keywords" content="MX-Memory, аудит договоров, протокол разногласий DOCX, сравнение редакций договора, проверка ТЗ ГОСТ, поиск по документам и дискам, 152-ФЗ, 275-ФЗ ГОЗ, СРО НАКС, импортозамещение ПО, ФИПС 2026600164" />
<meta name="robots" content="index, follow, max-snippet:-1, max-image-preview:large" />
<meta property="og:type" content="website" />
<meta property="og:locale" content="ru_RU" />
<meta property="og:title" content="MX-Memory • Суверенный аудит договоров, ТЗ и поиск по документам на CPU" />
<meta property="og:description" content="__DESC__" />
<meta property="og:url" content="__URL__" />
<script type="application/ld+json">{
  "@context": "https://schema.org",
  "@type": "SoftwareApplication",
  "name": "MX-Memory (MXPro 5.0)",
  "operatingSystem": "Windows, Linux, macOS, Astra Linux, РЕД ОС",
  "applicationCategory": "BusinessApplication",
  "inLanguage": "ru",
  "url": "__URL__",
  "description": "__DESC__",
  "featureList": "Детерминированный аудит договоров по ГК/АПК/НК РФ, сравнение двух редакций ТЗ и ГОСТ, автогенерация Протокола разногласий в DOCX, проверка допусков СРО/НАКС/БГ/ГОЗ/152-ФЗ, локальный поиск по Word/Excel/PDF/фото/видео на CPU без GPU",
  "offers": {"@type": "Offer", "price": "0", "priceCurrency": "RUB"}
}</script>
<style>
""".replace("__URL__", _APP_URL).replace("__DESC__", _SEO_DESC), unsafe_allow_html=True)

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
if not all(hasattr(mem, m) for m in ("sync_rf_norms", "audit_sanctions_and_risks", "_RISK_MATRIX", "run_core_stress_test", "build_implementation_passport_docx")):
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
    st.cache_resource.clear()
    mem = get_engine()
    st.session_state["rf_state"] = mem.sync_rf_norms(user_id=user_id, force=True)
    st.success("База кодексов РФ, позиций высших судов, ключевой ставки и курсов ЦБ РФ обновлена.")
    st.rerun()



with st.expander("Инструкция: что делает MX-Memory, сравнение с аналогами и промышленные стресс-тесты", expanded=False):
    st.markdown("""
    ### Что именно делает, ищет, проверяет и сравнивает MX-Memory (ФИПС № 2026600164)
    **MX-Memory** — это суверенный детерминированный движок (без нейросетей и GPU) для промышленных предприятий, инжиниринга, юристов, отделов закупок и бухгалтерии. Система работает на обычном офисном процессоре (`CPU-only`) внутри закрытого контура компании (152-ФЗ) и решает 5 задач в одном окне:
    1. **Глубокий смысловой поиск по дискам и архивам (Word, Excel, PDF, фото, видео):** раскладывает документы на логические квинтуплеты (`Субъект — Действие — Объект — Условие IF — Исключение UNLESS`), автоматически извлекает местные сокращения из текста (`далее — РД`, `ОБС`, `ТЗ`) и отбирает договоры по сумме сделки, году, региону ИНН и возрасту контрагента.
    2. **Промышленный аудит рисков, пеней и санкций (`_RISK_MATRIX`):** переводит дневные неустойки в годовые проценты и сравнивает с двукратной ключевой ставкой ЦБ РФ (ст. 333 ГК РФ), ловит авансирование без банковской гарантии (БГ), работы на ОПО/НПЗ без СРО и НАКС, нарушения 275-ФЗ (ГОЗ без ОБС), 152-ФЗ (ПДн), передачу споров в третейский суд, автопролонгацию и кабальные оговорки *«не освобождает от санкций»*.
    3. **Инженерное и юридическое сравнение двух редакций (`Diff` договора и ТЗ):** построчно сверяет исходный файл и версию контрагента, подсвечивая красным скрытую подмену слов (`включено` → `кроме`), марок стали (`12Х18Н10Т` → `Ст.3`), класса взрывозащиты (`Ex`), `ГОСТ/ТУ`, давления и ресурса оборудования в моточасах.
    4. **Автогенерация Протокола разногласий в `.DOCX` по ГОСТ:** в один клик собирает таблицу разногласий (`Пункт / Редакция контрагента / Выявленный риск и норма РФ / Предлагаемая редакция`) с реквизитами вашей компании (проверенными по контрольным цифрам ИНН/БИК/Р/с) и криптографическим хэшем `SHA-256`.
    5. **Контроль версионности допсоглашений и живая база РФ:** при загрузке нового допсоглашения автоматически переводит отменённые пункты старого договора в **Архив** и сверяет расчёты с курсами и ключевой ставкой ЦБ РФ.
    """)
    st.markdown("""
    <table class="mx-tbl">
      <thead>
        <tr>
          <th style="width:20%;">Критерий</th>
          <th style="width:26%;">Российские аналоги (правовые базы, ЭДО и учётные системы)</th>
          <th style="width:25%;">Западные ИИ-системы (облачные LLM и векторные базы)</th>
          <th style="width:29%;">MX-Memory (Россия • ФИПС № 2026600164)</th>
        </tr>
      </thead>
      <tbody>
        <tr>
          <td><b>Преимущества</b></td>
          <td>• Крупные архивы региональных актов и судебных дел.<br>• Глубокая интеграция с бухгалтерским учётом в холдингах.</td>
          <td>• Хорошо подходят для творческого пересказа и мозгового штурма по общим темам.</td>
          <td>• <b>Нулевые галлюцинации:</b> математический разбор условий, исключений и статей РФ (защита по ст. 119 АПК РФ).<br>• <b>100% закрытый контур (152-ФЗ):</b> работает на офисном CPU без GPU, интернета и платных токенов.<br>• <b>Инженерный и юридический Diff + Протокол разногласий .DOCX</b> за 0,15 сек.</td>
        </tr>
        <tr>
          <td><b>Ограничения</b></td>
          <td>• Дорогие лицензии на каждое рабочее место и долгое внедрение.<br>• Не сравнивают технические параметры ТЗ (ГОСТ, марки стали, Ex) и не генерят протоколы разногласий из коробки.</td>
          <td>• Запрещены в корпоративном секторе РФ из-за утечки данных за рубеж.<br>• Выдумывают несуществующие ГОСТы и дела, теряют частицу «не» и оговорку «кроме».</td>
          <td>• Для сканов PDF без текстового слоя требуется предварительное распознавание текста.<br>• Голосовой ввод работает в браузерах на движке Chromium (Яндекс Браузер, Chrome).</td>
        </tr>
      </tbody>
    </table>
    """, unsafe_allow_html=True)
    st.markdown("""
    ---
    ### 4 промышленных и юридических стресс-теста (пройдены на 10/10):
    1. **EPC-подряд и скрытая оговорка вины (Нефтегаз и строительство):** выявит пункт *«задержка выдачи рабочей документации (РД) заказчиком не освобождает подрядчика от пени 0,5% в день»*, переведёт `0,5%/день` в **`182,5% годовых`**, заблокирует по **ст. 333 ГК РФ** и сформирует формулировку для Протокола разногласий.
    2. **Инженерный аудит ТЗ на оборудование (Машиностроение и НПЗ):** при сравнении двух версий ТЗ поймает замену стали `12Х18Н10Т` на `Ст.3`, удаление взрывозащиты `Ex` или снижение назначенного ресурса в моточасах как **КРИТИЧЕСКУЮ ПРАВКУ**.
    3. **Контроль аванса, ОПО и Гособоронзаказа (`275-ФЗ`):** подсветит красным аванс свыше 15% без безотзывной банковской гарантии, монтаж на ОПО без допуска **СРО и НАКС**, а также контракт ГОЗ без отдельного банковского счёта (**ОБС**).
    4. **Налоговая и судебная защита холдинга:** проверит наличие налоговой оговорки (**ст. 54.1 НК РФ**), запрет на цессию без согласия (**ст. 382 ГК РФ**), полномочия филиала по доверенности (**ст. 55, 183 ГК РФ**) и заблокирует передачу споров в закрытый третейский суд.
    """, unsafe_allow_html=True)
with st.expander("Паспорт внедрения и методика приёмо-сдаточных испытаний (ПСИ) • Для службы ИБ и юрдепартамента", expanded=False):
    st.code(mem.get_implementation_passport_text(), language=None)
    st.download_button(
        "Скачать Паспорт внедрения и методику ПСИ (.DOCX)",
        data=mem.build_implementation_passport_docx(),
        file_name=f"Pasport_Vnedreniya_PSI_MX_Memory_{datetime.now().strftime('%Y%m%d')}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        type="primary",
        use_container_width=True
    )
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
          <button id="mx-mic-btn" type="button" title="Диктовать запрос" style="display:inline-flex; align-items:center; justify-content:center; width:34px; height:32px; background:#FFF; border:1px solid #D97757; border-radius:8px; cursor:pointer;"><svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="#D97757" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 2a3 3 0 0 0-3 3v7a3 3 0 0 0 6 0V5a3 3 0 0 0-3-3Z"/><path d="M19 10v2a7 7 0 0 1-14 0v-2"/><line x1="12" y1="19" x2="12" y2="22"/></svg></button>
          <span id="mx-mic-stat" style="font-size:12px; color:#5E5D59;"></span>
        </div>
        <script>
          const btn = document.getElementById('mx-mic-btn'), stat = document.getElementById('mx-mic-stat');
          const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
          if (!SR) { btn.disabled = true; btn.style.opacity = '0.45'; }
          else {
            const rec = new SR(); rec.lang = 'ru-RU';
            btn.onclick = () => { rec.start(); stat.textContent = 'Слушаю...'; };
            rec.onresult = (e) => {
              const ta = window.parent.document.querySelectorAll('textarea')[0];
              if (ta) { Object.getOwnPropertyDescriptor(window.HTMLTextAreaElement.prototype, 'value').set.call(ta, (ta.value ? ta.value + ' ' : '') + e.results[0][0].transcript); ta.dispatchEvent(new Event('input', { bubbles: true })); }
              stat.textContent = '';
            };
          }
        </script>
        """, height=38)
        rst_v = st.session_state.get("mx_reset_ver", 0)
        q_main = st.text_area("Окно ввода задачи:", height=220, key=f"q_in_{rst_v}", label_visibility="collapsed", placeholder="Введите задачу: проверить договор на риски, сравнить две редакции ТЗ, разобрать квинтуплеты или составить проект...")
        b_run, b_clr = st.columns([3, 1])
        if b_run.button("Сформировать / Найти", type="primary", use_container_width=True) and q_main.strip():
            res_doc = mem.draft_or_audit_document(q_main, user_id=user_id)
            st.session_state["mx_doc_editor"] = res_doc["text"]
            st.session_state["mx_doc_warnings"] = res_doc["warnings"]
            if res_doc.get("findings"):
                st.session_state["mx_audit_findings"] = res_doc["findings"]
            st.rerun()
        if b_clr.button("Очистить", use_container_width=True):
            mem.clear_user_data(user_id)
            st.session_state["file_blobs"] = {}
            st.session_state["mx_doc_editor"] = ""
            st.session_state["mx_doc_warnings"] = []
            st.session_state["mx_audit_findings"] = []
            st.session_state["mx_reset_ver"] = rst_v + 1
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

        edited_doc = st.text_area("Редактор документа:", value=st.session_state.get("mx_doc_editor", ""), height=320, key=f"ed_out_{rst_v}", label_visibility="collapsed", placeholder="Здесь появится готовый документ или отчёт. Вы можете свободно редактировать любой абзац...")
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
    with st.expander("5. Стресс-тест детерминированного ядра MXPro 5.0 (500 сценариев)", expanded=False):
        if st.button("Запустить стресс-тест ядра MXPro 5.0 (500 комбинированных ловушек)", type="primary", use_container_width=True):
            mc = mem.run_core_stress_test(500)
            c_mc1, c_mc2, c_mc3 = st.columns(3)
            c_mc1.metric("Пройдено сценариев", f"{mc['passed']} / {mc['total']}")
            c_mc2.metric("Точность детекции", f"{mc['accuracy']}%")
            c_mc3.metric("Скорость на CPU", f"{mc['elapsed_ms']} мс ({mc['per_doc_ms']} мс/док)")
            if mc["weak_spots"]:
                st.warning("Выявленные провисания: " + "; ".join(f"{k} ({v} сбоев)" for k, v in mc["weak_spots"].items()))
            else:
                st.success("Сбоев и провисаний не выявлено: все 500 инженерных, финансовых и юридических ловушек отработаны на 100%.")
    if hist:

        st.divider()
        st.subheader("Реестр проверенных норм отдела")
        clean_tbl = [{"№": r["id"], "Файл": r["doc_name"], "Субъект": r["subject"], "Предикат": r["predicate"], "Объект": r["object"], "Тип": r["modality"], "Статус": "Действует" if r["status"] == "ACTIVE" else "Архив"} for r in hist]
        st.dataframe(clean_tbl, use_container_width=True, hide_index=True)
