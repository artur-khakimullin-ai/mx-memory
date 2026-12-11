import os 
import re
import html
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
  .mx-title { font-family: Georgia, "Times New Roman", serif !important; font-size: clamp(17px, 2.6vw, 22px) !important; line-height: 1.28 !important; font-weight: 700 !important; letter-spacing: -0.015em !important; margin: 0; color: #141413 !important; }
  .mx-brand { color: #D97757 !important; font-family: Georgia, "Times New Roman", serif !important; }
  .mx-sub { font-size: 13.5px; color: #5E5D59 !important; margin-top: 4px; }
  .mx-tag { display: inline-block; font-size: 11px; font-weight: 700; padding: 2px 8px; border-radius: 6px; background: #FDF2EE !important; color: #D97757 !important; border: 1px solid #F3D9B8; }
  div.stButton > button[kind="primary"] { background-color: #D97757 !important; border: none !important; color: #FFFFFF !important; border-radius: 10px !important; font-weight: 700 !important; font-size: 14px !important; padding: 8px 20px !important; }
  div.stButton > button[kind="primary"] p { color: #FFFFFF !important; }
  div.stButton > button[kind="secondary"] { background-color: #FFFFFF !important; border: 1px solid #D5D2C8 !important; border-radius: 10px !important; font-weight: 600 !important; font-size: 13px !important; }
  .mx-tbl { width: 100%; border-collapse: collapse; font-size: 13px; line-height: 1.45; background: #FFFFFF; margin-top: 8px; }
  .mx-tbl th { background: #F2F0E9; text-align: left; padding: 10px 12px; border: 1px solid #E5E2D9; font-weight: 700; }
  .mx-tbl td { padding: 9px 12px; border: 1px solid #E5E2D9; vertical-align: top; }
  .mx-card { box-shadow: 0 1px 3px rgba(20,20,19,0.04) !important; }
  div[role="radiogroup"] { background: #F2F0E9 !important; padding: 4px !important; border-radius: 12px !important; border: 1px solid #E5E2D9 !important; gap: 4px !important; }
  div[role="radiogroup"] label { background: transparent !important; border-radius: 9px !important; padding: 6px 14px !important; margin: 0 !important; transition: all 0.15s ease !important; border: 1px solid transparent !important; }
  div[role="radiogroup"] label:has(input:checked) { background: #FFFFFF !important; border-color: #D97757 !important; box-shadow: 0 1px 3px rgba(217,119,87,0.18) !important; }
  div[role="radiogroup"] label:has(input:checked) p { color: #D97757 !important; font-weight: 700 !important; }
  div[role="radiogroup"] label > div:first-child { display: none !important; }
  .mx-title { font-family: Georgia, "Times New Roman", serif !important; letter-spacing: -0.01em !important; }
  textarea:focus, input:focus { border-color: #D97757 !important; box-shadow: 0 0 0 3px rgba(217, 119, 87, 0.14) !important; outline: none !important; }
  div.stButton > button { transition: all 0.16s ease !important; }
  div.stButton > button[kind="primary"]:hover { background-color: #C56546 !important; transform: translateY(-1px); box-shadow: 0 4px 10px rgba(217, 119, 87, 0.25) !important; }
  .mx-pill-bar { display: flex; gap: 8px; flex-wrap: wrap; margin-bottom: 10px; }
  .mx-pill { background: #FFFFFF; border: 1px solid #E5E2D9; border-radius: 8px; padding: 5px 12px; font-size: 12.5px; font-weight: 600; }
  .mx-pill-red { border-left: 3px solid #C62828; color: #991B1B !important; background: #FEF2F2; }
  .mx-pill-amber { border-left: 3px solid #D97706; color: #92400E !important; background: #FFFBEB; }
  [data-testid="stTabs"] [role="tablist"] { background: #F2F0E9 !important; padding: 6px !important; border-radius: 14px !important; border: 1px solid #E5E2D9 !important; gap: 8px !important; margin-bottom: 14px !important; flex-wrap: wrap !important; }
  [data-testid="stTabs"] [role="tab"] { background: #FAF9F5 !important; border-radius: 10px !important; padding: 8px 16px !important; border: 1px solid #D5D2C8 !important; transition: all 0.18s ease !important; box-shadow: 0 1px 2px rgba(20,20,19,0.04) !important; }
  [data-testid="stTabs"] [role="tab"]:hover { background: #FFFFFF !important; border-color: #D97757 !important; }
  [data-testid="stTabs"] [role="tab"][aria-selected="true"] { background: #FFFFFF !important; border: 1.5px solid #D97757 !important; box-shadow: 0 4px 12px rgba(217,119,87,0.22), 0 2px 4px rgba(20,20,19,0.08) !important; transform: translateY(-1px) !important; }
  [data-testid="stTabs"] [role="tab"][aria-selected="true"] p { color: #D97757 !important; font-weight: 700 !important; }


  div[data-baseweb="tab-highlight"], div[data-baseweb="tab-border"] { display: none !important; }
  div[data-testid="stVerticalBlockBorderWrapper"] { background: #FFFFFF !important; border: 1px solid #E5E2D9 !important; border-radius: 16px !important; padding: 18px !important; box-shadow: 0 2px 8px rgba(20,20,19,0.03) !important; }
</style>




""", unsafe_allow_html=True)

@st.cache_resource
def get_engine():
    return MXMemory("mx_memory_v4.db")

mem = get_engine()
if "mx_contour" not in st.session_state:
    st.session_state["mx_contour"] = f"private_{uuid.uuid4().hex[:10]}"
user_id = st.session_state["mx_contour"]
if not hasattr(mem, "get_playbook"):
    st.cache_resource.clear()
    mem = get_engine()








if "rf_state" not in st.session_state:
    st.session_state["rf_state"] = mem.sync_rf_norms(user_id=user_id)
if "mx_diag_acc" not in st.session_state:
    st.session_state["mx_diag_acc"] = mem.run_core_stress_test(120).get("accuracy", 100.0)
rf_cur = st.session_state["rf_state"]
with st.container(border=True):
    st.markdown(f"""
    <div style="border-left:4px solid #D97757; padding-left:14px; margin-bottom:10px;">
      <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px;">
        <h1 class="mx-title"><span class="mx-brand">MX-Memory</span> — Помощник для быстрой проверки документов (договоры, контракты, сметы)</h1>
        <span class="mx-tag">ФИПС № 2026600164 • CPU-ONLY • Точность ядра: {st.session_state['mx_diag_acc']}%</span>
      </div>
    </div>
    <div style="background:#FAF9F5; border:1px solid #E5E2D9; border-radius:8px; padding:6px 12px; font-size:12.5px; color:#5E5D59; margin-bottom:8px;">
      <b>Актуальная база РФ ({rf_cur.get('date', '')}):</b> Ставка ЦБ — <b>{rf_cur.get('key_rate', 16.0)}%</b> • CNY — <b>{rf_cur.get('CNY', 12.75)} ₽</b> • USD — <b>{rf_cur.get('USD', 92.5)} ₽</b> • Кодексы РФ (ГК, ГПК, АПК, ЖК) и позиции ВС / КС РФ
    </div>
    """, unsafe_allow_html=True)
    _, h_b1, h_b2 = st.columns([2.4, 0.9, 0.9])
    if h_b1.button("Паспорт ИБ и ПСИ", use_container_width=True):
        st.session_state["mx_show_psi"] = not st.session_state.get("mx_show_psi", False)
        st.session_state["mx_show_about"] = False
    if h_b2.button("Обновить нормы РФ", use_container_width=True):
        st.cache_resource.clear()
        mem = get_engine()
        st.session_state["rf_state"] = mem.sync_rf_norms(user_id=user_id, force=True)
        st.toast("База кодексов РФ, ключевая ставка и курсы ЦБ обновлены.")
        st.rerun()


if st.button("MX-Memory — применение и архитектура", use_container_width=True):
    st.session_state["mx_show_about"] = not st.session_state.get("mx_show_about", False)
    st.session_state["mx_show_psi"] = False


if st.session_state.get("mx_show_about"):
    with st.container(border=True):
        st.markdown("""
        ### Помощник для быстрой проверки договоров, смет и ТЗ (Патент ФИПС № 2026600164)
        **MX-Memory** за секунды проверяет входящие документы контрагентов и помогает подготовить Протокол разногласий без ручной вычитки сотен страниц:
        * **Ловит скрытые юридические ловушки:** видит хитрые формулировки с двойным отрицанием, отказ от налоговой оговорки (`ст. 54.1 НК РФ`), завышенные пени и попытки лишить вашу компанию права на отказ от договора (`ст. 715, 717 ГК РФ`).
        * **Сверяет цифры и цепочки допсоглашений:** сам связывает основной договор, ДС и спецификации Excel — находит расхождения в суммах и НДС, истекшие банковские гарантии, превышение лимита доверенности подписанта и подмену технических параметров (`сталь`, `PN`, `Ex`).
        * **Готовит документы в один клик:** подсвечивает опасные абзацы прямо в тексте, предлагает безопасные формулировки и выгружает готовый **Протокол разногласий в `.DOCX`** для отправки контрагенту.
        """)
        st.markdown("""
        <table class="mx-tbl">
          <thead>
            <tr>
              <th style="width:20%;">Что сравниваем</th>
              <th style="width:26%;">Обычные правовые базы</th>
              <th style="width:25%;">Нейросети (ChatGPT / GigaChat)</th>
              <th style="width:29%;">MX-Memory (Ваш помощник)</th>
            </tr>
          </thead>
          <tbody>
            <tr><td><b>Проверка ваших файлов</b></td><td>Показывают законы, но не проверяют текст и таблицы контрагента.</td><td>Могут пропустить частицу «не», перепутать цифры в Excel и выдумать статью закона.</td><td><b>Точный расчёт без выдумок:</b> проверяет ИНН, НДС, сроки БГ, сметы и скрытые условия.</td></tr>
            <tr><td><b>Защита коммерческой тайны</b></td><td>Зависит от настроек контура.</td><td>Отправляют текст договора на внешние серверы в интернет.</td><td><b>100% конфиденциально:</b> работает внутри компании без отправки данных наружу.</td></tr>
          </tbody>
        </table>
        """, unsafe_allow_html=True)


if st.session_state.get("mx_show_psi"):
    with st.container(border=True):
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
    col_left, col_right = st.columns([1.0, 1.3], gap="large")
    with col_left:
      with st.container(border=True):
        st.markdown("**1. Сторона договора и сценарий проверки**")

        role_ui = st.radio(
            "Ваша роль в договоре:",
            ["Подрядчик / Поставщик", "Заказчик / Покупатель"],
            horizontal=True,
            label_visibility="collapsed",
            key="mx_party_role_ui"
        )


        p_role_code = "customer" if "Заказчик" in role_ui else "contractor"
        ind_ui = st.selectbox(
            "Отраслевой контур проверки:",
            [
                "Автоопределение (Универсальный контур)",
                "Поставка МТР и оборудования (Инкотермс / ТР ТС)",
                "Строительство, СМР, ШМР и ПНР (ОПО / СРО / НАКС)",
                "Проектирование, ПИР и 3D-моделирование (ГГЭ / 1296 ГК)",
                "ИТ, разработка ПО и лицензии (Python / Git / 152-ФЗ)"
            ],
            key="mx_industry_ui"
        )
        ind_map = {"Авто": "auto", "Поставка": "supply", "Строительство": "epc", "Проектирование": "pir", "ИТ": "it"}
        ind_code = next((v for k, v in ind_map.items() if ind_ui.startswith(k)), "auto")
        rst_v = st.session_state.get("mx_reset_ver", 0)

        mode_ui = st.selectbox(
            "Что нужно сделать (быстрый сценарий):",
            [
                "1. Проверить договор / пакет ДС на риски (Аудит)",
                "2. Сравнить 2 редакции (Word ТЗ или смету Excel .xlsx)",
                "3. Найти факты / составить проект по задаче",
                "4. Пакетная проверка 10–50 договоров (Реестр + ZIP протоколов)"
            ],
            key=f"mx_mode_{rst_v}"
        )

        is_compare_mode = mode_ui.startswith("2.")
        if is_compare_mode:
            c_f1, c_f2 = st.columns(2)
            f_base_cmp = c_f1.file_uploader("1. Исходный файл (.docx/.xlsx/.pdf):", type=["docx", "xlsx", "pdf", "txt"], key=f"f_cmp1_{rst_v}")
            f_new_cmp = c_f2.file_uploader("2. Редакция контрагента:", type=["docx", "xlsx", "pdf", "txt"], key=f"f_cmp2_{rst_v}")
            q_main = ""
            q_body = st.text_area("Или вставьте два текста для сравнения (разделив словом СТАЛО:):", height=100, key=f"q_body_{rst_v}", placeholder="Было: сталь 03Х17Н14М3, PN 160\nСтало: сталь 20Л, PN 16")
        else:
            with st.container(border=True):
                st.markdown('<div style="font-size:13.5px; font-weight:700; margin-bottom:6px; text-align:left;">Загрузите или перетащите сюда файлы, или вставьте текст договора / контракта / ДС / сметы:</div>', unsafe_allow_html=True)
                f_inline_list = st.file_uploader("Загрузить файлы", type=["docx", "pdf", "xlsx", "txt", "jpg", "jpeg", "png"], accept_multiple_files=True, key=f"f_in_{rst_v}", label_visibility="collapsed")
                q_body = st.text_area("Текст документа:", height=130, key=f"q_body_{rst_v}", label_visibility="collapsed", placeholder="Вставьте текст договора, контракта, ДС или сметы сюда (если не загружаете файлом)...")
            q_main = st.text_input("Задача или вопрос по документу:", key=f"q_in_{rst_v}", placeholder="Например: Составь договор поставки или найди условия о гарантии...") if mode_ui.startswith("3.") else ""


        b_run, b_clr = st.columns([3, 1])
        if b_run.button("Запустить проверку", type="primary", use_container_width=True):
            chk_run = mem.check_trial_and_license(user_id, consume=True)
            if not chk_run["allowed"]:
                st.error("Бесплатный тестовый лимит (7 проверок) исчерпан. Введите лицензионный ключ MXPRO-... выше.")
                st.stop()
            if is_compare_mode:
                t1 = mem.extract_any_text(f_base_cmp, file_name=f_base_cmp.name) if f_base_cmp else ""
                t2 = mem.extract_any_text(f_new_cmp, file_name=f_new_cmp.name) if f_new_cmp else ""
                if not t1 and not t2 and "стало" in q_body.lower():
                    parts_c = re.split(r'стало[:\s]*', q_body, maxsplit=1, flags=re.I)
                    t1, t2 = re.sub(r'^было[:\s]*', '', parts_c[0], flags=re.I), parts_c[1]
                if t1.strip() or t2.strip():
                    diffs = mem.compare_contract_versions(t1, t2)
                    findings = [{"clause": d["clause"], "risk": d["risk"], "quote": d["new_text"], "reason": f"Было: {d['old_text']}", "fix": "Вернуть исходную редакцию."} for d in diffs]
                    st.session_state["mx_audit_findings"] = findings
                    st.session_state["mx_doc_warnings"] = [{"level": "red" if "КРИТИЧ" in x["risk"] else "amber", "title": f"{x['clause']} • {x['risk']}", "detail": x["reason"]} for x in findings]
                    rep = [f"СРАВНЕНИЕ РЕДАКЦИЙ И СПЕЦИФИКАЦИЙ ({datetime.now().strftime('%d.%m.%Y %H:%M')})\n"] + [f"• {x['clause']} [{x['risk']}]: {x['quote']}\n  {x['reason']}\n" for x in findings]
                    st.session_state["mx_doc_editor"] = "\n".join(rep) if findings else "Расхождений между двумя редакциями не выявлено."
                    st.rerun()
            elif mode_ui.startswith("4."):
                if not f_inline_list:
                    st.warning("Перетащите в окно выше от 2 до 50 файлов (.docx, .pdf, .xlsx) для пакетной проверки.")
                else:
                    import zipfile, io as _io
                    batch_rows, zip_buf = [], _io.BytesIO()
                    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                        for f_item in f_inline_list:
                            txt_b = mem.extract_any_text(f_item, file_name=f_item.name)
                            if not txt_b.strip():
                                continue
                            f_res = mem.audit_sanctions_and_risks(txt_b, user_id=user_id, party_role=p_role_code, industry=ind_code)
                            r_cnt = sum(1 for x in f_res if "КРАСН" in x["risk"] or "КРИТИЧ" in x["risk"])
                            y_cnt = sum(1 for x in f_res if "ЖЁЛТ" in x["risk"])
                            st_icon = f"🔴 КРИТИЧНО ({r_cnt})" if r_cnt else (f"🟡 ВНИМАНИЕ ({y_cnt})" if y_cnt else "🟢 ЧИСТО")
                            top_risk = f_res[0]["risk"] if f_res else "Нарушений не выявлено"
                            batch_rows.append({"Файл": f_item.name, "Статус": st_icon, "Красных": r_cnt, "Жёлтых": y_cnt, "Главный риск": top_risk})
                            if f_res:
                                p_doc = mem.build_disagreement_protocol_docx(f_res, user_id=user_id)
                                zf.writestr(f"Protokol_{os.path.splitext(f_item.name)[0]}.docx", p_doc)
                    st.session_state["mx_batch_rows"] = batch_rows
                    st.session_state["mx_batch_zip"] = zip_buf.getvalue()
                    st.session_state["mx_doc_editor"] = "\n".join(f"{r['Статус']} | {r['Файл']} — {r['Главный риск']}" for r in batch_rows)
                    st.rerun()
            else:
                files_txt = []

                for f_item in (f_inline_list or []):
                    if f_item.size > 15 * 1024 * 1024:
                        st.error(f"Файл «{f_item.name}» превышает 15 МБ.")
                        st.stop()
                    ext_t = mem.extract_any_text(f_item, file_name=f_item.name)
                    if ext_t.strip():
                        files_txt.append(f"\n--- ДОКУМЕНТ: {f_item.name} ---\n{ext_t}")
                attached_material = "\n".join(x for x in ("\n".join(files_txt).strip(), q_body.strip()) if x)
                prefix = "Проверь документ на риски" if mode_ui.startswith("1.") else (q_main.strip() or "Проверь документ")
                full_prompt = f"{prefix} ({q_main.strip()}):\n{attached_material}" if (q_main.strip() and attached_material and mode_ui.startswith("1.")) else (f"{prefix}:\n{attached_material}" if attached_material else q_main.strip())
                if full_prompt.strip():
                    st.session_state["mx_raw_contract"] = attached_material or q_main.strip()
                    res_doc = mem.draft_or_audit_document(full_prompt, user_id=user_id, party_role=p_role_code, industry=ind_code)
                    st.session_state["mx_doc_editor"] = res_doc["text"]

                    st.session_state["mx_doc_warnings"] = res_doc["warnings"]
                    st.session_state["mx_audit_findings"] = res_doc.get("findings", [])
                    st.rerun()



        if b_clr.button("Очистить всё и кэш", use_container_width=True):
            st.cache_resource.clear()
            mem.clear_user_data(user_id)
            st.session_state["file_blobs"] = {}
            st.session_state["mx_doc_editor"] = ""
            st.session_state["mx_raw_contract"] = ""
            st.session_state["mx_doc_warnings"] = []
            st.session_state["mx_audit_findings"] = []
            st.session_state["mx_batch_rows"] = []
            st.session_state["mx_batch_zip"] = b""
            st.session_state["show_share_box"] = False
            st.session_state["mx_reset_ver"] = rst_v + 1
            st.rerun()






        with st.expander("Реквизиты моей организации (для Протокола разногласий)", expanded=False):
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
                if v_errs:
                    st.error("; ".join(v_errs))
                else:
                    st.success("Реквизиты проверены и сохранены!")
        with st.expander("Корпоративный Плейбук (стандарты вашей компании)", expanded=False):
            cur_pb = mem.get_playbook(user_id)
            pb_adv = st.number_input("Лимит аванса без БГ (руб.):", value=float(cur_pb["max_adv_no_bg"]), step=1000000.0)
            pb_days = st.number_input("Минимальная отсрочка оплаты (дней):", value=int(cur_pb["min_pay_days"]), step=1)
            pb_pen = st.number_input("Макс. ставка пени на нас (% в день):", value=float(cur_pb["max_our_penalty"]), step=0.01, format="%.2f")
            if st.button("Сохранить стандарты Плейбука", use_container_width=True):
                mem.save_playbook(user_id, pb_adv, pb_days, pb_pen)
                st.success("Корпоративный Плейбук сохранён!")
        st.components.v1.html("""
        <div style="display:flex; align-items:center; gap:6px; background:#FAF9F5; padding:0; font-family:-apple-system,sans-serif;">
          <button id="mx-mic-btn" type="button" title="Голосовой ввод текста" style="display:inline-flex; align-items:center; justify-content:center; width:26px; height:26px; background:transparent; border:none; border-radius:6px; cursor:pointer; padding:0;"><svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="#9C6B58" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 2a3 3 0 0 0-3 3v7a3 3 0 0 0 6 0V5a3 3 0 0 0-3-3Z"/><path d="M19 10v2a7 7 0 0 1-14 0v-2"/><line x1="12" y1="19" x2="12" y2="22"/></svg></button>
          <span id="mx-mic-stat" style="font-size:11.5px; color:#8A8882;">Голосовой ввод</span>
        </div>
        <script>
          const btn = document.getElementById('mx-mic-btn'), stat = document.getElementById('mx-mic-stat');
          const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
          if (!SR) { btn.disabled = true; btn.style.opacity = '0.4'; }
          else {
            const rec = new SR(); rec.lang = 'ru-RU';
            btn.onclick = () => { rec.start(); stat.textContent = 'Слушаю...'; stat.style.color = '#D97757'; };
            rec.onresult = (e) => {
              const ta = window.parent.document.querySelectorAll('textarea')[0];
              if (ta) { Object.getOwnPropertyDescriptor(window.HTMLTextAreaElement.prototype, 'value').set.call(ta, (ta.value ? ta.value + ' ' : '') + e.results[0][0].transcript); ta.dispatchEvent(new Event('input', { bubbles: true })); }
              stat.textContent = 'Голосовой ввод'; stat.style.color = '#8A8882';
            };
          }
        </script>
        """, height=28)
  
    with col_right:


        st.markdown("**2. Аналитический отчёт и Протокол разногласий**")
        cur_w = st.session_state.get("mx_doc_warnings", [])
        cur_f = st.session_state.get("mx_audit_findings", [])
        if cur_w:
            red_c = sum(1 for x in cur_w if x.get("level") == "red")
            amb_c = len(cur_w) - red_c
            c_m1, c_m2, c_m3 = st.columns([1, 1, 1.6])
            c_m1.markdown(f"<div class='mx-pill mx-pill-red' style='text-align:center;'>Критичных: <b>{red_c}</b></div>", unsafe_allow_html=True)
            c_m2.markdown(f"<div class='mx-pill mx-pill-amber' style='text-align:center;'>Внимание: <b>{amb_c}</b></div>", unsafe_allow_html=True)
            if cur_f:
                c_m3.download_button(
                    "Скачать Протокол (.DOCX)",
                    data=mem.build_disagreement_protocol_docx(cur_f, user_id=user_id),
                    file_name=f"Protokol_Raznoglasiy_{datetime.now().strftime('%Y%m%d_%H%M')}.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    type="primary",
                    use_container_width=True,
                    key="top_proto_dl"
                )
        if st.session_state.get("mx_batch_rows"):
            st.dataframe(st.session_state["mx_batch_rows"], use_container_width=True, hide_index=True)
            st.download_button(
                "Скачать ZIP-архив всех Протоколов разногласий (.ZIP)",
                data=st.session_state.get("mx_batch_zip", b""),
                file_name=f"Batch_Protokoly_{datetime.now().strftime('%Y%m%d_%H%M')}.zip",
                mime="application/zip",
                type="primary",
                use_container_width=True
            )
        art_tab1, art_tab2, art_tab3 = st.tabs(["Карточки рисков", "Текст договора (подсветка и правка)", "Сводный отчёт"])
        with art_tab2:
            raw_c = st.session_state.get("mx_raw_contract", "")
            if not raw_c:
                st.info("Загрузите договор слева, чтобы увидеть текст с подсветкой опасных мест и применить автоправку.")
            else:
                if cur_f and st.button("Применить все безопасные редакции Заказчика в текст", type="primary", use_container_width=True):
                    patched_txt = raw_c
                    for it in cur_f:
                        q_str, f_str = it.get("quote", "").strip(), it.get("fix", "").strip()
                        if len(q_str) > 15 and q_str in patched_txt and f_str:
                            patched_txt = patched_txt.replace(q_str, f"{f_str} [ИСПРАВЛЕНО MX-MEMORY]")
                    st.session_state["mx_raw_contract"] = patched_txt
                    st.toast("Опасные пункты заменены на безопасные редакции Заказчика!")
                    st.rerun()
                hl_html = html.escape(raw_c)
                for it in cur_f:
                    q_esc = html.escape(it.get("quote", "").strip())
                    if len(q_esc) > 15 and q_esc in hl_html:
                        is_r = "КРАСН" in it.get("risk", "") or "КРИТИЧ" in it.get("risk", "")
                        mk_bg = "#FEE2E2" if is_r else "#FEF3C7"
                        mk_bd = "#C62828" if is_r else "#D97706"
                        hl_html = hl_html.replace(q_esc, f"<mark style='background:{mk_bg}; border-bottom:2px solid {mk_bd}; padding:1px 4px; border-radius:4px;' title='{html.escape(it.get('risk', ''))}'>{q_esc}</mark>")
                st.markdown(f"<div class='mx-card' style='max-height:280px; overflow-y:auto; white-space:pre-wrap; font-size:13px; line-height:1.55;'>{hl_html}</div>", unsafe_allow_html=True)
                new_raw = st.text_area("Ручная правка текста договора:", value=raw_c, height=180, key=f"raw_ed_{rst_v}")
                st.session_state["mx_raw_contract"] = new_raw
                st.download_button("Скачать исправленный договор (.DOCX)", data=mem.build_docx_with_logo(new_raw), file_name=f"Dogovor_Ispravlenny_{datetime.now().strftime('%Y%m%d_%H%M')}.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)
        with art_tab1:

            if not cur_f and not cur_w:
                st.markdown("""
                <div class="mx-card" style="text-align:center; padding:36px 20px; border:1px dashed #D5D2C8; background:#FAF9F5 !important;">
                  <div style="font-size:15px; font-weight:700; color:#141413; margin-bottom:6px;">Рабочая область готова к аудиту</div>
                  <div style="font-size:13px; color:#5E5D59;">Загрузите договор, пакет ДС или две редакции сметы слева — здесь появятся карточки выявленных рисков с готовыми формулировками для Протокола разногласий.</div>
                </div>
                """, unsafe_allow_html=True)
            for item in cur_f:
                is_r = "КРАСН" in item.get("risk", "") or "КРИТИЧ" in item.get("risk", "")
                bd_c = "#C62828" if is_r else "#D97706"
                bg_badge = "#FEE2E2" if is_r else "#FEF3C7"
                txt_badge = "#991B1B" if is_r else "#92400E"
                st.markdown(f"""
                <div class="mx-card" style="border-left:4px solid {bd_c}; padding:12px 16px; margin-bottom:10px;">
                  <div style="display:flex; justify-content:space-between; align-items:center; gap:8px; margin-bottom:6px;">
                    <span style="font-weight:700; font-size:13.5px;">{html.escape(str(item.get('clause', '')))}</span>
                    <span style="background:{bg_badge}; color:{txt_badge} !important; font-size:11px; font-weight:700; padding:2px 8px; border-radius:6px;">{html.escape(str(item.get('risk', '')))}</span>
                  </div>
                  <div style="background:#FAF9F5; border-left:2px solid #D5D2C8; padding:6px 10px; font-size:12.5px; color:#5E5D59 !important; margin-bottom:8px; border-radius:4px;">«{html.escape(str(item.get('quote', '')))}»</div>
                  <div style="font-size:13px; margin-bottom:6px;"><b>Риск:</b> {html.escape(str(item.get('reason', '')))}</div>
                  <div style="font-size:12.5px; color:#1E7E34 !important; background:#F0FDF4; padding:6px 10px; border-radius:6px;"><b>Редакция Заказчика:</b> {html.escape(str(item.get('fix', '')))}</div>
                </div>
                """, unsafe_allow_html=True)
        with art_tab3:
            edited_doc = st.text_area("Редактор документа:", value=st.session_state.get("mx_doc_editor", ""), height=340, key=f"ed_out_{rst_v}", label_visibility="collapsed", placeholder="Здесь появится полный текстовый отчёт. Вы можете отредактировать любой абзац перед выгрузкой...")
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
            print_html = f"<!DOCTYPE html><html lang='ru'><head><meta charset='UTF-8'><style>body{{font-family:Arial;padding:24px;}}.hdr{{text-align:right;font-size:10px;color:#5E5D59;border-bottom:1px solid #DDD;margin-bottom:14px;}}pre{{white-space:pre-wrap;font-family:Arial;font-size:13px;}}</style></head><body onload='window.print()'><div class='hdr'>MX-Memory • Детерминированный аудит РФ (ФИПС № 2026600164)</div><pre>{html.escape(edited_doc)}</pre></body></html>"
            b4.download_button("Печать / PDF", data=print_html.encode("utf-8"), file_name="MX_Memory_Print.html", mime="text/html", use_container_width=True)
            if st.session_state.get("show_share_box"):
                st.code(edited_doc, language=None)

    with st.expander("Индексация локальной папки на диске (для поиска по архиву)", expanded=False):
        disk_p = st.text_input("Путь к локальной папке на диске:", value=os.getcwd())
        if st.button("Просканировать локальную папку", use_container_width=True):
            st_s = mem.scan_local_directory(disk_p.strip(), user_id=user_id)
            if sum(st_s.values()):
                st.success(f"Найдено: документов {st_s['docs']}, медиа {st_s['media']}, папок {st_s['folders']}.")
            else:
                st.warning("Папка пуста или недоступна (в браузере перетаскивайте именно файлы в окно загрузки выше).")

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
                    st.markdown(f"<div class='mx-card'><b>{html.escape(str(d['doc_name']))}</b>: {html.escape(str(d['subject']))} — {html.escape(str(d['predicate']))} — {html.escape(str(d['object']))}<br><span style='font-size:12.5px; color:#5E5D59;'>«{html.escape(str(d['source']))}»</span></div>", unsafe_allow_html=True)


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

    st.markdown(f"""
    <table class="mx-tbl" style="margin-bottom:12px;">
      <thead>
        <tr>
          <th style="width:26%;">Показатель контура отдела</th>
          <th style="width:14%; text-align:center;">Значение</th>
          <th style="width:60%;">Что именно означает эта цифра для аудитора и руководителя</th>
        </tr>
      </thead>
      <tbody>
        <tr>
          <td><b>Всего норм в базе</b></td>
          <td style="text-align:center; font-size:15px;"><b>{len(hist)}</b></td>
          <td>Общее число логических правил, условий (IF) и исключений (UNLESS), извлечённых из документов выбранного отдела.</td>
        </tr>
        <tr>
          <td><b>Действующих</b></td>
          <td style="text-align:center; font-size:15px; color:#1E7E34;"><b>{active_cnt}</b></td>
          <td>Актуальные пункты договоров, ТЗ и приказов, имеющие юридическую силу на текущий момент.</td>
        </tr>
        <tr>
          <td><b>Устаревших / Конфликтов</b></td>
          <td style="text-align:center; font-size:15px; color:#B45309;"><b>{arch_cnt}</b></td>
          <td>Пункты, автоматически переведённые в статус <b>Архив</b> после загрузки новых допсоглашений или выявления противоречий.</td>
        </tr>
        <tr>
          <td><b>Точность и чистота</b></td>
          <td style="text-align:center; font-size:15px; color:#D97757;"><b>{clean_idx}%</b></td>
          <td>Индекс детерминированной согласованности базы (доля непротиворечивых действующих норм с хэшем SHA-256).</td>
        </tr>
      </tbody>
    </table>
    """, unsafe_allow_html=True)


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
        up_1c = st.file_uploader("Загрузить выгрузку из 1С (.csv до 15 МБ):", type=["csv"])
        if up_1c and st.button("Импортировать реестр из 1С", type="primary"):
            if up_1c.size > 15 * 1024 * 1024:
                st.error("Файл выгрузки 1С превышает лимит 15 МБ.")
                st.stop()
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

    with st.expander("3. Сводная записка для руководства по найденным фактам (Локальный синтез MXPro / GigaChat / YandexGPT)", expanded=False):
        st.caption("Как это работает: ядро MX-Memory сначала находит в загруженных файлах отдела только точные проверенные факты, а выбранный модуль красиво оформляет их в связную служебную записку без выдумывания цифр.")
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
            st.markdown(f"<div style='background:#FFF; border:1px solid #E5E2D9; border-left:3px solid #D97757; border-radius:8px; padding:8px 12px; margin-bottom:6px; font-size:13px;'><b>{html.escape(str(m['author']))}</b> ({html.escape(str(m['branch']))} • {html.escape(str(m['created_at']))}): {html.escape(str(m['message']))}</div>", unsafe_allow_html=True)

        ch_in1, ch_in2 = st.columns([4, 1])
        with ch_in1:
            c_msg = st.text_input("Сообщение коллегам:", key="sp_chat_in")
        with ch_in2:
            c_dir = st.checkbox("Всем отделам", disabled=not is_adm)
        if st.button("Отправить сообщение") and c_msg.strip():
            mem.add_chat_msg(user_id, signer_fio, access_role, c_msg, is_directive=c_dir)
            st.rerun()
    if is_adm:

        with st.expander("6. Генератор лицензионных ключей MX-Memory (Только для владельца)", expanded=False):
            g_cli = st.text_input("Организация-покупатель (латиница/кириллица без пробелов):", value="PETON")
            g_dt = st.text_input("Действует до (ГГГГ-ММ-ДД):", value="2027-12-31")
            g_hw = st.text_input("Привязка к ID оборудования (ANY — без привязки, или HW-...):", value="ANY")
            if st.button("Сгенерировать ключ MXPRO"):
                st.code(mem.generate_license_key(g_cli, g_dt, g_hw.strip().upper()))

    if hist:
        st.divider()
        st.subheader("Реестр проверенных норм отдела")
        clean_tbl = [{"№": r["id"], "Файл": r["doc_name"], "Субъект": r["subject"], "Предикат": r["predicate"], "Объект": r["object"], "Тип": r["modality"], "Статус": "Действует" if r["status"] == "ACTIVE" else "Архив"} for r in hist]
        st.dataframe(clean_tbl, use_container_width=True, hide_index=True)

st.divider()
with st.expander("Частые вопросы (FAQ): как пользоваться и чем полезен MX-Memory", expanded=False):
    st.markdown("""
    **1. Зачем нужен сервис и как начать работу за 1 минуту?**
    **MX-Memory** экономит часы ручной вычитки договоров, допсоглашений, спецификаций и сканов. Выберите вашу сторону сделки («Заказчик / Покупатель» или «Подрядчик / Поставщик»), перетащите файл (Word, PDF, Excel или фото документа) в окно загрузки и нажмите **«Запустить проверку»**. Через пару секунд справа появятся карточки рисков, подсветка опасных мест прямо в тексте и кнопка скачивания готового **Протокола разногласий в `.DOCX`**.

    **2. В чём выгода для Руководителя?**
    * **Защита от финансовых потерь:** сервис не пропустит кабальные штрафы, скрытое удорожание сметы, авансы без банковской гарантии и подписание договора лицом с просроченной доверенностью или превышением лимита.
    * **Скорость принятия решений:** вместо долгого ожидания заключений от нескольких отделов вы сразу видите сводку критичных рисков по сделке.
    * **Полная конфиденциальность:** документы не уходят в интернет и внешние облака — вся коммерческая тайна остаётся внутри контура вашей компании.

    **3. Чем сервис помогает Бухгалтеру и Финансисту?**
    * **Проверка реквизитов и цифр:** автоматически сверяет правильность ИНН и банковских реквизитов контрагента, проверяет расчёт НДС и сопоставляет итоговую сумму в тексте договора с таблицей спецификации.
    * **Налоговая безопасность:** контролирует наличие налоговой оговорки по ст. 54.1 НК РФ, защищая компанию от претензий ФНС и потери вычетов по НДС.
    * **Контроль авансов и гарантий:** предупреждает, если по графику предусмотрен аванс без действующей банковской гарантии или срок гарантии уже истёк.

    **4. Чем сервис полезен Сметчику и Инженеру?**
    * **Сравнение двух редакций в один клик:** загрузите ваш исходный файл (Word или смету Excel) и версию контрагента — сервис построчно покажет, где поменяли количество, цену за единицу, марку стали, рабочее давление или класс защиты.
    * **Контроль технических условий и допусков:** проверяет наличие требований к СРО и аттестации НАКС на опасных объектах, передачу исполнительной документации, паспортов, сертификатов и исходных 3D-моделей.

    **5. Как сервис помогает Заказчику / Покупателю?**
    * **Готовый Протокол разногласий:** по каждому спорному пункту сервис сразу предлагает юридически выверенную встречную формулировку в вашу пользу и собирает всё в аккуратный файл Word для отправки контрагенту.
    * **Пакетная проверка:** если прислали сразу 10–50 договоров, включите пакетный режим — сервис рассортирует их по принципу «светофора» (критично / внимание / чисто) и соберёт архив протоколов.

    **6. Чем сервис выгоден Подрядчику / Поставщику?**
    * **Защита от невыполнимых штрафов и неоплаты:** предупредит о завышенных ежедневных пенях, «оплате после оплаты» от третьего лица, односторонних актах штрафов, урезанной гарантии и слишком долгих отсрочках платежа.
    * **Проверка по стандартам вашей компании:** в блоке «Корпоративный Плейбук» можно задать свои допустимые сроки оплаты и ставки неустойки, чтобы менеджеры не подписывали невыгодные условия.
    """)

