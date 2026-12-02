import json
import streamlit as st
from docx import Document
from mx_memory import MXMemory

st.set_page_config(page_title="MX-Memory • Детерминированная память на CPU", layout="wide")

st.markdown("""
<style>
  :root {
    --background-color: #FAF9F5 !important;
    --secondary-background-color: #FFFFFF !important;
    --text-color: #141413 !important;
  }
  html, body, .stApp, [data-testid="stAppViewContainer"], [data-testid="stHeader"] {
    background-color: #FAF9F5 !important;
    color: #141413 !important;
  }
  p, span, label, div, h1, h2, h3, li { color: #141413; }
  textarea, input, [data-baseweb="input"] input, [data-baseweb="textarea"] textarea {
    background-color: #FFFFFF !important;
    color: #141413 !important;
    border: 1px solid #D5D2C8 !important;
    border-radius: 10px !important;
    -webkit-text-fill-color: #141413 !important;
  }
  [data-baseweb="base-input"] { background-color: #FFFFFF !important; }
  footer, #MainMenu, [data-testid="stDecoration"] { visibility: hidden; height: 0; }
  .mx-card {
    background: #FFFFFF !important; border: 1px solid #E5E2D9; border-radius: 14px;
    padding: 16px 20px; margin-bottom: 12px; color: #141413 !important;
  }
  .mx-head { border-left: 4px solid #D97757; }
  .mx-title { font-size: 20px; font-weight: 700; color: #141413 !important; margin: 0; }
  .mx-sub { font-size: 13.5px; color: #5E5D59 !important; margin-top: 4px; }
  .mx-tag {
    display: inline-block; font-size: 11px; font-weight: 700; padding: 2px 8px;
    border-radius: 6px; background: #FDF2EE !important; color: #D97757 !important; border: 1px solid #F3D9B8;
  }
  div.stButton > button[kind="primary"] {
    background-color: #D97757 !important; border: none !important; color: #FFFFFF !important;
    border-radius: 10px !important; font-weight: 700 !important; padding: 10px 18px !important;
  }
  div.stButton > button[kind="primary"] p { color: #FFFFFF !important; }
  div.stButton > button[kind="secondary"] {
    background-color: #FFFFFF !important; border: 1px solid #D5D2C8 !important; color: #141413 !important;
    border-radius: 10px !important; font-weight: 600 !important;
  }
</style>
""", unsafe_allow_html=True)

@st.cache_resource
def get_engine():
    return MXMemory("mx_memory_v2.db")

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
  <div class="mx-sub">Детерминированная корпоративная память и компилятор квинтуплетов без GPU и галлюцинаций LLM.</div>
</div>
""", unsafe_allow_html=True)

col_u1, col_u2 = st.columns([2, 3])
with col_u1:
    user_id = st.text_input("Контур / Идентификатор базы (user_id):", value="transneft_pilot")
with col_u2:
    st.markdown("<div style='padding-top:28px; font-size:13px; color:#5E5D59;'>Морфологический анализ словоформ, снятие омографов и автоматическая архивация противоречий.</div>", unsafe_allow_html=True)

tab1, tab2, tab3 = st.tabs([
    "01. Запись регламентов и Word/TXT",
    "02. Детерминированный поиск по смыслу",
    "03. Журнал аудита и экспорт в 1С / JSON"
])

with tab1:
    sample_txt = (
        "Поставщик вправе приостановить отгрузку товара, если задержка оплаты превышает 10 рабочих дней, за исключением государственных контрактов.\n"
        "Заказчик обязан подписать акт сдачи-приемки в течение 5 рабочих дней."
    )
    c_in1, c_in2 = st.columns([3, 2])
    with c_in1:
        in_text = st.text_area("Текст договора, приказа или регламента:", value=sample_txt, height=160)
    with c_in2:
        up_file = st.file_uploader("Или загрузите регламент (.docx / .txt):", type=["docx", "txt"])
        if up_file:
            in_text = read_doc_file(up_file)
            st.success(f"Загружен документ: {up_file.name}")

    if st.button("Скомпилировать в квинтуплеты и сохранить", type="primary"):
        if not in_text.strip():
            st.warning("Введите текст или загрузите файл для обработки.")
        else:
            res = mem.add(in_text, user_id=user_id)
            st.success(f"Скомпилировано узлов на CPU: {len(res)} (расход токенов LLM: 0)")
            for item in res:
                homo_note = f" | Омографы: <b>{item['homographs']}</b>" if item.get("homographs") else ""
                case_note = f" | Падежная нагрузка: <b>{item['gent_chain']}</b>" if item.get("gent_chain") else ""
                st.markdown(f"""
                <div class="mx-card">
                  <div style="display:flex; justify-content:space-between; margin-bottom:6px; flex-wrap:wrap; gap:6px;">
                    <b>{item['subject']} → {item['predicate']} → {item['object']}</b>
                    <span class="mx-tag">{item['modality']} • {item['bell_status']}</span>
                  </div>
                  <div style="font-size:12.5px; color:#5E5D59;">
                    Условие (IF): <b>{item['condition_if'] or 'нет'}</b> • Исключение (UNLESS): <b>{item['exception_unless'] or 'нет'}</b> • Отрицание: <b>{'Да' if item['negation'] else 'Нет'}</b>{homo_note}{case_note}
                  </div>
                  <div style="font-size:11px; color:#8E8C86; margin-top:4px;">SHA-256: {item['sha256']}</div>
                </div>
                """, unsafe_allow_html=True)
                if item["archived"]:
                    st.warning(f"Обнаружено и заархивировано противоречие с более ранним правилом (ID: {item['archived'][0]['archived_id']}).")

with tab2:
    q_str = st.text_input("Поисковый запрос (понимает любые падежи и словоформы):", placeholder="Например: приостановка отгрузок или подписание акта")
    if st.button("Найти проверенные факты", type="primary"):
        hits = mem.search(q_str, user_id=user_id)
        if not hits:
            st.info("Точных совпадений в активных квинтуплетах не найдено.")
        else:
            for h in hits:
                st.markdown(f"""
                <div class="mx-card">
                  <div style="display:flex; justify-content:space-between; margin-bottom:4px;">
                    <b>{h['subject']} — {h['predicate']} — {h['object']}</b>
                    <span class="mx-tag">{h['modality']}</span>
                  </div>
                  <div style="font-size:13px; color:#141413; margin-bottom:4px;">Первоисточник: «{h['source']}»</div>
                  <div style="font-size:12px; color:#5E5D59;">
                    Условие: <b>{h['condition_if'] or '—'}</b> | Исключение: <b>{h['exception_unless'] or '—'}</b> | SHA-256: <code>{h['sha256'][:16]}...</code>
                  </div>
                </div>
                """, unsafe_allow_html=True)

with tab3:
    hist = mem.history(user_id=user_id)
    if not hist:
        st.info("Журнал этого контура пока пуст.")
    else:
        st.download_button(
            "Скачать базу квинтуплетов для 1С / API (.json)",
            data=json.dumps(hist, ensure_ascii=False, indent=2),
            file_name=f"mx_memory_{user_id}.json",
            mime="application/json"
        )
        st.dataframe(hist, use_container_width=True)
