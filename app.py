import streamlit as st
from mx_memory import MXMemory

st.set_page_config(page_title="MX-Memory • Детерминированная память на CPU", layout="wide")

st.markdown("""
<style>
  .stApp { background-color: #FAF9F5; color: #141413; }
  footer, #MainMenu, [data-testid="stDecoration"] { visibility: hidden; height: 0; }
  .mx-card {
    background: #FFFFFF; border: 1px solid #E5E2D9; border-radius: 14px;
    padding: 16px 20px; margin-bottom: 14px;
  }
  .mx-head { border-left: 4px solid #D97757; }
  .mx-title { font-size: 20px; font-weight: 700; color: #141413; margin: 0; }
  .mx-sub { font-size: 13.5px; color: #5E5D59; margin-top: 4px; }
  .mx-tag {
    display: inline-block; font-size: 11px; font-weight: 700; padding: 2px 8px;
    border-radius: 6px; background: #FDF2EE; color: #D97757; border: 1px solid #F3D9B8;
  }
  div.stButton > button[kind="primary"] {
    background-color: #D97757 !important; border: none !important; color: #FFFFFF !important;
    border-radius: 10px !important; font-weight: 700 !important; padding: 10px 18px !important;
  }
  div.stButton > button[kind="secondary"] {
    background-color: #FFFFFF !important; border: 1px solid #E5E2D9 !important; color: #141413 !important;
    border-radius: 10px !important; font-weight: 600 !important;
  }
</style>
""", unsafe_allow_html=True)

@st.cache_resource
def get_engine():
    return MXMemory("mx_memory.db")

mem = get_engine()

st.markdown("""
<div class="mx-card mx-head">
  <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px;">
    <h1 class="mx-title">MX-Memory Engine (MXPro 5.0 Core)</h1>
    <span class="mx-tag">CPU-ONLY • ZERO LLM TOKENS • SHA-256</span>
  </div>
  <div class="mx-sub">Детерминированная память и компилятор квинтуплетов с кросс-верификацией противоречий для ИИ-агентов, бизнеса и 1С.</div>
</div>
""", unsafe_allow_html=True)

col_u1, col_u2 = st.columns([2, 3])
with col_u1:
    user_id = st.text_input("Контур / Идентификатор базы (user_id):", value="transneft_pilot")
with col_u2:
    st.markdown("<div style='padding-top:28px; font-size:13px; color:#5E5D59;'>Изолированное хранилище фактов с автоматической архивацией устаревших норм по принципу теста Белла.</div>", unsafe_allow_html=True)

tab1, tab2, tab3 = st.tabs([
    "01. Запись и компиляция квинтуплетов",
    "02. Детерминированный поиск (Без галлюцинаций)",
    "03. Журнал и аудит противоречий (SHA-256)"
])

with tab1:
    sample_txt = (
        "Поставщик вправе приостановить отгрузку товара, если задержка оплаты превышает 10 рабочих дней, за исключением государственных контрактов.\n"
        "Заказчик обязан подписать акт сдачи-приемки в течение 5 рабочих дней."
    )
    in_text = st.text_area("Введите текст регламента, договора или диалога:", value=sample_txt, height=150)
    if st.button("Скомпилировать в квинтуплеты и сохранить в память", type="primary"):
        if not in_text.strip():
            st.warning("Введите текст для обработки.")
        else:
            res = mem.add(in_text, user_id=user_id)
            st.success(f"Успешно обработано узлов на CPU: {len(res)} (расход токенов LLM: 0)")
            for item in res:
                st.markdown(f"""
                <div class="mx-card">
                  <div style="display:flex; justify-content:space-between; margin-bottom:6px;">
                    <b>{item['subject']} → {item['predicate']} → {item['object']}</b>
                    <span class="mx-tag">{item['modality']} • {item['bell_status']}</span>
                  </div>
                  <div style="font-size:12.5px; color:#5E5D59;">
                    Условие (IF): <b>{item['condition_if'] or 'нет'}</b> • Исключение (UNLESS): <b>{item['exception_unless'] or 'нет'}</b> • Отрицание: <b>{'Да' if item['negation'] else 'Нет'}</b>
                  </div>
                  <div style="font-size:11px; color:#8E8C86; margin-top:4px;">SHA-256: {item['sha256']}</div>
                </div>
                """, unsafe_allow_html=True)
                if item["archived"]:
                    st.warning(f"Обнаружено и заархивировано противоречие с более ранним правилом (ID: {item['archived'][0]['archived_id']}).")

with tab2:
    q_str = st.text_input("Поисковый запрос к базе знаний:", placeholder="Например: отгрузка товара или госконтракт")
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
        st.dataframe(hist, use_container_width=True)
