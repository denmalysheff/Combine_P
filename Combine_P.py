import streamlit as st

# Настройка страницы
st.set_page_config(page_title="Аналитический Хаб", layout="wide", initial_sidebar_state="collapsed")
st.markdown("""
    <style>
    /* Основной фон приложения и сайдбара */
    .stApp {
        background-color: #0b191d; /* Тёмная глубина мурены */
        color: #e0f2f1;
    }
    
    /* Боковая панель (Sidebar) */
    [data-testid="stSidebar"] {
        background-color: #061013;
        border-right: 1px solid #1b4d54;
    }
    
    /* Главные заголовки */
    h1, h2, h3 {
        color: #4db6ac !important;
        font-family: 'Segoe UI', Roboto, sans-serif;
    }
    
    /* Кнопки (Primary и обычные) */
    div.stButton > button {
        background-color: #004d40;
        color: #ffffff;
        border: 1px solid #00796b;
        border-radius: 8px;
        transition: all 0.3s ease;
    }
    
    div.stButton > button:hover {
        background-color: #00796b;
        border-color: #4db6ac;
        color: #ffffff;
        box-shadow: 0 4px 12px rgba(77, 182, 172, 0.2);
    }

    /* Карточки/контейнеры информационных блоков */
    [data-testid="stMetricValue"], div[data-baseweb="card"] {
        background-color: #12282d;
        border-radius: 10px;
        padding: 10px;
        border: 1px solid #1b4d54;
    }
    
    /* Поля ввода и загрузки файлов */
    div[data-baseweb="select"] > div, div[data-baseweb="input"] > div {
        background-color: #12282d !important;
        color: #e0f2f1 !important;
        border-color: #1b4d54 !important;
    }
    </style>
""", unsafe_allow_html=True)

# Кастомный CSS для красоты карточек (опционально)
st.markdown("""
    <style>
    .module-card {
        border: 1px solid #ddd;
        border-radius: 10px;
        padding: 20px;
        text-align: center;
        background-color: #f9f9f9;
        margin-bottom: 20px;
    }
    </style>
""", unsafe_allow_html=True)

st.title("🎛 Панель управления модулями")
st.write("Выберите необходимый инструмент для начала работы")

# Создаем сетку 2x3 (для 5 модулей)
col1, col2 = st.columns(2)
col3, col4 = st.columns(2)
col5, _ = st.columns(2)

# --- МОДУЛЬ 1 ---
with col1:
    st.markdown('<div class="module-card">', unsafe_allow_html=True)
    st.subheader("📊 Калькулятор Nuch")
    st.write("Расчет балловой оценки состояния пути.")
    if st.button("Открыть Модуль Nuch", key="btn1", use_container_width=True):
        st.switch_page("pages/1_Nuch_Combine_P.py")
    st.markdown('</div>', unsafe_allow_html=True)

# --- МОДУЛЬ 2 ---
with col2:
    st.markdown('<div class="module-card">', unsafe_allow_html=True)
    st.subheader("📐 Калькулятор Nuch")
    st.write("Расчет показателей качества устройства пути по формулам.")
    if st.button("Открыть Расчеты", key="btn2", use_container_width=True):
        st.switch_page("pages/2_Nuch.py")
    st.markdown('</div>', unsafe_allow_html=True)

# --- МОДУЛЬ 3 ---
with col3:
    st.markdown('<div class="module-card">', unsafe_allow_html=True)
    st.subheader("📦 Складской учет")
    st.write("Контроль наличия материалов и инвентаря на дистанции.")
    if st.button("Открыть Склад", key="btn3", use_container_width=True):
        # Замени на реальное имя файла в папке pages
        st.switch_page("pages/3_Sklad.py") 
    st.markdown('</div>', unsafe_allow_html=True)

# --- МОДУЛЬ 4 ---
with col4:
    st.markdown('<div class="module-card">', unsafe_allow_html=True)
    st.subheader("📅 Dinamika_OTS_Combine_P")
    st.write("Анализ роста амплитуд отступлений от предыдущей проверки к текущей.")
    if st.button("Открыть модуль Dinamika_OTS", key="btn4", use_container_width=True):
        st.switch_page("pages/4_Dinamika_OTS_Combine_P.py")
    st.markdown('</div>', unsafe_allow_html=True)

# --- МОДУЛЬ 5 ---
with col5:
    st.markdown('<div class="module-card">', unsafe_allow_html=True)
    st.subheader("👥 План устранения отступлений")
    st.write("Формирование плана.")
    if st.button("Начать", key="btn5", use_container_width=True):
        st.switch_page("pages/5_Plan_Ustr.py")
    st.markdown('</div>', unsafe_allow_html=True)
