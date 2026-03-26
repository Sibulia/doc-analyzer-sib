# =============================================================================
# 📄 ПРИЛОЖЕНИЕ ДЛЯ АНАЛИЗА ДОКУМЕНТОВ С GOOGLE GEMINI
# =============================================================================
# ИНСТРУКЦИЯ ПО ПОЛУЧЕНИЮ API КЛЮЧА:
# 1. Перейти: https://aistudio.google.com/apikey
# 2. Нажать: "Get API Key" / "Получить ключ"
# 3. Войти через Google аккаунт
# 4. Нажать: "Create API Key" / "Создать ключ"
# 5. Скопировать ключ (начинается с AIzaSy...)
# =============================================================================
# КОМАНДЫ ДЛЯ УСТАНОВКИ БИБЛИОТЕК:
# pip install streamlit google-generativeai pypdf python-docx pandas openpyxl
# =============================================================================
# ЗАПУСК ПРИЛОЖЕНИЯ:
# streamlit run app.py
# =============================================================================

# =============================================================================
# ИМПОРТЫ
# =============================================================================
import streamlit as st
import google.generativeai as genai
import pypdf
import docx
import pandas as pd
from io import BytesIO

# =============================================================================
# КОНФИГУРАЦИЯ СТРАНИЦЫ
# =============================================================================
st.set_page_config(
    page_title="📄 Анализ Документов",
    page_icon="🤖",
    layout="wide"
)

# =============================================================================
# БОКОВАЯ ПАНЕЛЬ (СЛЕВА)
# =============================================================================
with st.sidebar:
    st.header("⚙️ Настройки")
    
    # Поле для API ключа
    api_key = st.text_input(
        "🔑 API ключ Gemini",
        type="password",
        help="Получите ключ на: https://aistudio.google.com/apikey"
    )
    
    # Кнопка проверки ключа
    if api_key:
        try:
            genai.configure(api_key=api_key)
            models = genai.list_models()
            st.success("✅ Ключ действителен")
        except Exception as e:
            st.error(f"❌ Ошибка ключа: {str(e)}")
    
    # Выбор модели (ИСПРАВЛЕНО - актуальные названия 2025)
    model_name = st.selectbox(
        "🤖 Модель",
        options=[
            "gemini-2.5-flash",        # ⭐ Быстрая и бесплатная (рекомендуется)
            "gemini-2.5-pro",          # Более точная
            "gemini-2.0-flash",        # Стабильная версия
            "gemini-flash-latest",     # Последняя flash
            "gemini-pro-latest",       # Последняя pro
        ],
        index=0,
        help="Flash - быстрее, Pro - точнее"
    )
    
    st.divider()
    
    # Информация
    st.info("""
    **Как получить ключ:**
    1. Откройте: aistudio.google.com/apikey
    2. Войдите в Google аккаунт
    3. Нажмите "Create API Key"
    4. Скопируйте ключ сюда
    """)
    
    st.warning("💡 Бесплатный лимит: 60 запросов/минуту")

# =============================================================================
# ФУНКЦИИ ИЗВЛЕЧЕНИЯ ТЕКСТА
# =============================================================================
def extract_text_from_pdf(file):
    """Извлечение текста из PDF"""
    try:
        pdf_reader = pypdf.PdfReader(file)
        text = ""
        for page in pdf_reader.pages:
            page_text = page.extract_text()
            if page_text:
                text += page_text + "\n"
        return text
    except Exception as e:
        return f"Ошибка PDF: {str(e)}"

def extract_text_from_docx(file):
    """Извлечение текста из Word"""
    try:
        doc = docx.Document(file)
        text = "\n".join([para.text for para in doc.paragraphs if para.text])
        return text
    except Exception as e:
        return f"Ошибка DOCX: {str(e)}"

def extract_text_from_excel(file):
    """Извлечение текста из Excel"""
    try:
        df = pd.read_excel(file)
        text = df.to_string()
        return text
    except Exception as e:
        return f"Ошибка XLSX: {str(e)}"

def extract_text(file, file_type):
    """Универсальная функция извлечения текста"""
    if file_type == "pdf":
        return extract_text_from_pdf(file)
    elif file_type == "docx":
        return extract_text_from_docx(file)
    elif file_type == "xlsx":
        return extract_text_from_excel(file)
    else:
        return "Неподдерживаемый формат"

# =============================================================================
# ФУНКЦИЯ ЗАПРОСА К GEMINI
# =============================================================================
def query_gemini(text, prompt, api_key, model_name):
    """Отправка запроса к Google Gemini API"""
    try:
        # Настройка API
        genai.configure(api_key=api_key)
        
        # Создание модели
        model = genai.GenerativeModel(model_name)
        
        # Ограничение контекста
        max_chars = 10000
        warning = ""
        
        if len(text) > max_chars:
            warning = "⚠️ Текст обрезан (лимит 10000 символов)\n\n"
            text = text[:max_chars]
        
        # Формирование промта
        full_prompt = f"""Ты — помощник для анализа документов.

ДОКУМЕНТ:
{text}

ЗАПРОС ПОЛЬЗОВАТЕЛЯ:
{prompt}

Дай чёткий, структурированный ответ на русском языке. Используй форматирование Markdown."""

        # Запрос к API
        response = model.generate_content(full_prompt)
        
        return warning + response.text
    
    except Exception as e:
        error_msg = str(e)
        
        # Более понятные сообщения об ошибках
        if "404" in error_msg:
            return f"❌ Модель '{model_name}' не найдена. Попробуйте другую модель в настройках (слева)."
        elif "403" in error_msg:
            return "❌ Доступ запрещён. Проверьте API ключ."
        elif "429" in error_msg:
            return "❌ Превышен лимит запросов. Подождите минуту."
        elif "API_KEY_INVALID" in error_msg:
            return "❌ Неверный API ключ. Проверьте ключ в настройках."
        else:
            return f"❌ Ошибка API: {error_msg}"

# =============================================================================
# ОСНОВНОЙ ИНТЕРФЕЙС
# =============================================================================
st.title("📄 Анализ Документов с ИИ")
st.markdown("""
Загрузите файл (**.pdf**, **.docx**, **.xlsx**) и получите краткий пересказ или анализ 
с помощью Google Gemini AI. **Бесплатно до 60 запросов в минуту!**
""")

st.divider()

# =============================================================================
# ЗАГРУЗКА ФАЙЛА
# =============================================================================
col1, col2 = st.columns([2, 1])

with col1:
    uploaded_file = st.file_uploader(
        "📁 Загрузите файл",
        type=["pdf", "docx", "xlsx"],
        help="Максимальный размер: 10 МБ"
    )

with col2:
    if uploaded_file:
        file_size = uploaded_file.size / (1024 * 1024)
        if file_size > 10:
            st.error("❌ Файл больше 10 МБ")
            uploaded_file = None
        else:
            st.success(f"✅ Загружено: {uploaded_file.name}")
            st.info(f"📊 Размер: {file_size:.2f} МБ")

# =============================================================================
# ВЫБОР ЗАПРОСА
# =============================================================================
if uploaded_file:
    st.divider()
    st.subheader("❓ Выберите запрос")
    
    # Пресеты
    col1, col2, col3 = st.columns(3)
    
    with col1:
        if st.button("📝 Краткий пересказ", use_container_width=True):
            st.session_state.prompt = "Сделай краткий пересказ документа (5-7 предложений). Выдели главную мысль."
    
    with col2:
        if st.button("📊 Ключевые цифры", use_container_width=True):
            st.session_state.prompt = "Выдели все ключевые цифры, даты и факты из документа. Оформь списком."
    
    with col3:
        if st.button("❓ Свой запрос", use_container_width=True):
            st.session_state.prompt = ""
    
    # Поле для своего запроса
    if "prompt" not in st.session_state:
        st.session_state.prompt = ""
    
    custom_prompt = st.text_area(
        "Ваш запрос:",
        value=st.session_state.prompt,
        height=100,
        placeholder="Например: Какие основные выводы в этом документе? Найди все упоминания о бюджете..."
    )
    
    # Кнопка обработки
    st.divider()
    
    if st.button("🚀 Обработать документ", type="primary", use_container_width=True):
        if not api_key:
            st.error("❌ Введите API ключ в боковой панели (слева)")
        elif not custom_prompt.strip():
            st.warning("⚠️ Введите запрос")
        else:
            with st.spinner("⏳ Обрабатываю документ... Это займёт несколько секунд"):
                # Определение типа файла
                file_type = uploaded_file.name.split(".")[-1].lower()
                
                # Извлечение текста
                text = extract_text(uploaded_file, file_type)
                
                if text.startswith("Ошибка"):
                    st.error(text)
                elif not text.strip():
                    st.error("❌ Не удалось извлечь текст из файла")
                else:
                    # Статистика текста
                    st.info(f"📊 Извлечено символов: {len(text)}")
                    
                    # Запрос к ИИ
                    response = query_gemini(text, custom_prompt, api_key, model_name)
                    
                    # Вывод результата
                    st.divider()
                    st.subheader("📋 Результат")
                    st.markdown(response)
                    
                    # Кнопка копирования
                    st.code(response, language="text")

# =============================================================================
# ПОДВАЛ
# =============================================================================
st.divider()
st.markdown("""
<div style='text-align: center; color: gray;'>
    <small>🔒 Данные отправляются в Google Gemini API. Не загружайте конфиденциальные документы.</small><br>
    <small>💰 Бесплатный тариф: 60 запросов/минуту, 1500 запросов/день</small>
</div>
""", unsafe_allow_html=True)