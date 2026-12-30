# -*- coding: utf-8 -*-
"""Модуль 1 — расчет балловой оценки Nуч по исходному Excel КВЛ-П."""

import io
import re
import unicodedata
from datetime import datetime
from decimal import Decimal, InvalidOperation

import pandas as pd

# --- КОНФИГУРАЦИЯ ---
URL_STRUCT = "https://raw.githubusercontent.com/denmalysheff/Nuch/main/adm_struktur.xlsx"
MAIN_CODES = {24701, 24602, 24603}

# Общий набор колонок и соответствие оценок вкладкам. Экран и Excel
# используют один и тот же словарь таблиц — без повторной фильтрации.
SCORE_SHEETS = {5: "Отличные", 4: "Хорошие", 3: "Удовл", 2: "Неуд"}
SCORE_COLUMNS = ("КОДНАПР", "ПУТЬ", "ПД", "КМ", "ОЦЕНКА", "ПРИЧИНА")
RESULT_NUMERIC_COLUMNS = (
    "Nуч", "Проверено (км)", "План (км)", "Полнота %", "Отл", "Хор", "Удов", "Неуд",
)

# Названия и заголовки Excel могут содержать пробелы, смешение кириллицы и
# латиницы, неразрывные пробелы, точки, дефисы и скрытые символы.
VISUAL_EQUIVALENTS = str.maketrans("ABCEHKMOPTXY", "АВСЕНКМОРТХУ")


def normalize_name(value):
    """Единое представление имени для поиска, не для изменения исходных данных."""
    value = unicodedata.normalize("NFKC", str(value)).upper().translate(VISUAL_EQUIVALENTS)
    return re.sub(r"[\s_.\-\u200b\ufeff]+", "", value)


# Названия столбцов, нужных для расчета Nуч и достоверного вывода километров.
# Латинское KM и русское КМ совпадают после нормализации.
COLUMN_ALIASES = {
    "КОДНАПР": ("КОДНАПР", "КОДНАПРВ", "КОД НАПР", "КОД НАПРАВЛЕНИЯ"),
    "ПД": ("ПД",),
    "КМ": ("КМ", "КМ.", "КИЛОМЕТР", "№ КМ", "НОМЕР КМ"),
    "ПРОВЕРЕНО": ("ПРОВЕРЕНО",),
    "ОЦЕНКА": ("ОЦЕНКА",),
    "ПУТЬ": ("ПУТЬ", "НОМЕР ПУТИ", "№ ПУТИ"),
    "ПРИЧИНА": ("ПРИЧИНА",),
}
REQUIRED_COLUMNS = ("КОДНАПР", "ПД", "КМ", "ПРОВЕРЕНО", "ОЦЕНКА")
PREFERRED_SHEETS = {normalize_name(x) for x in ("Оценка КМ", "ОценкаКМ", "Оценка километров")}


def match_columns(columns):
    """Возвращает найденные имена и неоднозначные поля (две одинаковые колонки)."""
    found = {}
    ambiguous = []
    for canonical, aliases in COLUMN_ALIASES.items():
        variants = {normalize_name(x) for x in aliases}
        matches = [col for col in columns if normalize_name(col) in variants]
        if len(matches) == 1:
            found[canonical] = matches[0]
        elif len(matches) > 1:
            ambiguous.append(canonical)
    return found, ambiguous


def read_assessment_excel(source):
    """Читает лист оценки КМ независимо от пробелов или произвольного названия.

    Сначала проверяются заголовки всех листов. Предпочтение получает корректный
    лист с ожидаемым названием; иначе используется единственный подходящий по
    столбцам. Никаких нулевых километров при отсутствующем столбце не создаём.
    При нескольких одинаково подходящих листах показываем явное сообщение.
    """
    if hasattr(source, 'seek'):
        source.seek(0)
    try:
        # pandas автоматически выбирает движок: openpyxl для xlsx/xlsm,
        # xlrd для старого xls (если установлен).
        with pd.ExcelFile(source) as book:
            candidates = []
            info = []
            for name in book.sheet_names:
                # Обычный экспорт содержит заголовки в первой строке. Если сверху
                # есть название отчета, ищем полноценные заголовки среди первых
                # 15 строк, вместо того чтобы читать неправильные столбцы.
                preview = book.parse(name, header=None, nrows=15)
                match_rows = []
                first_missing = list(REQUIRED_COLUMNS)
                first_ambiguous = []
                for header_row, row in preview.iterrows():
                    labels = row.dropna().tolist()
                    found, ambiguous = match_columns(labels)
                    missing = [c for c in REQUIRED_COLUMNS if c not in found]
                    if header_row == 0:
                        first_missing, first_ambiguous = missing, ambiguous
                    if not missing and not ambiguous:
                        match_rows.append(int(header_row))
                if match_rows:
                    # Первый полный заголовок; повторный заголовок ниже не меняет
                    # расположение начала исходной таблицы.
                    candidates.append((name, match_rows[0]))
                else:
                    details = ", ".join(first_missing) or "нет обязательных полей"
                    extra = f"; неоднозначные заголовки: {', '.join(first_ambiguous)}" if first_ambiguous else ""
                    info.append(f"«{name}»: не найдены {details}{extra}")

            preferred = [entry for entry in candidates if normalize_name(entry[0]) in PREFERRED_SHEETS]
            possible = preferred or candidates
            if len(possible) != 1:
                if not possible:
                    raise ValueError("Не найден лист оценки КМ с требуемыми столбцами. "
                                     + "; ".join(info))
                names = ", ".join(f"«{name}»" for name, _ in possible)
                raise ValueError(f"Найдено несколько подходящих листов: {names}. "
                                 "Оставьте один лист оценки или назовите нужный «Оценка КМ».")
            sheet_name, header_row = possible[0]
            df = book.parse(sheet_name=sheet_name, header=header_row)
    except ImportError as exc:
        raise ValueError("Не установлен движок чтения Excel. Для .xlsx/.xlsm нужен openpyxl, "
                         "для .xls — xlrd (pip install xlrd).") from exc

    # Переименовываем только известные поля в единые имена. Неизвестные поля
    # сохраняем, чтобы не потерять дополнительные сведения исходного Excel.
    found, ambiguous = match_columns(df.columns)
    missing = [c for c in REQUIRED_COLUMNS if c not in found]
    if missing or ambiguous:
        raise ValueError(f"Лист «{sheet_name}»: отсутствуют {missing}, неоднозначные колонки {ambiguous}.")
    df = df.rename(columns={original: canonical for canonical, original in found.items()})
    if df.empty:
        raise ValueError(f"Лист «{sheet_name}» содержит только заголовки, данных нет.")
    return df, sheet_name, header_row


def select_main_directions(df):
    """Приводим коды и оценки к числам, не подменяя номера пути и километра."""
    codes = pd.to_numeric(df["КОДНАПР"].astype(str).str.strip(), errors="coerce")
    result = df.loc[codes.isin(MAIN_CODES)].copy()
    result["КОДНАПР"] = codes.loc[result.index].astype(int)
    # Номера ПД могут быть сохранены в Excel как текст: '7' и 7 одинаковы.
    pd_num = pd.to_numeric(result["ПД"], errors="coerce")
    if (pd_num.isna() | (pd_num % 1 != 0) | (pd_num <= 0)).any():
        raise ValueError("В выбранных направлениях есть пустой или неверный номер ПД.")
    result["ПД"] = pd_num.astype(int)
    # Это также обеспечивает одинаковую фильтрацию оценок в отчёте и интерфейсе.
    result["ОЦЕНКА"] = pd.to_numeric(result["ОЦЕНКА"], errors="coerce")
    return result


def load_admin_structure(url):
    """Читает прежний справочник ПД с GitHub; ошибка отделена от входного Excel."""
    import requests

    response = requests.get(url, timeout=15)
    response.raise_for_status()
    df = pd.read_excel(io.BytesIO(response.content), engine="openpyxl")
    df.columns = [str(col).strip().upper() for col in df.columns]
    required = {"ПД", "КМНАЧ", "КМКОН"}
    if not required.issubset(df.columns):
        raise ValueError(f"Справочник: нет колонок {', '.join(sorted(required-set(df.columns)))}.")
    # Нормализуем числовые номера ПД, сохраняя исходные строки справочника.
    # Формула расчетной длины справочника осталась прежней.
    numeric_pd = pd.to_numeric(df["ПД"], errors="coerce")
    df["ПД"] = numeric_pd.where(numeric_pd.notna(), df["ПД"])
    df["ПЛАН_ДЛИНА"] = (df["КМКОН"] - df["КМНАЧ"]).abs()
    return df


def calculate_metrics(group_name, group_data, level, plan_km=0):
    checked = pd.to_numeric(group_data["ПРОВЕРЕНО"], errors='coerce').fillna(0)
    scores = pd.to_numeric(group_data["ОЦЕНКА"], errors='coerce').fillna(0)
    fact_km = checked.sum()
    
    km_5 = checked[scores == 5].sum()
    km_4 = checked[scores == 4].sum()
    km_3 = checked[scores == 3].sum()
    km_2 = checked[scores == 2].sum()

    n_uch = (km_5*5 + km_4*4 + km_3*3 - km_2*5) / fact_km if fact_km > 0 else 0

    return {
        "Уровень": level,
        "Группа": group_name,
        "Nуч": round(n_uch, 2),
        "Проверено (км)": round(fact_km, 3),
        "План (км)": round(plan_km, 3),
        "Полнота %": round((fact_km / plan_km * 100), 1) if plan_km > 0 else 0,
        "Отл": round(km_5, 3), "Хор": round(km_4, 3), "Удов": round(km_3, 3), "Неуд": round(km_2, 3)
    }

def results_for_screen(df):
    """Округляет только копию итоговой таблицы для экрана до десятых."""
    screen = df.copy()
    cols = [col for col in RESULT_NUMERIC_COLUMNS if col in screen.columns]
    screen[cols] = screen[cols].round(1)
    return screen


def style_results(df):
    def apply_row_style(row):
        if row['Уровень'] == 'Дистанция':
            return ['background-color: #1f4e78; color: white; font-weight: bold; font-size: 15px'] * len(row)
        elif row['Уровень'] == 'Зам. ПЧ':
            return ['background-color: #2e75b6; color: white; font-weight: bold'] * len(row)
        elif row['Уровень'] == 'Эксплуатационный':
            return ['background-color: #deeaf6; color: black; font-weight: bold'] * len(row)
        return [''] * len(row)

    return df.style.apply(apply_row_style, axis=1)\
        .background_gradient(subset=['Nуч'], cmap='RdYlGn', vmin=3, vmax=5)\
        .background_gradient(subset=['Полнота %'], cmap='YlOrRd', vmin=80, vmax=100)\
        .format({col: '{:.1f}' for col in RESULT_NUMERIC_COLUMNS if col in df.columns}, na_rep='—')

def build_results(df_eval, df_struct):
    """Исходные формулы Nуч и состав подразделений оставлены без изменений."""
    pd_plan_map = df_struct.groupby('ПД')['ПЛАН_ДЛИНА'].sum().to_dict()
    final_stats = []

    # 1. ПД (Линейный уровень)
    for pd_id in sorted(df_eval["ПД"].unique()):
        group = df_eval[df_eval["ПД"] == pd_id]
        final_stats.append(calculate_metrics(f"ПД-{pd_id}", group, "Линейный", pd_plan_map.get(pd_id, 0)))

    # 2. ПЧУ (Эксплуатационный уровень)
    pchu_cfg = {"ПЧУ-1": [1,2,3], "ПЧУ-2": [4,5,12], "ПЧУ-3": [7,8,13], "ПЧУ-4": [9,10,11], "ПЧУ-5": [6,14,15]}
    for name, pds in pchu_cfg.items():
        g_data = df_eval[df_eval["ПД"].isin(pds)]
        g_plan = sum([pd_plan_map.get(p, 0) for p in pds])
        final_stats.append(calculate_metrics(name, g_data, "Эксплуатационный", g_plan))

    # 3. Руководство
    adm_cfg = {"ПЧЗ Юг": [1,2,3,4,5,12], "ПЧЗ Запад": [6,7,8,9,10,11,13,14,15], "ПЧ (Дистанция)": list(range(1,16))}
    for name, pds in adm_cfg.items():
        g_data = df_eval[df_eval["ПД"].isin(pds)]
        g_plan = sum([pd_plan_map.get(p, 0) for p in pds])
        lvl = "Дистанция" if "ПЧ (" in name else "Зам. ПЧ"
        final_stats.append(calculate_metrics(name, g_data, lvl, g_plan))

    results_df = pd.DataFrame(final_stats)

    return results_df


def build_score_tables(df_eval):
    """Один раз формирует 4 таблицы по оценкам в том же порядке, что исходный Excel.

    Все исходные строки сохраняются, включая один КМ на разных путях или разном
    направлении. Индекс pandas не является километром; сбрасываем его и в UI
    не показываем. Ни сортировка, ни округление координат не выполняются.
    """
    columns = [col for col in SCORE_COLUMNS if col in df_eval.columns]
    scores = pd.to_numeric(df_eval["ОЦЕНКА"], errors="coerce")
    return {score: df_eval.loc[scores == score, columns].reset_index(drop=True).copy()
            for score in SCORE_SHEETS}


def display_cell(value):
    """Отображает координату/идентификатор как текст, не меняя исходное значение.

    2329.0 -> 2329, но 2329.25 -> 2329.25; буквенные пути и исходные строки
    (например, 2А или 001) сохраняются. Так Streamlit не добавляет формат
    тысяч, хвост .0 и не путает номер КМ с индексом строки.
    """
    if pd.isna(value):
        return ""
    if isinstance(value, str):
        return value
    try:
        number = Decimal(str(value))
        if number.is_finite() and number == number.to_integral_value():
            return str(int(number))
    except (InvalidOperation, ValueError, TypeError):
        pass
    return str(value)


def score_table_for_screen(table):
    """Приводит отображаемую копию к строковому типу, избегая автоформата чисел.

    Excel получает исходную таблицу, а не эту копию, поэтому ее типы, точность,
    причины и километры в файле остаются неизменными.
    """
    return table.apply(lambda col: col.map(display_cell).astype("string"))


def create_report_excel(df_eval, results_df, score_tables=None):
    """Создает прежний Excel-отчет с итогами и списками оценок 5/4/3/2."""
    if score_tables is None:
        score_tables = build_score_tables(df_eval)
    cols_to_extract = list(SCORE_COLUMNS)
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        results_df.to_excel(writer, sheet_name='Итоги_Nуч', index=False)
        for score, sheet_name in SCORE_SHEETS.items():
            score_tables[score].to_excel(writer, sheet_name=sheet_name, index=False)

        # Прежнее форматирование Excel — центрирование ячеек.
        from openpyxl.styles import Alignment
        for ws in writer.sheets.values():
            for row in ws.iter_rows():
                for cell in row:
                    cell.alignment = Alignment(horizontal='center', vertical='center')
    return buffer.getvalue(), cols_to_extract


def main():
    """Интерфейс Streamlit; расчетные функции можно импортировать для проверки."""
    import streamlit as st

    st.set_page_config(page_title="Аналитика Nуч (Модуль 1)", layout="wide")

    # --- ИНТЕРФЕЙС ---
    st.title("📊 Модуль 1: Расчет балловой оценки (Nуч)")

    try:
        # Кэш справочника сохраняет прежний принцип работы: загружаем его с GitHub.
        df_struct = st.cache_data(load_admin_structure)(URL_STRUCT)
    except Exception as exc:
        st.error(f"Ошибка справочника структур: {exc}")
        df_struct = None

    st.markdown("### 📥 Шаг 1: Загрузка первичных данных")
    uploaded_file = st.file_uploader("Загрузите Excel-файл КВЛ-П (лист оценки КМ определяется автоматически)", type=["xlsx", "xlsm", "xls"])

    if uploaded_file is not None:
        try:
            # Определяем нужный лист по названию и обязательным столбцам.
            # Подходит и один лист с произвольным названием, если его структура верна.
            df_raw, sheet_name, header_row = read_assessment_excel(uploaded_file)
            st.success(f"Распознан лист: «{sheet_name}» (заголовки в строке {header_row + 1})")
            if df_struct is None:
                st.error("Excel прочитан, но для расчета необходим справочник административной структуры.")
                return
            df_eval = select_main_directions(df_raw)
            if df_eval.empty:
                raise ValueError("В листе оценки не найдены записи направлений 24701, 24602, 24603.")

            results_df = build_results(df_eval, df_struct)

            # --- ПОДГОТОВКА EXCEL ---
            st.markdown("### 📝 Шаг 2: Анализ и экспорт")
            
            # Один набор строк для всех вкладок, а также соответствующих листов Excel.
            score_tables = build_score_tables(df_eval)
            report_data, _ = create_report_excel(df_eval, results_df, score_tables=score_tables)

            st.download_button(
                label="💾 Скачать итоговый отчет Excel",
                data=report_data,
                file_name=f"Nuch_Report_{datetime.now().strftime('%d_%m_%Y')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

            # --- ВИЗУАЛИЗАЦИЯ В ПРИЛОЖЕНИИ ---
            tabs = st.tabs(["📊 Итоги Nуч", "✅ Отличные", "⭐ Хорошие", "⚠️ Удовл.", "🚨 Неуд"])
            
            with tabs[0]:
                # Только экранный формат. В Excel сохраняем прежнюю точность
                # Nуч, проверенной длины и других расчетных показателей.
                numeric_config = {
                    col: st.column_config.NumberColumn(format="%.1f")
                    for col in RESULT_NUMERIC_COLUMNS if col in results_df.columns
                }
                st.dataframe(style_results(results_for_screen(results_df)), use_container_width=True,
                             height=550, hide_index=True, column_config=numeric_config)

            for i, score in enumerate([5, 4, 3, 2]):
                with tabs[i+1]:
                    # На экране точно те же записи и столбцы, что на листе Excel.
                    subset = score_tables[score]
                    if not subset.empty:
                        st.caption(f"Записей: {len(subset)}")
                        shown = score_table_for_screen(subset)
                        st.dataframe(shown, use_container_width=True, hide_index=True)
                    else:
                        st.info(f"Километров с оценкой {score} не обнаружено.")

        except Exception as e:
            st.error(f"Ошибка обработки: {e}")


if __name__ == "__main__":
    main()
