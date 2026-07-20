import pandas as pd
import streamlit as st
import io
import os
import sqlite3
from datetime import datetime
from openpyxl.styles import Alignment, Font, Border, Side
from openpyxl.utils import get_column_letter

# Импорт автономного модуля БД для работы с историей повторов
try:
    from db_manager import TrackDatabase
    HAS_DB_MODULE = True
except ImportError:
    HAS_DB_MODULE = False

# Определение жесткого пути к БД в корне проекта
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DB_PATH = os.path.join(BASE_DIR, "track_history.db")

def normalize_column_name(col):
    """Нормализует имя столбца или вкладки для защиты от ошибок раскладки (РУС/ENG) и пробелов"""
    if not isinstance(col, str):
        return col
    col = col.strip().upper().replace(" ", "").replace("_", "")
    replacements = {
        'K': 'К', 'M': 'М', 'P': 'Р', 'A': 'А', 'C': 'С', 
        'O': 'О', 'T': 'Т', 'B': 'В', 'E': 'Е', 'H': 'Н', 'X': 'Х'
    }
    for eng, rus in replacements.items():
        col = col.replace(eng, rus)
    return col

def find_column(df, target_name):
    """Ищет столбец в листе Excel по его нормализованному имени"""
    norm_target = normalize_column_name(target_name)
    for col in df.columns:
        if normalize_column_name(col) == norm_target:
            return col
    return None

def find_sheet_smart(excel_file, target_name):
    """Умный поиск имени вкладки в файле Excel"""
    norm_target = normalize_column_name(target_name)
    for sheet in excel_file.sheet_names:
        if normalize_column_name(sheet) == norm_target:
            return sheet
    return None

def safe_int(value, default=0):
    """Безопасно преобразует значение в int"""
    if pd.isna(value):
        return default
    val_str = str(value).strip()
    if val_str in ['-', '', 'nan', 'None', '.0']:
        return default
    try:
        return int(float(val_str))
    except ValueError:
        return default

def process_track_data(uploaded_file, run_date_str="2026-01-01", use_history=True, tolerance_m=10,
                       inc_bridge_objects=False, inc_is=False,
                       inc_dnprof=False, inc_pru=False, inc_anp=False, inc_zaz=False, inc_rshk=False):
    try:
        xl = pd.ExcelFile(uploaded_file)
        
        sheet_assessment_name = find_sheet_smart(xl, 'ОЦЕНКАКМ')
        sheet_defects_name = find_sheet_smart(xl, 'ОТСТУПЛЕНИЯ')
        
        if not sheet_assessment_name:
            raise ValueError("В исходном файле не найдена вкладка 'Оценка КМ'.")
        if not sheet_defects_name:
            raise ValueError("В исходном файле не найдена вкладка 'Отступления'.")
            
        df_assessment = xl.parse(sheet_assessment_name)
        df_defects = xl.parse(sheet_defects_name)
    except Exception as e:
        raise ValueError(f"Ошибка при чтении файла Excel: {e}")

    # --- Сбор и нормализация столбцов 'Оценка КМ' ---
    col_kodnapr = find_column(df_assessment, 'КОДНАПР')
    col_path_assess = find_column(df_assessment, 'ПУТЬ')
    col_km_assess = find_column(df_assessment, 'КМ')
    col_pd_assess = find_column(df_assessment, 'ПД')
    col_rating = find_column(df_assessment, 'ОЦЕНКА')
    col_score_assess = find_column(df_assessment, 'БАЛЛ')
    col_lim_pass = find_column(df_assessment, 'СК_ОГР_ПАСС')
    col_lim_gruz = find_column(df_assessment, 'СК_ОГР_ГРУЗ')

    if not col_kodnapr or not col_km_assess:
        raise KeyError("В листе 'Оценка КМ' не найдены обязательные столбцы КОДНАПР или КМ.")

    target_directions = [24701, 24602, 24603]
    df_assess_filtered = df_assessment[df_assessment[col_kodnapr].isin(target_directions)].copy()
    if df_assess_filtered.empty:
        raise ValueError("В листе 'Оценка КМ' не найдено записей для направлений 24701, 24602, 24603")

    df_assess_filtered['MATCH_ПУТЬ'] = df_assess_filtered[col_path_assess].apply(safe_int)
    df_assess_filtered['MATCH_КМ'] = df_assess_filtered[col_km_assess].apply(safe_int)

    def make_speed_limit(row):
        p = str(row[col_lim_pass]).split('.')[0].strip() if col_lim_pass and pd.notna(row[col_lim_pass]) else "-"
        g = str(row[col_lim_gruz]).split('.')[0].strip() if col_lim_gruz and pd.notna(row[col_lim_gruz]) else "-"
        if p in ['', 'nan', '-']: p = "-"
        if g in ['', 'nan', '-']: g = "-"
        if p == "-" and g == "-": return ""
        return f"{p}/{g}"

    df_assess_filtered['ОГРАНИЧЕНИЕ_СКОРОСТИ'] = df_assess_filtered.apply(make_speed_limit, axis=1)

    # --- Сбор и нормализация столбцов 'Отступления' ---
    col_path_def = find_column(df_defects, 'ПУТЬ')
    col_km_def = find_column(df_defects, 'КМ М') or find_column(df_defects, 'КМ')
    col_meter = find_column(df_defects, 'МЕТР') or find_column(df_defects, 'М')
    col_defect = find_column(df_defects, 'ОТСТУПЛЕНИЕ')
    col_degree = find_column(df_defects, 'СТЕПЕНЬ')
    col_ampl = find_column(df_defects, 'АМПЛИТУДА')
    col_len = find_column(df_defects, 'ДЛИНА')
    col_is = find_column(df_defects, 'ИС')
    col_str = find_column(df_defects, 'СТРЕЛКА')
    col_obk = find_column(df_defects, 'ОБК')
    col_most = find_column(df_defects, 'МОСТ')
    col_pr = find_column(df_defects, 'PR_PREDUPR')
    col_score_def = find_column(df_defects, 'БАЛЛ')
    col_def_lim_p = find_column(df_defects, 'СК_ОГР_ПАСС') or find_column(df_defects, 'ДОП_ПАСС')

    if not col_km_def or not col_degree:
        raise KeyError("В листе 'Отступления' не найдены столбцы КМ или СТЕПЕНЬ.")

    df_defects['MATCH_ПУТЬ'] = df_defects[col_path_def].apply(safe_int)
    df_defects['MATCH_КМ'] = df_defects[col_km_def].apply(safe_int)
    df_defects['INT_СТЕПЕНЬ'] = df_defects[col_degree].apply(safe_int)

    if col_str:
        df_defects['FILTER_СТРЕЛКА'] = df_defects[col_str].apply(safe_int)
        df_defects = df_defects[df_defects['FILTER_СТРЕЛКА'] == 0]

    if col_defect:
        df_defects['TMP_DEF_UPPER'] = df_defects[col_defect].astype(str).str.strip().str.upper()
    else:
        df_defects['TMP_DEF_UPPER'] = ""

    df_defects['IS_DNPROF_VAL'] = df_defects['TMP_DEF_UPPER'] == 'ДНПРОФ'
    df_defects['IS_PRU_VAL'] = df_defects['TMP_DEF_UPPER'] == 'ПРУ'
    df_defects['IS_ANP_VAL'] = df_defects['TMP_DEF_UPPER'] == 'АНП'
    df_defects['IS_ZAZ_VAL'] = df_defects['TMP_DEF_UPPER'] == 'ЗАЗ'
    df_defects['IS_RSHK_VAL'] = df_defects['TMP_DEF_UPPER'] == 'РШК'

    df_defects['IS_SPECIAL_PARAM'] = (
        df_defects['IS_DNPROF_VAL'] | df_defects['IS_PRU_VAL'] | 
        df_defects['IS_ANP_VAL'] | df_defects['IS_ZAZ_VAL'] | df_defects['IS_RSHK_VAL']
    )

    def keep_by_checkbox(row):
        if not row['IS_SPECIAL_PARAM']:
            return True 
        if row['IS_DNPROF_VAL'] and inc_dnprof: return True
        if row['IS_PRU_VAL'] and inc_pru: return True
        if row['IS_ANP_VAL'] and inc_anp: return True
        if row['IS_ZAZ_VAL'] and inc_zaz: return True
        if row['IS_RSHK_VAL'] and inc_rshk: return True
        return False

    df_defects = df_defects[df_defects.apply(keep_by_checkbox, axis=1)].copy()

    # --- БЛОК АНАЛИЗА ПОВТОРОВ ИЗ БД С УЧЕТОМ РЕГУЛЯТОРА ПОГРЕШНОСТИ ---
    df_defects['repeat_info'] = ""
    if use_history and HAS_DB_MODULE and not df_defects.empty:
        try:
            db = TrackDatabase(db_path=DB_PATH)
            
            df_db_input = df_defects.copy()
            df_db_input['km'] = df_db_input['MATCH_КМ']
            df_db_input['meter'] = df_db_input[col_meter].apply(safe_int) if col_meter else 0
            df_db_input['defect_type'] = df_db_input['TMP_DEF_UPPER']
            df_db_input['degree'] = df_db_input['INT_СТЕПЕНЬ']
            df_db_input['amplitude'] = df_db_input[col_ampl].apply(safe_int) if col_ampl else 0
            df_db_input['length'] = df_db_input[col_len].apply(safe_int) if col_len else 0
            
            processed_chunks = []
            dir_col = col_kodnapr if col_kodnapr in df_db_input else 'MATCH_ПУТЬ'
            for (dir_val, path_val), group in df_db_input.groupby([dir_col, 'MATCH_ПУТЬ']):
                analyzed_group = db.process_and_save_run(
                    df_current=group,
                    run_date=run_date_str,
                    direction_code=str(dir_val).strip(),
                    path_num=str(path_val).strip(),
                    filename=getattr(uploaded_file, 'name', 'KVL_File.xlsx'),
                    tolerance_m=tolerance_m  # Используем значение из ползунка!
                )
                processed_chunks.append(analyzed_group)
                
            if processed_chunks:
                df_defects = pd.concat(processed_chunks, axis=0)
        except Exception as db_err:
            st.warning(f"⚠️ Ошибка при работе с базой данных повторов: {db_err}")
            df_defects['repeat_info'] = ""

    # --- ПРОВЕРКА ОГРАНИЧЕНИЙ ДЛЯ 2 СТЕПЕНИ (2к3ст) ---
    def check_is_2_pr(row):
        if row['IS_SPECIAL_PARAM']: return False 
        if safe_int(row['INT_СТЕПЕНЬ']) != 2: return False
        if col_pr:
            pr_val = str(row[col_pr]).strip().upper()
            if pr_val not in ['0', '0.0', '', 'NAN', 'NONE', '-']: return True
        if col_def_lim_p and pd.notna(row[col_def_lim_p]):
            try:
                spd_p = float(row[col_def_lim_p])
                if 0 < spd_p < 140: return True
            except ValueError: pass
        return False

    df_defects['IS_2_PR'] = df_defects.apply(check_is_2_pr, axis=1)
    df_defects['IS_2_REGULAR'] = (df_defects['INT_СТЕПЕНЬ'] == 2) & (~df_defects['IS_2_PR']) & (~df_defects['IS_SPECIAL_PARAM'])
    df_defects['IS_3'] = (df_defects['INT_СТЕПЕНЬ'] == 3) & (~df_defects['IS_SPECIAL_PARAM'])
    df_defects['IS_4'] = (df_defects['INT_СТЕПЕНЬ'] == 4) & (~df_defects['IS_SPECIAL_PARAM'])

    if col_defect:
        if col_is and inc_is:
            df_defects['IS_PROSADKA_IS'] = (
                df_defects['TMP_DEF_UPPER'].isin(['ПР.Л', 'ПР.П', 'ПР Л', 'ПР П']) & 
                (df_defects['INT_СТЕПЕНЬ'] > 1) & 
                (df_defects[col_is].apply(safe_int) == 1)
            )
        else:
            df_defects['IS_PROSADKA_IS'] = False
            
        if col_ampl:
            df_defects['IS_USH_CRITICAL'] = (
                df_defects['TMP_DEF_UPPER'].isin(['УШ', 'УШ.']) & 
                (df_defects[col_ampl].apply(safe_int) >= 1545)
            )
        else:
            df_defects['IS_USH_CRITICAL'] = False

        if inc_bridge_objects and col_ampl and (col_most or col_obk):
            is_bridge = df_defects[col_most].apply(safe_int) == 1 if col_most else False
            is_object = df_defects[col_obk].apply(safe_int) == 1 if col_obk else False
            df_defects['IS_BRIDGE_OBJECT_CRITICAL'] = (
                df_defects['TMP_DEF_UPPER'].isin(['ПР.Л', 'ПР.П', 'ПР Л', 'ПР П', 'П', 'П.']) &
                (df_defects[col_ampl].apply(safe_int) > 20) & (is_bridge | is_object)
            )
        else:
            df_defects['IS_BRIDGE_OBJECT_CRITICAL'] = False
    else:
        df_defects['IS_PROSADKA_IS'] = False
        df_defects['IS_USH_CRITICAL'] = False
        df_defects['IS_BRIDGE_OBJECT_CRITICAL'] = False

    df_valid_defects = df_defects[
        df_defects['INT_СТЕПЕНЬ'].isin([2, 3, 4]) | 
        df_defects['IS_PROSADKA_IS'] | 
        df_defects['IS_USH_CRITICAL'] |
        df_defects['IS_BRIDGE_OBJECT_CRITICAL'] |
        df_defects['IS_SPECIAL_PARAM']
    ].copy()

    def aggregate_km_defects(group):
        count_2 = group['IS_2_REGULAR'].sum()
        count_2_3 = group['IS_2_PR'].sum()
        count_3 = group['IS_3'].sum()
        count_4 = group['IS_4'].sum()
        
        dnprof_c = group['IS_DNPROF_VAL'].sum()
        pru_c = group['IS_PRU_VAL'].sum()
        anp_c = group['IS_ANP_VAL'].sum()
        zaz_c = group['IS_ZAZ_VAL'].sum()
        rshk_c = group['IS_RSHK_VAL'].sum()
        
        text_rows = group[
            (group['IS_3'] | group['IS_4'] | group['IS_2_PR'] | 
             group['IS_PROSADKA_IS'] | group['IS_USH_CRITICAL'] | group['IS_BRIDGE_OBJECT_CRITICAL']) & 
            (~group['IS_SPECIAL_PARAM'])
        ]
        
        if col_meter and col_defect:
            text_rows = text_rows.drop_duplicates(subset=[col_meter, col_defect])
        
        list_desc = []
        for _, row in text_rows.iterrows():
            m_val = str(safe_int(row[col_meter])) if col_meter else "0"
            def_type = str(row[col_defect]).strip() if col_defect else "ОТСТ"
            deg_str = "2к3ст" if row['IS_2_PR'] else f"{safe_int(row['INT_СТЕПЕНЬ'])}ст"
            ampl = str(safe_int(row[col_ampl])) if col_ampl else "0"
            length = str(safe_int(row[col_len])) if col_len else "0"
            def_score = str(safe_int(row[col_score_def])) if col_score_def else "0"
            
            rep_info = f" {row['repeat_info']}" if 'repeat_info' in row and pd.notna(row['repeat_info']) and str(row['repeat_info']).strip() != '' else ""
            
            tags = []
            if col_obk and pd.notna(row[col_obk]) and str(row[col_obk]).strip() not in ['0', '0.0', '', '-']: tags.append("обк")
            if col_most and pd.notna(row[col_most]) and str(row[col_most]).strip() not in ['0', '0.0', '', '-']: tags.append("м")
            if col_is and pd.notna(row[col_is]) and str(row[col_is]).strip() not in ['0', '0.0', '', '-']: tags.append("ис")
            
            tag_str = " " + " ".join(tags) if tags else ""
            desc = f"{m_val}-{def_type} {deg_str} {ampl}/{length}{tag_str.lower()} {def_score}б.{rep_info}"
            list_desc.append(desc)
            
        final_text = ", ".join(list_desc) if list_desc else ""
        
        counts_list = []
        if dnprof_c > 0: counts_list.append(f"Днпроф - {dnprof_c} шт.")
        if pru_c > 0: counts_list.append(f"ПрУ - {pru_c} шт.")
        if anp_c > 0: counts_list.append(f"Анп - {anp_c} шт.")
        if zaz_c > 0: counts_list.append(f"Заз - {zaz_c} шт.")
        if rshk_c > 0: counts_list.append(f"РШК - {rshk_c} шт.")
        
        if counts_list:
            counts_str = ", ".join(counts_list)
            if final_text:
                final_text += f", {counts_str}"
            else:
                final_text = counts_str
        
        return pd.Series({
            'КОЛ_ВО_2': count_2,
            'КОЛ_ВО_2_3': count_2_3,
            'КОЛ_ВО_3': count_3,
            'КОЛ_ВО_4': count_4,
            'ПЕРЕЧЕНЬ_ОТСТУПЛЕНИЙ': final_text
        })

    if not df_valid_defects.empty:
        df_aggregated = df_valid_defects.groupby(['MATCH_ПУТЬ', 'MATCH_КМ']).apply(aggregate_km_defects, include_groups=False).reset_index()
        result_df = pd.merge(df_assess_filtered, df_aggregated, on=['MATCH_ПУТЬ', 'MATCH_КМ'], how='left')
    else:
        result_df = df_assess_filtered.copy()
        result_df['КОЛ_ВО_2'] = 0
        result_df['КОЛ_ВО_2_3'] = 0
        result_df['КОЛ_ВО_3'] = 0
        result_df['КОЛ_ВО_4'] = 0
        result_df['ПЕРЕЧЕНЬ_ОТСТУПЛЕНИЙ'] = ""

    for col in ['КОЛ_ВО_2', 'КОЛ_ВО_2_3', 'КОЛ_ВО_3', 'КОЛ_ВО_4']:
        result_df[col] = result_df[col].fillna(0).astype(int)
        result_df[col] = result_df[col].apply(lambda x: "" if x == 0 else x)
        
    result_df['ПЕРЕЧЕНЬ_ОТСТУПЛЕНИЙ'] = result_df['ПЕРЕЧЕНЬ_ОТСТУПЛЕНИЙ'].fillna("")

    output_data = {
        'Направление': result_df[col_kodnapr],
        'ПД': result_df[col_pd_assess] if col_pd_assess else "",
        'Путь': result_df['MATCH_ПУТЬ'],
        'Км': result_df['MATCH_КМ'],
        'Оценка': result_df[col_rating],
        'Балл': result_df[col_score_assess],
        '2 ст': result_df['КОЛ_ВО_2'],
        '2к3ст': result_df['КОЛ_ВО_2_3'],
        '3 ст': result_df['КОЛ_ВО_3'],
        '4 ст': result_df['КОЛ_ВО_4'],
        'Огр. скорости': result_df['ОГРАНИЧЕНИЕ_СКОРОСТИ'],
        'Перечень отступлений': result_df['ПЕРЕЧЕНЬ_ОТСТУПЛЕНИЙ']
    }
    final_df = pd.DataFrame(output_data)

    for i in range(1, 11):
        final_df[f"График_{i}"] = ""

    def pd_sheet_sort_key(name):
        digits = ''.join(c for c in str(name) if c.isdigit())
        return int(digits) if digits else 999

    final_df['ПД'] = final_df['ПД'].astype(str).str.strip()
    unique_pds = [x for x in final_df['ПД'].unique() if x not in ['', 'nan', 'None']]
    unique_pds_sorted = sorted(unique_pds, key=pd_sheet_sort_key)

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        for pd_name in unique_pds_sorted:
            df_pd = final_df[final_df['ПД'] == pd_name].copy()
            df_pd.sort_values(by=['Направление', 'Путь', 'Км'], ascending=[True, True, True], inplace=True)
            
            sheet_title = f"ПД-{pd_name}" if not str(pd_name).startswith('ПД') else str(pd_name)
            df_pd.to_excel(writer, sheet_name=sheet_title, index=False, startrow=3)
            
            workbook = writer.book
            worksheet = workbook[sheet_title]
            
            worksheet.page_setup.orientation = worksheet.ORIENTATION_LANDSCAPE
            worksheet.page_setup.paperSize = worksheet.PAPERSIZE_A3
            
            align_header = Alignment(horizontal='center', vertical='center', wrap_text=True)
            align_center = Alignment(horizontal='center', vertical='center')
            align_left = Alignment(horizontal='left', vertical='center')
            
            font_title = Font(name='Arial', size=16, bold=True)
            font_header = Font(name='Arial', size=10, bold=False)  
            font_bold_cell = Font(name='Arial', size=11, bold=True)
            font_normal_cell = Font(name='Arial', size=11, bold=False)
            
            thin_side = Side(border_style="thin", color="000000")
            thick_side = Side(border_style="medium", color="000000")
            border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
            
            worksheet.merge_cells(start_row=1, start_column=1, end_row=2, end_column=worksheet.max_column)
            title_cell = worksheet.cell(row=1, column=1)
            title_cell.value = f"ПЛАН УСТРАНЕНИЯ ОТСТУПЛЕНИЙ {sheet_title.upper()}"
            title_cell.font = font_title
            title_cell.alignment = align_center
            
            worksheet.row_dimensions[4].height = 35
            
            for col_idx in range(1, worksheet.max_column + 1):
                cell = worksheet.cell(row=4, column=col_idx)
                cell.alignment = align_header
                cell.font = font_header
                cell.border = border_cell
                
                if col_idx > 12:
                    cell.value = ""
            
            for row_idx in range(5, worksheet.max_row + 1):
                worksheet.row_dimensions[row_idx].height = 24
                rating_value = str(worksheet.cell(row=row_idx, column=5).value).strip()
                is_rating_2 = (rating_value == '2' or rating_value == '2.0')
                
                for col_idx in range(1, worksheet.max_column + 1):
                    cell = worksheet.cell(row=row_idx, column=col_idx)
                    cell.border = border_cell
                    
                    if col_idx == 12:
                        cell.alignment = align_left
                    else:
                        cell.alignment = align_center
                        
                    cell.font = font_bold_cell if is_rating_2 else font_normal_cell

            for r in range(4, worksheet.max_row + 1):
                for c in range(1, worksheet.max_column + 1):
                    cell = worksheet.cell(row=r, column=c)
                    l = thick_side if c == 1 else cell.border.left
                    rt = thick_side if c == worksheet.max_column else cell.border.right
                    t = thick_side if r == 4 else cell.border.top
                    b = thick_side if r == worksheet.max_row else cell.border.bottom
                    cell.border = Border(left=l, right=rt, top=t, bottom=b)

            for col_idx in range(1, worksheet.max_column + 1):
                col_letter = get_column_letter(col_idx)
                
                if col_idx in [1, 2, 5, 6]:
                    worksheet.column_dimensions[col_letter].width = 13
                elif col_idx in [3, 4, 7, 8, 9, 10]:
                    worksheet.column_dimensions[col_letter].width = 9
                elif col_idx == 11:
                    worksheet.column_dimensions[col_letter].width = 14
                elif col_idx == 12:
                    worksheet.column_dimensions[col_letter].width = 75
                else:
                    worksheet.column_dimensions[col_letter].width = 7
                    
    processed_data = output.getvalue()
    return processed_data

# --- Веб-Интерфейс Streamlit ---
st.set_page_config(page_title="ЧП-22 Планирование", layout="wide")
st.title("🚂 ЧП-22 Планирование")
st.subheader("Формирование плана устранения отступлений с учетом повторов")

# --- БОКОВАЯ ПАНЕЛЬ: Управление Базой Данных Повторов ---
with st.sidebar:
    st.header("🗄️ База данных проходов")
    if os.path.exists(DB_PATH):
        try:
            conn = sqlite3.connect(DB_PATH)
            query = """
            SELECT 
                r.run_date AS "Дата проезда",
                r.direction_code AS "Код напр.",
                r.path_num AS "Путь",
                r.filename AS "Файл",
                COUNT(d.id) AS "Отступлений"
            FROM runs r
            LEFT JOIN defects d ON r.id = d.run_id
            GROUP BY r.id
            ORDER BY r.run_date DESC
            """
            runs_df = pd.read_sql_query(query, conn)
            conn.close()

            if not runs_df.empty:
                st.markdown("**Загруженные проходы в БД:**")
                st.dataframe(runs_df, use_container_width=True, hide_index=True)
            else:
                st.info("База данных пуста (проходы не загружены).")
        except Exception as db_read_err:
            st.error(f"Ошибка чтения БД: {db_read_err}")
            
        st.markdown("---")
        
        if "confirm_clear_db" not in st.session_state:
            st.session_state.confirm_clear_db = False

        if not st.session_state.confirm_clear_db:
            if st.button("🗑️ Очистить базу данных", type="secondary", use_container_width=True):
                st.session_state.confirm_clear_db = True
                st.rerun()
        else:
            st.warning("⚠️ Вы уверены? Вся история проходов и повторов будет удалена!")
            c_yes, c_no = st.columns(2)
            with c_yes:
                if st.button("Да, удалить", type="primary", use_container_width=True):
                    try:
                        conn = sqlite3.connect(DB_PATH)
                        cursor = conn.cursor()
                        cursor.execute("DELETE FROM defects;")
                        cursor.execute("DELETE FROM runs;")
                        conn.commit()
                        conn.close()
                        st.session_state.confirm_clear_db = False
                        st.toast("✅ База данных успешно очищена!")
                        st.rerun()
                    except Exception as clear_err:
                        st.error(f"Ошибка очистки: {clear_err}")
            with c_no:
                if st.button("Отмена", use_container_width=True):
                    st.session_state.confirm_clear_db = False
                    st.rerun()
    else:
        st.info("Файл БД еще не создан. Он появится при первой загрузке файла КВЛ-П.")

# --- ОСНОВНАЯ ОБЛАСТЬ ИНТЕРФЕЙСА ---
uploaded_file = st.file_uploader("Выберите исходный Excel-файл КВЛ-П", type=["xlsx", "xls"])

st.markdown("### 📅 Настройки прохода вагона и базы истории повторов:")
c_date, c_hist, c_tol = st.columns([1.2, 1.5, 1.5])

with c_date:
    run_date = st.date_input("Дата прохода вагона", value=datetime.today())
    run_date_str = run_date.strftime("%Y-%m-%d")

with c_hist:
    use_history = st.checkbox("Накапливать историю повторов в БД (SQLite)", value=True)
    if not HAS_DB_MODULE and use_history:
        st.info("💡 Модуль 'db_manager.py' не найден в корне проекта.")

with c_tol:
    # --- РЕГУЛЯТОР ВЕЛИЧИНЫ СОВПАДЕНИЯ МЕТРОВ ---
    tolerance_m = st.slider(
        "Регулировка совпадения повторов (± метров):",
        min_value=1,
        max_value=50,
        value=4,
        step=1,
        help="Задаёт допустимое смещение координаты отступления между проездами. Если новое отступление попадает в эту дистанцию от старого, оно помечается как повтор."
    )

# --- УПРАВЛЕНИЕ ГАЛОЧКАМИ (КНОПКА «ВЫБРАТЬ ВСЕ») ---
checkbox_keys = ["inc_bridge_objects", "inc_is", "inc_dnprof", "inc_pru", "inc_anp", "inc_zaz", "inc_rshk"]

for key in checkbox_keys:
    if key not in st.session_state:
        st.session_state[key] = False

st.markdown("### 🛠️ Настройки включаемых в анализ параметров путеизмерителя:")

c_btn, c_space = st.columns([1, 3])
with c_btn:
    all_selected = all(st.session_state[k] for k in checkbox_keys)
    btn_label = "❌ Снять все" if all_selected else "☑️ Выбрать все"
    if st.button(btn_label, use_container_width=True):
        new_state = not all_selected
        for k in checkbox_keys:
            st.session_state[k] = new_state
        st.rerun()

col1, col2 = st.columns(2)

with col1:
    inc_bridge_objects = st.checkbox(
        "Включить выборку просадок > 20 мм на МОСТАХ или в Обкатке (МОСТ=1 / ОБК=1)", 
        key="inc_bridge_objects"
    )
    inc_is = st.checkbox("Включить просадки на изолированных стыках (ИС)", key="inc_is")
    inc_dnprof = st.checkbox("Включить длинные профильные неровности (ДНПРОФ)", key="inc_dnprof")
    inc_pru = st.checkbox("Включить отклонения от уровня в кривых (ПРУ)", key="inc_pru")

with col2:
    inc_anp = st.checkbox("Включить непогашенное ускорение (АНП)", key="inc_anp")
    inc_zaz = st.checkbox("Включить стыковые зазоры (ЗАЗ)", key="inc_zaz")
    inc_rshk = st.checkbox("Включить разность ширины колеи (РШК)", key="inc_rshk")

if uploaded_file is not None:
    if st.button("Сформировать План-График ЧП-22", type="primary"):
        with st.spinner("⏳ Выполняется анализ и формирование форм для печати..."):
            try:
                excel_data = process_track_data(
                    uploaded_file, 
                    run_date_str=run_date_str,
                    use_history=use_history,
                    tolerance_m=tolerance_m,
                    inc_bridge_objects=inc_bridge_objects,
                    inc_is=inc_is,
                    inc_dnprof=inc_dnprof,
                    inc_pru=inc_pru,
                    inc_anp=inc_anp,
                    inc_zaz=inc_zaz,
                    inc_rshk=inc_rshk
                )
                
                current_time = datetime.now().strftime("%d-%m-%Y_%H-%M")
                file_title = f"CHP22_Plan_Grafik_{current_time}.xlsx"
                
                st.success("✅ План-График успешно сформирован!")
                
                st.download_button(
                    label="📥 Скачать готовый план",
                    data=excel_data,
                    file_name=file_title,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            except Exception as e:
                st.error(f"❌ Ошибка при обработке данных: {str(e)}")
