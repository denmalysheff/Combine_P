# -*- coding: utf-8 -*-
"""ЧП-22 Планирование — формирование плана по данным вагона КВЛ-П.

Основной файл приложения Streamlit. Для работы истории нужен db_manager.py.
Расчётная часть отделена от интерфейса: её можно проверять без запуска веб-сервера.
"""

import io
import os
import re
import sqlite3
import sys
import warnings
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Font, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins
from openpyxl.worksheet.properties import PageSetupProperties

# Модуль БД может лежать и рядом с файлом, и в корне проекта (если файл находится в pages).
SCRIPT_DIR = Path(__file__).resolve().parent
if not (SCRIPT_DIR / 'db_manager.py').is_file() and (SCRIPT_DIR.parent / 'db_manager.py').is_file():
    sys.path.insert(0, str(SCRIPT_DIR.parent))
try:
    import db_manager
    from db_manager import TrackDatabase
    HAS_DB_MODULE = True
    BASE_DIR = Path(db_manager.__file__).resolve().parent
except ImportError:
    HAS_DB_MODULE = False
    BASE_DIR = SCRIPT_DIR

# Единый путь для чтения, накопления истории и очистки. Можно указать существующую БД
# переменной окружения CHP22_DB_PATH, не меняя код.
DB_PATH = str(Path(os.environ.get('CHP22_DB_PATH', BASE_DIR / 'track_history.db')).expanduser().resolve())

TARGET_DIRECTIONS = {24701, 24602, 24603}
KEYS = ['MATCH_НАПР', 'MATCH_ПУТЬ', 'MATCH_КМ']
COUNT_COLS = ['2 ст', '2к3ст', '3 ст', '4 ст']
GRAPH_COUNT = 20

# Уточнённые границы для направления 24701, пути 1 и 2. Ключ состоит из трёх
# координат, чтобы не менять принадлежность одноимённых километров других путей.
FIXED_PD_BY_KEY = {
    (24701, '1', 68): 2,
    (24701, '1', 69): 3,
    (24701, '1', 175): 12,
    (24701, '1', 176): 13,
    (24701, '2', 168): 5,
}


class AssessmentDuplicateWarning(UserWarning):
    """Несколько исходных оценок одного километра в одном ПД."""


class AssessmentConflictError(ValueError):
    """Все неподтверждённые привязки километров к ПД за одну проверку."""

    def __init__(self, conflicts):
        self.conflicts = list(conflicts)
        super().__init__(f'Найдено конфликтных километров: {len(self.conflicts)}. '
                         'Необходимо уточнить привязку к ПД.')

# Только эти типы являются основными и участвуют в четырёх счётчиках.
MAIN_PARAMS = {'П', 'Р', 'ПР.Л', 'ПР.П', 'РСТ', 'УШ', 'ОШК', 'У', 'СУЖ', 'Р.НР'}
EXTRA_PARAMS = {'ЗАЗ.П', 'ЗАЗ.Л', 'ЗАЗ', 'ДНПРОФ', 'РШК', 'КРИВАЯ', 'ПРУ', 'АНП'}
# Часто встречающиеся варианты записи, отличающиеся лишь точками/пробелами.
PARAM_ALIASES = {'П.': 'П', 'ПР Л': 'ПР.Л', 'ПР П': 'ПР.П', 'УШ.': 'УШ'}


def normalize_column_name(col):
    """Нормализация заголовков и листов с учётом русской/английской раскладки."""
    if not isinstance(col, str):
        return col
    col = re.sub(r'[\s_]+', '', col.strip().upper())
    return col.translate(str.maketrans('KMPACOTBEHX', 'КМРАСОТВЕНХ'))


def find_column(df, target_name):
    """Ищет реальный заголовок, не подменяя недостающий столбец другим полем."""
    norm_target = normalize_column_name(target_name)
    matches = [col for col in df.columns if normalize_column_name(col) == norm_target]
    if len(matches) > 1:
        raise ValueError(f'Неоднозначный столбец {target_name}: {matches}')
    return matches[0] if matches else None


def find_sheet_smart(excel_file, target_name):
    """Поиск листа без зависимости от пробелов и регистра."""
    matches = [s for s in excel_file.sheet_names
               if normalize_column_name(s) == normalize_column_name(target_name)]
    if len(matches) > 1:
        raise ValueError(f'Найдено несколько листов {target_name}: {matches}')
    return matches[0] if matches else None


def get_col(df, sheet, *names, required=True):
    """Проверяет обязательные поля до начала расчёта, допускает известные псевдонимы."""
    for name in names:
        found = find_column(df, name)
        if found is not None:
            return found
    if required:
        raise ValueError(f'Лист «{sheet}»: отсутствует столбец {" / ".join(names)}.')
    return None


def is_missing(value):
    return pd.isna(value) or str(value).strip().upper() in {'', '-', 'NAN', 'NONE'}


def exact_int(value, field):
    """Проверяет целочисленную координату: 125.0 допустимо, 125.9 — ошибка.

    В КВЛ-П метр может превышать 1000 (например, 1072); не переносим его в
    следующий километр. Координата из файла сохраняется в исходной системе.
    """
    if is_missing(value) or isinstance(value, bool):
        raise ValueError(f'{field}: отсутствует целое число ({value!r}).')
    try:
        number = Decimal(str(value).strip().replace(',', '.'))
        if not number.is_finite() or number != number.to_integral_value():
            raise ValueError(f'{field}: ожидается целое число, получено {value!r}. Усечение запрещено.')
        return int(number)
    except InvalidOperation as exc:
        raise ValueError(f'{field}: неверное целое число {value!r}.') from exc


def normalize_path(value, field):
    """Номер пути — идентификатор. Не превращаем 2А в ноль и не смешиваем с 2."""
    try:
        result = exact_int(value, field)
        if result < 0:
            raise ValueError(f'{field}: отрицательный номер пути.')
        return str(result)
    except ValueError:
        val = str(value).strip().upper()
        if re.fullmatch(r'\d+[А-ЯЁA-Z]+', val):
            return val
        raise


def normalize_pd(value, field):
    """Убирает префикс ПД, сохраняя исходный номер подразделения."""
    val = re.sub(r'^ПД[\s-]*', '', str(value).strip().upper())
    result = exact_int(val, field)
    if result <= 0:
        raise ValueError(f'{field}: номер ПД должен быть положительным.')
    return result


def checked_series(series, function, label):
    """Указывает номер строки Excel при неверных координатах/числовых полях."""
    result = []
    for idx, value in series.items():
        result.append(function(value, f'{label}, строка Excel {idx + 2}'))
    return pd.Series(result, index=series.index, dtype='object')


def number_or_none(value):
    """Числовые атрибуты: пустое поле не смешиваем с нулём."""
    if is_missing(value):
        return None
    try:
        d = Decimal(str(value).strip().replace(',', '.'))
    except InvalidOperation as exc:
        raise ValueError(f'Некорректное числовое значение {value!r}.') from exc
    if not d.is_finite():
        raise ValueError(f'Некорректное числовое значение {value!r}.')
    return int(d) if d == d.to_integral_value() else float(d)


def display_number(value):
    """Формат без лишнего .0, с сохранением дробной части измерения."""
    n = number_or_none(value)
    return '-' if n is None else str(n).replace('.', ',')


def flag_on(value):
    """Флаг ИС/МОСТ/ОБК/СТРЕЛКА: 1 означает наличие признака."""
    return number_or_none(value) == 1


def canonical_type(value):
    if is_missing(value):
        raise ValueError('В листе «Отступления» есть запись без вида отступления.')
    name = str(value).strip().upper()
    return PARAM_ALIASES.get(name, name)


def normalize_keys(df, direction_col, path_col, km_col, sheet):
    """Фильтруем направления, нормализуем все три ключа только для нужных путей."""
    df = df.copy()
    df[KEYS[0]] = checked_series(df[direction_col], exact_int, f'{sheet}: код направления')
    df = df[df[KEYS[0]].isin(TARGET_DIRECTIONS)].copy()
    df[KEYS[1]] = checked_series(df[path_col], normalize_path, f'{sheet}: путь')
    df[KEYS[2]] = checked_series(df[km_col], exact_int, f'{sheet}: км')
    if (df[KEYS[2]] < 0).any():
        raise ValueError(f'{sheet}: отрицательный номер километра.')
    return df


def prepare_assessment(raw, cols):
    """Сохраняет каждую исходную оценку (балл, оценку и ограничение) отдельно."""
    a = normalize_keys(raw, cols['direction'], cols['path'], cols['km'], 'ОценкаКМ')
    if a.empty:
        raise ValueError('В «ОценкаКМ» нет записей направлений 24701, 24602, 24603.')
    # Исходный ПД сохраняем отдельно: если после корректировки получилось
    # несколько оценок в одном ПД, предпочтём строку, уже относившуюся к нему.
    a['PD_ORIGINAL'] = checked_series(a[cols['pd']], normalize_pd, 'ОценкаКМ: ПД')
    a['PD_REPORT'] = a['PD_ORIGINAL'].copy()

    # Ранее согласованные точечные исправления для ошибочных исходных ПД.
    a.loc[(a[KEYS[2]] == 176) & (a.PD_REPORT == 12), 'PD_REPORT'] = 13
    a.loc[(a[KEYS[2]] == 68) & (a.PD_REPORT == 3), 'PD_REPORT'] = 2

    # Согласованные правила для целых километров направления 24701, пути 1
    # (68/69 и 175/176), пути 2 (168) имеют приоритет. Исправляем все оценки этих километров,
    # даже если исходный ПД указан неверно; баллы и оценки не меняем.
    for (direction, path, km), target_pd in FIXED_PD_BY_KEY.items():
        mask = ((a[KEYS[0]] == direction) & (a[KEYS[1]] == path) & (a[KEYS[2]] == km))
        a.loc[mask, 'PD_REPORT'] = target_pd

    # Внутренний уникальный идентификатор строки нужен, поскольку тройка ключей
    # может встречаться дважды при разделе километра между ПД.
    a['ASSESS_ROW'] = a.index
    return a


def assign_assessment_rows(assessment, defects):
    """Привязывает каждое отступление ровно к одной строке оценки.

    Несколько записей оценки одного километра в одном ПД не означают, что
    отступления нужно считать несколько раз. Сохраняем исходные оценки и баллы,
    но назначаем одну строку для всех отступлений этого ПД на данном километре.
    Если ПД различаются, применяем только согласованные правила распределения.
    """
    index = {}
    duplicate_groups = []
    conflicts = []
    for key, group in assessment.groupby(KEYS, sort=False):
        pds = set(group.PD_REPORT)
        # Разрешаем однозначный ПД, в т.ч. две оценки после корректировки 68/69 км.
        # Для разных ПД разрешены только известные конфликтные километры.
        if len(pds) > 1:
            if key == (24602, '2', 2229) and pds == {10, 11}:
                pass
            elif key == (24603, '1', 2350) and pds == {13, 14}:
                pass
            else:
                # Не останавливаемся на первой ошибке. Собираем все группы
                # за один проход по листу; строки указываем в нумерации Excel.
                pd_rows = []
                for pd_num, sub in group.groupby('PD_REPORT', sort=True):
                    excel_rows = ', '.join(str(int(r) + 2) for r in sub.ASSESS_ROW)
                    pd_rows.append(f'ПД {pd_num}: строки {excel_rows}')
                conflicts.append({
                    'Направление': key[0],
                    'Путь': key[1],
                    'Км': key[2],
                    'ПД в исходных оценках': ', '.join(str(p) for p in sorted(pds)),
                    'Строки листа ОценкаКМ': '; '.join(pd_rows),
                })
                continue

        # На один ПД сохраняется ровно один идентификатор строки для счётчиков.
        # Приоритет: строка, изначально относившаяся к правильному ПД. Если таких
        # несколько или все строки исправлены, берём первую по порядку в Excel.
        # Остальные записи оценки (оценка, балл, скорости) не удаляются.
        by_pd = {}
        for pd_num, same_pd in group.groupby('PD_REPORT', sort=False):
            original = same_pd[same_pd.PD_ORIGINAL == pd_num]
            candidates = original if not original.empty else same_pd
            row_id = candidates.iloc[0].ASSESS_ROW
            by_pd[pd_num] = row_id
            if len(same_pd) > 1:
                excel_rows = ', '.join(str(int(n) + 2) for n in same_pd.ASSESS_ROW)
                duplicate_groups.append(
                    f'напр. {key[0]}, путь {key[1]}, км {key[2]}, ПД {pd_num}: '
                    f'строки {excel_rows}; отступления только в строке {int(row_id) + 2}'
                )
        index[key] = by_pd

    # При наличии хотя бы одной неоднозначной привязки не формируем неполный
    # план и не записываем данные в SQLite. Интерфейс покажет сразу весь список.
    if conflicts:
        conflicts.sort(key=lambda c: (c['Направление'], c['Путь'], c['Км']))
        raise AssessmentConflictError(conflicts)

    assigned = []
    pd_values = []
    for direction, path, km, meter in defects[KEYS + ['METER']].itertuples(index=False, name=None):
        key = (direction, path, km)
        by_pd = index.get(key, {})
        if not by_pd:
            raise ValueError(f'Нет строки оценки КМ для отступления {key}, метр {meter}.')

        # Для известных конфликтов ПД определяется правилом, а не порядком строк.
        if key in FIXED_PD_BY_KEY:
            target_pd = FIXED_PD_BY_KEY[key]
        elif key == (24602, '2', 2229):
            target_pd = 10
        elif key == (24603, '1', 2350):
            if meter < 1:
                raise ValueError(f'На км 2350 метраж {meter} вне согласованных границ ПД.')
            target_pd = 13 if meter <= 500 else 14
        else:
            # Неизвестные группы с несколькими разными ПД уже отклонены выше.
            target_pd = next(iter(by_pd))
        if target_pd not in by_pd:
            raise ValueError(f'Для {key}, метр {meter}, отсутствует строка оценки ПД {target_pd}.')
        assigned.append(by_pd[target_pd])
        pd_values.append(target_pd)

    if duplicate_groups:
        warnings.warn(
            'Несколько оценок одного километра в одном ПД. Исходные оценки сохранены, '
            'список и счётчики отступлений назначены только одной строке: '
            + '; '.join(duplicate_groups),
            AssessmentDuplicateWarning, stacklevel=2,
        )
    result = defects.copy()
    result['ASSESS_ROW'] = assigned
    result['PD_REPORT'] = pd_values
    return result


def prepare_defects(raw, cols, assessment):
    """Подготавливает измерения и сохраняет все записи выбранных направлений до фильтрации."""
    d = normalize_keys(raw, cols['direction'], cols['path'], cols['km'], 'Отступления')
    d['METER'] = checked_series(d[cols['meter']], exact_int, 'Отступления: метр')
    if (d.METER < 0).any():
        raise ValueError('Отступления: отрицательный метраж.')
    d['TYPE'] = d[cols['type']].apply(canonical_type)
    d['DEGREE'] = checked_series(d[cols['degree']], exact_int, 'Отступления: степень')
    for field in ('ampl', 'length', 'score'):
        d[field.upper()] = d[cols[field]].apply(number_or_none)
    # Как и раньше, стрелочные отступления не входят в этот план.
    if cols['switch']:
        d = d.loc[~d[cols['switch']].apply(lambda x: (number_or_none(x) or 0) != 0).astype(bool)].copy()
    unknown = sorted(set(d.TYPE) - MAIN_PARAMS - EXTRA_PARAMS)
    if unknown:
        raise ValueError(f'Неизвестные виды отступлений: {", ".join(unknown)}. Уточните их классификацию.')
    d = assign_assessment_rows(assessment, d)
    d['repeat_info'] = ''
    return d


def select_parameters(defects, options):
    """Галочки влияют на вывод дополнительных типов, но не на основные счётчики.

    Кривая остаётся видимой без отдельного чекбокса, как в исходной версии.
    ОШК — основной параметр, не является РШК.
    """
    enabled = set(MAIN_PARAMS) | {'КРИВАЯ'}
    for option, types in {
        'inc_dnprof': {'ДНПРОФ'}, 'inc_pru': {'ПРУ'}, 'inc_anp': {'АНП'},
        'inc_zaz': {'ЗАЗ.П', 'ЗАЗ.Л', 'ЗАЗ'}, 'inc_rshk': {'РШК'},
    }.items():
        if options[option]:
            enabled.update(types)
    return defects[defects.TYPE.isin(enabled)].copy()


def classify_defects(d, cols, options):
    """Сохраняет прежние условия степени 2к3ст, ИС, мостов и уширения.

    Дополнительные параметры никогда не увеличивают G:J, в том числе Кривая.
    """
    d = d.copy()
    # При пустом листе сохраняем структуру и корректный тип масок.
    if d.empty:
        for col in ('IS_2_PR', 'IS_2_REGULAR', 'IS_3', 'IS_4', 'IS_PROSADKA_IS', 'IS_USH_CRITICAL', 'IS_BRIDGE_OBJECT_CRITICAL'):
            d[col] = pd.Series(False, index=d.index, dtype=bool)
        return d
    main = d.TYPE.isin(MAIN_PARAMS)
    pr = d[cols['pr']].apply(lambda x: str(x).strip().upper() not in {'0', '0.0', '0,0', '', 'NAN', 'NONE', '-'}) if cols['pr'] else pd.Series(False, index=d.index)
    speed = d[cols['speed']].apply(lambda x: (n := number_or_none(x)) is not None and 0 < n < 140) if cols['speed'] else pd.Series(False, index=d.index)
    d['IS_2_PR'] = main & (d.DEGREE == 2) & (pr | speed)
    d['IS_2_REGULAR'] = main & (d.DEGREE == 2) & ~d.IS_2_PR
    d['IS_3'] = main & (d.DEGREE == 3)
    d['IS_4'] = main & (d.DEGREE == 4)
    def flags(field):
        return d[cols[field]].apply(flag_on) if cols[field] else pd.Series(False, index=d.index)
    d['IS_PROSADKA_IS'] = options['inc_is'] & d.TYPE.isin({'ПР.Л', 'ПР.П'}) & (d.DEGREE > 1) & flags('is')
    d['IS_USH_CRITICAL'] = (d.TYPE == 'УШ') & d.AMPL.apply(lambda x: pd.notna(x) and x >= 1545)
    d['IS_BRIDGE_OBJECT_CRITICAL'] = (options['inc_bridge_objects'] & d.TYPE.isin({'ПР.Л', 'ПР.П', 'П'})
                                      & d.AMPL.apply(lambda x: pd.notna(x) and x > 20)
                                      & (flags('bridge') | flags('obk')))
    return d


def aggregate_defects(d, cols):
    """Собирает счётчики и текст L по уникальной строке оценки.

    По договорённости количество — число строк исходных отступлений нужной
    степени. Старое правило удаления дублей только в тексте используется для
    совпадающих видимых описаний, а не для счётчиков.
    """
    results = []
    for row_id, group in d.groupby('ASSESS_ROW', sort=False):
        counts = [int(group[c].sum()) for c in ('IS_2_REGULAR', 'IS_2_PR', 'IS_3', 'IS_4')]
        detailed = group[group.IS_2_PR | group.IS_3 | group.IS_4 | group.IS_PROSADKA_IS |
                         group.IS_USH_CRITICAL | group.IS_BRIDGE_OBJECT_CRITICAL |
                         group.TYPE.isin({'ЗАЗ.П', 'ЗАЗ.Л', 'ЗАЗ', 'КРИВАЯ'})]
        descriptions = []
        seen = set()
        for _, row in detailed.iterrows():
            meter = row.METER
            typ = str(row[cols['type']]).strip()
            repeat = str(row.repeat_info).strip() if pd.notna(row.repeat_info) else ''
            if row.TYPE in {'ЗАЗ.П', 'ЗАЗ.Л', 'ЗАЗ'}:
                # Зазоры отображаются отдельно в миллиметрах, без степени и баллов.
                desc = f'{meter}-{typ} {display_number(row.AMPL)} мм'
            else:
                degree = '2к3ст' if row.IS_2_PR else f'{row.DEGREE}ст'
                tags = [label for field, label in [('obk', 'обк'), ('bridge', 'м'), ('is', 'ис')]
                        if cols[field] and flag_on(row[cols[field]])]
                tag_str = ' ' + ' '.join(tags) if tags else ''
                # Для строки «Кривая» в старом отчёте отсутствие амплитуды
                # обозначалось 0/0; сохраняем именно этот согласованный формат.
                def measurement(value):
                    return '0' if row.TYPE == 'КРИВАЯ' and is_missing(value) else display_number(value)

                desc = (f'{meter}-{typ} {degree} {measurement(row.AMPL)}/{measurement(row.LENGTH)}'
                        f'{tag_str} {measurement(row.SCORE)}б.')
            if repeat:
                desc += f' {repeat}'
            # Не скрываем различные измерения одного вида на одном метре.
            if desc not in seen:
                descriptions.append(desc)
                seen.add(desc)

        # Дополнительные параметры сохраняют старый формат отдельных количеств.
        # Лишнего счётчика ЗАЗ нет: каждый зазор уже выведен своим текстом.
        for typ, label in [('ДНПРОФ', 'Днпроф'), ('ПРУ', 'ПрУ'), ('АНП', 'Анп'), ('РШК', 'РШК')]:
            n = int((group.TYPE == typ).sum())
            if n:
                descriptions.append(f'{label} - {n} шт.')
        results.append([row_id, *counts, ', '.join(descriptions)])
    return pd.DataFrame(results, columns=['ASSESS_ROW', *COUNT_COLS, 'Перечень отступлений'])


def get_speed(row, cols):
    """Скорости из «ОценкаКМ» оставляем исходными: не перерассчитываем их по ПД."""
    values = [display_number(row[c]) if c else '-' for c in (cols['speed_p'], cols['speed_g'])]
    return '' if values == ['-', '-'] else '/'.join(values)


def add_history(defects, assessment, run_date_str, filename, tolerance_m):
    """История группируется только по настоящему коду направления и пути.

    Записываем все нестрелочные отступления выбранных направлений, независимо от
    текущего состояния галочек. Поэтому повторное формирование плана с другими
    галочками не стирает дополнительные параметры из исторического прохода.
    """
    if not HAS_DB_MODULE:
        raise RuntimeError('Для истории повторов требуется db_manager.py. Установите модуль или отключите историю.')
    db = TrackDatabase(db_path=DB_PATH)
    d = defects.copy()
    for dest, source in [('km', KEYS[2]), ('meter', 'METER'), ('defect_type', 'TYPE'), ('degree', 'DEGREE'),
                         ('amplitude', 'AMPL'), ('length', 'LENGTH'), ('pd', 'PD_REPORT')]:
        d[dest] = d[source]
    chunks = []
    # Даже проход без отступлений нужно зарегистрировать, чтобы история не перескакивала
    # через такой проход при поиске предыдущей даты.
    for direction, path in assessment[KEYS[:2]].drop_duplicates().itertuples(index=False, name=None):
        group = d[(d[KEYS[0]] == direction) & (d[KEYS[1]] == path)]
        chunks.append(db.process_and_save_run(group, run_date=run_date_str,
                                              direction_code=str(direction), path_num=str(path),
                                              filename=filename, tolerance_m=tolerance_m))
    return pd.concat(chunks).sort_index() if chunks else d


def build_plan_dataframe(uploaded_file, run_date_str='2026-01-01', use_history=True, tolerance_m=10,
                         inc_bridge_objects=False, inc_is=False, inc_dnprof=False, inc_pru=False,
                         inc_anp=False, inc_zaz=False, inc_rshk=False):
    """Читает Excel и возвращает итоговую таблицу до форматирования. Удобно для тестов."""
    options = dict(inc_bridge_objects=inc_bridge_objects, inc_is=inc_is, inc_dnprof=inc_dnprof,
                   inc_pru=inc_pru, inc_anp=inc_anp, inc_zaz=inc_zaz, inc_rshk=inc_rshk)
    with pd.ExcelFile(uploaded_file) as xl:
        assessment_sheet = find_sheet_smart(xl, 'ОценкаКМ')
        defects_sheet = find_sheet_smart(xl, 'Отступления')
        if not assessment_sheet or not defects_sheet:
            raise ValueError('В книге необходимы листы «ОценкаКМ» и «Отступления».')
        raw_a = xl.parse(assessment_sheet)
        raw_d = xl.parse(defects_sheet)

    # Имена направления в двух таблицах отличаются: КОДНАПР / КОДНАПРВ.
    # Номер пути ни при каких обстоятельствах не заменяет код направления.
    a = lambda *names, **kw: get_col(raw_a, assessment_sheet, *names, **kw)
    d = lambda *names, **kw: get_col(raw_d, defects_sheet, *names, **kw)
    ac = dict(direction=a('КОДНАПР', 'КОДНАПРВ'), path=a('ПУТЬ'), km=a('КМ'), pd=a('ПД'),
              rating=a('ОЦЕНКА'), score=a('БАЛЛ'), speed_p=a('СК_ОГР_ПАСС', required=False),
              speed_g=a('СК_ОГР_ГРУЗ', required=False))
    dc = dict(direction=d('КОДНАПРВ', 'КОДНАПР'), path=d('ПУТЬ'), km=d('КМ', 'КМ М'),
              meter=d('М', 'МЕТР'), type=d('ОТСТУПЛЕНИЕ'), degree=d('СТЕПЕНЬ'),
              ampl=d('АМПЛИТУДА'), length=d('ДЛИНА'), score=d('БАЛЛ'),
              switch=d('СТРЕЛКА'), pr=d('PR_PREDUPR', required=False),
              speed=d('СК_ОГР_ПАСС', 'ДОП_ПАСС', required=False),
              obk=d('ОБК', required=False), bridge=d('МОСТ', required=False))
    dc['is'] = d('ИС', required=False)
    if dc['pr'] is None and dc['speed'] is None:
        raise ValueError('Нужны PR_PREDUPR или СК_ОГР_ПАСС для определения 2к3ст.')
    if inc_is and not dc['is']:
        raise ValueError('Для выборки ИС нужен столбец ИС.')
    if inc_bridge_objects and (not dc['obk'] or not dc['bridge']):
        raise ValueError('Для выборки мостов/обкатки нужны МОСТ и ОБК.')
    assessment = prepare_assessment(raw_a, ac)
    defects = prepare_defects(raw_d, dc, assessment)

    # Проверяем правила классификации до первой записи в SQLite.
    selected = classify_defects(select_parameters(defects, options), dc, options)

    if use_history:
        if isinstance(uploaded_file, (str, os.PathLike)):
            filename = Path(uploaded_file).name
        else:
            filename = getattr(uploaded_file, 'name', 'KVL_File.xlsx')
        defects = add_history(defects, assessment, run_date_str, filename, tolerance_m)
        selected['repeat_info'] = defects['repeat_info'].reindex(selected.index)

    aggregated = aggregate_defects(selected, dc)
    # Отступления уже распределены по уникальным строкам оценки с использованием
    # всех трёх координатных ключей. validate не разрешает незаметное размножение.
    result = assessment.merge(aggregated, on='ASSESS_ROW', how='left', validate='one_to_one')
    out = pd.DataFrame({
        'Направление': result[KEYS[0]], 'ПД': result.PD_REPORT.astype(str),
        'Путь': result[KEYS[1]].map(lambda x: int(x) if x.isdigit() else x), 'Км': result[KEYS[2]],
        'Оценка': result[ac['rating']], 'Балл': result[ac['score']],
    })
    for col in COUNT_COLS:
        out[col] = result[col].map(lambda n: int(n) if pd.notna(n) and n else '')
    out['Огр. скорости'] = result.apply(get_speed, axis=1, cols=ac)
    out['Перечень отступлений'] = result['Перечень отступлений'].fillna('')
    for i in range(1, GRAPH_COUNT + 1):
        out[f'График_{i}'] = ''
    return out


def text_width(text):
    """Приближённая ширина текста Arial в единицах ширины цифры Excel.

    Консервативная оценка помогает подобрать высоту без COM/установленного Excel.
    """
    return sum(0.55 if c in ' .,;:!|iIl' else 1.45 if c in 'ШЩМЖЮФЫW@' else 1.10 for c in str(text))


def wrapped_line_count(text, width):
    """Оценивает перенос по словам с запасом на поля и жирный текст."""
    limit = max(1, width - 4) * 0.90
    count = 0
    for paragraph in str(text).split('\n'):
        current = 0.0
        count += 1
        for word in paragraph.split():
            length = text_width(word)
            if current and current + 0.55 + length > limit:
                count += 1
                current = 0.0
            while length > limit:
                count += 1
                length -= limit
            current = length if not current else current + 0.55 + length
    return max(1, count)


def format_worksheet(ws, title):
    """Оформление плана по прежнему образцу: сетка, жирная оценка 2, печать А3."""
    last_col = 12 + GRAPH_COUNT
    last_row = ws.max_row
    # Ширина L адаптируется к самому длинному списку на листе; верхний предел
    # оставляет место для всех 20 граф в одной печатной ширине А3.
    max_text_width = max((text_width(ws.cell(r, 12).value or '') for r in range(5, last_row + 1)), default=0)
    l_width = min(75, max(43, round(max_text_width + 5)))
    widths = [13, 7, 7, 8, 8, 8, 7, 8, 7, 7, 12, l_width] + [3.3] * GRAPH_COUNT
    for col_idx, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = 'E5'
    ws.merge_cells(start_row=1, start_column=1, end_row=2, end_column=last_col)
    ws['A1'] = f'ПЛАН УСТРАНЕНИЯ ОТСТУПЛЕНИЙ {title.upper()}'
    ws['A1'].font = Font(name='Arial', size=16, bold=True)
    center = Alignment(horizontal='center', vertical='center')
    ws['A1'].alignment = center
    ws.row_dimensions[4].height = 35
    header = Font(name='Arial', size=10)
    normal = Font(name='Arial', size=11)
    bold = Font(name='Arial', size=11, bold=True)
    thin = Side(style='thin', color='000000')
    thick = Side(style='medium', color='000000')
    for r in range(4, last_row + 1):
        if r > 4:
            text = ws.cell(r, 12).value or ''
            lines = wrapped_line_count(text, l_width)
            height = max(24, 16 * lines + 8)
            if height > 409:
                raise ValueError(f'{title}, строка {r}: перечень слишком длинный для одной строки Excel.')
            ws.row_dimensions[r].height = height
        rating_2 = r > 4 and str(ws.cell(r, 5).value).strip() in {'2', '2.0'}
        for c in range(1, last_col + 1):
            cell = ws.cell(r, c)
            cell.font = header if r == 4 else (bold if rating_2 else normal)
            cell.alignment = Alignment(horizontal='center' if c != 12 or r == 4 else 'left',
                                       vertical='center', wrap_text=(r == 4 or c == 12))
            cell.border = Border(left=thick if c == 1 else thin, right=thick if c == last_col else thin,
                                 top=thick if r == 4 else thin, bottom=thick if r == last_row else thin)
            if r == 4 and c > 12:
                cell.value = None  # Графы M–AF заполняются при планировании работ.
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True, autoPageBreaks=False)
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.page_setup.fitToWidth = 1  # Не разрываем график по горизонтали.
    ws.page_setup.fitToHeight = 0  # Несколько страниц по высоте, без чрезмерного сжатия.
    ws.page_margins = PageMargins(left=.25, right=.25, top=.25, bottom=.25, header=.1, footer=.1)
    ws.print_area = f'A1:AF{last_row}'
    ws.print_title_rows = '1:4'
    ws.print_options.horizontalCentered = True


def process_track_data(uploaded_file, run_date_str='2026-01-01', use_history=True, tolerance_m=10,
                       inc_bridge_objects=False, inc_is=False, inc_dnprof=False, inc_pru=False,
                       inc_anp=False, inc_zaz=False, inc_rshk=False):
    """Совместимый интерфейс: возвращает готовую Excel-книгу в виде байтов."""
    final_df = build_plan_dataframe(uploaded_file, run_date_str, use_history, tolerance_m,
                                    inc_bridge_objects, inc_is, inc_dnprof, inc_pru,
                                    inc_anp, inc_zaz, inc_rshk)
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        for pd_name in sorted(final_df['ПД'].unique(), key=int):
            df_pd = final_df[final_df['ПД'] == pd_name].copy()
            # Числовые пути сортируем как числа, буквенные — как идентификаторы.
            df_pd.sort_values(['Направление', 'Путь', 'Км'], inplace=True,
                              key=lambda s: s.map(lambda v: f'{int(v):010d}' if str(v).isdigit() else str(v)) if s.name == 'Путь' else s)
            title = f'ПД-{pd_name}'
            df_pd.to_excel(writer, sheet_name=title, index=False, startrow=3)
            format_worksheet(writer.sheets[title], title)
    return output.getvalue()


def main():
    """Веб-интерфейс. Отдельный запуск позволяет тестировать расчёты без Streamlit."""
    import streamlit as st

    # --- Веб-Интерфейс Streamlit ---
    st.set_page_config(page_title="ЧП-22 Планирование", layout="wide")
    st.title("🚂 ЧП-22 Планирование")
    st.subheader("Формирование плана устранения отступлений с учетом повторов")

    # --- БОКОВАЯ ПАНЕЛЬ: Управление Базой Данных Повторов ---
    with st.sidebar:
        st.header("🗄️ База данных проходов")
        st.caption(f"Файл БД: {DB_PATH}")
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
            st.error("Модуль db_manager.py не найден. Установите его рядом с программой или в корне проекта.")

    with c_tol:
        # --- РЕГУЛЯТОР ВЕЛИЧИНЫ СОВПАДЕНИЯ МЕТРОВ ---
        tolerance_m = st.slider(
            "Регулировка совпадения повторов (± метров):",
            min_value=1,
            max_value=50,
            value=4,
            step=1,
            help="Сравниваются только однотипные отступления одного направления, пути и километра в пределах указанного метража."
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
        inc_zaz = st.checkbox("Включить стыковые зазоры (Заз.п / Заз.л)", key="inc_zaz")
        inc_rshk = st.checkbox("Включить разность ширины колеи (РШК)", key="inc_rshk")

    if uploaded_file is not None:
        if st.button("Сформировать План-График ЧП-22", type="primary"):
            with st.spinner("⏳ Выполняется анализ и формирование форм для печати..."):
                try:
                    with warnings.catch_warnings(record=True) as caught:
                        warnings.simplefilter('always', AssessmentDuplicateWarning)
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
                    for notice in caught:
                        if issubclass(notice.category, AssessmentDuplicateWarning):
                            st.warning(str(notice.message))
                
                    current_time = datetime.now().strftime("%d-%m-%Y_%H-%M")
                    file_title = f"CHP22_Plan_Grafik_{current_time}.xlsx"
                
                    st.success("✅ План-График успешно сформирован!")
                
                    st.download_button(
                        label="📥 Скачать готовый план",
                        data=excel_data,
                        file_name=file_title,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )
                except AssessmentConflictError as e:
                    st.error(str(e))
                    # Один список вместо последовательного показа первой ошибки.
                    st.dataframe(pd.DataFrame(e.conflicts), use_container_width=True, hide_index=True)
                    # Вывод в копируемом виде: удобно отправить список для согласования.
                    conflict_lines = [
                        f"{item['Направление']} / путь {item['Путь']} / км {item['Км']} / ПД {item['ПД в исходных оценках']}"
                        for item in e.conflicts
                    ]
                    st.code("\n".join(conflict_lines), language="text")
                    st.info("План не сформирован. Уточните весь список, чтобы исключить потерю или двойной учёт отступлений.")
                except Exception as e:
                    st.error(f"❌ Ошибка при обработке данных: {str(e)}")


if __name__ == "__main__":
    main()
