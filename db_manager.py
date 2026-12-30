# -*- coding: utf-8 -*-
"""SQLite: накопление проходов КВЛ-П и поиск повторов по точным координатам."""

from bisect import bisect_left
from collections import defaultdict
from contextlib import closing
from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path
import sqlite3

import pandas as pd


class TrackDatabase:
    """Совместимый с прежним проектом модуль. Существующую схему не удаляет."""

    def __init__(self, db_path=None):
        # По умолчанию БД находится рядом с этим модулем, независимо от текущей
        # рабочей папки Streamlit. Главный файл может передать явный путь.
        default_path = Path(__file__).resolve().parent / 'track_history.db'
        self.db_path = str(Path(db_path or default_path).expanduser().resolve())
        self._init_db()

    def _get_connection(self):
        conn = sqlite3.connect(self.db_path, timeout=30)
        conn.execute('PRAGMA foreign_keys = ON')
        return conn

    def _init_db(self):
        """Создаёт таблицы впервые и добавляет индекс для поиска метража.

        Поля старой БД сохраняются, включая abs_m для совместимости. При поиске
        повторов abs_m больше не используется как единственный ключ координаты.
        """
        with closing(self._get_connection()) as conn, conn:
            conn.execute('''
                CREATE TABLE IF NOT EXISTS runs (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    run_date TEXT NOT NULL,
                    direction_code TEXT NOT NULL,
                    path_num TEXT NOT NULL,
                    filename TEXT,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    UNIQUE(run_date, direction_code, path_num)
                )
            ''')
            conn.execute('''
                CREATE TABLE IF NOT EXISTS defects (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    run_id INTEGER NOT NULL,
                    pd TEXT,
                    km INTEGER NOT NULL,
                    meter INTEGER NOT NULL,
                    abs_m INTEGER NOT NULL,
                    defect_type TEXT NOT NULL,
                    degree INTEGER,
                    amplitude REAL,
                    length REAL,
                    repeat_count INTEGER DEFAULT 1,
                    FOREIGN KEY (run_id) REFERENCES runs (id) ON DELETE CASCADE
                )
            ''')
            conn.execute('CREATE INDEX IF NOT EXISTS idx_abs_m ON defects(abs_m)')
            conn.execute('CREATE INDEX IF NOT EXISTS idx_run_search ON defects(run_id, defect_type)')
            conn.execute('CREATE INDEX IF NOT EXISTS idx_run_km_meter ON defects(run_id, km, defect_type, meter)')

    @staticmethod
    def _exact_int(value, label):
        """Не допускает молчаливого усечения метража даже при вызове модуля отдельно."""
        try:
            n = Decimal(str(value).strip().replace(',', '.'))
        except InvalidOperation as exc:
            raise ValueError(f'{label}: ожидается целое число, получено {value!r}.') from exc
        if not n.is_finite() or n != n.to_integral_value():
            raise ValueError(f'{label}: ожидается целое число, получено {value!r}.')
        return int(n)

    @classmethod
    def _run_key(cls, run_date, direction_code, path_num):
        # Даты хранятся в ISO, благодаря чему строковая сортировка в SQLite верна.
        try:
            run_date = date.fromisoformat(str(run_date)).isoformat()
        except ValueError as exc:
            raise ValueError('Дата прохода должна быть в формате ГГГГ-ММ-ДД.') from exc
        direction = cls._exact_int(direction_code, 'Код направления')
        if direction <= 0:
            raise ValueError('Код направления должен быть положительным.')
        path = str(path_num).strip().upper()
        if not path or path in {'NAN', 'NONE', '-'}:
            raise ValueError('Номер пути не задан.')
        # Числовые ключи пути 1 и 1.0 считаются одним идентификатором.
        try:
            path = str(cls._exact_int(path, 'Путь'))
        except ValueError:
            import re
            if not re.fullmatch(r'\d+[А-ЯЁA-Z]+', path):
                raise
        return run_date, str(direction), path

    @staticmethod
    def _register(conn, run_date, direction_code, path_num, filename):
        """Создаёт запись прохода; при повторной загрузке обновляет только имя файла."""
        conn.execute('''
            INSERT INTO runs(run_date, direction_code, path_num, filename)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(run_date, direction_code, path_num) DO UPDATE SET filename=excluded.filename
        ''', (run_date, direction_code, path_num, filename))
        return conn.execute('''SELECT id FROM runs WHERE run_date=? AND direction_code=? AND path_num=?''',
                            (run_date, direction_code, path_num)).fetchone()[0]

    def register_run(self, run_date, direction_code, path_num, filename=''):
        """Публичный метод из исходного модуля сохранён для совместимости."""
        key = self._run_key(run_date, direction_code, path_num)
        with closing(self._get_connection()) as conn, conn:
            return self._register(conn, *key, filename)

    @staticmethod
    def _value_or_none(value):
        return None if pd.isna(value) else value

    def process_and_save_run(self, df_current, run_date, direction_code, path_num,
                             filename='', tolerance_m=10):
        """Ищет повтор предыдущего проезда и атомарно заменяет записи текущего.

        Совпасть должны направление, путь, километр и тип отступления. Допуск
        применяется к метражу внутри этого километра. Степень может измениться;
        сохраняем прежний подход поиска ближайшего однотипного отступления.
        """
        run_date, direction_code, path_num = self._run_key(run_date, direction_code, path_num)
        tolerance = self._exact_int(tolerance_m, 'Допуск, м')
        if tolerance < 0:
            raise ValueError('Допуск не может быть отрицательным.')
        mandatory = {'km', 'meter', 'defect_type', 'degree', 'amplitude', 'length'}
        if not df_current.empty and not mandatory.issubset(df_current.columns):
            raise ValueError(f'Вход БД: нет полей {sorted(mandatory - set(df_current.columns))}.')
        df = df_current.copy()
        df['is_repeat'] = False
        df['repeat_count'] = 1
        df['repeat_info'] = ''
        if not df.empty:
            df['km'] = df['km'].apply(lambda x: self._exact_int(x, 'Км'))
            df['meter'] = df['meter'].apply(lambda x: self._exact_int(x, 'Метр'))
            if (df['km'] < 0).any() or (df['meter'] < 0).any():
                raise ValueError('Километр и метраж не могут быть отрицательными.')
            df['degree'] = df['degree'].apply(lambda x: self._exact_int(x, 'Степень') if pd.notna(x) else None)
            df['defect_type'] = df['defect_type'].astype(str).str.strip().str.upper()
            if df.defect_type.isin(['', 'NAN', 'NONE']).any():
                raise ValueError('Пустой вид отступления.')
            # Сохраняем старое поле для внешних читателей БД. Оно НЕ используется
            # для объединения разных километров, т.к. метраж может быть >1000.
            df['abs_m'] = df['km'] * 1000 + df['meter']
        else:
            df['abs_m'] = pd.Series(dtype='int64')

        # Вся проверка предыдущего проезда и замена текущего происходят в одной
        # транзакции. При ошибке удаление старых данных откатывается автоматически.
        with closing(self._get_connection()) as conn, conn:
            conn.execute('BEGIN IMMEDIATE')
            previous = conn.execute('''
                SELECT id FROM runs WHERE direction_code=? AND path_num=? AND run_date < ?
                ORDER BY run_date DESC LIMIT 1
            ''', (direction_code, path_num, run_date)).fetchone()
            previous_by_key = defaultdict(list)
            if previous:
                for km, meter, typ, repeat_count, record_id in conn.execute('''
                    SELECT km, meter, defect_type, repeat_count, id FROM defects WHERE run_id=?
                    ORDER BY km, defect_type, meter, id
                ''', (previous[0],)):
                    previous_by_key[(km, typ.strip().upper())].append((meter, repeat_count, record_id))
            # Отсортированные массивы метражей ускоряют поиск ближайшего совпадения.
            meter_index = {key: [rec[0] for rec in records] for key, records in previous_by_key.items()}
            records = []
            for i, (_, row) in enumerate(df.iterrows()):
                km, meter, typ = int(row.km), int(row.meter), row.defect_type
                key = (km, typ)
                n = 1
                prev = previous_by_key.get(key, [])
                if prev:
                    meters = meter_index[key]
                    pos = bisect_left(meters, meter)
                    candidate_meters = []
                    if pos < len(prev):
                        candidate_meters.append(meters[pos])
                    if pos:
                        candidate_meters.append(meters[pos - 1])
                    # При равном расстоянии выбираем меньший метр, затем запись с меньшим id.
                    closest_meter = min(candidate_meters, key=lambda x: (abs(x - meter), x))
                    if abs(closest_meter - meter) <= tolerance:
                        closest = prev[bisect_left(meters, closest_meter)]
                        n = int(closest[1] or 1) + 1
                info = '(ПОВТОР)' if n == 2 else (f'(ПОВТОР {n}-й проход)' if n > 2 else '')
                # iat использует позицию, поэтому дублирующийся индекс pandas не мешает.
                df.iat[i, df.columns.get_loc('is_repeat')] = n > 1
                df.iat[i, df.columns.get_loc('repeat_count')] = n
                df.iat[i, df.columns.get_loc('repeat_info')] = info
                pd_num = self._value_or_none(row.get('pd'))
                degree = self._value_or_none(row.degree)
                ampl = self._value_or_none(row.amplitude)
                length = self._value_or_none(row.length)
                records.append((str(pd_num) if pd_num is not None else None, km, meter,
                                int(row.abs_m), typ, int(degree) if degree is not None else None,
                                float(ampl) if ampl is not None else None,
                                float(length) if length is not None else None, n))
            current_id = self._register(conn, run_date, direction_code, path_num, filename)
            conn.execute('DELETE FROM defects WHERE run_id=?', (current_id,))
            conn.executemany('''
                INSERT INTO defects(run_id, pd, km, meter, abs_m, defect_type, degree,
                                    amplitude, length, repeat_count)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', [(current_id, *record) for record in records])
        return df
