import os
import sqlite3
import pandas as pd


class TrackDatabase:

    def __init__(self, db_path: str = 'track_history.db'):
        """Инициализация подключения к БД SQLite."""
        self.db_path = db_path
        self._init_db()

    def _get_connection(self):
        return sqlite3.connect(self.db_path)

    def _init_db(self):
        """Создание структуры таблиц при первом запуске."""
        with self._get_connection() as conn:
            cursor = conn.cursor()

            # Таблица проходов вагона-путеизмерителя
            cursor.execute('''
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

            # Таблица отступлений
            cursor.execute('''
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

            # Индексы для молниеносного поиска по координатам
            cursor.execute('CREATE INDEX IF NOT EXISTS idx_abs_m ON defects(abs_m)')
            cursor.execute('CREATE INDEX IF NOT EXISTS idx_run_search ON defects(run_id, defect_type)')
            conn.commit()

    def register_run(self, run_date: str, direction_code: str, path_num: str, filename: str = '') -> int:
        """Записывает проход в БД (если уже существует — возвращает его ID)."""
        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute(
                '''
                INSERT OR IGNORE INTO runs (run_date, direction_code, path_num, filename)
                VALUES (?, ?, ?, ?)
            ''',
                (str(run_date), str(direction_code), str(path_num), filename),
            )

            cursor.execute(
                '''
                SELECT id FROM runs 
                WHERE run_date = ? AND direction_code = ? AND path_num = ?
            ''',
                (str(run_date), str(direction_code), str(path_num)),
            )

            return cursor.fetchone()[0]

    def process_and_save_run(
        self,
        df_current: pd.DataFrame,
        run_date: str,
        direction_code: str,
        path_num: str,
        filename: str = '',
        tolerance_m: int = 10,
    ) -> pd.DataFrame:
        """Главный метод:
        1. Рассчитывает abs_m (абсолютный метр).
        2. Ищет предыдущий проход в БД по direction_code и path_num.
        3. Находит повторы в радиусе tolerance_m (по умолчанию 10м).
        4. Сохраняет текущий проход в БД.
        5. Возвращает исходный df с доп. колонками: 'is_repeat', 'repeat_count', 'repeat_info'.
        """
        if df_current.empty:
            df_current['is_repeat'] = False
            df_current['repeat_count'] = 1
            df_current['repeat_info'] = ''
            return df_current

        # Работаем с копией, чтобы не испортить исходные данные
        df = df_current.copy()

        # 1. Расчет абсолютного метра (км * 1000 + метр)
        df['abs_m'] = df['km'].astype(int) * 1000 + df['meter'].astype(int)
        df['defect_type'] = df['defect_type'].astype(str).str.strip()

        # По умолчанию считаем все отступления новыми
        df['is_repeat'] = False
        df['repeat_count'] = 1
        df['repeat_info'] = ''

        # 2. Ищем последний предыдущий проход перед текущей датой
        with self._get_connection() as conn:
            query = '''
                SELECT id, run_date FROM runs 
                WHERE direction_code = ? AND path_num = ? AND run_date < ?
                ORDER BY run_date DESC LIMIT 1
            '''
            prev_run = pd.read_sql_query(query, conn, params=(str(direction_code), str(path_num), str(run_date)))

        # 3. Если есть с чем сравнивать — выполняем оконный поиск сопоставлений
        if not prev_run.empty:
            prev_run_id = int(prev_run.iloc[0]['id'])

            with self._get_connection() as conn:
                prev_defects = pd.read_sql_query(
                    '''
                    SELECT abs_m, defect_type, degree, repeat_count 
                    FROM defects 
                    WHERE run_id = ?
                ''',
                    conn,
                    params=(prev_run_id,),
                )

            if not prev_defects.empty:
                # Оконное сопоставление по пространственным координатам
                for idx, row in df.iterrows():
                    # Фильтруем прошлые отступления того же типа в радиусе ±tolerance_m
                    match = prev_defects[
                        (prev_defects['defect_type'] == row['defect_type'])
                        & (prev_defects['abs_m'] >= row['abs_m'] - tolerance_m)
                        & (prev_defects['abs_m'] <= row['abs_m'] + tolerance_m)
                    ]

                    if not match.empty:
                        # Берем ближайшее совпадение
                        closest_match = match.iloc[(match['abs_m'] - row['abs_m']).abs().argsort()[:1]]
                        prev_cnt = int(closest_match['repeat_count'].values[0])

                        new_cnt = prev_cnt + 1
                        df.at[idx, 'is_repeat'] = True
                        df.at[idx, 'repeat_count'] = new_cnt

                        if new_cnt == 2:
                            df.at[idx, 'repeat_info'] = '(ПОВТОР)'
                        else:
                            df.at[idx, 'repeat_info'] = f'(ПОВТОР {new_cnt}-й проход)'

        # 4. Сохраняем текущий проход в БД
        run_id = self.register_run(run_date, direction_code, path_num, filename)

        # Удаляем старые записи этого прохода, если перезагружаем повторно этот же файл
        with self._get_connection() as conn:
            conn.execute('DELETE FROM defects WHERE run_id = ?', (run_id,))

        # Подготавливаем dataframe для сохранения в БД
        db_records = df[
            ['km', 'meter', 'abs_m', 'defect_type', 'degree', 'amplitude', 'length', 'repeat_count']
        ].copy()
        db_records['run_id'] = run_id
        if 'pd' in df.columns:
            db_records['pd'] = df['pd']

        with self._get_connection() as conn:
            db_records.to_sql('defects', conn, if_exists='append', index=False)

        return df
