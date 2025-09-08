# -*- coding: utf-8 -*-
"""
Загрузка данных RailFlow в PostgreSQL с валидацией и логированием.

Назначение:
    Автоматическая загрузка CSV-файлов отчётов RailFlow в базу данных PostgreSQL.
    Включает валидацию данных, проверку целостности и детальное логирование процесса.

Основные функции:
    - Группировка файлов по типу отчёта (etr_main_1, etr_main_2, etr_main_3, etr_main_4_vag, etr_main_4_cont)
    - Проверка соответствия дат в файлах ожидаемому диапазону
    - Валидация уникальных идентификаторов накладных между отчётами
    - Загрузка в PostgreSQL с retry-логикой и обработкой ошибок
    - Логирование статистики в таблицу railflow_logs_stats

Переменные окружения:
    DB_USER, DB_PASSWORD, DB_HOST, DB_PORT, DB_NAME - параметры подключения к PostgreSQL

Использование:
    python railflow_loading_final3.py
"""
import json
import os
import glob
import logging
import multiprocessing as mp
import time
from datetime import datetime, timedelta
import numpy as np
import pandas as pd
from sqlalchemy import create_engine
from sqlalchemy.exc import SQLAlchemyError
from functools import wraps

# ========================
# Настройка логирования (как в скрипте выгрузки)
# ========================
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s %(levelname)s %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S'
    )
logger = logging.getLogger(__name__)

# ========================
# ДЕКОРАТОР RETRY (из скрипта выгрузки)
# ========================
def retry(no_limit=False, max_attempts=3, initial_delay=2, backoff_factor=2, retry_on=(Exception,)):
    """
    Декоратор для повторного выполнения функции при возникновении заданных исключений.
    Реализует экспоненциальное увеличение задержки между попытками и подробное логирование.
    """
    def decorator(func):
        @wraps(func)
        def wrapper(*args, **kwargs):
            attempts = 0
            delay = initial_delay
            while True:
                try:
                    return func(*args, **kwargs)
                except retry_on as e:
                    attempts += 1
                    logger.error(
                        f"Ошибка в {func.__name__}: {e}. Попытка {attempts}" +
                        ("" if no_limit else f" из {max_attempts}") +
                        f", задержка {delay} сек."
                        )
                    time.sleep(delay)
                    delay *= backoff_factor/2
                    if not no_limit and attempts >= max_attempts:
                        raise Exception(f"Превышено число попыток ({max_attempts}) в {func.__name__}")
        return wrapper
    return decorator

# ========================
# ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
# ========================
def psql_insert_copy(table, conn, keys, data_iter):
    """
    Функция для быстрой вставки данных в PostgreSQL через to_sql.
    """
    from psycopg2.extras import execute_values
    values = [tuple(x) for x in data_iter]
    # columns = ','.join(keys)
    columns_quoted = ', '.join([f'"{col}"' for col in keys])
    sql = f'INSERT INTO "{table.name}" ({columns_quoted}) VALUES %s'
    cursor = conn.connection.cursor()
    try:
        execute_values(cursor, sql, values)
        conn.connection.commit()
    except Exception as e:
        conn.connection.rollback()
        raise e

def test_connection(engine):
    try:
        conn = engine.connect()
        conn.close()
    except SQLAlchemyError as e:
        logger.error(f"Ошибка подключения к БД: {e}")

# ========================
# ОБРАБОТКА DataFrame: заполнение пустых значений и логирование их количества
# ========================
def process_dataframe(df, report_type):
    """
    Логирует количество пустых значений по столбцам и, при необходимости, выполняет заполнение.
    """
    for col in ['Идентификатор заявки', 'Номер заявки', '№ вагона', 'Код рода вагона',
                'Номер вагона ваг. листа', 'Код рода вагона (ВЛ)', 'Длина дистанции']:
        try:
            df[col] = df[col].fillna(0)
        except:
            pass
    try:
        df['Соседняя страна'] = df['Соседняя страна'].fillna('NO')
    except:
        pass
    missing_counts = df.isnull().sum()
    for col, count in missing_counts.iteritems():
        if count > 0:
            logger.info(f"Отчёт {report_type}: столбец '{col}' содержит {count} пустых значений.")
            # Заполнение пустых значений для некоторых столбцов
    return df

# ========================
# ФУНКЦИИ ЧТЕНИЯ И ОБЪЕДИНЕНИЯ ФАЙЛОВ
# ========================
def find_csv_files(data_dir: str, date_str: str, num_files: int):
    """
    Ищет CSV-файлы для указанной даты.
    Файлы должны иметь префикс с датой в формате YYYY.MM.DD, например: 2024.06.19__...__etr_main_1.csv
    """
    try:
        date_obj = datetime.strptime(date_str, "%Y-%m-%d")
        date_prefix = date_obj.strftime("%Y.%m.%d")
    except ValueError as e:
        raise Exception(f"Неверный формат даты: {date_str}. Ожидается YYYY-MM-DD.") from e
    pattern = os.path.join(data_dir, f"{date_prefix}__*.csv")
    files = glob.glob(pattern)
    if not files:
        raise Exception(f"Файлы для даты {date_str} ({date_prefix}) не найдены в {data_dir}.")
    if len(files) < num_files or len(files) > num_files:
        raise Exception(f"Количество файлов ({len(files)}) для даты {date_str} в каталоге {data_dir} не соответствует ожидаемой.")
    logger.info(f"Найдено {len(files)} файлов для даты {date_str} в каталоге {data_dir}.")
    return files

def extract_report_type(filename: str):
    """
    Извлекает тип отчёта из имени файла.
    Ожидаемый формат: <date>__<number>__<start>__<end>__<report_type>.csv
    """
    base = os.path.basename(filename)
    parts = base.split('__')
    if len(parts) < 5:
        logger.warning(f"Невозможно определить тип отчёта для файла {base}")
        return None
    return parts[-1].replace('.csv', '')

def read_csv_by_type(filepath: str, report_type: str):
    """Чтение CSV файла с нужными параметрами в зависимости от типа отчёта."""
    try:
        if report_type == 'etr_main_1':
            df = pd.read_csv(
                filepath, sep=';',
                parse_dates=['Дата погрузки/завоза', 'Дата приемосд. (действующие док-ты)',
                             'Дата приема с инодороги', 'Дата сдачи на инодорогу',
                             'Дата прибытия', 'Дата уведомления', 'Дата раскр. (действующие док-ты)'],
                dayfirst=True, decimal=','
                )
        elif report_type in ['etr_main_2', 'etr_main_2_gr_gr', 'etr_main_3', 'etr_main_4_cont_length']:
            df = pd.read_csv(
                filepath, sep=';',
                parse_dates=['Дата раскр. (действующие док-ты)'],
                dayfirst=True, decimal=','
                )
        elif report_type in ['etr_main_4_vag', 'etr_main_4_cont']:
            df = pd.read_csv(
                filepath, sep=';',
                parse_dates=['Дата раскр. (действующие док-ты)'],
                dayfirst=True, decimal=',',
                )

        df.columns = [col.replace('   ', ' ') for col in df.columns]

    except Exception as e:
        raise Exception(f"Ошибка чтения файла {filepath}: {e}") from e
    return process_dataframe(df, report_type)

def group_and_read_files(file_list: list):
    """
    Группирует файлы по типу отчёта и объединяет их (конкатенирует), затем удаляет дубликаты.
    """
    grouped_dfs = {}
    groups = {}
    for f in file_list:
        rtype = extract_report_type(f)
        if not rtype:
            continue
        groups.setdefault(rtype, []).append(f)
    for rtype, files in groups.items():
        files.sort()
        df_list = []
        for file in files:
            logger.info(f"Чтение файла: {os.path.basename(file)} для отчёта {rtype}")
            df = read_csv_by_type(file, rtype)
            if df.empty:
                raise Exception(f"Файл {os.path.basename(file)} пустой.")
            df_list.append(df)
        combined_df = pd.concat(df_list, ignore_index=True) if len(df_list) > 1 else df_list[0]
        # logger.info(f"Отчёт {rtype}: {len(combined_df)} записей после объединения.")
        grouped_dfs[rtype] = combined_df.drop_duplicates().reset_index(drop=True)
    return grouped_dfs

def check_date_consistency(grouped_dfs: dict, expected_date: datetime):
    """
    Проверяет, что в столбце "Дата раскр. (действующие док-ты)" для каждого отчёта содержится не более двух дат
    и что ожидаемая дата присутствует.
    """
    for rtype, df in grouped_dfs.items():
        if "Дата раскр. (действующие док-ты)" not in df.columns:
            raise Exception(f"Отчёт {rtype} не содержит столбца 'Дата раскр. (действующие док-ты)'.")

        tolerance = timedelta(seconds=1)
        interval_start = expected_date
        interval_end = expected_date + timedelta(days=1)
        # Проверяем, что все значения находятся в допустимом интервале
        if not ((df['Дата раскр. (действующие док-ты)'] >= (interval_start - tolerance)) &
                (df['Дата раскр. (действующие док-ты)'] <= (interval_end + tolerance))).all():
            raise Exception(f"{rtype} Некоторые документы имеют дату вне допустимого интервала: {interval_start} - {interval_end}")
        logger.info(f"Отчёт {rtype}: даты соответствуют ожидаемой.")


def check_invoice_ids(grouped_dfs: dict):
    """
    Сравнивает наборы уникальных идентификаторов накладной ("Идентификатор накладной") между группами.
    Логирует количество уникальных идентификаторов для каждого отчёта.
    Возвращает словарь, где ключ – тип отчёта, а значение – количество уникальных ID.
    """
    unique_counts = {}
    for rtype, df in grouped_dfs.items():
        if "Идентификатор накладной" not in df.columns:
            raise Exception(f"В отчёте {rtype} отсутствует колонка 'Идентификатор накладной'.")
        count = df["Идентификатор накладной"].dropna().astype(str).nunique()
        unique_counts[rtype] = count

    logger.info(f"Отчёты содержат {list(set(unique_counts.values()))} уникальных идентификаторов накладных.")
    return unique_counts

# ========================
# ЗАГРУЗКА В POSTGRESQL (обёрнута в retry)
# ========================
@retry(max_attempts=3, initial_delay=2, backoff_factor=2, retry_on=(Exception,))
def load_to_postgresql(date_obj, grouped_dfs, db_config=np.nan, if_exists_mode='append'):
    conn_str = f"postgresql://{db_config['user']}:{db_config['password']}@" \
               f"{db_config['host']}:{db_config['port']}/{db_config['database']}"
    try:
        engine = create_engine(conn_str)
    except Exception as e:
        raise Exception(f"Ошибка создания engine: {e}") from e

    # Загрузка данных и логирование для каждого отчёта
    for rtype, df in grouped_dfs.items():
        try:
            logger.info(f"Загрузка данных в таблицу {rtype} ({len(df)} записей)...")
            df.to_sql(f'temp_{rtype}', engine, if_exists=if_exists_mode, index=False)
            logger.info(f"Данные для отчёта {rtype} успешно загружены.")
            upload_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            unique_date = df["Дата раскр. (действующие док-ты)"].dropna().dt.date.unique()
            doc_type_code = 1 if 'main' in rtype.lower() else (3 if 'dos' in rtype.lower() else 0)
            # Логирование для каждого отчёта (исходный формат)
            df_len = len(df)
            col_nulls_count = json.dumps(
                {col: int(df[col].isnull().sum())
                 for col in df.columns if df[col].isnull().sum() > 0},
                ensure_ascii=False
            )
            log_upload(date=date_obj,
                       document_type_code=doc_type_code,
                       filename=f"{date_obj.strftime('%Y.%m.%d')}_{rtype}.csv",
                       upload_time=upload_time,
                       engine=engine,
                       unique_dates=list(unique_date),
                       table_load=True,
                       col_nulls_count = col_nulls_count,
                       df_len = df_len,
                       if_exists_mode='append'
                       )
        except Exception as e:
            logger.error(f"Ошибка загрузки данных в таблицу {rtype}: {e}")
            upload_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            doc_type_code = 1 if 'main' in rtype.lower() else (3 if 'dos' in rtype.lower() else 0)
            col_nulls_count = json.dumps({}, ensure_ascii=False)
            log_upload(date=date_obj,
                       document_type_code=doc_type_code,
                       filename=f"{date_obj.strftime('%Y.%m.%d')}_{rtype}.csv",
                       upload_time=upload_time,
                       engine=engine,
                       unique_dates=[None],
                       table_load=False,
                       col_nulls_count = col_nulls_count,
                       df_len = 0,
                       if_exists_mode='append'
                       )
            raise Exception(f"Ошибка загрузки в таблицу {rtype}: {e}") from e

    return engine

# ========================
# ЛОГИРОВАНИЕ ДАННЫХ (исходный формат логов)
# ========================
def log_upload(date, document_type_code, filename, upload_time, engine, unique_dates, table_load, col_nulls_count, df_len, if_exists_mode='append'):
    """
    Фиксирует информацию о загрузке в таблицу логов в БД.
    Исходные столбцы:
        - 'Дата раскр. (действующие док-ты)': дата в формате YYYY-MM-DD,
        - 'Тип': document_type_code,
        - 'Имя файла': filename,
        - 'Дата в имени': извлечённая дата (список, например, ["2024-01-01"]),
        - 'Уникальные даты раскр.': unique_dates (например, строка "2024-01-01"),
        - 'Время загрузки': upload_time,
        - 'Загрузка таблицы': table_load,
        - 'col_nulls_count': словарь с количеством пустых значений по столбцам, например, {"col1": 1000, "col2": 500}.
    """
    log_data = {
        'Дата раскр. (действующие док-ты)': [date.strftime("%Y-%m-%d")],
        'Тип': [document_type_code],
        'Имя файла': [filename],
        'Дата в имени': [[filename.split('_')[0].replace('.', '-')]],  # список строк
        'Уникальные даты раскр.': [unique_dates],  # можно передать как скаляр (строку) или список, если нужно
        'Время загрузки': [upload_time],
        'Загрузка таблицы': [table_load],
        'col_nulls_count': [col_nulls_count],  # передаём словарь, например, {"Соседняя страна": 123, ...}
        'df_len': [df_len]
        }
    log_df = pd.DataFrame(log_data)
    try:
        test_connection(engine)
        log_df.to_sql(f'logs_railflow_new', engine, if_exists=if_exists_mode, index=False)
        # Здесь можно записать log_df в БД
        logger.info(f"Лог успешно записан для файла {filename}.")
    except Exception as e:
        logger.error(f"Ошибка записи лога в базу для файла {filename}: {e}")

# ========================
# ФУНКЦИЯ load_daily_stats
# ========================
def load_daily_stats(date_obj, grouped_dfs, engine):
    """
    Вычисляет ежедневную статистику и записывает её в таблицу railflow_logs_stats.

    Итоговая таблица railflow_logs_stats будет иметь следующие столбцы:
      - "Дата раскр. (действующие док-ты)" – дата (YYYY-MM-DD)
      - bool – две строки:
            * Для bool=True: в столбцах ids_in_etr_main_1, ids_in_etr_main_2,
              ids_in_etr_main_3, ids_in_etr_main_4_v, ids_in_etr_main_4_c
              записываются фактические количества уникальных ID для каждого отчёта.
            * Для bool=False: в тех же столбцах – разница: (max_ids - фактическое значение).
      - max_ids – максимальное количество уникальных ID по всем отчётам.
      - all_equal – True, если во всех отчётах количество уникальных ID равно max_ids, иначе False.
      - e2_e4_v_c_bnw_test, e2_e4_nw_test, e2_e1e3_w_grob_dist_test, e2_e1e3_nw_test –
            тестовые показатели (доли соответствия), рассчитанные на основе e1_final.
    """
    REPORT_KEYS = [
        "etr_main_1",
        "etr_main_2",
        "etr_main_2_gr_gr",
        "etr_main_3",
        "etr_main_4_vag",
        "etr_main_4_cont",
        "etr_main_4_cont_length",
    ]
    # --- Словарь «отчёт → множество id» ---
    ids_by_report: dict[str, set] = {}
    empty_dfs = 0
    for key in REPORT_KEYS:
        df = grouped_dfs.get(key)
        if df is None or df.empty:
            empty_dfs += 1
            logger.info("Отчёт %s отсутствует или пуст – пропускаю", key)
            continue
        if "Идентификатор накладной" not in df.columns:
            logger.warning("В %s нет колонки 'Идентификатор накладной' – пропускаю", key)
            continue
        ids_by_report[key] = set(df["Идентификатор накладной"].unique())
    if not ids_by_report:
        logger.warning("Нет ни одного отчёта с идентификаторами – проверка пропущена")
        return
    # --- Объединённое множество и его размер ---
    union_ids: set[str] = set().union(*ids_by_report.values())
    union_size = len(union_ids)
    max_ids = len(union_ids)
    logger.info("Всего уникальных идентификаторов: %d", union_size)
    # --- Матрица присутствия id (пригодна для отладки/аналитики) ---
    df_ids = pd.DataFrame({"Идентификатор накладной": list(union_ids)})
    for key, ids in ids_by_report.items():
        df_ids[key] = df_ids["Идентификатор накладной"].isin(ids)
    # --- Поиск «кривых» отчётов ---
    inconsistent_reports: list[str] = []
    for key, ids in ids_by_report.items():
        if len(ids) != union_size:
            missing = union_size - len(ids)
            logger.error("В отчёте %s не хватает %d идентификаторов", key, missing)
            inconsistent_reports.append(key)
    # --- Если всё хорошо ---
    if not inconsistent_reports:
        logger.info("Идентификаторы во всех отчётах совпадают")
        # return


    if empty_dfs == 0:
        # --- Получение отдельных отчетов из grouped_dfs ---
        etr_1 = grouped_dfs.get("etr_main_1")
        etr_2 = grouped_dfs.get("etr_main_2")
        etr_2_gr_gr = grouped_dfs.get("etr_main_2_gr_gr")
        etr_3 = grouped_dfs.get("etr_main_3")
        etr_4_v = grouped_dfs.get("etr_main_4_vag")
        etr_4_c = grouped_dfs.get("etr_main_4_cont")
        etr_4_c_l = grouped_dfs.get("etr_main_4_cont_length")

        # --- Расчёты для etr_main_2 ---
        e2_gruzes = etr_2[['Идентификатор накладной', 'Дата раскр. (действующие док-ты)', 'Код груза ЕТ СНГ']] \
            .drop_duplicates() \
            .drop('Код груза ЕТ СНГ', axis=1) \
            .value_counts().reset_index().rename(columns={0: 'e2_gruzes'})

        e2_vl_vags = etr_2[['Идентификатор накладной', 'Дата раскр. (действующие док-ты)']].drop_duplicates() \
            .merge(
            etr_2[['Идентификатор накладной', 'Дата раскр. (действующие док-ты)', 'Номер вагона ваг. листа']] \
                .dropna().drop_duplicates().groupby(['Идентификатор накладной', 'Дата раскр. (действующие док-ты)'], as_index=False).count(),
            on=['Идентификатор накладной', 'Дата раскр. (действующие док-ты)'],
            how='left'
            ).fillna(0) \
            .rename(columns={'Номер вагона ваг. листа': 'e2_vl_vags'}) \
            .assign(e2_vl_vags=lambda x: x['e2_vl_vags'].astype('int64'))

        e2_max_or_sum = etr_2.groupby(['Идентификатор накладной', 'Дата раскр. (действующие док-ты)'], as_index=False) \
            .agg(max_br_vag=('Масса брутто в вагоне (отч.)', 'max'),
                 sum_br_vag=('Масса брутто в вагоне (отч.)', 'sum'),
                 max_net_vag=('Масса нетто в вагоне (отч.)', 'max'),
                 sum_net_vag=('Масса нетто в вагоне (отч.)', 'sum'),
                 max_br_cont=('Масса брутто конт. (отч.)', 'max'),
                 sum_br_cont=('Масса брутто конт. (отч.)', 'sum'),
                 max_net_cont=('Масса нетто конт. (отч.)', 'max'),
                 sum_net_cont=('Масса нетто конт. (отч.)', 'sum'),
                 max_weight=('Общая масса груза погр.(кг)отч', 'max'),
                 sum_weight=('Общая масса груза погр.(кг)отч', 'sum'))

        # --- Расчёт для etr_main_3 ---
        e3_numbered_final = etr_3.sort_values(by=['Идентификатор накладной', 'Номер станции в пути след-я']).copy()
        e3_numbered_final['row_num'] = e3_numbered_final.groupby('Идентификатор накладной').cumcount() + 1
        start_pos = (e3_numbered_final[e3_numbered_final['Первая по РЖД (0 или 1)'] == 1]
                     .groupby('Идентификатор накладной')['row_num'].max()
                     .reset_index().rename(columns={'row_num': 'start_pos'}))
        end_pos = (e3_numbered_final[e3_numbered_final['Последняя по РЖД (0 или 1)'] == 1]
                   .groupby('Идентификатор накладной')['row_num'].max()
                   .reset_index().rename(columns={'row_num': 'end_pos'}))
        e3_numbered_final = e3_numbered_final.merge(start_pos, on='Идентификатор накладной', how='left') \
            .merge(end_pos, on='Идентификатор накладной', how='left')
        e3_numbered_final['U'] = np.where(
            (e3_numbered_final['row_num'] >= e3_numbered_final['start_pos']) &
            (e3_numbered_final['end_pos'].isna() | (e3_numbered_final['row_num'] <= e3_numbered_final['end_pos'])),
            1, 0)
        e3_numbered_final = (e3_numbered_final.loc[e3_numbered_final['U'] == 1]
                             .groupby(['Идентификатор накладной', 'Дата раскр. (действующие док-ты)'])['Длина дистанции']
                             .sum().reset_index().rename(columns={'Длина дистанции': 'e3 Длина дистанции NEW'}))

        # --- Формирование e1_semi_final из etr_main_1 ---
        e1_semi_final = etr_1[['Идентификатор накладной', 'Дата раскр. (действующие док-ты)', 'Наим. вида отправки',
                               'Оплаченный грузооборот РЖД отч', 'Тарифный грузооборот РЖД отч', 'Расстояние']] \
            .rename(columns={
            'Оплаченный грузооборот РЖД отч': 'e1 Оплаченный грузооборот РЖД отч',
            'Тарифный грузооборот РЖД отч': 'e1 Тарифный грузооборот РЖД отч',
            'Расстояние': 'e1 Расстояние'
            })
        e1_semi_final = e1_semi_final.merge(e2_gruzes, on=['Идентификатор накладной','Дата раскр. (действующие док-ты)'], how='left') \
            .merge(e2_vl_vags, on=['Идентификатор накладной','Дата раскр. (действующие док-ты)'], how='left') \
            .merge(e2_max_or_sum, on=['Идентификатор накладной','Дата раскр. (действующие док-ты)'], how='left') \
            .merge(etr_4_v, on=['Идентификатор накладной','Дата раскр. (действующие док-ты)'], how='left') \
            .merge(etr_4_c, on=['Идентификатор накладной','Дата раскр. (действующие док-ты)'], how='left') \
            .merge(e3_numbered_final, on=['Идентификатор накладной','Дата раскр. (действующие док-ты)'], how='left')

        # --- Вычисление дополнительных столбцов в e1_semi_final ---
        e1_semi_final['e2_br_vag'] = np.where(
            (e1_semi_final['e2_gruzes'] == 1) & (e1_semi_final['e2_vl_vags'] <= 1),
            e1_semi_final['sum_br_vag'], e1_semi_final['max_br_vag']
            )
        e1_semi_final['e2_net_vag'] = np.where(
            (e1_semi_final['e2_gruzes'] == 1) & (e1_semi_final['e2_vl_vags'] <= 1),
            e1_semi_final['sum_net_vag'], e1_semi_final['max_net_vag']
            )
        e1_semi_final['e2_br_cont'] = np.where(
            (e1_semi_final['e2_gruzes'] == 1) & (e1_semi_final['e2_vl_vags'] <= 1) &
            (e1_semi_final['Наим. вида отправки'] != 'Контейнерная комплектом на вагон'),
            e1_semi_final['sum_br_cont'], e1_semi_final['max_br_cont']
            )
        e1_semi_final['e2_net_cont'] = np.where(
            (e1_semi_final['e2_gruzes'] == 1) & (e1_semi_final['e2_vl_vags'] <= 1) &
            (e1_semi_final['Наим. вида отправки'] != 'Контейнерная комплектом на вагон'),
            e1_semi_final['sum_net_cont'], e1_semi_final['max_net_cont']
            )


        # 1. Вычисляем числитель (если gruzes ≠ 1 → sum, иначе → max)
        numerator = np.where(e1_semi_final['e2_gruzes'] != 1,
                             e1_semi_final['sum_weight'],
                             e1_semi_final['max_weight'])
        # 2. Вычисляем знаменатель по условиям SQL
        denom = np.select(
            condlist=[
                e1_semi_final['e2_gruzes'] == e1_semi_final['e2_vl_vags'],
                (e1_semi_final['e2_gruzes'] > 1) & (e1_semi_final['e2_vl_vags'] > 1)
            ],
            choicelist=[
                e1_semi_final['e2_gruzes'],
                e1_semi_final['e2_vl_vags']
            ],
            default=1
        )
        # 3. Финальное деление
        e1_semi_final['e2_weight_aggred'] = numerator / denom

        e1_semi_final['e2_weight_aggred'] = numerator / denom
        e1_semi_final['e4_br_vag_base'] = e1_semi_final['Масса брутто в вагоне (отч.)'].fillna(0)
        e1_semi_final['e4_net_vag_base'] = e1_semi_final['Масса нетто в вагоне (отч.)'].fillna(0)
        e1_semi_final['e4_br_cont_base'] = e1_semi_final['Масса брутто конт. (отч.)'].fillna(0)
        e1_semi_final['e4_net_cont_base'] = e1_semi_final['Масса нетто конт. (отч.)'].fillna(0)

        e1_semi_final = e1_semi_final[['Идентификатор накладной','Дата раскр. (действующие док-ты)',
                                       'Наим. вида отправки','e2_gruzes','e2_vl_vags','e1 Расстояние',
                                       'e2_br_vag','e2_net_vag','e2_br_cont','e2_net_cont',
                                       'e2_weight_aggred','e4_br_vag_base','e4_net_vag_base',
                                       'e4_br_cont_base','e4_net_cont_base','e1 Оплаченный грузооборот РЖД отч',
                                       'e1 Тарифный грузооборот РЖД отч','e3 Длина дистанции NEW']]
        e1_final = e1_semi_final.fillna(0)

        # --- Вычисляем тестовые показатели ---
        e1_final["e2_e4_v_c_bnw_test"] = (
                (e1_final["e2_br_vag"] == e1_final["e4_br_vag_base"]) &
                (e1_final["e2_net_vag"] == e1_final["e4_net_vag_base"]) &
                (e1_final["e2_br_cont"] == e1_final["e4_br_cont_base"]) &
                (e1_final["e2_net_cont"] == e1_final["e4_net_cont_base"])
        )
        expected = np.where(
            (e1_final["Наим. вида отправки"] == 'Контейнерная') |
            (e1_final["Наим. вида отправки"] == 'Контейнерная комплектом на вагон'),
            e1_final["e4_net_cont_base"],
            e1_final["e4_net_vag_base"]
            )
        e1_final["e2_e4_nw_test"] = (e1_final["e2_weight_aggred"] == expected)
        calc_primary = (
                (e1_final["e1 Оплаченный грузооборот РЖД отч"] / e1_final["e3 Длина дистанции NEW"].replace(0, np.nan))
                .fillna(0) * 1000
        ).round()
        e1_final["e2_e1e3_w_grob_dist_test"] = (e1_final["e2_weight_aggred"] == calc_primary)

        def compute_e2_e1e3_nw_test(row):
            primary_den = row["e3 Длина дистанции NEW"]
            primary_val = 0 if primary_den == 0 else round(row["e1 Оплаченный грузооборот РЖД отч"] / primary_den * 1000)
            fallback_den = row["e1 Расстояние"]
            fallback_val = 0 if fallback_den == 0 else round(row["e1 Оплаченный грузооборот РЖД отч"] / fallback_den * 1000)
            comp_primary, comp_fallback = [row["e2_net_cont"], row["e2_net_cont"]] if (row["e2_net_vag"] != 0 and row["e2_net_cont"] != 0) or (row["e2_net_vag"] == 0) else [row["e2_net_vag"], row["e2_net_vag"]]
            if primary_val == comp_primary:
                return True
            else:
                return fallback_val == comp_fallback
        e1_final["e2_e1e3_nw_test"] = e1_final.apply(compute_e2_e1e3_nw_test, axis=1)

        # --- Формирование тестовых статистик ---
        date_val = e1_final['Дата раскр. (действующие док-ты)'].dt.date.unique()[0]
        test_df = pd.DataFrame({'Дата раскр. (действующие док-ты)': [str(date_val)]*2, 'bool': [True, False]})
        result = {}
        for col in e1_final.columns:
            if 'test' in col:
                counts = e1_final[col].value_counts(normalize=True)
                result[col] = {True: counts.get(True, 0), False: counts.get(False, 0)}

        df_stats = (pd.DataFrame(result).reindex([True, False]).reset_index()).rename(columns={'index':'bool'})

    for rpt, colname in [("etr_main_1", "ids_in_etr_main_1"),
                         ("etr_main_2", "ids_in_etr_main_2"),
                         ("etr_main_2_gr_gr", "ids_in_etr_main_2_gr_gr"),
                         ("etr_main_3", "ids_in_etr_main_3"),
                         ("etr_main_4_vag", "ids_in_etr_main_4_v"),
                         ("etr_main_4_cont", "ids_in_etr_main_4_c"),
                         ("etr_main_4_cont_length", "ids_in_etr_main_4_c_l")
                         ]:
        df_ids[colname] = df_ids['Идентификатор накладной'].isin(grouped_dfs.get(rpt, pd.DataFrame())['Идентификатор накладной'])
    unique_counts_union = {}
    for col in ["ids_in_etr_main_1", "ids_in_etr_main_2", "ids_in_etr_main_2_gr_gr", "ids_in_etr_main_3", "ids_in_etr_main_4_v", "ids_in_etr_main_4_c", "ids_in_etr_main_4_c_l"]:
        unique_counts_union[col] = int(df_ids[col].sum())

    rows = []
    for b in [True, False]:
        row = {}
        row["bool"] = b
        for col in ["ids_in_etr_main_1", "ids_in_etr_main_2", "ids_in_etr_main_2_gr_gr", "ids_in_etr_main_3", "ids_in_etr_main_4_v", "ids_in_etr_main_4_c", "ids_in_etr_main_4_c_l"]:
            val = unique_counts_union.get(col, 0)
            row[col] = val if b else (max_ids - val)
        row["max_ids"] = max_ids
        row["all_equal"] = (all(val == max_ids for val in unique_counts_union.values()))
        rows.append(row)
    df_ids_stats = pd.DataFrame(rows)

    # Объединяем статистику по уникальным ID и тестовые показатели по обоим ключам:
    df_daily_stats = test_df.merge(df_ids_stats, on="bool", how="outer") \
        .merge(df_stats, on="bool", how="outer")

    # Задаем требуемый порядок столбцов:
    desired_order = ["Дата раскр. (действующие док-ты)", "bool",
                     "ids_in_etr_main_1", "ids_in_etr_main_2", "ids_in_etr_main_2_gr_gr", "ids_in_etr_main_3", "ids_in_etr_main_4_v", "ids_in_etr_main_4_c", "ids_in_etr_main_4_c_l",
                     "max_ids", "all_equal",
                     "e2_e4_v_c_bnw_test", "e2_e4_nw_test", "e2_e1e3_w_grob_dist_test", "e2_e1e3_nw_test"]
    for col in desired_order:
        if col not in list(df_daily_stats.columns):
            df_daily_stats.assign(col = np.nan)
    df_daily_stats = df_daily_stats.reindex(columns=desired_order)
    df_daily_stats['Время загрузки'] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    try:
        test_connection(engine)
        df_daily_stats.to_sql('logs_railflow_stats', engine, if_exists='append', index=False, method=psql_insert_copy)
        logger.info(f"Статистика за {date_obj.strftime('%Y-%m-%d')} успешно записана в railflow_logs_stats.")
    except Exception as e:
        logger.error(f"Ошибка записи статистики в базу: {e}")

def delete_udplicates(engine):
    logger.info('Удаляю дубликаты в temp_etr_main_1')
    engine.execute('''
        WITH cte AS (
            SELECT ctid, row_number() OVER (PARTITION BY "Идентификатор накладной","Код типа накладной","Идентификатор заявки","Номер заявки","Дата погрузки/завоза","Дата приемосд. (действующие док-ты)","Дата приема с инодороги","Дата сдачи на инодорогу","Дата прибытия","Дата уведомления","Дата раскр. (действующие док-ты)","Срок доставки","Дней опоздания","Наим. вида сообщения","Наим. вида отправки","Наим. скорости","Вид грузовой работы","Количество вагонов","Количество контейнеров","Расстояние","Оплаченный грузооборот РЖД отч","Тарифный грузооборот РЖД отч","Итого сумма по отправлению","Итого сумма по прибытию","Кол-во отправок") AS row_num
        FROM temp_etr_main_1
        )
        DELETE FROM temp_etr_main_1 WHERE ctid IN (SELECT ctid FROM cte WHERE row_num > 1);
        ''')
    logger.info('Удаляю дубликаты в temp_etr_main_2')
    engine.execute('''
        WITH cte AS (
            SELECT ctid, row_number() OVER (PARTITION BY "Идентификатор накладной","Дата раскр. (действующие док-ты)","№ вагона","Код рода вагона","Номер вагона ваг. листа","Код рода вагона (ВЛ)","Код груза ЕТ СНГ","Масса брутто в вагоне (отч.)","Масса нетто в вагоне (отч.)","Сумма сбора по ваг.","Масса брутто конт. (отч.)","Масса нетто конт. (отч.)","Сумма сбора по конт.","Общая масса груза погр.(кг)отч","Кол-во отправок") AS row_num
        FROM temp_etr_main_2
        )
        DELETE FROM temp_etr_main_2 WHERE ctid IN (SELECT ctid FROM cte WHERE row_num > 1);
        ''')
    logger.info('Удаляю дубликаты в temp_etr_main_2_gr_gr')
    engine.execute('''
        WITH cte AS (
            SELECT ctid, row_number() OVER (PARTITION BY "Идентификатор накладной","Дата раскр. (действующие док-ты)","Номер группы груза (обобщ.)","Наим. группы груза (обобщ.)","Кол-во отправок") AS row_num
        FROM temp_etr_main_2_gr_gr
        )
        DELETE FROM temp_etr_main_2_gr_gr WHERE ctid IN (SELECT ctid FROM cte WHERE row_num > 1);
        ''')
    logger.info('Удаляю дубликаты в temp_etr_main_3')
    engine.execute('''
        WITH cte AS (
            SELECT ctid, row_number() OVER (PARTITION BY "Идентификатор накладной","Дата раскр. (действующие док-ты)","Номер станции в пути след-я","Код станции след-я","Код Ж/Д следования","Наим. страны следования","Опорная","Пограничная","Перевалка на автотранспорт","Перевалка на паром (и-э)","Перевалка на паром","Грузовая","Экспорт в СНГ","Международный экспорт","Перевалка на новостройку","Перевалка на реку (и-э)","Перевалка на реку","Перевалка на море (и-э)","Перевалка на море","Соседняя страна","Длина дистанции","Первая по РЖД (0 или 1)","Последняя по РЖД (0 или 1)","Станция промывки (0 или 1)","Станция переадр. (0 или 1)","Станция заадр. (0 или 1)","Кол-во отправок") AS row_num
        FROM temp_etr_main_3
        )
        DELETE FROM temp_etr_main_3 WHERE ctid IN (SELECT ctid FROM cte WHERE row_num > 1);
        ''')
    logger.info('Удаляю дубликаты в temp_etr_main_4_cont')
    engine.execute('''
        WITH cte AS (
            SELECT ctid, row_number() OVER (PARTITION BY "Идентификатор накладной","Дата раскр. (действующие док-ты)","Тарифный грузооборот РЖД отч","Оплаченный грузооборот РЖД отч","Масса брутто конт. (отч.)","Масса нетто конт. (отч.)","Сумма сбора по конт.","Кол-во отправок") AS row_num
        FROM temp_etr_main_4_cont
        )
        DELETE FROM temp_etr_main_4_cont WHERE ctid IN (SELECT ctid FROM cte WHERE row_num > 1);
        ''')
    logger.info('Удаляю дубликаты в temp_etr_main_4_vag')
    engine.execute('''
        WITH cte AS (
            SELECT ctid, row_number() OVER (PARTITION BY "Идентификатор накладной","Дата раскр. (действующие док-ты)","Тарифный грузооборот РЖД отч","Оплаченный грузооборот РЖД отч","Масса брутто в вагоне (отч.)","Масса нетто в вагоне (отч.)","Сумма сбора по ваг.","Кол-во отправок") AS row_num
        FROM temp_etr_main_4_vag
        )
        DELETE FROM temp_etr_main_4_vag WHERE ctid IN (SELECT ctid FROM cte WHERE row_num > 1);
        ''')
    logger.info('Удаляю дубликаты в temp_etr_main_4_cont_length')
    engine.execute('''
        WITH cte AS (
            SELECT ctid, row_number() OVER (PARTITION BY "Идентификатор накладной","Дата раскр. (действующие док-ты)","Номер контейнера","Длина конт. в футах","Код размера контейнера","Размер контейнера","Номер вагона для контейнера","Наим. вида отправки","Грузоподъемность контейнера","Наим. типа КТК","Кол-во отправок") AS row_num
        FROM temp_etr_main_4_cont_length
        )
        DELETE FROM temp_etr_main_4_cont_length WHERE ctid IN (SELECT ctid FROM cte WHERE row_num > 1);
        ''')
    logger.info('Все дубликаты удалены')

# ========================
# ОБРАБОТКА ДАННЫХ ЗА ОДИН ДЕНЬ
# ========================
def final_final(data_item):
    """
    Функция для обработки данных за один день.
    data_item – список [date, group_df], где group_df содержит информацию из выгрузки.
    """
    try:
        date_obj, group_df = data_item
        date_str = date_obj.strftime("%Y-%m-%d")
        # Из group_df извлекаем путь к каталогу (download_path_main)
        download_path_main = group_df.iloc[0]['download_path_main']
        download_path_main = str(os.path.join(download_path_main, str(date_obj.year), date_str))
        logger.info(f"Начало обработки даты {date_str} из каталога {download_path_main}")

        num_files = group_df.assign(num_files = lambda x: (24 / x['interval']).astype('int'))['num_files'].sum()

        # Параметры подключения к БД (заданы внутри)
        db_config = {
            'user': os.getenv('DB_USER',''),
            'password': os.getenv('DB_PASSWORD',''),
            'host': os.getenv('DB_HOST','localhost'),
            'port': os.getenv('DB_PORT','5432'),
            'database': os.getenv('DB_NAME','cd')
        }
        # Поиск файлов для указанной даты
        file_list = find_csv_files(download_path_main, date_str, num_files)
        # Группировка и чтение файлов
        grouped_dfs = group_and_read_files(file_list)
        # Проверка дат в столбце "Дата раскр. (действующие док-ты)"
        expected_date = pd.to_datetime(date_str)
        check_date_consistency(grouped_dfs, expected_date)

        # Загружаем данные, получая engine
        engine = load_to_postgresql(date_obj, grouped_dfs, db_config, if_exists_mode='append')

        load_daily_stats(date_obj, grouped_dfs, engine)

        msg = f"Загрузка данных за {date_str} завершена успешно."
        logger.info(msg)
        engine.dispose()
        return msg
    except Exception as ex:
        logger.error(f"Ошибка при обработке {date_str}: {ex}")
        return f"Ошибка при обработке {date_str}: {ex}"

# =====================
# ОСНОВНОЙ БЛОК ЗАПУСКА
# =====================
if __name__ == '__main__':
    # Задаём диапазон дат для обработки
    start_date = datetime.strptime('2024-12-01', '%Y-%m-%d')
    end_date = datetime.strptime('2025-07-31', '%Y-%m-%d')

    # Каталог с выгруженными файлами (download_path_main)
    download_path_main = r'C:\Users\MusinRM\Downloads\railflow_parsing_5_forms_new_2024.12-2025.07'

    # Формируем DataFrame с информацией для каждого отчёта
    dates = pd.date_range(start_date, end_date)
    df = pd.concat([
        pd.DataFrame({'dates': dates, 'otch': 'etr_main_1', 'interval': 12, 'download_path_main': download_path_main}),
        pd.DataFrame({'dates': dates, 'otch': 'etr_main_2', 'interval': 8,  'download_path_main': download_path_main}),
        pd.DataFrame({'dates': dates, 'otch': 'etr_main_2_gr_gr', 'interval': 24,  'download_path_main': download_path_main}),
        pd.DataFrame({'dates': dates, 'otch': 'etr_main_4_cont_length', 'interval': 24, 'download_path_main': download_path_main}),
        pd.DataFrame({'dates': dates, 'otch': 'etr_main_3', 'interval': 24, 'download_path_main': download_path_main}),
        pd.DataFrame({'dates': dates, 'otch': 'etr_main_4_vag', 'interval': 24, 'download_path_main': download_path_main}),
        pd.DataFrame({'dates': dates, 'otch': 'etr_main_4_cont', 'interval': 24, 'download_path_main': download_path_main})
        ], axis=0).sort_values(['dates', 'otch']).reset_index(drop=True)

    # Группировка по дате: для каждого дня формируется пара [date, group_df]
    data_to_process = [[date, group] for date, group in df.groupby(['dates'])]
    cpu = 1
    with mp.Pool(cpu) as pool:
        results = pool.map(final_final, data_to_process)
        for res in results:
            logger.info(res)

    db_config = {
        'user': os.getenv('DB_USER',''),
        'password': os.getenv('DB_PASSWORD',''),
        'host': os.getenv('DB_HOST','localhost'),
        'port': os.getenv('DB_PORT','5432'),
        'database': os.getenv('DB_NAME','cd')
    }
    conn_str = f"postgresql://{db_config['user']}:{db_config['password']}@" \
               f"{db_config['host']}:{db_config['port']}/{db_config['database']}"
    try:
        engine = create_engine(conn_str)
        delete_udplicates(engine)
    except Exception as e:
        raise Exception(f"Ошибка создания engine: {e}") from e
