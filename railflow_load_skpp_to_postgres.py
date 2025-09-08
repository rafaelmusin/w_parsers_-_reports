"""
Загрузка данных RailFlow в таблицы СКПП PostgreSQL.

Назначение:
    Специализированная загрузка данных RailFlow в таблицы СКПП с валидацией.
    Включает обработку CSV-файлов и загрузку в соответствующие таблицы БД.

Переменные окружения:
    DB_USER, DB_PASSWORD, DB_HOST, DB_PORT, DB_NAME - параметры PostgreSQL

Использование:
    python railflow_loading_skpp.py
"""

def final_main(row):
    import pandas as pd
    import time
    import os
    import numpy as np
    from datetime import datetime
    from sqlalchemy import create_engine
    import csv
    from functools import wraps
    from io import StringIO

    ### Функция для загрузки данных
    def psql_insert_copy(table, conn, keys, data_iter):
        """
        Execute SQL statement inserting data

        Parameters
        ----------
        table : pandas.io.sql.SQLTable
        conn : sqlalchemy.engine.Engine or sqlalchemy.engine.Connection
        keys : list of str
            Column names
        data_iter : Iterable that iterates the values to be inserted
        """
        # gets a DBAPI connection that can provide a cursor
        dbapi_conn = conn.connection
        with dbapi_conn.cursor() as cur:
            s_buf = StringIO()
            writer = csv.writer(s_buf)
            writer.writerows(data_iter)
            s_buf.seek(0)

            columns = ', '.join(['"{}"'.format(k) for k in keys])
            if table.schema:
                table_name = '{}.{}'.format(table.schema, table.name)
            else:
                table_name = table.name

            sql = 'COPY {} ({}) FROM STDIN WITH CSV'.format(
                table_name, columns)
            cur.copy_expert(sql=sql, file=s_buf)

    ### Декоратор retry()
    def retry(no_att=False, max_attempts=3, delay=2):
        if no_att:
            def decorator(func):
                @wraps(func)
                def wrapper(*args, **kwargs):
                    while True:
                        try:
                            return func(*args, **kwargs)
                        except Exception as e:
                            print(f"Ошибка: {e}. Повторная попытка...")
                            time.sleep(delay)

                return wrapper

            return decorator
        else:
            def decorator(func):
                @wraps(func)
                def wrapper(*args, **kwargs):
                    attempts = 0
                    while attempts < max_attempts:
                        try:
                            return func(*args, **kwargs)
                        except Exception as e:
                            attempts += 1
                            print(f"Ошибка: {e}. Попытка {attempts} из {max_attempts}...")
                            time.sleep(delay)
                    raise Exception(f"Ошибка: Превышено максимальное количество попыток ({max_attempts}).")

                return wrapper

            return decorator

    # Функция для проверки соединения с базой данных
    @retry(no_att=True)
    def test_connection(engine):
        try:
            engine.connect()
            # return print("Соединение с базой данных установлено")
        except Exception as e:
            return print(f"Ошибка: {e}. Не удалось подключиться к базе данных.")

    # Функция для создания подключения к базе данных
    @retry(no_att=True)
    def base_connection():
        db_config = {
            'user': os.getenv('DB_USER',''),  # имя пользователя
            'pwd': os.getenv('DB_PASSWORD',''),  # пароль
            'host': os.getenv('DB_HOST','localhost'),  # адрес сервера
            'port': os.getenv('DB_PORT','5432'),  # порт подключения
            'db': os.getenv('DB_NAME','cd'),  # название базы данных
            }
        connection_string = 'postgresql+psycopg2://{}:{}@{}:{}/{}'.format(db_config['user'], db_config['pwd'],
                                                                          db_config['host'],
                                                                          db_config['port'], db_config['db'])
        engine = create_engine(connection_string)
        return engine

    ### Подключение к базе
    engine = base_connection()

    # Constants
    rn = row[0]
    row = row[1]
    month_to_load = row['dates']
    download_path = row[2]

    @retry(no_att=True)
    def log_upload(file_path, filename, upload_time, engine, table_load):
        try:
            """Log the upload information to a DataFrame."""
            month_dict = {'янв': 1, 'фев': 2, 'мар': 3, 'апр': 4, 'мая': 5, 'июн': 6, 'июл': 7, 'авг': 8, 'сен': 9,
                          'окт': 10, 'ноя': 11, 'дек': 12}

            df = pd.read_excel(file_path, sheet_name='Отчет', nrows=1)

            date_in_file = df['Unnamed: 1'][0].strip().split(' ')
            date_in_file = datetime(
                int(date_in_file[-2]),
                int(month_dict[date_in_file[-3][0:3]]),
                int(date_in_file[-4])).date()

            date_in_name = datetime(
                int(filename[:-4].split('__')[1].split('.')[0]),
                int(filename[:-4].split('__')[1].split('.')[1]),
                int(filename[:-4].split('__')[1].split('.')[2])).date()

            # Create a dictionary with the log information

            log_data = {
                'date': [date_in_name],
                'filename': [filename],
                'date_in_name': [date_in_name],
                'date_in_file': [date_in_file],
                'load_time': [upload_time],
                'load_status': [table_load]
            }
            # Create a DataFrame from the dictionary
            log_df = pd.DataFrame(log_data)
            # Test the database connection
            test_connection(engine)
            # Insert the log DataFrame into the database
            log_df.to_sql(f'railflow_logs_skpp', engine, if_exists='append', index=False, method=psql_insert_copy)
        except Exception as e:
            print(e)

    @retry(no_att=True)
    def process_document(file_path, filename, engine):
        date_in_name = datetime(
            int(filename[:-4].split('__')[1].split('.')[0]),
            int(filename[:-4].split('__')[1].split('.')[1]),
            int(filename[:-4].split('__')[1].split('.')[2])).date()

        df = pd.read_excel(file_path, sheet_name='Отчет', skiprows=6)[3:]
        df.columns = [
            'index',
            'dor_pogr',  # 'Дорога отправления'
            'reg_pogr',  # 'Регион отправления'
            'stan_pogr',  # 'Станция отправления'
            'name_gr_otpr',  # 'Наименование грузоотправителя'
            'okpo_gr_otpr',  # 'ОКПО грузоотправителя'
            'vid_per',  # 'Вид сообщения'
            'gr_gr',  # 'Наименование группы груза'
            'vid_dop_usl',  # 'Вид дополнительной услуги'
            'dop_usl',  # 'Дополнительная услуга'
            'dor_nazn',  # 'Дорога назначения'
            'stan_nazn',  # 'Станция назначения'
            'punkt_perev',  # 'Пункт перевалки'
            'name_gr_pol',  # 'Наименование грузополучателя'
            'rps',  # 'РПС'
            'plan_vag',  # 'Суточный клиентский план погрузки ваг'
            'plan_t',  # 'Суточный клиентский план погрузки тонн'
            'sogl_dmzi_vag',  # 'Согласовано ДМ ЗИ ваг'
            'sogl_port_vag',  # 'Согласовано портом ваг'
            'sogl_vag',  # 'Согласовано итого ваг'
            'sogl_t',  # 'Согласовано итого тонн'
            'fact_pred_vag',  # 'Факт погрузки с 18-00 до 24-00 по согласованному СКПП предыдущих ж.д. Суток ваг'
            'fact_pred_t',  # 'Факт погрузки с 18-00 до 24-00 по согласованному СКПП предыдущих ж.д. Суток тонн'
            'fact_otch_vag',  # 'Факт погрузки в отч сутки ваг'
            'fact_otch_t',  # 'Факт погрузки в отч сутки тонн'
            'fact_next_vag',  # 'Факт погрузки с 18-00 до 24-00 по согласованному СКПП отчетных ж.д. Суток ваг'
            'fact_next_t',  # 'Факт погрузки с 18-00 до 24-00 по согласованному СКПП отчетных ж.д. Суток тонн'
            'neg_otkl_fact_to_plan',  # 'Отрицательное отклонение факта к согласованному плану'
            'ratio_fact_to_plan',  # '% отклонения факта к согласованному плану'
            'otv_perev',  # 'По ответственности: Перевозчик'
            'otv_otpr',  # 'По ответственности: Грузоотправитель'
            'otv_oper',  # 'По ответственности: Оператор'
            'otv_other'  # 'По ответственности: Другие'
        ]
        df = df.query('index == 0')
        df = (df.drop(['index', 'name_gr_otpr', 'okpo_gr_otpr', 'name_gr_pol'], axis=1))
        df['neg_otkl_fact_to_plan'] = df['neg_otkl_fact_to_plan'].fillna(0)
        df['date'] = pd.to_datetime(date_in_name)

        for col in ['plan_vag', 'plan_t', 'sogl_dmzi_vag', 'sogl_port_vag', 'sogl_vag', 'sogl_t',
                    'fact_pred_vag', 'fact_otch_vag',
                    'fact_next_vag', 'neg_otkl_fact_to_plan',
                    'otv_perev', 'otv_otpr', 'otv_oper', 'otv_other']:
            df[col] = df[col].astype('int')
        for col in ['fact_pred_t', 'fact_otch_t', 'fact_next_t', 'ratio_fact_to_plan']:
            df[col] = df[col].astype('float')

        # Split the DataFrame into smaller chunks
        df_chunks = np.array_split(df, 100)

        # Insert each chunk into the database
        test_connection(engine)
        for chunk in df_chunks:
            chunk.to_sql(f'railflow_skpp', engine, if_exists='append', index=False, method=psql_insert_copy)
            pass

    @retry(no_att=True)
    def main(engine, month_to_load):
        skpp_loaded_files = pd.read_sql('''
                            SELECT DISTINCT filename
                            FROM railflow_logs_skpp
                            WHERE load_status is True
                            ''', engine)
        skpp_loaded_files = list(skpp_loaded_files['filename'])

        documents_path = os.path.join(download_path, str(month_to_load.year), month_to_load.strftime('%Y-%m'))
        loaded_files = os.listdir(documents_path)
        files_to_load = list(set(loaded_files) - set(skpp_loaded_files))
        # Process each file in the directory
        if len(files_to_load) > 0:
            print(f"Файлов к загрузке {len(files_to_load)}")
            for filename in files_to_load:
                print(f"{month_to_load} Приступаю к загрузке файла {filename} {datetime.now()}")
                file_path = os.path.join(documents_path, filename)
                try:
                    process_document(file_path, filename, engine)
                    table_load = True
                    log_upload(file_path, filename, datetime.now(), engine, table_load)
                    print(f"Processed file: {file_path}")
                except Exception as e:
                    table_load = False
                    log_upload(file_path, filename, datetime.now(), engine, table_load)
                    print(f"Error processing file {filename}:  {e}")
        else:
            print(f"Файлов к загрузке {len(files_to_load)}")

    main(engine, month_to_load)

if __name__ == '__main__':
    import pandas as pd
    import multiprocess as mp
    from datetime import datetime, date
    from dateutil.relativedelta import relativedelta
    from sqlalchemy import create_engine

    start_date = datetime(date.today().year, date.today().month, 1) - relativedelta(months=1)
    end_date = date.today() + relativedelta(months=1)

    download_path = r'C:\form_shah\railflow_skpp_new'
    
    dates = pd.date_range(start_date, end_date, freq='m')
    df = pd.concat([
        pd.DataFrame({'dates': dates, 'otch': 'etr_skpp', 'download_path': download_path})
    ], axis=0).sort_values(['dates', 'otch']).reset_index(drop=True)
    df['dates'] = df['dates'].apply(lambda x: datetime(x.year, x.month, 1))
    df = df.sort_values('dates', ascending=False).reset_index(drop=True)
    data_to_process = [row for row in df.iterrows()]

    cpu = 1
    with mp.Pool(cpu) as p:
        # results = p.map(final_final, data_to_process)
        results = list(p.imap(final_main, data_to_process))
        for res in results:
            print(res)


    db_config = {
        'user': os.getenv('DB_USER',''),  # имя пользователя
        'pwd': os.getenv('DB_PASSWORD',''),  # пароль
        'host': os.getenv('DB_HOST','localhost'),  # адрес сервера
        'port': os.getenv('DB_PORT','5432'),  # порт подключения
        'db': os.getenv('DB_NAME','cd'),  # название базы данных
        }
    engine = create_engine('postgresql+psycopg2://{}:{}@{}:{}/{}'.format(db_config['user'], db_config['pwd'],
                                                                         db_config['host'],
                                                                         db_config['port'], db_config['db']))
    engine.execute('REFRESH MATERIALIZED VIEW ih_skpp;')
    engine.execute('REFRESH MATERIALIZED VIEW ih_skpp_adm;')
    engine.execute('REFRESH MATERIALIZED VIEW ih_skpp_gruz;')
    engine.execute('REFRESH MATERIALIZED VIEW ih_skpp_gruz_adm;')
    engine.execute('REFRESH MATERIALIZED VIEW sis_skpp;')
    engine.execute('REFRESH MATERIALIZED VIEW sis_skpp_gruz_w_sng;')
    engine.execute('REFRESH MATERIALIZED VIEW sis_skpp_w_sng;')

