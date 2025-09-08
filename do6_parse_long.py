"""
Парсер данных с длинным интервалом обработки.

Назначение:
    Парсинг данных с использованием Selenium Edge с длинным интервалом ожидания.
    Максимальная надёжность для обработки больших объёмов данных.

Переменные окружения:
    DB_USER, DB_PASSWORD, DB_HOST, DB_PORT, DB_NAME - параметры PostgreSQL
    MSEDGEDRIVER_PATH - путь к msedgedriver

Использование:
    python do_parcing_6_long.py
"""

def final_func(to_load_base_main):
    import time
    import pandas as pd
    from datetime import datetime
    from sqlalchemy import create_engine
    from selenium import webdriver
    from selenium.webdriver.common.by import By
    from selenium.webdriver.edge.options import Options
    from selenium.webdriver.edge.service import Service as EdgeService
    from functools import wraps
    import asyncio
    import os
    from io import StringIO

    # Декоратор для повторного выполнения функции в случае возникновения исключения.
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

    def create_engine_instance():
        from importlib import reload
        import constants
        constants = reload(constants)

        # создаем подключение к базе
        db_config = {
            'user': constants.CONN_PARAMS['user'],  # имя пользователя
            'pwd': constants.CONN_PARAMS['password'],  # пароль
            'host': constants.CONN_PARAMS['host'],  # адрес сервера
            'port': constants.CONN_PARAMS['port'],  # порт подключения
            'db': constants.CONN_PARAMS['database'],  # название базы данных
        }

        connection_string = 'postgresql+psycopg2://{}:{}@{}:{}/{}'.format(
            db_config['user'], db_config['pwd'], db_config['host'], db_config['port'], db_config['db']
        )
        return create_engine(connection_string)

    # @retry(no_att=True)
    def test_connection(engine):
        for attempt in range(10):
            try:
                engine.connect()
                return engine
                break
            except Exception as e:
                time.sleep(10)
                engine = create_engine_instance()  # Update the global engine variable
                return engine
        else:
            raise ConnectionError("Failed to connect to the database")

    # @retry(no_att=True)
    def base_connection():
        engine = create_engine_instance()
        engine = test_connection(engine)
        return engine

    def login_func(driver):
        driver.get(os.getenv('DO6_URL', ''))
        if driver.title.startswith('ДО-6'):
            return True
        return False

    def user_settings():
        params = {
            'musinrm':[0,10, os.getenv('DB_HOST','localhost'),'musinrm', 'msedgedriver129'],
            'DobryninaEA':[10,20, os.getenv('DB_HOST','localhost'),'DobryninaEA','msedgedriver124']
        }
        user_login = params[os.getlogin()][3]
        user_bdriver = params[os.getlogin()][4]
        user_host = params[os.getlogin()][2] #закоментить
        # user_df_slice = [params[os.getlogin()][0],params[os.getlogin()][1]] #закоментить
        return user_login, user_bdriver, user_host

    def fetch_data(driver, row, url):
        try:
            driver.get(url.format(vagnum=row['vag_num'], roadcode=row['road_code'], stancode=row['stan_code']))
            # print(f"Загружен URL: {url.format(vagnum=['vag_num'], roadcode=row['road_code'], stancode=row['stan_code'])}")

            err_mess = driver.find_elements(By.XPATH, "//font[contains(text(), 'ПО ЗАДАННЫМ ВХОДНЫМ ПАРАМЕТРАМ НЕТ ДАННЫХ!')]")
            len_check = len(err_mess)

            # print(f'Длина проверочного поля: {len_check}')
            if len_check == 0:
                return driver
            else:
                print(driver.find_element(By.XPATH, "//font[contains(text(), 'ПО ЗАДАННЫМ ВХОДНЫМ ПАРАМЕТРАМ НЕТ ДАННЫХ!')]").text)
                return None
        except Exception as e:
            print(f"Ошибка при обработке: {e}")
            return None

    def transform_data(driver, row, current_date):
        if driver is not None:
            table_element = driver.find_element(By.ID, "tableForPack")

            table_html = table_element.get_attribute("outerHTML")
            df = pd.read_html(StringIO(table_html), thousands='', encoding='cp1251')[0]
            df.columns = ['stan_name_bad','mnemocode','dt_oper','cat_prost','train_num','train_id']
            df = df.assign(vag_num = lambda x: int(row['vag_num']),
                           road_code = lambda x: int(row['road_code']),
                           stan_code = lambda x: row['stan_code'],
                           date = lambda x: current_date)
            df['stan_name_bad'] = df['stan_name_bad'].fillna('no')
            max_dt_oper = df[~df['dt_oper'].isnull()]['dt_oper'].max()
            df['dt_oper'] = df['dt_oper'].fillna(max_dt_oper)

            return df
        else:
            return pd.DataFrame()

    # Функция для сохранения данных в базу
    def save_data_to_db(df, engine, table_name):
        engine = test_connection(engine)
        if not df.empty:
            df.to_sql(table_name, engine, if_exists='append', index=False)
            # return print(f'Поток: {report_num}. Данные отправлены в базу')
            # return print(f'Данные отправлены в базу')
        else:
            # return print(f'Поток: {report_num}. Данные пустые')
            # return print(f'Данные пустые')
            pass

    # Функция для сохранения логов
    def save_log(engine, table_name, counter, current_date, road_code, stan_code, vag_num, elapsed_time, table_ex,
                 start_secs, user_login, end_secs_driver, start_secs_driver, end_secs_df, start_secs_df, end_secs_df_to_sql,
                 start_secs_df_to_sql, start_secs_log_to_sql):
        engine = test_connection(engine)
        log_df = pd.DataFrame(zip([table_name], [counter], [current_date], [road_code], [stan_code],
                                  [time.time() - start_secs],[datetime.now()],
                                  [table_ex],[vag_num],[user_login],
                                  [end_secs_driver - start_secs_driver],[end_secs_df - start_secs_df],[end_secs_df_to_sql - start_secs_df_to_sql],[time.time() - start_secs_log_to_sql]),
                              columns=['table','counter','date','road_code','stan_code','secs','current_time','table_ex', 'vag_num', 'comp','secs_driver',
                                       'secs_df','secs_df_to_sql','secs_log_to_sql'])

        log_df.to_sql('logs_do_6vc_ras_vag', engine, if_exists='append', index=False)

    def etl_do_6vc_3_tables(lst, engine, user_login, user_bdriver):
        if lst[0].shape[0] > 0:
            print(f'Длина df в потоке:  {lst[0].shape[0]}')
            df_to_load = lst[0]
            url = lst[1]
            table_name = lst[2]

            options = Options()
            options.add_argument('--headless')
            options.add_argument('--no-sandbox')
            options.add_argument('--disable-gpu')
            options.add_argument('--disable-extensions')
            options.add_argument('--disable-web-security')
            options.add_argument('--disable-webgl')

            cService = EdgeService(executable_path=f'c:\\do\\msedgedriver129.exe')
            driver = webdriver.Edge(service=cService, options=options)
            driver = login_func(driver)

            def etl_vag_as(row, engine):
                counter = 1
                current_date = row['date']
                start_secs = time.time()

                start_secs_driver = time.time()
                driver_url = fetch_data(driver, row, url)
                end_secs_driver = time.time()


                try:
                    start_secs_df = time.time()
                    df = transform_data(driver_url, row, current_date)
                    end_secs_df = time.time()
                    table_ex = not df.empty

                    start_secs_df_to_sql =  time.time()
                    save_data_to_db(df, engine, table_name)
                    end_secs_df_to_sql = time.time()

                    start_secs_log_to_sql = time.time()
                    save_log(engine, table_name, counter, current_date, int(row['road_code']), int(row['stan_code']), int(row['vag_num']),
                             time.time() - start_secs, table_ex,
                             start_secs, user_login, end_secs_driver, start_secs_driver, end_secs_df, start_secs_df, end_secs_df_to_sql, start_secs_df_to_sql, start_secs_log_to_sql)
                except Exception as e:
                    print(e)
                    start_secs_df = time.time()
                    df = pd.DataFrame()
                    end_secs_df = time.time()
                    table_ex = not df.empty

                    start_secs_df_to_sql =  time.time()
                    save_data_to_db(df, engine, table_name)
                    end_secs_df_to_sql = time.time()

                    start_secs_log_to_sql = time.time()
                    save_log(engine, table_name, counter, current_date, int(row['road_code']), int(row['stan_code']), int(row['vag_num']),
                             time.time() - start_secs, table_ex,
                             start_secs, user_login, end_secs_driver, start_secs_driver, end_secs_df, start_secs_df, end_secs_df_to_sql, start_secs_df_to_sql, start_secs_log_to_sql)
                counter += 1

            list_of_df_to_load = [row for index, row in df_to_load.iterrows()]

            def async_etl(engine):
                for df_to_load in list_of_df_to_load:
                    etl_vag_as(df_to_load, engine)
            async_etl(engine)

            if driver is not None:
                print("Закрываю driver")
                driver.quit()

        else:
            print('Таблица к загрузке пустая')

        return print('Успешно обработал часть данных')

    user_login, user_bdriver, user_host = user_settings()

    engine = base_connection()
    print('Создал подключение к базе ' + str(datetime.now()))

    to_load_base = to_load_base_main
    print(f'Получил таблицу к загрузке: {to_load_base[0].shape}')

    etl_do_6vc_3_tables(to_load_base, engine, user_login, user_bdriver)

    print("Закрываю engine")
    engine.dispose()

    return print('Успешно обработал все данные')

def prepare_data(cpu):
    from datetime import datetime, timedelta
    import time
    import pandas as pd
    import numpy as np
    from sqlalchemy import create_engine
    from datetime import datetime
    import multiprocess as mp

    from importlib import reload
    import constants
    constants = reload(constants)


    # создаем подключение к базе
    db_config = {
        'user': constants.CONN_PARAMS['user'],  # имя пользователя
        'pwd': constants.CONN_PARAMS['password'],  # пароль
        'host': constants.CONN_PARAMS['host'],  # адрес сервера
        'port': constants.CONN_PARAMS['port'],  # порт подключения
        'db': constants.CONN_PARAMS['database'],  # название базы данных
    }

    connection_string = 'postgresql+psycopg2://{}:{}@{}:{}/{}'.format(
        db_config['user'], db_config['pwd'], db_config['host'], db_config['port'], db_config['db']
    )
    engine = create_engine(connection_string)

    to_load_base = pd.read_sql(f"""
                SELECT DISTINCT
                  t1.vag_num,
                  CASE WHEN length(t1.road_code::text) = 1 THEN '0' || t1.road_code::text ELSE t1.road_code::text END::text AS road_code,
                  CASE WHEN length(t1.stan_code::text) = 5 THEN '0' || t1.stan_code::text ELSE t1.stan_code::text END::text AS stan_code,
                  t1.date::date
--                   , t2.table_ex --закоментить
--                 FROM (SELECT * FROM do_6vc_ras WHERE date='{str(datetime.now()-timedelta(1))[0:10]}') t1
                FROM (SELECT * FROM temp_do_6vc_ras WHERE date='{str(datetime.now()-timedelta(1))[0:10]}') t1
                LEFT JOIN (SELECT DISTINCT date::date, road_code, stan_code, vag_num, table_ex
                      FROM logs_do_6vc_ras_vag
                      WHERE table_ex=True and "current_time"::date='{str(datetime.now())[0:10]}') t2 USING (date, road_code, stan_code, vag_num)
                WHERE 1=1 
                    and (table_ex=False or table_ex is Null) --раскоментить
                ORDER BY stan_code DESC, vag_num DESC
            """, engine)

    to_load = to_load_base

    print(f"Длина DF: {to_load.shape[0]}")


    data_to_process = (
        [[np.array_split(to_load[(to_load['load_table_name'] == 'b_per')], cpu)[i],
          os.getenv('DO6_REF_URL1', ""),
          'temp_do_6vc_tr_b_per'] for i in range(cpu)] +
        [[np.array_split(to_load[(to_load['load_table_name'] == 's_per')], cpu)[i],
          os.getenv('DO6_REF_URL2', ""),
          'temp_do_6vc_tr_s_per'] for i in range(cpu)] +
        [[np.array_split(to_load[(to_load['load_table_name'] == 'r_park')], cpu)[i],
          os.getenv('DO6_REF_URL3', ""),
          'temp_do_6vc_tr_r_park'] for i in range(cpu)] +
        [[np.array_split(to_load[(to_load['load_table_name'] == 'vag_oper')], cpu)[i],
          os.getenv('DO6_REF_URL4', ""),
          'temp_do_6vc_tr_vag_oper'] for i in range(cpu)]
    )
    engine.dispose()
    return data_to_process

if __name__ == '__main__':
    import multiprocess as mp
    import subprocess
    # cpu = int(mp.cpu_count()-1)

    cpu = 8
    print(f'CPU {cpu}/{mp.cpu_count()}')
    num_runs = 6

    for run in range(num_runs):
        print(f'Загрузка № {run}')
        data_to_process  =  prepare_data(cpu)
        with mp.Pool(cpu) as p:
            results = p.map(final_func, data_to_process)
            for res in results:
                print(res)
    try:
        subprocess.run(["taskkill", "/F", "/IM", "msedge.exe"], check=True)
        print("Процесс msedge.exe завершен")
    except subprocess.CalledProcessError as e:
        print(f"Произошла ошибка при завершении процесса: {e}")
