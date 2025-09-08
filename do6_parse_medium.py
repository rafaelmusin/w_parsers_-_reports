"""
Парсер данных со средним интервалом обработки.

Назначение:
    Парсинг данных с использованием Selenium Edge с средним интервалом ожидания.
    Баланс между скоростью и надёжностью обработки.

Переменные окружения:
    DB_USER, DB_PASSWORD, DB_HOST, DB_PORT, DB_NAME - параметры PostgreSQL
    MSEDGEDRIVER_PATH - путь к msedgedriver

Использование:
    python do_parcing_6_middle.py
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

    @retry(no_att=True)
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

    @retry(no_att=True)
    def base_connection():
        engine = create_engine_instance()
        engine = test_connection(engine)
        return engine

    # Функция для загрузки словаря колонок
    @retry(no_att=True)
    def f_df_slovar(engine):
        engine = test_connection(engine)
        slovar = pd.read_sql(f"""
            SELECT table_name, column_name, ordinal_position
            FROM information_schema.columns
            WHERE table_schema = 'public'
            ORDER BY table_name, ordinal_position
            """, engine)
        return slovar

    def user_settings():
        params = {
            'musinrm':[0,10, os.getenv('DB_HOST','localhost'),'musinrm', 'msedgedriver126'],
        }
        user_login = params[os.getlogin()][3]
        user_bdriver = params[os.getlogin()][4]
        user_host = params[os.getlogin()][2] #закоментить
        # user_df_slice = [params[os.getlogin()][0],params[os.getlogin()][1]] #закоментить
        return user_login, user_bdriver, user_host

    # Функция для выполнения входа в систему через WebDriver
    @retry(no_att=True)
    def login_func(driver):
        driver.get(os.getenv('DO6_URL', ''))
        if driver.title.startswith('ДО-6'):
            return driver
        else:
            raise Exception('Не удалось открыть ДО-6: проверьте DO6_URL')

    @retry()
    def fetch_data(driver, row, formatted_date, url):
        try:
            driver.get(url.format(stancode=row['stan_code'], formatted_date=formatted_date, roadcode=row['road_code']))
            # print(f"Загружен URL: {url.format(stancode=row['stan_code'], formatted_date=formatted_date, roadcode=row['road_code'])}")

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

    @retry()
    def transform_data(driver, row, slovar, table_name, current_date):
        if driver is not None:
            table_element = driver.find_element(By.XPATH, '(//*[@id="tableForPack"])[2]')

            table_html = table_element.get_attribute("outerHTML")
            df = pd.read_html(StringIO(table_html), thousands='', decimal=',')[0].iloc[:, 1:]
            df.columns = [i[-1] for i in df.columns.values]
            df = df.assign(road_code=int(row['road_code']),
                           stan_code=int(row['stan_code']),
                           date=current_date)
            df.columns = slovar[slovar['table_name'] == table_name]['column_name']
            return df
        else:
            return pd.DataFrame()

    # Функция для сохранения данных в базу
    @retry()
    def save_data_to_db(df, engine, table_name):
        engine = test_connection(engine)
        if not df.empty:
            df.to_sql(table_name, engine, if_exists='append', index=False)
        else:
            pass

    # Функция для сохранения логов
    @retry()
    def save_log(engine, table_name, counter, current_date, road_code, stan_code, elapsed_time, table_ex):
        engine = test_connection(engine)
        log_df = pd.DataFrame(zip([table_name], [counter], [current_date], [road_code], [stan_code],
                                  [elapsed_time], [datetime.now()], [table_ex]),
                              columns=['table', 'counter', 'date', 'road_code', 'stan_code', 'secs', 'current_time', 'table_ex'])
        log_df.to_sql('logs_do_6vc_ras', engine, if_exists='append', index=False)

    @retry(max_attempts=10)
    def etl_do_6vc_3_tables(lst, engine, user_bdriver):
        if lst[0].shape[0] > 0:
            print(f'Длина df:  {lst[0].shape[0]}')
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

            cService = EdgeService(executable_path=f'c:\\do\\{user_bdriver}.exe')
            driver = webdriver.Edge(service=cService, options=options)
            driver = login_func(driver)

            slovar = f_df_slovar(engine)
            counter = 1

            for index, row in df_to_load.iterrows():
                current_date = row['date']
                start_secs = time.time()
                formatted_date = f"{current_date.year}-{str(current_date.month).zfill(2)}-{str(current_date.day).zfill(2)}"

                # try:
                driver_url = fetch_data(driver, row, formatted_date, url)
                try:
                    df = transform_data(driver_url, row, slovar, table_name, current_date)
                    table_ex = not df.empty
                    save_data_to_db(df, engine, table_name)
                    save_log(engine, table_name, counter, current_date, int(row['road_code']), int(row['stan_code']), time.time() - start_secs, table_ex)
                except Exception as e:
                    print(e)
                    df = pd.DataFrame()
                    table_ex = not df.empty
                    save_data_to_db(df, engine, table_name)
                    save_log(engine, table_name, counter, current_date, int(row['road_code']), int(row['stan_code']), time.time() - start_secs, table_ex)

                counter += 1

            if driver is not None:
                print("Закрываю driver")
                driver.quit()
            return print('Успешно обработал часть данных')
        else:
            print('Таблица к загрузке пустая')


    user_login, user_bdriver, user_host = user_settings()

    engine = base_connection()
    print('Создал подключение к базе ' + str(datetime.now()))

    to_load_base = to_load_base_main
    print(f'Получил таблицу к загрузке: {to_load_base[0].shape}')

    etl_do_6vc_3_tables(to_load_base, engine, user_bdriver)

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
                SELECT t.stan_name_0,
                       t.vags,
                       t.date,
                       CASE WHEN length(t.road_code::text) = 1 THEN '0' || t.road_code::text ELSE t.road_code::text END::text AS road_code,
                       t.stan_name,
                       CASE WHEN length(t.stan_code::text) = 5 THEN '0' || t.stan_code::text ELSE t.stan_code::text END::text AS stan_code,
                       t.load_table_name
                FROM (
                         SELECT * FROM (
                                           (SELECT vc.stan_name as stan_name_0,trans_vag_bper as vags,date,sp.road_code,sp.stan_name,sp.stan_code, 'b_per' as load_table_name
                                            FROM do_6vc_main_os vc
                                                     LEFT JOIN (SELECT DISTINCT road_code, stan_name, stan_code FROM dorstan WHERE load_date = '{str(datetime.now()-timedelta(1))[0:10]}') as sp on vc.stan_name = sp.stan_name and vc.road_code = sp.road_code
                                            WHERE sp.stan_name is not null and (trans_vag_bper!=0 or trans_vag_per!=0 or mest_vag_all!=0) and date > '2023-11-01'
                                            UNION
                                            SELECT vc.stan_name as stan_name_0, trans_vag_per as vags,date,sp.road_code,sp.stan_name,sp.stan_code, 's_per' as load_table_name
                                            FROM do_6vc_main_os vc
                                                     LEFT JOIN (SELECT DISTINCT road_code, stan_name, stan_code FROM dorstan WHERE load_date = '{str(datetime.now()-timedelta(1))[0:10]}') as sp on vc.stan_name = sp.stan_name and vc.road_code = sp.road_code
                                            WHERE sp.stan_name is not null and (trans_vag_bper!=0 or trans_vag_per!=0 or mest_vag_all!=0) and date > '2023-11-01'
                                            UNION
                                            SELECT vc.stan_name as stan_name_0, mest_vag_all as vags,date,sp.road_code,sp.stan_name,sp.stan_code, 'mest' as load_table_name
                                            FROM do_6vc_main_os vc
                                                     LEFT JOIN (SELECT DISTINCT road_code, stan_name, stan_code FROM dorstan WHERE load_date = '{str(datetime.now()-timedelta(1))[0:10]}') as sp on vc.stan_name = sp.stan_name and vc.road_code = sp.road_code
                                            WHERE sp.stan_name is not null and (trans_vag_bper!=0 or trans_vag_per!=0 or mest_vag_all!=0) and date > '2023-11-01')
                                       ) t
                         WHERE vags > 0
                         ORDER BY date
                     ) t
                         LEFT JOIN (
                                    SELECT DISTINCT date::date, road_code, stan_code, table_ex,
                                                    case
                                                        when "table" like '%%mest' then 'mest'
                                                        when "table" like '%%b_per' then 'b_per'
                                                        when "table" like '%%s_per' then 's_per'
                                                        end load_table_name
                                    FROM logs_do_6vc_ras
                                    WHERE table_ex=True
                                    ) t2 USING (date, road_code, stan_code, load_table_name)
                WHERE table_ex=False or table_ex is Null and date >= '{str(datetime.now()-timedelta(2))[0:10]}'-- and date <=  '2024-06-06'
                ORDER BY date DESC
            """, engine)

    to_load = to_load_base

    data_to_process = ([[np.array_split(to_load[(to_load['load_table_name'] == 'b_per')], cpu)[i],
                         os.getenv('DO6_REF_URL', ""),
                         'temp_do_6vc_tr_b_per'] for i in range(cpu)] +
                       [[np.array_split(to_load[(to_load['load_table_name'] == 's_per')], cpu)[i],
                         os.getenv('DO6_REF_URL2', ""),
                         'temp_do_6vc_tr_s_per'] for i in range(cpu)] +
                       [[np.array_split(to_load[(to_load['load_table_name'] == 'mest')], cpu)[i],
                         os.getenv('DO6_REF_URL3', ""),
                         'temp_do_6vc_tr_mest'] for i in range(cpu)])
    engine.dispose()
    return data_to_process

if __name__ == '__main__':
    import multiprocess as mp
    cpu = mp.cpu_count() - 1
    num_runs = 5

    for run in range(num_runs):
        print(f'Загрузка № {run}')
        data_to_process  =  prepare_data(cpu)
        with mp.Pool(cpu) as p:
            results = p.map(final_func, data_to_process)
            for res in results:
                print(res)


