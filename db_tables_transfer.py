"""
Перенос данных между таблицами PostgreSQL.

Назначение:
    Скрипт для переноса и трансформации данных между таблицами в PostgreSQL.
    Включает валидацию и логирование процесса переноса.

Переменные окружения:
    DB_USER, DB_PASSWORD, DB_HOST, DB_PORT, DB_NAME - параметры PostgreSQL

Использование:
    python do_tables_transfer.py
"""

print('---------------------------------------------------------------------------------------------------------------')
from datetime import datetime, timedelta
import os

print('Импортирую библиотеки ' + str(datetime.now()))

# Импорты
import time
import pandas as pd
import numpy as np
from sqlalchemy import create_engine
from datetime import datetime

print('Импортировал библиотеки ' + str(datetime.now()))

# Подготовка
print('Создаю подключение к базе, объявляю функции ' + str(datetime.now()))
# Создание подключения по протоколу sqlalqchemy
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

print('Создал подключение к базе ' + str(datetime.now()))

print('Приступаю к трансферу данных ' + str(datetime.now()))

if pd.read_sql('SELECT COUNT(*) FROM temp_do_6vc_ras_vag', con=engine).values[0][0] > 0:
    try:
        print('Трансфер temp_do_6vc_ras_vag начался ' + str(datetime.now()))
        engine.execute('''
        INSERT INTO do_6vc_ras_vag (mnemocode, dt_oper, cat_prost, train_num, train_id, vag_num, road_code, stan_code, date)
        SELECT DISTINCT spm.code::smallint as mnemocode,
               CASE WHEN dt_oper is null then lag(dt_oper) over (partition by vag_num, stan_code order by vag_num, dt_oper) ELSE dt_oper END::timestamp dt_oper,
               CASE WHEN cat_prost is null then 0 ELSE scp.cat_prost_code END::smallint cat_prost,
               train_num::smallint,
               train_id::bigint,
               vag_num::integer,
               road_code::smallint,
               stan_code::integer,
               date::date
        FROM temp_do_6vc_ras_vag dov
        LEFT JOIN (SELECT DISTINCT code, mnemocode FROM sp_mnemocode WHERE mnemocode is not null) spm USING (mnemocode)
        LEFT JOIN sp_cat_prost scp on dov.cat_prost = scp.cat_prost_name
        ON CONFLICT (mnemocode, dt_oper, cat_prost, train_num, train_id, vag_num, road_code, stan_code) DO UPDATE SET date = GREATEST(do_6vc_ras_vag.date, EXCLUDED.date);
        ''')
        engine.execute('''
        TRUNCATE TABLE temp_do_6vc_ras_vag;
        ''')
        print('Трансфер temp_do_6vc_ras_vag завершился ' + str(datetime.now()))
    except Exception as e:
        print(f'Ошибка: {e}')
else:
    print('Таблица temp_do_6vc_ras_vag пустая ' + str(datetime.now()))

if pd.read_sql('SELECT COUNT(*) FROM temp_do_6vc_tr_b_per', con=engine).values[0][0] > 0:
    try:
        print('Трансфер temp_do_6vc_tr_b_per начался ' + str(datetime.now()))
        engine.execute('''
        INSERT INTO do_6vc_tr_b_per (vag_num, all_prost, beg_prost, beg_mnemocode, end_prost, end_mnemocode, prost_bper_zad, road_code, stan_code, date)
        SELECT DISTINCT
            vag_num::integer,
            all_prost::real,
            beg_prost::timestamp,
            spm1.code::smallint as beg_mnemocode,
            end_prost::timestamp,
            spm2.code::smallint as end_mnemocode,
            prost_bper_zad::real,
            road_code::smallint,
            stan_code::integer,
            date::date
        FROM temp_do_6vc_tr_b_per db
        LEFT JOIN (SELECT DISTINCT code, mnemocode FROM sp_mnemocode WHERE mnemocode is not null) spm1 on db.beg_mnemocode = spm1.mnemocode
        LEFT JOIN (SELECT DISTINCT code, mnemocode FROM sp_mnemocode WHERE mnemocode is not null) spm2 on db.end_mnemocode = spm2.mnemocode
        ON CONFLICT (vag_num, all_prost, beg_prost, beg_mnemocode, end_prost, end_mnemocode, prost_bper_zad, road_code, stan_code) DO UPDATE SET date = GREATEST(do_6vc_tr_b_per.date, EXCLUDED.date);
        ''')
        engine.execute('''
        TRUNCATE TABLE temp_do_6vc_tr_b_per;
        ''')
        print('Трансфер temp_do_6vc_tr_b_per завершился ' + str(datetime.now()))
    except Exception as e:
        print(f'Ошибка: {e}')
else:
    print('Таблица temp_do_6vc_tr_b_per пустая ' + str(datetime.now()))

if pd.read_sql('SELECT COUNT(*) FROM temp_do_6vc_tr_s_per', con=engine).values[0][0] > 0:
    try:
        print('Трансфер temp_do_6vc_tr_s_per начался ' + str(datetime.now()))
        engine.execute('''
        INSERT INTO do_6vc_tr_s_per (vag_num, all_prost, beg_prost, beg_mnemocode, end_prost, end_mnemocode, road_code, stan_code, date)
        SELECT DISTINCT
            vag_num::integer,
            all_prost::real,
            beg_prost::timestamp,
            spm1.code::smallint as beg_mnemocode,
            end_prost::timestamp,
            spm2.code::smallint as end_mnemocode,
            road_code::smallint,
            stan_code::integer,
            date::date
        FROM temp_do_6vc_tr_s_per db
        LEFT JOIN (SELECT DISTINCT code, mnemocode FROM sp_mnemocode WHERE mnemocode is not null) spm1 on db.beg_mnemocode = spm1.mnemocode
        LEFT JOIN (SELECT DISTINCT code, mnemocode FROM sp_mnemocode WHERE mnemocode is not null) spm2 on db.end_mnemocode = spm2.mnemocode
        ON CONFLICT (vag_num, all_prost, beg_prost, beg_mnemocode, end_prost, end_mnemocode, road_code, stan_code) DO UPDATE SET date = GREATEST(do_6vc_tr_s_per.date, EXCLUDED.date);
        ''')
        engine.execute('''
        TRUNCATE TABLE temp_do_6vc_tr_s_per;
        ''')
        print('Трансфер temp_do_6vc_tr_s_per завершился ' + str(datetime.now()))
    except Exception as e:
        print(f'Ошибка: {e}')
else:
    print('Таблица temp_do_6vc_tr_s_per пустая ' + str(datetime.now()))

if pd.read_sql('SELECT COUNT(*) FROM temp_do_6vc_tr_mest', con=engine).values[0][0] > 0:
    try:
        print('Трансфер temp_do_6vc_tr_mest начался ' + str(datetime.now()))
        engine.execute('''
        INSERT INTO do_6vc_tr_mest (vag_num, all_beg, all_prost, all_end, obs_resprzd, obs_respsobs, obs_otst, neobs_all_beg, neobs_all_prost, neobs_all_end, neobs_resprzd, neobs_respsobs, road_code, stan_code, date)
        SELECT DISTINCT
            vag_num::integer,
            all_beg::timestamp,
            all_prost::real,
            all_end::timestamp,
            obs_resprzd::real,
            obs_respsobs::real,
            obs_otst::real,
            COALESCE(neobs_all_beg, '2000-01-01 00:00:00.000000')::timestamp neobs_all_beg,
            neobs_all_prost::real,
            COALESCE(neobs_all_end, '2000-01-01 00:00:00.000000')::timestamp neobs_all_end,
            neobs_resprzd::real,
            neobs_respsobs::real,
            road_code::smallint,
            stan_code::integer,
            date::date
        FROM temp_do_6vc_tr_mest
        ON CONFLICT (vag_num, all_beg, all_prost, all_end, obs_resprzd, obs_respsobs, obs_otst, neobs_all_beg, neobs_all_prost, neobs_all_end, neobs_resprzd, neobs_respsobs, road_code, stan_code) DO UPDATE SET date = GREATEST(do_6vc_tr_mest.date, EXCLUDED.date);

        ''')
        engine.execute('''
        TRUNCATE TABLE temp_do_6vc_tr_mest;
        ''')
        print('Трансфер temp_do_6vc_tr_mest завершился ' + str(datetime.now()))
    except Exception as e:
        print(f'Ошибка: {e}')
else:
    print('Таблица temp_do_6vc_tr_mest пустая ' + str(datetime.now()))

print('Приступаю к очистке логов ' + str(datetime.now()))

tables_to_clean = ['logs_do_6vc','logs_do_6vc_new','logs_do_6vc_ras','logs_do_6vc_ras_vag','logs_do_24vc','logs_go_7','logs_temp_do_6vc']

for table_to_clean in tables_to_clean:
    if pd.read_sql(f"SELECT * FROM {table_to_clean} WHERE date::date < '{str(datetime.now()-timedelta(10))[0:10]}'", con=engine).shape[0] > 0:
        try:
            print(f'Очищение логов таблицы {table_to_clean} началось ' + str(datetime.now()))
            engine.execute(f'''
            DELETE FROM {table_to_clean} WHERE date::date < '{str(datetime.now()-timedelta(10))[0:10]}'
            ''')
            print(f'Очищение логов таблицы {table_to_clean} завершилось ' + str(datetime.now()))
        except Exception as e:
            print(f'Ошибка: {e}')
    else:
        print(f'Нет логов в таблице {table_to_clean} к удалению ' + str(datetime.now()))

engine.dispose()

print('Завершил всю работу ' + str(datetime.now()))
print()
print('---------------------------------------------------------------------------------------------------------------')

