"""
Генератор шахматок для анализа погрузки железных дорог.

Назначение:
    Создание горизонтальных шахматок с анализом погрузки по дорогам погрузки/назначения.
    Поддерживает различные периоды (сутки, срезы, с начала месяца) и типы данных (вагоны/тонны).
    Включает сравнение с АППГ и ППТГ.

Переменные окружения:
    DB_USER, DB_PASSWORD, DB_HOST, DB_PORT, DB_NAME - параметры подключения к PostgreSQL
    FORM_SHAH_ROOT - корневая директория для шаблонов и результатов

Использование:
    python big_shah_new_final_NEW_final.py
"""

import logging
import sys
logging.basicConfig(level=logging.INFO, handlers=[logging.StreamHandler(sys.stdout)])
from functools import wraps
import time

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

@retry(no_att=True)
def shah_hor_new(otch_date, vag_or_t = 'vag', mean_or_sum = 'mean', file_path = '', ros_sng = '', shablon_file_name = None):
    try:
        ## Импорты
        import pandas as pd
        import numpy as np
        import matplotlib.pyplot as plt
        import os
        from datetime import datetime, timedelta, date
        from dateutil.relativedelta import relativedelta
        import shutil
        from openpyxl import load_workbook
        #from sklearn.preprocessing import MinMaxScaler
        from sqlalchemy import create_engine
        import logging

        vid_otch_dict = {
            'сутки': 'Суточный анализ',
            # 'пр. неделя': 'Анализ пятница-четверг',
            'срез 3 дн.': 'Анализ накопительно 3 дня',
            'срез 7 дн.': 'Анализ накопительно 7 дней',
            'срез 10 дн.': 'Анализ накопительно 10 дней',
            'с н.м.': 'Исполнение с начала месяца',
        }

        def form_shah(period_type, otch_date, vag_or_t = vag_or_t, mean_or_sum = mean_or_sum, vid_otch_dict = vid_otch_dict): # vag_or_t -> 'vag' | 't'
            # задаем параметры для выгрузки тонн или вагонов
            if vag_or_t == 'vag':
                table = 'sis_skpp'
            elif vag_or_t == 't':
                table = f'ih_skpp{ros_sng}'

            # подключение к базе
            try:
                if os.getlogin() == 'musinrm':
                    user_host = 'localhost'
                else:
                    user_host = 'localhost'
            except:
                user_host = 'localhost'

            db_config = {
                'user': os.getenv('DB_USER', ''),
                'pwd': os.getenv('DB_PASSWORD', ''),
                'host': os.getenv('DB_HOST', user_host),
                'port': os.getenv('DB_PORT', '5432'),
                'db': os.getenv('DB_NAME', 'cd'),
            }
            engine = create_engine('postgresql+psycopg2://{}:{}@{}:{}/{}'.format(db_config['user'], db_config['pwd'],
                                                                                 db_config['host'],
                                                                                 db_config['port'], db_config['db']))

            ## Определяем интервал дат. АППГ, ППТГ теперь только в snm
            def otch_dates(period_type='', date=None):
                def is_last_day_of_month(date):
                    date = pd.to_datetime(date)
                    next_day = date + timedelta(days=1)
                    return next_day.month != date.month

                if period_type == 'с н.м.':
                    end_date = pd.to_datetime(date)
                    start_date = end_date.replace(day=1)
                elif period_type == 'сутки':
                    start_date = pd.to_datetime(date)
                    end_date = pd.to_datetime(date)

                elif period_type == 'срез 3 дн.':
                    end_date = pd.to_datetime(date)
                    start_date = end_date - timedelta(days=3)
                elif period_type == 'срез 7 дн.':
                    end_date = pd.to_datetime(date)
                    start_date = end_date - timedelta(days=7)
                elif period_type == 'срез 10 дн.':
                    end_date = pd.to_datetime(date)
                    start_date = end_date - timedelta(days=10)

                elif period_type == 'interval':
                    start_date = pd.to_datetime(date[0])
                    end_date = pd.to_datetime(date[1])
                else:
                    raise ValueError('No such period_type!')

                if is_last_day_of_month(pd.to_datetime(date)):
                    start_pptg = start_date - relativedelta(months=1)
                    end_pptg = end_date - relativedelta(months=1)
                else:
                    start_pptg = start_date - relativedelta(months=1)
                    end_pptg = (end_date - relativedelta(months=1)).replace(day=1) + relativedelta(months=1) - timedelta(days=1)
                start_appg = start_date - relativedelta(years=1)
                end_appg = end_date - relativedelta(years=1)

                return start_date, end_date, start_appg, end_appg, start_pptg, end_pptg

            start_date, end_date, start_appg, end_appg, start_pptg, end_pptg = otch_dates(period_type, otch_date)

            vid_otch_ru = vid_otch_dict[period_type]

            if period_type == 'с н.м.':
                print(
                    f'Дата начала ТП   {start_date}',
                    f'Дата конца  ТП   {end_date}',
                    f'Дата начала АППГ {start_appg}',
                    f'Дата конца  АППГ {end_appg}',
                    f'Дата начала ППТГ {start_pptg}',
                    f'Дата конца  ППТГ {end_pptg}',
                    sep='\n')
            else:
                print(
                    f'Дата начала ТП   {start_date}',
                    f'Дата конца  ТП   {end_date}',
                    sep='\n')

            shadow_cols_t = ['--' if vag_or_t != 't' else ''][0]
            shadow_cols_vag = ['--' if vag_or_t != 'vag' else ''][0]

            t_skpp = pd.read_sql(f'''
                SELECT 
                    date "Дата",
                    dor_pogr "Дорога погрузки",
                    CASE
                        WHEN rc1.s_name = 'ЖДЯ' THEN 100
                        WHEN rc1.s_name = 'РУБ' THEN 101
                        WHEN rc1.s_name = 'КРМ' THEN 102
                        WHEN rc1.s_name = 'ЖДН' THEN 103
                            WHEN rc1.s_name = 'БЕЛ' THEN 104
                            WHEN rc1.s_name = 'УКР' THEN 105
                            WHEN rc1.s_name = 'МЛД' THEN 106
                            WHEN rc1.s_name = 'АЗБ' THEN 107
                            WHEN rc1.s_name = 'АРМ' THEN 108
                            WHEN rc1.s_name = 'ГРЗ' THEN 109
                            WHEN rc1.s_name = 'КЗХ' THEN 110
                            WHEN rc1.s_name = 'УЗБ' THEN 111
                            WHEN rc1.s_name = 'ТРК' THEN 112
                            WHEN rc1.s_name = 'КРГ' THEN 113
                            WHEN rc1.s_name = 'ТДЖ' THEN 114
                            WHEN rc1.s_name = 'ЭСТ' THEN 115
                            WHEN rc1.s_name = 'ЛАТ' THEN 116
                            WHEN rc1.s_name = 'ЛИТ' THEN 117
                        ELSE rc1.road_code
                    END road_code_pogr,
                    dor_nazn "Дорога назначения",
                    CASE
                        WHEN rc2.s_name = 'ЖДЯ' THEN 100
                        WHEN rc2.s_name = 'РУБ' THEN 101
                        WHEN rc2.s_name = 'КРМ' THEN 102
                        WHEN rc2.s_name = 'ЖДН' THEN 103
                            WHEN rc2.s_name = 'БЕЛ' THEN 104
                            WHEN rc2.s_name = 'УКР' THEN 105
                            WHEN rc2.s_name = 'МЛД' THEN 106
                            WHEN rc2.s_name = 'АЗБ' THEN 107
                            WHEN rc2.s_name = 'АРМ' THEN 108
                            WHEN rc2.s_name = 'ГРЗ' THEN 109
                            WHEN rc2.s_name = 'КЗХ' THEN 110
                            WHEN rc2.s_name = 'УЗБ' THEN 111
                            WHEN rc2.s_name = 'ТРК' THEN 112
                            WHEN rc2.s_name = 'КРГ' THEN 113
                            WHEN rc2.s_name = 'ТДЖ' THEN 114
                            WHEN rc2.s_name = 'ЭСТ' THEN 115
                            WHEN rc2.s_name = 'ЛАТ' THEN 116
                            WHEN rc2.s_name = 'ЛИТ' THEN 117
                        ELSE rc2.road_code
                    END road_code_nazn,
                    plan_ish "Ш_без_огр",
                    plan "ТП",
                    plan_{vag_or_t} "ИСКПП",
                    sogl_{vag_or_t} "ССКПП"
                    {shadow_cols_vag},sutki "Факт"
                    --{shadow_cols_t},CASE WHEN date < '2024-09-01' THEN fact_otch_t ELSE sutki END "Факт" 
                    {shadow_cols_t},CASE WHEN date < '2025-02-01' THEN fact_otch_t ELSE sutki END "Факт" 
                FROM {table}
                LEFT JOIN sp_road_code rc1 on rc1.s_name = {table}.dor_pogr
                LEFT JOIN sp_road_code rc2 on rc2.s_name = {table}.dor_nazn
                WHERE 1=1
                        and (dor_pogr in ('ОКТ','КЛГ','МСК','ГОР','СЕВ','СКВ','ЮВС','ПРВ','КБШ','СВР','ЮУР','ЗСБ','КРС','ВСБ','ЗАБ','ДВС','ЖДЯ','РУБ','КРМ','ЖДН') and 
                             dor_nazn in ('ОКТ','КЛГ','МСК','ГОР','СЕВ','СКВ','ЮВС','ПРВ','КБШ','СВР','ЮУР','ЗСБ','КРС','ВСБ','ЗАБ','ДВС','ЖДЯ','РУБ','КРМ','ЖДН','БЕЛ','УКР','МЛД','АЗБ','АРМ','ГРЗ','КЗХ','УЗБ','ТРК','КРГ','ТДЖ','ЭСТ','ЛАТ','ЛИТ'))                         
                    and (
                        (date >= '{start_date}' and date <= '{end_date}')
                        or (date >= '{start_pptg}' and date <= '{end_pptg}')
                        or (date >= '{start_appg}' and date <= '{end_appg}')
                    )
            ''', engine, parse_dates='date')

            ## Добавляем строки с разными группировками
            def add_groupped_rows(df):
                # словарь с кодами для правильной сортировки
                group_dict = {
                    'poly': {
                        '301_СЗП': ['ОКТ','КЛГ','МСК','ГОР','СЕВ','СВР'],
                        '302_ЮП': ['СКВ','ЮВС','ПРВ','КБШ','ЮУР'],
                        '303_ВП': ['ЗСБ','КРС','ВСБ','ЗАБ','ДВС'],
                        '304_ПРОЧ': ['ЖДЯ','РУБ','КРМ','ЖДН'],
                        '305_СНГ': ['БЕЛ','УКР','МЛД','АЗБ','АРМ','ГРЗ','КЗХ','УЗБ','ТРК','КРГ','ТДЖ','ЭСТ','ЛАТ','ЛИТ']
                    },
                    'itog': {
                        '200_Итого': ['ОКТ','КЛГ','МСК','ГОР','СЕВ','СВР','СКВ','ЮВС','ПРВ','КБШ','ЮУР','ЗСБ','КРС','ВСБ','ЗАБ','ДВС','ЖДЯ','РУБ','КРМ','ЖДН','БЕЛ','УКР','МЛД','АЗБ','АРМ','ГРЗ','КЗХ','УЗБ','ТРК','КРГ','ТДЖ','ЭСТ','ЛАТ','ЛИТ']
                    }
                }

                # словарь для переименования для дальнейшего merge
                rename_dict ={
                    'Полигон погрузки': 'Дорога погрузки',
                    'poly_code_pogr': 'road_code_pogr',
                    'Полигон назначения': 'Дорога назначения',
                    'poly_code_nazn': 'road_code_nazn',
                    'Итог погрузки': 'Дорога погрузки',
                    'itog_code_pogr': 'road_code_pogr',
                    'Итог назначения': 'Дорога назначения',
                    'itog_code_nazn': 'road_code_nazn'
                }

                # столбцы для правильного concat
                final_columns = ['Дата','Дорога погрузки','road_code_pogr','Дорога назначения','road_code_nazn','Ш_без_огр','ТП','ИСКПП','ССКПП','Факт']

                def get_group(road, group_dict, group_type = ''):
                    dict = group_dict[group_type]
                    for group, roads in dict.items():
                        if road in roads:
                            return group
                    raise ValueError(f'No road "{road}" in group_dict.')

                for pogr_dot_ru, pogr_dot_en in zip(['погрузки','назначения'], ['pogr','nazn']):
                    df[f'Полигон {pogr_dot_ru}'] = df[f'Дорога {pogr_dot_ru}'].apply(lambda x: get_group(x, group_dict, 'poly'))
                    df[f'poly_code_{pogr_dot_en}'], df[f'Полигон {pogr_dot_ru}'] = df[f'Полигон {pogr_dot_ru}'].apply(lambda x: int(x.split('_')[0])), df[f'Полигон {pogr_dot_ru}'].apply(lambda x: x.split('_')[1])

                    df[f'Итог {pogr_dot_ru}'] = df[f'Дорога {pogr_dot_ru}'].apply(lambda x: get_group(x, group_dict, 'itog'))
                    df[f'itog_code_{pogr_dot_en}'], df[f'Итог {pogr_dot_ru}'] = df[f'Итог {pogr_dot_ru}'].apply(lambda x: int(x.split('_')[0])), df[f'Итог {pogr_dot_ru}'].apply(lambda x: x.split('_')[1])

                conc_df = pd.concat([df[final_columns]], axis=0)

                for comb in [
                    # полигон
                    ['Дата','Полигон погрузки','poly_code_pogr','Полигон назначения','poly_code_nazn'],
                    ['Дата','Полигон погрузки','poly_code_pogr','Дорога назначения','road_code_nazn'],
                    ['Дата','Дорога погрузки','road_code_pogr','Полигон назначения','poly_code_nazn'],
                    # итог
                    ['Дата','Итог погрузки','itog_code_pogr','Итог назначения','itog_code_nazn'],
                    ['Дата','Итог погрузки','itog_code_pogr','Дорога назначения','road_code_nazn'],
                    ['Дата','Дорога погрузки','road_code_pogr','Итог назначения','itog_code_nazn'],
                    # итог - полигон
                    ['Дата','Итог погрузки','itog_code_pogr','Полигон назначения','poly_code_nazn'],
                    ['Дата','Полигон погрузки','poly_code_pogr','Итог назначения','itog_code_nazn']
                ]:
                    conc_df = pd.concat([conc_df,
                                         (df[comb + ['Ш_без_огр','ТП','ИСКПП','ССКПП','Факт']].groupby(comb, as_index=False).sum().rename(rename_dict, axis=1))[final_columns]],
                                        axis=0)
                return conc_df
            t_skpp = add_groupped_rows(t_skpp)

            ## Группируем и считаем mean и std и добавляем столбцы АППГ, ППТГ
            def pivot_appg_pptg(df, start_date, end_date, start_appg, end_appg, start_pptg, end_pptg):

                tg = df[(df['Дата'] >= start_date) & (df['Дата'] <= end_date)]

                tg = tg.groupby(['road_code_pogr','Дорога погрузки','road_code_nazn','Дорога назначения'], as_index=False).agg(
                    Ш_без_огр = ('Ш_без_огр',mean_or_sum),
                    ТП = ('ТП',mean_or_sum),
                    ИСКПП = ('ИСКПП',mean_or_sum),
                    ССКПП = ('ССКПП',mean_or_sum),
                    Факт = ('Факт',mean_or_sum),
                )

                full_roads = tg[['road_code_pogr','Дорога погрузки','road_code_nazn','Дорога назначения']].copy().drop_duplicates()

                appg = df[(df['Дата'] >= start_appg) & (df['Дата'] <= end_appg)][['Дата','Дорога погрузки','road_code_pogr','Дорога назначения','road_code_nazn','Факт']].rename({'Факт': 'АППГ'}, axis=1)
                pptg = df[(df['Дата'] >= start_pptg) & (df['Дата'] <= end_pptg)][['Дата','Дорога погрузки','road_code_pogr','Дорога назначения','road_code_nazn','Факт']].rename({'Факт': 'ППТГ'}, axis=1)

                appg = appg.groupby(['road_code_pogr','Дорога погрузки','road_code_nazn','Дорога назначения'], as_index=False).agg(АППГ = ('АППГ',mean_or_sum))
                appg = full_roads.merge(appg, on=['road_code_pogr','Дорога погрузки','road_code_nazn','Дорога назначения'], how='left').fillna(0)

                pptg = pptg.groupby(['road_code_pogr','Дорога погрузки','road_code_nazn','Дорога назначения'], as_index=False).agg(ППТГ = ('ППТГ',mean_or_sum))
                pptg = full_roads.merge(pptg, on=['road_code_pogr','Дорога погрузки','road_code_nazn','Дорога назначения'], how='left').fillna(0)

                tg = ((tg
                       .merge(appg, on=['Дорога погрузки','road_code_pogr','Дорога назначения','road_code_nazn'], how='left')
                       )
                      .merge(pptg, on=['Дорога погрузки','road_code_pogr','Дорога назначения','road_code_nazn'], how='left')
                      ).fillna(0)
                return tg
            t_skpp = pivot_appg_pptg(t_skpp, start_date, end_date, start_appg, end_appg, start_pptg, end_pptg)

            ## Считаем проценты отклонения или абс. разницу
            pok_dict = {
                'Ш без огр - АППГ': ['Ш_без_огр','АППГ'],
                'ТП - АППГ': ['ТП','АППГ'],
                'ТП - Ш без огр': ['ТП','Ш_без_огр'],
                'ССКПП - ТП': ['ССКПП','ТП'],
                'Факт - ССКПП': ['Факт','ССКПП'],
                'Факт - ТП': ['Факт','ТП']
            }
            for key in pok_dict:
                t_skpp[key] = t_skpp[f'{pok_dict[key][0]}'] - t_skpp[f'{pok_dict[key][1]}']

            return [t_skpp, [start_date, end_date], [start_appg, end_appg], [start_pptg, end_pptg], vid_otch_ru, user_host]

        df_list = []
        start_end_dates = []
        start_end_appg = []
        start_end_pptg = []
        vid_otch_ru = []
        user_host = []


        for period_type in vid_otch_dict.keys():
            result = form_shah(period_type, otch_date, vag_or_t = vag_or_t, mean_or_sum = mean_or_sum, vid_otch_dict=vid_otch_dict)
            df_list.append(result[0])
            start_end_dates.append(result[1])
            start_end_appg.append(result[2])
            start_end_pptg.append(result[3])
            vid_otch_ru.append(result[4])
            user_host.append(result[5])

        for vo, per in zip(vid_otch_ru, [[j.strftime('%d.%m.%Y') for j in i] for i in start_end_dates]):
            print(f'{vo} {per}')

        user_host = list(set(user_host))[0]

        def copy_excel_file(user_host, otch_date, vag_or_t, file_path, shablon_file_name, ros_sng):
            if user_host.startswith('localhost'):
                if file_path == '':
                    shablon_file = os.path.join(os.getcwd(), shablon_file_name)
                else:
                    shablon_file = os.path.join(fr"C:\form_shah", shablon_file_name)
            else:
                shablon_file = os.path.join('/home/telaveli87/BIG_SHAH/', shablon_file_name)

            new_file_name =  f'Шахматка (горизонтальная) {otch_date}_{vag_or_t}_{mean_or_sum}{ros_sng}.xlsx'
            new_file_name = new_file_name.replace('_t','_тонны').replace('_vag','_вагоны').replace('_sum','_абс').replace('_mean','_средн').replace('_adm','_с выд. адм.н')
            if user_host.startswith('localhost'):
                if file_path == '':
                    new_file = os.path.join(os.getcwd(), new_file_name)
                else:
                    new_file = os.path.join(file_path, new_file_name)
            else:
                new_file = os.path.join('/home/telaveli87/BIG_SHAH_OTCH/', new_file_name)

            shutil.copy(shablon_file, new_file)
            return new_file, new_file_name

        new_file, new_file_name = copy_excel_file(user_host, otch_date, vag_or_t, file_path, shablon_file_name, ros_sng)

        book = load_workbook(new_file)

        index = 0
        for period_type in vid_otch_dict.keys():
            sheet = book[f'ИД_{period_type}']

            ## Назначаем Вид отчета
            if period_type == 'с н.м.':
                period = start_end_dates[index][1].strftime('%d.%m.%Y') + " С Н.М."
                period_appg = start_end_appg[index][1].strftime('%d.%m.%Y') + " С Н.М."
                period_pptg = start_end_pptg[index][1].strftime('%d.%m.%Y') + " С Н.М."
            elif period_type == 'месяцы':
                period = start_end_dates[index][0].strftime('%d.%m.%Y') + " - " + (start_end_dates[index][1]).strftime('%d.%m.%Y')
                period_appg = start_end_appg[index][0].strftime('%d.%m.%Y') + " - " + (start_end_appg[index][1]).strftime('%d.%m.%Y')
                period_pptg = start_end_pptg[index][0].strftime('%d.%m.%Y') + " - " + (start_end_pptg[index][1]).strftime('%d.%m.%Y')
            elif period_type == 'сутки':
                period = start_end_dates[index][0].strftime('%d.%m.%Y')
                period_appg = start_end_appg[index][0].strftime('%d.%m.%Y')
                period_pptg = start_end_pptg[index][0].strftime('%d.%m.%Y')
            else:
                period = start_end_dates[index][0].strftime('%d.%m.%Y') + " - " + (start_end_dates[index][1]).strftime('%d.%m.%Y')
                period_appg = start_end_appg[index][0].strftime('%d.%m.%Y') + " - " + (start_end_appg[index][1]).strftime('%d.%m.%Y')
                period_pptg = start_end_pptg[index][0].strftime('%d.%m.%Y') + " - " + (start_end_pptg[index][1]).strftime('%d.%m.%Y')

            # собираем показатели, которые хотим вывести в отчет
            values_list = ['АППГ','ППТГ','Ш_без_огр','Ш без огр - АППГ','ТП','ТП - АППГ','ТП - Ш без огр','ИСКПП','ССКПП','ССКПП - ТП','Факт','Факт - ССКПП','Факт - ТП']
            excluded_cols = {'АППГ','ППТГ'}
            if period_type == 'с н.м.':
                values_list = values_list
            else:
                values_list = [item for item in values_list if not any(substr in item for substr in excluded_cols )]


            # назначаем Единицу измерени
            if mean_or_sum == 'mean':
                ed_izm = ['Тыс. тонн в среднем в сутки' if vag_or_t == 't' else 'Вагонов в среднем в сутки'][0]
            elif mean_or_sum == 'sum':
                ed_izm = ['Тыс. тонн абс' if vag_or_t == 't' else 'Вагонов абс'][0]

            base_start_row = 1
            header_start_row = 6
            start_col_index = 1
            a1_cell = f'Форма анализа погрузки железных дорог на {pd.to_datetime(otch_date).strftime("%d.%m.%Y")}\n({", ".join([vid_otch_ru[index].lower(), ed_izm.lower()])}{ros_sng})'
            a1_cell = a1_cell.replace('_adm',' с выделением администраций стран назначения')
            sheet.cell(row=base_start_row, column=start_col_index, value=a1_cell)
            sheet.cell(row=base_start_row+1, column=start_col_index, value=f'{datetime.now().strftime("%d.%m.%Y %H:%M:%S")}')

            for value in [values_list]:
                to_file = df_list[index]
                to_file.loc[(to_file['Дорога назначения'].isin(['ОКТ','КЛГ','МСК','ГОР','СЕВ','СВР','СКВ','ЮВС','ПРВ','КБШ','ЮУР','ЗСБ','КРС','ВСБ','ЗАБ','ДВС','ЖДЯ','РУБ','КРМ','ЖДН','БЕЛ','УКР','МЛД','АЗБ','АРМ','ГРЗ','КЗХ','УЗБ','ТРК','КРГ','ТДЖ','ЭСТ','ЛАТ','ЛИТ'])), 'road_code_nazn'] += 200
                to_file.loc[(to_file['Дорога назначения'].isin(['СЗП','ЮП','ВП','ПРОЧ','СНГ'])), 'road_code_nazn'] -= 200
                to_file.loc[(to_file['Дорога назначения'].isin(['Итого'])), 'road_code_nazn'] -= 200

                to_file = (to_file.pivot(index=['road_code_pogr','Дорога погрузки'], columns=['road_code_nazn','Дорога назначения'], values=value)
                           .reorder_levels([1,2,0], axis=1)
                           .sort_index(level=[0,1], ascending=[True, False], axis=1)
                           .droplevel(level=0, axis=1)
                           .droplevel(level=0, axis=0)).reset_index()
                ## Загружаем его в копию шаблона
                sheet.cell(row=base_start_row+2, column=start_col_index, value=vid_otch_ru[index])
                if period_type == 'с н.м.':
                    period = f'Тек. пер. {period} / АППГ {period_appg} / ППТГ {period_pptg}'
                sheet.cell(row=base_start_row+3, column=start_col_index, value=period)
                sheet.cell(row=base_start_row+4, column=start_col_index, value=ed_izm)

                # Начальные строки для заголовков
                start_row = header_start_row + to_file.columns.nlevels  # Отступаем на число уровней MultiIndex
                # Пишем MultiIndex в заголовок
                for level in range(to_file.columns.nlevels):
                    for col, val in enumerate(to_file.columns.get_level_values(level), start=start_col_index):
                        sheet.cell(row=header_start_row + level, column=col, value=val)
                # Пишем данные DataFrame, начиная с нужной строки
                for r_idx, row in enumerate(to_file.itertuples(), start=start_row):
                    for c_idx, val in enumerate(row[1:], start=start_col_index):
                        sheet.cell(row=r_idx, column=c_idx, value=val)

            index += 1
            # Сохраняем изменения
        book.save(new_file)
        logging.info(f"Generated file: {new_file_name}")
    except Exception as e:
        print(e)

@retry(no_att=True)
def shah_vert(otch_date, vag_or_t = 'vag', mean_or_sum = 'mean', file_path = '', ros_sng = '', shablon_file_name = None):
    try:
        ## Импорты
        import pandas as pd
        import numpy as np
        import matplotlib.pyplot as plt
        import os
        from datetime import datetime, timedelta, date
        from dateutil.relativedelta import relativedelta
        import shutil
        from openpyxl import load_workbook
        from openpyxl.utils import get_column_letter
        from sqlalchemy import create_engine
        import logging

        # задаем вид отчета
        vid_otch_dict = {
            'анализ': {
                'сутки': 'Суточный анализ',

                # 'пр. неделя': 'Анализ пятница-четверг',
                'срез 3 дн.': 'Анализ накопительно 3 дня',
                'срез 7 дн.': 'Анализ накопительно 7 дней',
                'срез 10 дн.': 'Анализ накопительно 10 дней',

                'с н.м.': 'Исполнение с начала месяца',
                'месяцы': 'X мес. с н.г.'
            },
            'план' : {
                'с н.м.': 'Планирование месяца',

                # 'пр. неделя': 'Планирование пятница-четверг',
                'срез 3 дн.': 'Планирование накопительно 3 дня',
                'срез 7 дн.': 'Планирование накопительно 7 дней',
                'срез 10 дн.': 'Планирование накопительно 10 дней',

                'месяцы': 'Планирование года'
            }
        }

        main_pok_dict = {
            ('анализ','сутки') : ['ТП','Факт','Факт - ТП','(Факт - ТП) / ТП'],

            # ('анализ','пр. неделя') : ['ТП','Факт','Факт - ТП','(Факт - ТП) / ТП'],
            ('анализ','срез 3 дн.') : ['ТП','Факт','Факт - ТП','(Факт - ТП) / ТП'],
            ('анализ','срез 7 дн.') : ['ТП','Факт','Факт - ТП','(Факт - ТП) / ТП'],
            ('анализ','срез 10 дн.') : ['ТП','Факт','Факт - ТП','(Факт - ТП) / ТП'],

            ('анализ','с н.м.') : ['АППГ','ТП','Факт','Факт - ТП','(Факт - ТП) / ТП','Факт - АППГ'],
            ('анализ','месяцы') : ['АППГ','ТП','Факт','Факт - ТП','(Факт - ТП) / ТП','Факт - АППГ'],
            ('план','с н.м.') : ['АППГ','ППТГ','ШБО','ТП','ШБО - АППГ','ТП - ШБО','ТП - АППГ','ТП - ППТГ'],

            # ('план','пр. неделя') : ['ТП'],
            ('план','срез 3 дн.') : ['ТП'],
            ('план','срез 7 дн.') : ['ТП'],
            ('план','срез 10 дн.') : ['ТП'],

            ('план','месяцы') : ['АППГ','ШБО','ТП','ШБО - АППГ','ТП - ШБО','ТП - АППГ']
        }
        def form_shah_new(period_type, otch_date, vag_or_t = vag_or_t, mean_or_sum = mean_or_sum, vid_otch_ru_short = '', vid_otch_dict = vid_otch_dict): # vag_or_t -> 'vag' | 't' # included_cols -> ['АППГ','ППТГ','ШБО','ТП','Факт','ШБО - АППГ','ТП - ШБО','ТП - АППГ','ТП - ППТГ','Факт - ТП','Факт - АППГ'] # vid_otch -> 'анализ' | 'план'
            try:
                # задаем параметры для выгрузки тонн или вагонов
                if vag_or_t == 'vag':
                    table = 'sis_skpp_w_sng'
                elif vag_or_t == 't':
                    table = f'ih_skpp{ros_sng}'

                # подключение к базе
                try:
                    if os.getlogin() == 'musinrm':
                        user_host = 'localhost'
                    else:
                        user_host = 'localhost'
                except:
                    user_host = 'localhost'

                db_config = {
                    'user': os.getenv('DB_USER', ''),
                    'pwd': os.getenv('DB_PASSWORD', ''),
                    'host': os.getenv('DB_HOST', user_host),
                    'port': os.getenv('DB_PORT', '5432'),
                    'db': os.getenv('DB_NAME', 'cd'),
                }
                engine = create_engine('postgresql+psycopg2://{}:{}@{}:{}/{}'.format(db_config['user'], db_config['pwd'],
                                                                                     db_config['host'],
                                                                                     db_config['port'], db_config['db']))

                ## Определяем интервал дат. АППГ, ППТГ теперь только в с н.м.
                def otch_dates(period_type='', date=None, vid_otch_ru_short=None):
                    try:
                        def is_last_day_of_month(date):
                            date = pd.to_datetime(date)
                            next_day = date + timedelta(days=1)
                            return next_day.month != date.month

                        if period_type == 'с н.м.' and vid_otch_ru_short == 'анализ':
                            end_date = pd.to_datetime(date)
                            start_date = end_date.replace(day=1)
                        elif period_type == 'с н.м.' and vid_otch_ru_short == 'план' and not is_last_day_of_month(pd.to_datetime(date)):
                            end_date = pd.to_datetime(date).replace(day=1) - timedelta(days=1)
                            start_date = end_date.replace(day=1)
                        elif period_type == 'с н.м.' and vid_otch_ru_short == 'план' and is_last_day_of_month(pd.to_datetime(date)):
                            end_date = pd.to_datetime(date)
                            start_date = end_date.replace(day=1)
                        elif period_type == 'сутки':
                            start_date = pd.to_datetime(date)
                            end_date = pd.to_datetime(date)

                        elif period_type == 'срез 3 дн.':
                            end_date = pd.to_datetime(date)
                            start_date = end_date - timedelta(days=3)
                        elif period_type == 'срез 7 дн.':
                            end_date = pd.to_datetime(date)
                            start_date = end_date - timedelta(days=7)
                        elif period_type == 'срез 10 дн.':
                            end_date = pd.to_datetime(date)
                            start_date = end_date - timedelta(days=10)

                        elif period_type == 'interval':
                            start_date = pd.to_datetime(date[0])
                            end_date = pd.to_datetime(date[1])
                        elif period_type == 'месяцы' and not is_last_day_of_month(pd.to_datetime(date)):
                            end_date = pd.to_datetime(date).replace(day=1) - timedelta(days=1)
                            start_date = end_date.replace(day=1).replace(month=1)
                        elif period_type == 'месяцы' and is_last_day_of_month(pd.to_datetime(date)):
                            end_date = pd.to_datetime(date)
                            start_date = end_date.replace(day=1).replace(month=1)
                        else:
                            raise ValueError('No such period_type!')

                        if is_last_day_of_month(pd.to_datetime(date)):
                            start_pptg = start_date - relativedelta(months=1)
                            end_pptg = end_date - relativedelta(months=1)
                        else:
                            start_pptg = start_date - relativedelta(months=1)
                            end_pptg = (end_date - relativedelta(months=1)).replace(day=1) + relativedelta(months=1) - timedelta(days=1)
                        start_appg = start_date - relativedelta(years=1)
                        end_appg = end_date - relativedelta(years=1)

                        return start_date, end_date, start_appg, end_appg, start_pptg, end_pptg
                    except Exception as e:
                        raise Exception(f"Не удалось завершить функцию otch_dates: {e}")

                start_date, end_date, start_appg, end_appg, start_pptg, end_pptg = otch_dates(period_type, otch_date, vid_otch_ru_short)

                if period_type == 'месяцы':
                    vid_otch_dict['анализ']['месяцы'] = vid_otch_dict['анализ']['месяцы'].replace('X',str((end_date.month - start_date.month) + 1))

                vid_otch_ru = vid_otch_dict[vid_otch_ru_short][period_type]

                shadow_cols_t = ['--' if vag_or_t != 't' else ''][0]
                shadow_cols_vag = ['--' if vag_or_t != 'vag' else ''][0]

                t_skpp_base = pd.read_sql(f'''
                    SELECT 
                        date "Дата",
                        dor_pogr "Дорога погрузки",
                        CASE
                            WHEN rc1.s_name = 'ЖДЯ' THEN 100 + 700
                            WHEN rc1.s_name = 'РУБ' THEN 101 + 700
                            WHEN rc1.s_name = 'КРМ' THEN 102 + 700
                            WHEN rc1.s_name = 'ЖДН' THEN 103 + 700
                            WHEN rc1.s_name = 'БЕЛ' THEN 104 + 700
                            WHEN rc1.s_name = 'УКР' THEN 105 + 700
                            WHEN rc1.s_name = 'МЛД' THEN 106 + 700
                            WHEN rc1.s_name = 'АЗБ' THEN 107 + 700
                            WHEN rc1.s_name = 'АРМ' THEN 108 + 700
                            WHEN rc1.s_name = 'ГРЗ' THEN 109 + 700
                            WHEN rc1.s_name = 'КЗХ' THEN 110 + 700
                            WHEN rc1.s_name = 'УЗБ' THEN 111 + 700
                            WHEN rc1.s_name = 'ТРК' THEN 112 + 700
                            WHEN rc1.s_name = 'КРГ' THEN 113 + 700
                            WHEN rc1.s_name = 'ТДЖ' THEN 114 + 700
                            WHEN rc1.s_name = 'ЭСТ' THEN 115 + 700
                            WHEN rc1.s_name = 'ЛАТ' THEN 116 + 700
                            WHEN rc1.s_name = 'ЛИТ' THEN 117 + 700
                            ELSE rc1.road_code + 700
                        END road_code_pogr,
                        dor_nazn "Дорога назначения",
                        CASE
                            WHEN rc2.s_name = 'ЖДЯ' THEN 100 + 700
                            WHEN rc2.s_name = 'РУБ' THEN 101 + 700
                            WHEN rc2.s_name = 'КРМ' THEN 102 + 700
                            WHEN rc2.s_name = 'ЖДН' THEN 103 + 700
                            WHEN rc2.s_name = 'БЕЛ' THEN 104 + 700
                            WHEN rc2.s_name = 'УКР' THEN 105 + 700
                            WHEN rc2.s_name = 'МЛД' THEN 106 + 700
                            WHEN rc2.s_name = 'АЗБ' THEN 107 + 700
                            WHEN rc2.s_name = 'АРМ' THEN 108 + 700
                            WHEN rc2.s_name = 'ГРЗ' THEN 109 + 700
                            WHEN rc2.s_name = 'КЗХ' THEN 110 + 700
                            WHEN rc2.s_name = 'УЗБ' THEN 111 + 700
                            WHEN rc2.s_name = 'ТРК' THEN 112 + 700
                            WHEN rc2.s_name = 'КРГ' THEN 113 + 700
                            WHEN rc2.s_name = 'ТДЖ' THEN 114 + 700
                            WHEN rc2.s_name = 'ЭСТ' THEN 115 + 700
                            WHEN rc2.s_name = 'ЛАТ' THEN 116 + 700
                            WHEN rc2.s_name = 'ЛИТ' THEN 117 + 700
                            ELSE rc2.road_code + 700
                        END road_code_nazn,
                        plan_ish "ШБО",
                        plan "ТП",
                        plan_{vag_or_t} "ИСКПП",
                        sogl_{vag_or_t} "ССКПП"
                        {shadow_cols_vag},sutki "Факт"
                        --{shadow_cols_t},CASE WHEN date < '2024-09-01' THEN fact_otch_t ELSE sutki END "Факт" 
                        {shadow_cols_t},CASE WHEN date < '2025-02-01' THEN fact_otch_t ELSE sutki END "Факт" 
                    FROM {table}
                    LEFT JOIN sp_road_code rc1 on rc1.s_name = {table}.dor_pogr
                    LEFT JOIN sp_road_code rc2 on rc2.s_name = {table}.dor_nazn
                    WHERE 1=1
                        and (dor_pogr in ('ОКТ','КЛГ','МСК','ГОР','СЕВ','СКВ','ЮВС','ПРВ','КБШ','СВР','ЮУР','ЗСБ','КРС','ВСБ','ЗАБ','ДВС','ЖДЯ','РУБ','КРМ','ЖДН') and 
                             dor_nazn in ('ОКТ','КЛГ','МСК','ГОР','СЕВ','СКВ','ЮВС','ПРВ','КБШ','СВР','ЮУР','ЗСБ','КРС','ВСБ','ЗАБ','ДВС','ЖДЯ','РУБ','КРМ','ЖДН','БЕЛ','УКР','МЛД','АЗБ','АРМ','ГРЗ','КЗХ','УЗБ','ТРК','КРГ','ТДЖ','ЭСТ','ЛАТ','ЛИТ'))                         
                        and (
                            (date >= '{start_date}' and date <= '{end_date}')
                            or (date >= '{start_pptg}' and date <= '{end_pptg}')
                            or (date >= '{start_appg}' and date <= '{end_appg}')
                        )
                ''', engine, parse_dates='date')

                def prepare_corrs(df):
                    df_dates = df[['Дата']].drop_duplicates()

                    # Дороги отправления
                    pogr_data = {
                        'Дорога погрузки': ['ОКТ', 'КЛГ', 'МСК', 'ГОР', 'СЕВ', 'СКВ', 'ЮВС', 'ПРВ', 'КБШ', 'СВР',
                                            'ЮУР', 'ЗСБ', 'КРС', 'ВСБ', 'ЗАБ', 'ДВС', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН'],
                        'road_code_pogr': [701, 710, 717, 724, 728, 751, 758, 761, 763, 776,
                                           780, 783, 788, 792, 794, 796, 800, 801, 802, 803]
                    }
                    # Дороги назначения
                    nazn_data = {
                        'Дорога назначения': ['ОКТ', 'КЛГ', 'МСК', 'ГОР', 'СЕВ', 'СКВ', 'ЮВС', 'ПРВ', 'КБШ', 'СВР',
                                              'ЮУР', 'ЗСБ', 'КРС', 'ВСБ', 'ЗАБ', 'ДВС', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН',
                                              'БЕЛ', 'УКР', 'МЛД', 'АЗБ', 'АРМ', 'ГРЗ', 'КЗХ', 'УЗБ', 'ТРК', 'КРГ',
                                              'ТДЖ', 'ЭСТ', 'ЛАТ', 'ЛИТ'],
                        'road_code_nazn': [701, 710, 717, 724, 728, 751, 758, 761, 763, 776,
                                           780, 783, 788, 792, 794, 796, 800, 801, 802, 803,
                                           804, 805, 806, 807, 808, 809, 810, 811, 812, 813,
                                           814, 815, 816, 817]
                    }

                    # Преобразуем в DataFrame
                    df_pogr = pd.DataFrame(pogr_data)
                    df_nazn = pd.DataFrame(nazn_data)
                    # Декартово произведение
                    df_corrs = df_pogr.merge(df_nazn, how='cross')
                    df_corrs_dates = df_dates.merge(df_corrs, how='cross')
                    return df_corrs_dates

                t_skpp = (prepare_corrs(t_skpp_base).merge(t_skpp_base, on = ['Дата','Дорога погрузки','road_code_pogr','Дорога назначения','road_code_nazn'], how='left')).fillna(0)

                ## Добавляем строки с разными группировками
                def add_groupped_rows(df):
                    try:
                        # словарь с кодами для правильной сортировки и группировки
                        group_dict = {
                            'itog_pogr': {
                                'Всего': ['ОКТ','КЛГ','МСК','ГОР','СЕВ','СВР','СКВ','ЮВС','ПРВ','КБШ','ЮУР','ЗСБ','КРС','ВСБ','ЗАБ','ДВС','ЖДЯ','РУБ','КРМ','ЖДН'],
                                'УДАЛИТЬ': ['БЕЛ','УКР','МЛД','АЗБ','АРМ','ГРЗ','КЗХ','УЗБ','ТРК','КРГ','ТДЖ','ЭСТ','ЛАТ','ЛИТ']
                            },
                            'itog_nazn': {
                                'Всего': ['ОКТ','КЛГ','МСК','ГОР','СЕВ','СВР','СКВ','ЮВС','ПРВ','КБШ','ЮУР','ЗСБ','КРС','ВСБ','ЗАБ','ДВС','ЖДЯ','РУБ','КРМ','ЖДН','БЕЛ','УКР','МЛД','АЗБ','АРМ','ГРЗ','КЗХ','УЗБ','ТРК','КРГ','ТДЖ','ЭСТ','ЛАТ','ЛИТ']
                            },
                            'poly': {
                                'СЗП': ['ОКТ','КЛГ','МСК','ГОР','СЕВ','СВР'],
                                'ЮЗП': ['СКВ','ЮВС','ПРВ','КБШ','ЮУР'],
                                'ВП': ['ЗСБ','КРС','ВСБ','ЗАБ','ДВС'],
                                'УДАЛИТЬ': ['ЖДЯ','РУБ','КРМ','ЖДН','БЕЛ','УКР','МЛД','АЗБ','АРМ','ГРЗ','КЗХ','УЗБ','ТРК','КРГ','ТДЖ','ЭСТ','ЛАТ','ЛИТ']
                            },
                            'napr': { # СЗ	ЮЗ	Восток
                                'СЗ': ['ОКТ','КЛГ','МСК','СЕВ'],
                                'ЮЦ': ['ГОР','СКВ','ЮВС','ПРВ','КБШ','СВР','ЮУР','ЗСБ'],
                                'В': ['КРС','ВСБ','ЗАБ','ДВС','ЖДЯ','РУБ'],
                                'УДАЛИТЬ': ['КРМ','ЖДН','БЕЛ','УКР','МЛД','АЗБ','АРМ','ГРЗ','КЗХ','УЗБ','ТРК','КРГ','ТДЖ','ЭСТ','ЛАТ','ЛИТ']
                            },
                            'proch': {
                                'Проч. РФ': ['ЖДЯ','РУБ','КРМ','ЖДН'],
                                'УДАЛИТЬ': ['ОКТ','КЛГ','МСК','ГОР','СЕВ','СВР','СКВ','ЮВС','ПРВ','КБШ','ЮУР','ЗСБ','КРС','ВСБ','ЗАБ','ДВС','БЕЛ','УКР','МЛД','АЗБ','АРМ','ГРЗ','КЗХ','УЗБ','ТРК','КРГ','ТДЖ','ЭСТ','ЛАТ','ЛИТ'],
                            },
                            'sng': {
                                'СНГ': ['БЕЛ','УКР','МЛД','АЗБ','АРМ','ГРЗ','КЗХ','УЗБ','ТРК','КРГ','ТДЖ','ЭСТ','ЛАТ','ЛИТ'],
                                'УДАЛИТЬ': ['ОКТ','КЛГ','МСК','ГОР','СЕВ','СВР','СКВ','ЮВС','ПРВ','КБШ','ЮУР','ЗСБ','КРС','ВСБ','ЗАБ','ДВС','ЖДЯ','РУБ','КРМ','ЖДН'],
                            },
                            'sprav': { # СЗ	ЮЗ	Восток
                                'Местная': [True],
                                'На др. ЖД': [False],
                            },
                        }
                        # словарь для назначения кодов
                        group_code_dict = {'Всего':100,'СЗ':201,'ЮЦ':202,'В':203,'СЗП':301,'ЮЗП':302,'ВП':303,'Проч. РФ':401,'СНГ':501,'Местная':601,'На др. ЖД':602, 'УДАЛИТЬ':10000}

                        def get_group(road, group_dict, group_type = ''):

                            dict = group_dict[group_type]
                            for group, roads in dict.items():
                                if road in roads:
                                    return group
                            raise ValueError(f'No road "{road}" in group_dict.')

                        for pogr_dot_ru, pogr_dot_en in zip(['погрузки'], ['pogr']):
                            for cat_ru, cat_en in zip(['Полигон','Всего',],
                                                      ['poly','itog_pogr']):
                                df[f'{cat_ru} {pogr_dot_ru}'] = df[f'Дорога {pogr_dot_ru}'].apply(lambda x: get_group(x, group_dict, f'{cat_en}'))
                                df[f'{cat_en}_code_{pogr_dot_en}'] = df[f'{cat_ru} {pogr_dot_ru}'].apply(lambda x: group_code_dict[x])

                        for nazn_dot_ru, nazn_dot_en in zip(['назначения'], ['nazn']):
                            for cat_ru, cat_en in zip(['Полигон','Всего','Направление','Прочее','Справочно','СНГ'],
                                                      ['poly','itog_nazn','napr','proch','sprav','sng']):
                                if cat_en != 'sprav':
                                    df[f'{cat_ru} {nazn_dot_ru}'] = df[f'Дорога {nazn_dot_ru}'].apply(lambda x: get_group(x, group_dict, f'{cat_en}'))
                                elif cat_en == 'sprav':
                                    df[f'{cat_ru} {nazn_dot_ru}'] = df[['Дорога погрузки','Дорога назначения']].apply(lambda row: get_group((row['Дорога погрузки'] == row['Дорога назначения']), group_dict, f'{cat_en}'), axis=1)
                                df[f'{cat_en}_code_{nazn_dot_en}'] = df[f'{cat_ru} {nazn_dot_ru}'].apply(lambda x: group_code_dict[x])

                        # словарь для переименования
                        rename_dict ={
                            # полигон
                            'Полигон погрузки': 'Дорога погрузки',
                            'poly_code_pogr': 'road_code_pogr',
                            'Полигон назначения': 'Дорога назначения',
                            'poly_code_nazn': 'road_code_nazn',
                            # всего
                            'Всего погрузки': 'Дорога погрузки',
                            'itog_pogr_code_pogr': 'road_code_pogr',
                            'Всего назначения': 'Дорога назначения',
                            'itog_nazn_code_nazn': 'road_code_nazn',
                            # направления
                            'Направление назначения': 'Дорога назначения',
                            'napr_code_nazn': 'road_code_nazn',
                            # прочее
                            'Прочее назначения': 'Дорога назначения',
                            'proch_code_nazn': 'road_code_nazn',
                            # справочно
                            'Справочно назначения': 'Дорога назначения',
                            'sprav_code_nazn': 'road_code_nazn',
                            # снг
                            'СНГ назначения': 'Дорога назначения',
                            'sng_code_nazn': 'road_code_nazn'
                        }
                        # столбцы для правильного concat
                        final_columns = ['Дата','Дорога погрузки','road_code_pogr','Дорога назначения','road_code_nazn','ШБО','ТП','ИСКПП','ССКПП','Факт']
                        conc_df = pd.concat([df[final_columns]], axis=0)

                        for comb in [
                            # полигон
                            ['Дата','Полигон погрузки','poly_code_pogr','Полигон назначения','poly_code_nazn'],
                            ['Дата','Полигон погрузки','poly_code_pogr','Дорога назначения','road_code_nazn'],
                            ['Дата','Дорога погрузки','road_code_pogr','Полигон назначения','poly_code_nazn'],
                            # Всего
                            ['Дата','Всего погрузки','itog_pogr_code_pogr','Всего назначения','itog_nazn_code_nazn'],
                            ['Дата','Всего погрузки','itog_pogr_code_pogr','Дорога назначения','road_code_nazn'],
                            ['Дата','Дорога погрузки','road_code_pogr','Всего назначения','itog_nazn_code_nazn'],
                            # Всего - полигон
                            ['Дата','Всего погрузки','itog_pogr_code_pogr','Полигон назначения','poly_code_nazn'],
                            ['Дата','Полигон погрузки','poly_code_pogr','Всего назначения','itog_nazn_code_nazn'],
                            # направление
                            ['Дата','Всего погрузки','itog_pogr_code_pogr','Направление назначения','napr_code_nazn'],
                            ['Дата','Полигон погрузки','poly_code_pogr','Направление назначения','napr_code_nazn'],
                            ['Дата','Дорога погрузки','road_code_pogr','Направление назначения','napr_code_nazn'],
                            # справочно
                            ['Дата','Всего погрузки','itog_pogr_code_pogr','Справочно назначения','sprav_code_nazn'],
                            ['Дата','Полигон погрузки','poly_code_pogr','Справочно назначения','sprav_code_nazn'],
                            ['Дата','Дорога погрузки','road_code_pogr','Справочно назначения','sprav_code_nazn'],
                            # прочее
                            ['Дата','Всего погрузки','itog_pogr_code_pogr','Прочее назначения','proch_code_nazn'],
                            ['Дата','Полигон погрузки','poly_code_pogr','Прочее назначения','proch_code_nazn'],
                            ['Дата','Дорога погрузки','road_code_pogr','Прочее назначения','proch_code_nazn'],
                            ['Дата','Всего погрузки','itog_pogr_code_pogr','СНГ назначения','sng_code_nazn'],
                            ['Дата','Полигон погрузки','poly_code_pogr','СНГ назначения','sng_code_nazn'],
                            ['Дата','Дорога погрузки','road_code_pogr','СНГ назначения','sng_code_nazn'],
                        ]:
                            conc_df = pd.concat([conc_df,
                                                 (df[comb + ['ШБО','ТП','ИСКПП','ССКПП','Факт']].groupby(comb, as_index=False).sum().rename(rename_dict, axis=1))[final_columns]],
                                                axis=0)
                        conc_df = conc_df[~conc_df.eq('УДАЛИТЬ').any(axis=1)]

                        return conc_df
                    except Exception as e:
                        raise Exception(f"Не удалось завершить функцию add_groupped_rows: {e}")


                t_skpp = add_groupped_rows(t_skpp)

                # Группируем и добавляем столбцы АППГ, ППТГ
                def pivot_appg_pptg(df, start_date, end_date, start_appg, end_appg, start_pptg, end_pptg):
                    try:
                        tg = df[(df['Дата'] >= start_date) & (df['Дата'] <= end_date)]

                        tg = tg.groupby(['road_code_pogr','Дорога погрузки','road_code_nazn','Дорога назначения'], as_index=False).agg(
                            ШБО = ('ШБО',mean_or_sum),
                            ТП = ('ТП',mean_or_sum),
                            ИСКПП = ('ИСКПП',mean_or_sum),
                            ССКПП = ('ССКПП',mean_or_sum),
                            Факт = ('Факт',mean_or_sum),
                        )

                        full_roads = tg[['road_code_pogr','Дорога погрузки','road_code_nazn','Дорога назначения']].copy().drop_duplicates()

                        appg = df[(df['Дата'] >= start_appg) & (df['Дата'] <= end_appg)][['Дата','Дорога погрузки','road_code_pogr','Дорога назначения','road_code_nazn','Факт']].rename({'Факт': 'АППГ'}, axis=1)
                        pptg = df[(df['Дата'] >= start_pptg) & (df['Дата'] <= end_pptg)][['Дата','Дорога погрузки','road_code_pogr','Дорога назначения','road_code_nazn','Факт']].rename({'Факт': 'ППТГ'}, axis=1)

                        appg = appg.groupby(['road_code_pogr','Дорога погрузки','road_code_nazn','Дорога назначения'], as_index=False).agg(АППГ = ('АППГ',mean_or_sum))

                        pptg = pptg.groupby(['road_code_pogr','Дорога погрузки','road_code_nazn','Дорога назначения'], as_index=False).agg(ППТГ = ('ППТГ',mean_or_sum))

                        tg = ((tg
                               .merge(appg, on=['Дорога погрузки','road_code_pogr','Дорога назначения','road_code_nazn'], how='left')
                               )
                              .merge(pptg, on=['Дорога погрузки','road_code_pogr','Дорога назначения','road_code_nazn'], how='left')
                              ).fillna(0)
                        return tg
                    except Exception as e:
                        raise Exception(f"Не удалось завершить функцию pivot_appg_pptg: {e}")

                t_skpp = pivot_appg_pptg(t_skpp, start_date, end_date, start_appg, end_appg, start_pptg, end_pptg)

                t_skpp = t_skpp[~t_skpp['Дорога погрузки'].isin(['БЕЛ','УКР','МЛД','АЗБ','АРМ','ГРЗ','КЗХ','УЗБ','ТРК','КРГ','ТДЖ','ЭСТ','ЛАТ','ЛИТ'])]

                # считаем отклонения
                pok_dict = {
                    'ШБО - АППГ': ['ШБО','АППГ'],
                    'ТП - ШБО': ['ТП','ШБО'],
                    'ТП - АППГ': ['ТП','АППГ'],
                    'ТП - ППТГ': ['ТП','ППТГ'],
                    'Факт - ТП': ['Факт','ТП'],
                    '(Факт - ТП) / ТП': ['Факт','ТП'],
                    'Факт - АППГ': ['Факт','АППГ']
                }
                for key in pok_dict:
                    if '/' in key:
                        t_skpp[key] = (t_skpp[f'{pok_dict[key][0]}'] - t_skpp[f'{pok_dict[key][1]}']) / t_skpp[f'{pok_dict[key][1]}']
                    else:
                        t_skpp[key] = t_skpp[f'{pok_dict[key][0]}'] - t_skpp[f'{pok_dict[key][1]}']

                return [t_skpp, [start_date, end_date], [start_appg, end_appg], [start_pptg, end_pptg], vid_otch_ru, user_host]
            except Exception as e:
                raise Exception(f"Не удалось завершить функцию form_shah_new: {e}")


        df_list = []
        start_end_dates = []
        start_end_appg = []
        start_end_pptg = []
        vid_otch_ru = []
        user_host = []

        for vid_otch_ru_short in vid_otch_dict.keys():
            for period_type in vid_otch_dict[vid_otch_ru_short].keys():
                result = form_shah_new(period_type, otch_date, vag_or_t = vag_or_t, mean_or_sum = mean_or_sum, vid_otch_ru_short = vid_otch_ru_short, vid_otch_dict=vid_otch_dict)
                df_list.append(result[0])
                start_end_dates.append(result[1])
                start_end_appg.append(result[2])
                start_end_pptg.append(result[3])
                vid_otch_ru.append(result[4])
                user_host.append(result[5])

        for vo, per in zip(vid_otch_ru, [[j.strftime('%d.%m.%Y') for j in i] for i in start_end_dates]):
            print(f'{vo} {per}')

        user_host = list(set(user_host))[0]

        def copy_excel_file(user_host, otch_date, vag_or_t, file_path, shablon_file_name, ros_sng):
            if user_host.startswith('localhost'):
                if file_path == '':
                    shablon_file = os.path.join(os.getcwd(), shablon_file_name)
                else:
                    shablon_file = os.path.join(fr"C:\form_shah", shablon_file_name)
            else:
                shablon_file = os.path.join('/home/telaveli87/BIG_SHAH/', shablon_file_name)

            if 'MOD' in shablon_file_name:
                new_file_name =  f'MOD Шахматка (вертикальная) {otch_date}_{vag_or_t}_{mean_or_sum}.xlsx'
            else:
                new_file_name =  f'Шахматка (вертикальная) {otch_date}_{vag_or_t}_{mean_or_sum}{ros_sng}.xlsx'
            new_file_name = new_file_name.replace('_t','_тонны').replace('_vag','_вагоны').replace('_sum','_абс').replace('_mean','_средн').replace('_adm','_с выд. адм.н')
            if user_host.startswith('localhost'):
                if file_path == '':
                    new_file = os.path.join(os.getcwd(), new_file_name)
                else:
                    new_file = os.path.join(file_path, new_file_name)
            else:
                new_file = os.path.join('/home/telaveli87/BIG_SHAH_OTCH/', new_file_name)

            shutil.copy(shablon_file, new_file)
            return new_file, new_file_name

        new_file, new_file_name = copy_excel_file(user_host, otch_date, vag_or_t, file_path, shablon_file_name, ros_sng)

        book = load_workbook(new_file)

        index = 0
        for vid_otch_ru_short in vid_otch_dict.keys():
            for period_type in vid_otch_dict[vid_otch_ru_short].keys():
                sheet = book[f'ИД_{vid_otch_ru_short}_{period_type}']
                sheet_for_perc = book[f'Ф_{vid_otch_ru_short}_{period_type}']

                ## Назначаем Вид отчета
                if period_type == 'с н.м.':
                    period = start_end_dates[index][1].strftime('%d.%m.%Y') + " С Н.М."
                    period_appg = start_end_appg[index][1].strftime('%d.%m.%Y') + " С Н.М."
                    period_pptg = start_end_pptg[index][1].strftime('%d.%m.%Y') + " С Н.М."
                elif period_type == 'месяцы':
                    period = start_end_dates[index][0].strftime('%d.%m.%Y') + " - " + (start_end_dates[index][1]).strftime('%d.%m.%Y')
                    period_appg = start_end_appg[index][0].strftime('%d.%m.%Y') + " - " + (start_end_appg[index][1]).strftime('%d.%m.%Y')
                    period_pptg = start_end_pptg[index][0].strftime('%d.%m.%Y') + " - " + (start_end_pptg[index][1]).strftime('%d.%m.%Y')
                elif period_type == 'сутки':
                    period = start_end_dates[index][0].strftime('%d.%m.%Y')
                    period_appg = start_end_appg[index][0].strftime('%d.%m.%Y')
                    period_pptg = start_end_pptg[index][0].strftime('%d.%m.%Y')
                else:
                    period = start_end_dates[index][0].strftime('%d.%m.%Y') + " - " + (start_end_dates[index][1]).strftime('%d.%m.%Y')
                    period_appg = start_end_appg[index][0].strftime('%d.%m.%Y') + " - " + (start_end_appg[index][1]).strftime('%d.%m.%Y')
                    period_pptg = start_end_pptg[index][0].strftime('%d.%m.%Y') + " - " + (start_end_pptg[index][1]).strftime('%d.%m.%Y')

                # собираем показатели, которые хотим вывести в отчет
                values_list = main_pok_dict[tuple([vid_otch_ru_short, period_type])]

                # назначаем Единицу измерени
                if mean_or_sum == 'mean':
                    ed_izm = ['Тыс. тонн в среднем в сутки' if vag_or_t == 't' else 'Вагонов в среднем в сутки'][0]
                elif mean_or_sum == 'sum':
                    # ed_izm = ['Млн. тонн абс' if vag_or_t == 't' else 'Тыс. вагонов абс'][0]
                    ed_izm = ['Тыс. тонн абс' if vag_or_t == 't' else 'Вагонов абс'][0]

                base_start_row = 1
                header_start_row = 6
                start_col_index = 1

                a1_cell = f'Форма анализа погрузки железных дорог на {pd.to_datetime(otch_date).strftime("%d.%m.%Y")} ({", ".join([vid_otch_ru_short, vid_otch_ru[index].lower(), ed_izm.lower()])}{ros_sng})'
                a1_cell = a1_cell.replace('_adm',' с выделением администраций стран назначения')
                sheet.cell(row=base_start_row, column=start_col_index, value=a1_cell)
                sheet.cell(row=base_start_row+1, column=start_col_index, value=f'{datetime.now().strftime("%d.%m.%Y %H:%M:%S")}')

                for value in values_list:
                    value_base = value
                    to_file = (df_list[index].pivot(index=['road_code_pogr','Дорога погрузки'], columns=['road_code_nazn','Дорога назначения'], values=[value])
                               .reorder_levels([1,2,0], axis=1)
                               .sort_index(level=[0,1], ascending=[True, False], axis=1)
                               .droplevel(level=0, axis=1)
                               .droplevel(level=0, axis=0)).reset_index()
                    ## Загружаем его в копию шаблона
                    sheet.cell(row=base_start_row+2, column=start_col_index, value=vid_otch_ru[index])
                    if value in ['ШБО','ТП','Факт']:
                        value = value + " (" + period + ")"
                    elif value in ['АППГ']:
                        value = value + " (" + period_appg + ")"
                    elif value in ['ППТГ']:
                        value = value + " (" + period_pptg + ")"
                    sheet.cell(row=base_start_row+3, column=start_col_index, value=value)
                    sheet.cell(row=base_start_row+4, column=start_col_index, value=ed_izm)

                    # Начальные строки для заголовков
                    start_row = header_start_row + to_file.columns.nlevels  # Отступаем на число уровней MultiIndex
                    # Пишем MultiIndex в заголовок
                    for level in range(to_file.columns.nlevels):
                        for col, val in enumerate(to_file.columns.get_level_values(level), start=start_col_index):
                            sheet.cell(row=header_start_row + level, column=col, value=val)
                    # Пишем данные DataFrame, начиная с нужной строки
                    for r_idx, row in enumerate(to_file.itertuples(), start=start_row):
                        for c_idx, val in enumerate(row[1:], start=start_col_index):
                            sheet.cell(row=r_idx, column=c_idx, value=val)
                    if value_base == '(Факт - ТП) / ТП':
                        for r_idx, row in enumerate(to_file.itertuples(), start=start_row):
                            for c_idx, val in enumerate(row[1:], start=start_col_index):
                                if c_idx == 1:
                                    sheet_for_perc.cell(row=r_idx, column=c_idx, value=val)
                                else:
                                    col_letter = get_column_letter(c_idx)
                                    val_formula = (
                                        f'=IF(AND(SUMIFS({col_letter}:{col_letter},A:A,A{r_idx},AX:AX,"ТП")=0,'
                                        f'SUMIFS({col_letter}:{col_letter},A:A,A{r_idx},AX:AX,"Фа")=0),"П&Ф=0",'
                                        f'IF(AND(SUMIFS({col_letter}:{col_letter},A:A,A{r_idx},AX:AX,"ТП")=0,'
                                        f'SUMIFS({col_letter}:{col_letter},A:A,A{r_idx},AX:AX,"Фа")>0),"П=0",'
                                        f'IF(AND(SUMIFS({col_letter}:{col_letter},A:A,A{r_idx},AX:AX,"ТП")>0,'
                                        f'SUMIFS({col_letter}:{col_letter},A:A,A{r_idx},AX:AX,"Фа")=0),"Ф=0",'
                                        f'IFERROR((SUMIFS({col_letter}:{col_letter},A:A,A{r_idx},AX:AX,"Фа")-'
                                        f'SUMIFS({col_letter}:{col_letter},A:A,A{r_idx},AX:AX,"ТП"))/'
                                        f'SUMIFS({col_letter}:{col_letter},A:A,A{r_idx},AX:AX,"ТП"),0))))'
                                    )
                                    sheet_for_perc.cell(row=r_idx, column=c_idx, value=val_formula)

                    base_start_row += 30
                    header_start_row += 30

                index += 1
                # Сохраняем изменения
        book.save(new_file)
        logging.info(f"Generated file: {new_file_name}")
    except Exception as e:
        raise Exception(f"Не удалось завершить функцию shah_vert: {e}")

@retry(no_att=True)
def shah_vert_gruz(otch_date, vag_or_t = 'vag', mean_or_sum = 'mean', file_path = '', ros_sng = '', shablon_file_name = None):
    try:
        ## Импорты
        import pandas as pd
        import numpy as np
        import matplotlib.pyplot as plt
        import os
        from datetime import datetime, timedelta, date
        from dateutil.relativedelta import relativedelta
        import shutil
        from openpyxl import load_workbook
        from openpyxl.utils import get_column_letter
        from sqlalchemy import create_engine
        import logging

        # задаем вид отчета
        vid_otch_dict = {
            'анализ': {
                'сутки': 'Суточный анализ',

                'срез 3 дн.': 'Анализ накопительно 3 дня',
                'срез 7 дн.': 'Анализ накопительно 7 дней',
                'срез 10 дн.': 'Анализ накопительно 10 дней',

                'с н.м.': 'Исполнение с начала месяца',
                'месяцы': 'X мес. с н.г.'
            },
            'план' : {
                'с н.м.': 'Планирование месяца',

                'срез 3 дн.': 'Планирование накопительно 3 дня',
                'срез 7 дн.': 'Планирование накопительно 7 дней',
                'срез 10 дн.': 'Планирование накопительно 10 дней',

                'месяцы': 'Планирование года'
            }
        }

        main_pok_dict = {
            ('анализ','сутки') : ['ТП','Факт','Факт - ТП','(Факт - ТП) / ТП'],

            ('анализ','срез 3 дн.') : ['ТП','Факт','Факт - ТП','(Факт - ТП) / ТП'],
            ('анализ','срез 7 дн.') : ['ТП','Факт','Факт - ТП','(Факт - ТП) / ТП'],
            ('анализ','срез 10 дн.') : ['ТП','Факт','Факт - ТП','(Факт - ТП) / ТП'],

            ('анализ','с н.м.') : ['АППГ','ТП','Факт','Факт - ТП','(Факт - ТП) / ТП','Факт - АППГ'],
            ('анализ','месяцы') : ['АППГ','ТП','Факт','Факт - ТП','(Факт - ТП) / ТП','Факт - АППГ'],
            ('план','с н.м.') : ['АППГ','ППТГ','ТП','ТП - АППГ','ТП - ППТГ'],

            ('план','срез 3 дн.') : ['ТП'],
            ('план','срез 7 дн.') : ['ТП'],
            ('план','срез 10 дн.') : ['ТП'],

            ('план','месяцы') : ['АППГ','ТП','ТП - АППГ']
        }
        def form_shah_new(period_type, otch_date, vag_or_t = vag_or_t, mean_or_sum = mean_or_sum, vid_otch_ru_short = '', vid_otch_dict = vid_otch_dict): # vag_or_t -> 'vag' | 't' # included_cols -> ['АППГ','ППТГ','ШБО','ТП','Факт','ШБО - АППГ','ТП - ШБО','ТП - АППГ','ТП - ППТГ','Факт - ТП','Факт - АППГ'] # vid_otch -> 'анализ' | 'план'
            try:
                # задаем параметры для выгрузки тонн или вагонов
                if vag_or_t == 'vag':
                    table = 'sis_skpp_gruz_w_sng'
                elif vag_or_t == 't':
                    table = f'ih_skpp{ros_sng}'

                # подключение к базе
                try:
                    if os.getlogin() == 'musinrm':
                        user_host = 'localhost'
                    else:
                        user_host = 'localhost'
                except:
                    user_host = 'localhost'

                db_config = {
                    'user': os.getenv('DB_USER', ''),
                    'pwd': os.getenv('DB_PASSWORD', ''),
                    'host': os.getenv('DB_HOST', user_host),
                    'port': os.getenv('DB_PORT', '5432'),
                    'db': os.getenv('DB_NAME', 'cd'),
                }
                engine = create_engine('postgresql+psycopg2://{}:{}@{}:{}/{}'.format(db_config['user'], db_config['pwd'],
                                                                                     db_config['host'],
                                                                                     db_config['port'], db_config['db']))

                ## Определяем интервал дат. АППГ, ППТГ теперь только в с н.м.
                def otch_dates(period_type='', date=None, vid_otch_ru_short=None):
                    try:
                        def is_last_day_of_month(date):
                            date = pd.to_datetime(date)
                            next_day = date + timedelta(days=1)
                            return next_day.month != date.month

                        if period_type == 'с н.м.' and vid_otch_ru_short == 'анализ':
                            end_date = pd.to_datetime(date)
                            start_date = end_date.replace(day=1)
                        elif period_type == 'с н.м.' and vid_otch_ru_short == 'план' and not is_last_day_of_month(pd.to_datetime(date)):
                            end_date = pd.to_datetime(date).replace(day=1) - timedelta(days=1)
                            start_date = end_date.replace(day=1)
                        elif period_type == 'с н.м.' and vid_otch_ru_short == 'план' and is_last_day_of_month(pd.to_datetime(date)):
                            end_date = pd.to_datetime(date)
                            start_date = end_date.replace(day=1)
                        elif period_type == 'сутки':
                            start_date = pd.to_datetime(date)
                            end_date = pd.to_datetime(date)

                        elif period_type == 'срез 3 дн.':
                            end_date = pd.to_datetime(date)
                            start_date = end_date - timedelta(days=3)
                        elif period_type == 'срез 7 дн.':
                            end_date = pd.to_datetime(date)
                            start_date = end_date - timedelta(days=7)
                        elif period_type == 'срез 10 дн.':
                            end_date = pd.to_datetime(date)
                            start_date = end_date - timedelta(days=10)

                        elif period_type == 'interval':
                            start_date = pd.to_datetime(date[0])
                            end_date = pd.to_datetime(date[1])
                        elif period_type == 'месяцы' and not is_last_day_of_month(pd.to_datetime(date)):
                            end_date = pd.to_datetime(date).replace(day=1) - timedelta(days=1)
                            start_date = end_date.replace(day=1).replace(month=1)
                        elif period_type == 'месяцы' and is_last_day_of_month(pd.to_datetime(date)):
                            end_date = pd.to_datetime(date)
                            start_date = end_date.replace(day=1).replace(month=1)
                        else:
                            raise ValueError('No such period_type!')

                        if is_last_day_of_month(pd.to_datetime(date)):
                            start_pptg = start_date - relativedelta(months=1)
                            end_pptg = end_date - relativedelta(months=1)
                        else:
                            start_pptg = start_date - relativedelta(months=1)
                            end_pptg = (end_date - relativedelta(months=1)).replace(day=1) + relativedelta(months=1) - timedelta(days=1)
                        start_appg = start_date - relativedelta(years=1)
                        end_appg = end_date - relativedelta(years=1)

                        return start_date, end_date, start_appg, end_appg, start_pptg, end_pptg
                    except Exception as e:
                        raise Exception(f"Не удалось завершить функцию otch_dates: {e}")

                start_date, end_date, start_appg, end_appg, start_pptg, end_pptg = otch_dates(period_type, otch_date, vid_otch_ru_short)

                if period_type == 'месяцы':
                    vid_otch_dict['анализ']['месяцы'] = vid_otch_dict['анализ']['месяцы'].replace('X',str((end_date.month - start_date.month) + 1))

                vid_otch_ru = vid_otch_dict[vid_otch_ru_short][period_type]

                shadow_cols_t = ['--' if vag_or_t != 't' else ''][0]
                shadow_cols_vag = ['--' if vag_or_t != 'vag' else ''][0]

                t_skpp_base = pd.read_sql(f'''
                    SELECT 
                        date "Дата",
                        dor_pogr "Дорога погрузки",
                        CASE
                            WHEN rc1.s_name = 'ЖДЯ' THEN 100 + 700
                            WHEN rc1.s_name = 'РУБ' THEN 101 + 700
                            WHEN rc1.s_name = 'КРМ' THEN 102 + 700
                            WHEN rc1.s_name = 'ЖДН' THEN 103 + 700
                            WHEN rc1.s_name = 'БЕЛ' THEN 104 + 700
                            WHEN rc1.s_name = 'УКР' THEN 105 + 700
                            WHEN rc1.s_name = 'МЛД' THEN 106 + 700
                            WHEN rc1.s_name = 'АЗБ' THEN 107 + 700
                            WHEN rc1.s_name = 'АРМ' THEN 108 + 700
                            WHEN rc1.s_name = 'ГРЗ' THEN 109 + 700
                            WHEN rc1.s_name = 'КЗХ' THEN 110 + 700
                            WHEN rc1.s_name = 'УЗБ' THEN 111 + 700
                            WHEN rc1.s_name = 'ТРК' THEN 112 + 700
                            WHEN rc1.s_name = 'КРГ' THEN 113 + 700
                            WHEN rc1.s_name = 'ТДЖ' THEN 114 + 700
                            WHEN rc1.s_name = 'ЭСТ' THEN 115 + 700
                            WHEN rc1.s_name = 'ЛАТ' THEN 116 + 700
                            WHEN rc1.s_name = 'ЛИТ' THEN 117 + 700
                            ELSE rc1.road_code + 700
                        END road_code_pogr,
                        dor_nazn "Дорога назначения",
                        CASE
                            WHEN rc2.s_name = 'ЖДЯ' THEN 100 + 700
                            WHEN rc2.s_name = 'РУБ' THEN 101 + 700
                            WHEN rc2.s_name = 'КРМ' THEN 102 + 700
                            WHEN rc2.s_name = 'ЖДН' THEN 103 + 700
                            WHEN rc2.s_name = 'БЕЛ' THEN 104 + 700
                            WHEN rc2.s_name = 'УКР' THEN 105 + 700
                            WHEN rc2.s_name = 'МЛД' THEN 106 + 700
                            WHEN rc2.s_name = 'АЗБ' THEN 107 + 700
                            WHEN rc2.s_name = 'АРМ' THEN 108 + 700
                            WHEN rc2.s_name = 'ГРЗ' THEN 109 + 700
                            WHEN rc2.s_name = 'КЗХ' THEN 110 + 700
                            WHEN rc2.s_name = 'УЗБ' THEN 111 + 700
                            WHEN rc2.s_name = 'ТРК' THEN 112 + 700
                            WHEN rc2.s_name = 'КРГ' THEN 113 + 700
                            WHEN rc2.s_name = 'ТДЖ' THEN 114 + 700
                            WHEN rc2.s_name = 'ЭСТ' THEN 115 + 700
                            WHEN rc2.s_name = 'ЛАТ' THEN 116 + 700
                            WHEN rc2.s_name = 'ЛИТ' THEN 117 + 700
                            ELSE rc2.road_code + 700
                        END road_code_nazn
                        , gruz "Группа груза"
            --             ,plan_ish "ШБО"
                        ,plan "ТП"
                        ,plan_{vag_or_t} "ИСКПП"
                        ,sogl_{vag_or_t} "ССКПП"
                        {shadow_cols_vag},sutki "Факт"
                        --{shadow_cols_t},CASE WHEN date < '2024-09-01' THEN fact_otch_t ELSE sutki END "Факт" 
                        {shadow_cols_t},CASE WHEN date < '2025-02-01' THEN fact_otch_t ELSE sutki END "Факт" 
        --                 {shadow_cols_t},sutki "Факт" 
                    FROM {table}
                    LEFT JOIN sp_road_code rc1 on rc1.s_name = {table}.dor_pogr
                    LEFT JOIN sp_road_code rc2 on rc2.s_name = {table}.dor_nazn
                    WHERE 1=1
                        and (dor_pogr in ('ОКТ','КЛГ','МСК','ГОР','СЕВ','СКВ','ЮВС','ПРВ','КБШ','СВР','ЮУР','ЗСБ','КРС','ВСБ','ЗАБ','ДВС','ЖДЯ','РУБ','КРМ','ЖДН') and 
                             dor_nazn in ('ОКТ','КЛГ','МСК','ГОР','СЕВ','СКВ','ЮВС','ПРВ','КБШ','СВР','ЮУР','ЗСБ','КРС','ВСБ','ЗАБ','ДВС','ЖДЯ','РУБ','КРМ','ЖДН','БЕЛ','УКР','МЛД','АЗБ','АРМ','ГРЗ','КЗХ','УЗБ','ТРК','КРГ','ТДЖ','ЭСТ','ЛАТ','ЛИТ'))                         
                        and (
                            (date >= '{start_date}' and date <= '{end_date}')
                            or (date >= '{start_pptg}' and date <= '{end_pptg}')
                            or (date >= '{start_appg}' and date <= '{end_appg}')
                        )
                ''', engine, parse_dates='date')

                def prepare_corrs(df):
                    df_dates = df[['Дата']].drop_duplicates()

                    # Дороги отправления
                    pogr_data = {
                        'Дорога погрузки': ['ОКТ', 'КЛГ', 'МСК', 'ГОР', 'СЕВ', 'СКВ', 'ЮВС', 'ПРВ', 'КБШ', 'СВР',
                                            'ЮУР', 'ЗСБ', 'КРС', 'ВСБ', 'ЗАБ', 'ДВС', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН'],
                        'road_code_pogr': [701, 710, 717, 724, 728, 751, 758, 761, 763, 776,
                                           780, 783, 788, 792, 794, 796, 800, 801, 802, 803]
                    }
                    # Дороги назначения
                    nazn_data = {
                        'Дорога назначения': ['ОКТ', 'КЛГ', 'МСК', 'ГОР', 'СЕВ', 'СКВ', 'ЮВС', 'ПРВ', 'КБШ', 'СВР',
                                              'ЮУР', 'ЗСБ', 'КРС', 'ВСБ', 'ЗАБ', 'ДВС', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН',
                                              'БЕЛ', 'УКР', 'МЛД', 'АЗБ', 'АРМ', 'ГРЗ', 'КЗХ', 'УЗБ', 'ТРК', 'КРГ',
                                              'ТДЖ', 'ЭСТ', 'ЛАТ', 'ЛИТ'],
                        'road_code_nazn': [701, 710, 717, 724, 728, 751, 758, 761, 763, 776,
                                           780, 783, 788, 792, 794, 796, 800, 801, 802, 803,
                                           804, 805, 806, 807, 808, 809, 810, 811, 812, 813,
                                           814, 815, 816, 817]
                    }
                    gruz_data = {'Группа груза': ['УГОЛЬ','КОКС','НЕФТЬ','РУДЫ',
                                                  'ЧЕРНЫЕ МЕТАЛЛЫ','ЛЕСНЫЕ ГРУЗЫ',
                                                  'МИНЕРАЛЬНО-СТРОИТЕЛЬНЫЕ ГРУЗЫ','УДОБРЕНИЯ',
                                                  'ХЛЕБНЫЕ ГРУЗЫ','ОСТАЛЬНЫЕ ГРУЗЫ'
                                                  ]}

                    # Преобразуем в DataFrame
                    df_pogr = pd.DataFrame(pogr_data)
                    df_nazn = pd.DataFrame(nazn_data)
                    df_gruz = pd.DataFrame(gruz_data)
                    # Декартово произведение
                    df_corrs = df_pogr.merge(df_nazn, how='cross').merge(df_gruz, how='cross')
                    df_corrs_dates = df_dates.merge(df_corrs, how='cross')
                    return df_corrs_dates

                t_skpp = (prepare_corrs(t_skpp_base).merge(t_skpp_base, on = ['Дата','Дорога погрузки','road_code_pogr','Дорога назначения','road_code_nazn', 'Группа груза'], how='left')).fillna(0)


                ## Добавляем строки с разными группировками
                def add_groupped_rows(df):
                    try:
                        # словарь с кодами для правильной сортировки и группировки
                        group_dict = {
                            'itog_pogr': {
                                'Всего': ['ОКТ','КЛГ','МСК','ГОР','СЕВ','СВР','СКВ','ЮВС','ПРВ','КБШ','ЮУР','ЗСБ','КРС','ВСБ','ЗАБ','ДВС','ЖДЯ','РУБ','КРМ','ЖДН'],
                                'УДАЛИТЬ': ['БЕЛ','УКР','МЛД','АЗБ','АРМ','ГРЗ','КЗХ','УЗБ','ТРК','КРГ','ТДЖ','ЭСТ','ЛАТ','ЛИТ']
                            },
                            'itog_nazn': {
                                'Всего': ['ОКТ','КЛГ','МСК','ГОР','СЕВ','СВР','СКВ','ЮВС','ПРВ','КБШ','ЮУР','ЗСБ','КРС','ВСБ','ЗАБ','ДВС','ЖДЯ','РУБ','КРМ','ЖДН','БЕЛ','УКР','МЛД','АЗБ','АРМ','ГРЗ','КЗХ','УЗБ','ТРК','КРГ','ТДЖ','ЭСТ','ЛАТ','ЛИТ']
                            },
                            'poly': {
                                'СЗП': ['ОКТ','КЛГ','МСК','ГОР','СЕВ','СВР'],
                                'ЮЗП': ['СКВ','ЮВС','ПРВ','КБШ','ЮУР'],
                                'ВП': ['ЗСБ','КРС','ВСБ','ЗАБ','ДВС'],
                                'УДАЛИТЬ': ['ЖДЯ','РУБ','КРМ','ЖДН','БЕЛ','УКР','МЛД','АЗБ','АРМ','ГРЗ','КЗХ','УЗБ','ТРК','КРГ','ТДЖ','ЭСТ','ЛАТ','ЛИТ']
                            },
                            'napr': { # СЗ	ЮЗ	Восток
                                'СЗ': ['ОКТ','КЛГ','МСК','СЕВ'],
                                'ЮЦ': ['ГОР','СКВ','ЮВС','ПРВ','КБШ','СВР','ЮУР','ЗСБ'],
                                'В': ['КРС','ВСБ','ЗАБ','ДВС','ЖДЯ','РУБ'],
                                'УДАЛИТЬ': ['КРМ','ЖДН','БЕЛ','УКР','МЛД','АЗБ','АРМ','ГРЗ','КЗХ','УЗБ','ТРК','КРГ','ТДЖ','ЭСТ','ЛАТ','ЛИТ']
                            },
                            'proch': {
                                'Проч. РФ': ['ЖДЯ','РУБ','КРМ','ЖДН'],
                                'УДАЛИТЬ': ['ОКТ','КЛГ','МСК','ГОР','СЕВ','СВР','СКВ','ЮВС','ПРВ','КБШ','ЮУР','ЗСБ','КРС','ВСБ','ЗАБ','ДВС','БЕЛ','УКР','МЛД','АЗБ','АРМ','ГРЗ','КЗХ','УЗБ','ТРК','КРГ','ТДЖ','ЭСТ','ЛАТ','ЛИТ'],
                            },
                            'sng': {
                                'СНГ': ['БЕЛ','УКР','МЛД','АЗБ','АРМ','ГРЗ','КЗХ','УЗБ','ТРК','КРГ','ТДЖ','ЭСТ','ЛАТ','ЛИТ'],
                                'УДАЛИТЬ': ['ОКТ','КЛГ','МСК','ГОР','СЕВ','СВР','СКВ','ЮВС','ПРВ','КБШ','ЮУР','ЗСБ','КРС','ВСБ','ЗАБ','ДВС','ЖДЯ','РУБ','КРМ','ЖДН'],
                            },
                            'sprav': {
                                'Местная': [True],
                                'На др. ЖД': [False],
                            },
                        }
                        # словарь для назначения кодов
                        group_code_dict = {'Всего':100,'СЗ':201,'ЮЦ':202,'В':203,'СЗП':301,'ЮЗП':302,'ВП':303,'Проч. РФ':401,'СНГ':501,'Местная':601,'На др. ЖД':602, 'УДАЛИТЬ':10000}

                        def get_group(road, group_dict, group_type = ''):
                            dict = group_dict[group_type]
                            for group, roads in dict.items():
                                if road in roads:
                                    return group
                            raise ValueError(f'No road "{road}" in group_dict.')

                        for pogr_dot_ru, pogr_dot_en in zip(['погрузки'], ['pogr']):
                            for cat_ru, cat_en in zip(['Полигон','Всего',],
                                                      ['poly','itog_pogr']):
                                df[f'{cat_ru} {pogr_dot_ru}'] = df[f'Дорога {pogr_dot_ru}'].apply(lambda x: get_group(x, group_dict, f'{cat_en}'))
                                df[f'{cat_en}_code_{pogr_dot_en}'] = df[f'{cat_ru} {pogr_dot_ru}'].apply(lambda x: group_code_dict[x])

                        for nazn_dot_ru, nazn_dot_en in zip(['назначения'], ['nazn']):
                            for cat_ru, cat_en in zip(['Полигон','Всего','Направление','Прочее','Справочно','СНГ'],
                                                      ['poly','itog_nazn','napr','proch','sprav','sng']):
                                if cat_en != 'sprav':
                                    df[f'{cat_ru} {nazn_dot_ru}'] = df[f'Дорога {nazn_dot_ru}'].apply(lambda x: get_group(x, group_dict, f'{cat_en}'))
                                elif cat_en == 'sprav':
                                    df[f'{cat_ru} {nazn_dot_ru}'] = df[['Дорога погрузки','Дорога назначения']].apply(lambda row: get_group((row['Дорога погрузки'] == row['Дорога назначения']), group_dict, f'{cat_en}'), axis=1)
                                df[f'{cat_en}_code_{nazn_dot_en}'] = df[f'{cat_ru} {nazn_dot_ru}'].apply(lambda x: group_code_dict[x])

                        # словарь для переименования
                        rename_dict ={
                            # полигон
                            'Полигон погрузки': 'Дорога погрузки',
                            'poly_code_pogr': 'road_code_pogr',
                            'Полигон назначения': 'Дорога назначения',
                            'poly_code_nazn': 'road_code_nazn',
                            # всего
                            'Всего погрузки': 'Дорога погрузки',
                            'itog_pogr_code_pogr': 'road_code_pogr',
                            'Всего назначения': 'Дорога назначения',
                            'itog_nazn_code_nazn': 'road_code_nazn',
                            # направления
                            'Направление назначения': 'Дорога назначения',
                            'napr_code_nazn': 'road_code_nazn',
                            # прочее
                            'Прочее назначения': 'Дорога назначения',
                            'proch_code_nazn': 'road_code_nazn',
                            # справочно
                            'Справочно назначения': 'Дорога назначения',
                            'sprav_code_nazn': 'road_code_nazn',
                            # снг
                            'СНГ назначения': 'Дорога назначения',
                            'sng_code_nazn': 'road_code_nazn'
                        }
                        # столбцы для правильного concat
                        final_columns = ['Дата','Дорога погрузки','road_code_pogr','Дорога назначения','road_code_nazn','Группа груза','ТП','ИСКПП','ССКПП','Факт']
                        conc_df = pd.concat([df[final_columns]], axis=0)
                        for comb in [
                            # полигон
                            ['Дата','Полигон погрузки','poly_code_pogr','Полигон назначения','poly_code_nazn','Группа груза'],
                            ['Дата','Полигон погрузки','poly_code_pogr','Дорога назначения','road_code_nazn','Группа груза'],
                            ['Дата','Дорога погрузки','road_code_pogr','Полигон назначения','poly_code_nazn','Группа груза'],
                            # Всего
                            ['Дата','Всего погрузки','itog_pogr_code_pogr','Всего назначения','itog_nazn_code_nazn','Группа груза'],
                            ['Дата','Всего погрузки','itog_pogr_code_pogr','Дорога назначения','road_code_nazn','Группа груза'],
                            ['Дата','Дорога погрузки','road_code_pogr','Всего назначения','itog_nazn_code_nazn','Группа груза'],
                            # Всего - полигон
                            ['Дата','Всего погрузки','itog_pogr_code_pogr','Полигон назначения','poly_code_nazn','Группа груза'],
                            ['Дата','Полигон погрузки','poly_code_pogr','Всего назначения','itog_nazn_code_nazn','Группа груза'],
                            # направление
                            ['Дата','Всего погрузки','itog_pogr_code_pogr','Направление назначения','napr_code_nazn','Группа груза'],
                            ['Дата','Полигон погрузки','poly_code_pogr','Направление назначения','napr_code_nazn','Группа груза'],
                            ['Дата','Дорога погрузки','road_code_pogr','Направление назначения','napr_code_nazn','Группа груза'],
                            # справочно
                            ['Дата','Всего погрузки','itog_pogr_code_pogr','Справочно назначения','sprav_code_nazn','Группа груза'],
                            ['Дата','Полигон погрузки','poly_code_pogr','Справочно назначения','sprav_code_nazn','Группа груза'],
                            ['Дата','Дорога погрузки','road_code_pogr','Справочно назначения','sprav_code_nazn','Группа груза'],
                            # прочее
                            ['Дата','Всего погрузки','itog_pogr_code_pogr','Прочее назначения','proch_code_nazn','Группа груза'],
                            ['Дата','Полигон погрузки','poly_code_pogr','Прочее назначения','proch_code_nazn','Группа груза'],
                            ['Дата','Дорога погрузки','road_code_pogr','Прочее назначения','proch_code_nazn','Группа груза'],
                            ['Дата','Всего погрузки','itog_pogr_code_pogr','СНГ назначения','sng_code_nazn','Группа груза'],
                            ['Дата','Полигон погрузки','poly_code_pogr','СНГ назначения','sng_code_nazn','Группа груза'],
                            ['Дата','Дорога погрузки','road_code_pogr','СНГ назначения','sng_code_nazn','Группа груза'],
                        ]:
                            conc_df = pd.concat([conc_df,
                                                 (df[comb + ['ТП','ИСКПП','ССКПП','Факт']].groupby(comb, as_index=False).sum().rename(rename_dict, axis=1))[final_columns]],
                                                axis=0)
                        conc_df = conc_df[~conc_df.eq('УДАЛИТЬ').any(axis=1)]

                        return conc_df
                    except Exception as e:
                        raise Exception(f"Не удалось завершить функцию add_groupped_rows: {e}")


                t_skpp = add_groupped_rows(t_skpp)


                # Группируем и добавляем столбцы АППГ, ППТГ
                def pivot_appg_pptg(df, start_date, end_date, start_appg, end_appg, start_pptg, end_pptg):
                    try:
                        tg = df[(df['Дата'] >= start_date) & (df['Дата'] <= end_date)]
                        tg = tg.groupby(['road_code_pogr','Дорога погрузки','road_code_nazn','Дорога назначения','Группа груза'], as_index=False).agg(
                            ТП = ('ТП',mean_or_sum),
                            ИСКПП = ('ИСКПП',mean_or_sum),
                            ССКПП = ('ССКПП',mean_or_sum),
                            Факт = ('Факт',mean_or_sum)
                        )

                        appg = df[(df['Дата'] >= start_appg) & (df['Дата'] <= end_appg)][['Дата','Дорога погрузки','road_code_pogr','Дорога назначения','road_code_nazn','Группа груза','Факт']].rename({'Факт': 'АППГ'}, axis=1)
                        pptg = df[(df['Дата'] >= start_pptg) & (df['Дата'] <= end_pptg)][['Дата','Дорога погрузки','road_code_pogr','Дорога назначения','road_code_nazn','Группа груза','Факт']].rename({'Факт': 'ППТГ'}, axis=1)

                        appg = appg.groupby(['road_code_pogr','Дорога погрузки','road_code_nazn','Дорога назначения','Группа груза'], as_index=False).agg(АППГ = ('АППГ',mean_or_sum))

                        pptg = pptg.groupby(['road_code_pogr','Дорога погрузки','road_code_nazn','Дорога назначения','Группа груза'], as_index=False).agg(ППТГ = ('ППТГ',mean_or_sum))

                        tg = ((tg
                               .merge(appg, on=['Дорога погрузки','road_code_pogr','Дорога назначения','road_code_nazn','Группа груза'], how='left')
                               )
                              .merge(pptg, on=['Дорога погрузки','road_code_pogr','Дорога назначения','road_code_nazn','Группа груза'], how='left')
                              ).fillna(0)

                        return tg
                    except Exception as e:
                        raise Exception(f"Не удалось завершить функцию pivot_appg_pptg: {e}")

                t_skpp = pivot_appg_pptg(t_skpp, start_date, end_date, start_appg, end_appg, start_pptg, end_pptg)

                t_skpp = t_skpp[~t_skpp['Дорога погрузки'].isin(['БЕЛ','УКР','МЛД','АЗБ','АРМ','ГРЗ','КЗХ','УЗБ','ТРК','КРГ','ТДЖ','ЭСТ','ЛАТ','ЛИТ'])]

                # считаем отклонения
                pok_dict = {
                    'ТП - АППГ': ['ТП','АППГ'],
                    'ТП - ППТГ': ['ТП','ППТГ'],
                    'Факт - ТП': ['Факт','ТП'],
                    '(Факт - ТП) / ТП': ['Факт','ТП'],
                    'Факт - АППГ': ['Факт','АППГ']
                }
                for key in pok_dict:
                    if '/' in key:
                        t_skpp[key] = (t_skpp[f'{pok_dict[key][0]}'] - t_skpp[f'{pok_dict[key][1]}']) / t_skpp[f'{pok_dict[key][1]}']
                    else:
                        t_skpp[key] = t_skpp[f'{pok_dict[key][0]}'] - t_skpp[f'{pok_dict[key][1]}']

                return [t_skpp, [start_date, end_date], [start_appg, end_appg], [start_pptg, end_pptg], vid_otch_ru, user_host]
            except Exception as e:
                raise Exception(f"Не удалось завершить функцию form_shah_new: {e}")


        df_list = []
        start_end_dates = []
        start_end_appg = []
        start_end_pptg = []
        vid_otch_ru = []
        user_host = []

        for vid_otch_ru_short in vid_otch_dict.keys():
            for period_type in vid_otch_dict[vid_otch_ru_short].keys():
                result = form_shah_new(period_type, otch_date, vag_or_t = vag_or_t, mean_or_sum = mean_or_sum, vid_otch_ru_short = vid_otch_ru_short, vid_otch_dict=vid_otch_dict)
                df_list.append(result[0])
                start_end_dates.append(result[1])
                start_end_appg.append(result[2])
                start_end_pptg.append(result[3])
                vid_otch_ru.append(result[4])
                user_host.append(result[5])

        for vo, per in zip(vid_otch_ru, [[j.strftime('%d.%m.%Y') for j in i] for i in start_end_dates]):
            print(f'{vo} {per}')

        user_host = list(set(user_host))[0]

        def copy_excel_file(user_host, otch_date, vag_or_t, file_path, shablon_file_name, ros_sng):
            if user_host.startswith('localhost'):
                if file_path == '':
                    shablon_file = os.path.join(os.getcwd(), shablon_file_name)
                else:
                    shablon_file = os.path.join(fr"C:\form_shah", shablon_file_name)
            else:
                shablon_file = os.path.join('/home/telaveli87/BIG_SHAH/', shablon_file_name)

            if 'MOD' in shablon_file_name:
                new_file_name =  f'MOD Шахматка (вертикальная, грузы) {otch_date}_{vag_or_t}_{mean_or_sum}.xlsx'
            else:
                new_file_name =  f'Шахматка (вертикальная, грузы) {otch_date}_{vag_or_t}_{mean_or_sum}{ros_sng}.xlsx'
            new_file_name = new_file_name.replace('_t','_тонны').replace('_vag','_вагоны').replace('_sum','_абс').replace('_mean','_средн').replace('_adm','_с выд. адм.н')
            if user_host.startswith('localhost'):
                if file_path == '':
                    new_file = os.path.join(os.getcwd(), new_file_name)
                else:
                    new_file = os.path.join(file_path, new_file_name)
            else:
                new_file = os.path.join('/home/telaveli87/BIG_SHAH_OTCH/', new_file_name)

            shutil.copy(shablon_file, new_file)
            return new_file, new_file_name

        new_file, new_file_name = copy_excel_file(user_host, otch_date, vag_or_t, file_path, shablon_file_name, ros_sng)

        book = load_workbook(new_file)


        gr_sort_dict = {'ВСЕГО': '00_ВСЕГО',
                        'УГОЛЬ': '01_УГОЛЬ',
                        'КОКС': '02_КОКС',
                        'НЕФТЬ': '03_НЕФТЬ',
                        'РУДЫ': '04_РУДЫ',
                        'ЧЕРНЫЕ МЕТАЛЛЫ': '05_ЧЕРНЫЕ МЕТАЛЛЫ',
                        'ЛЕСНЫЕ ГРУЗЫ': '06_ЛЕСНЫЕ ГРУЗЫ',
                        'МИНЕРАЛЬНО-СТРОИТЕЛЬНЫЕ ГРУЗЫ': '07_МИНЕРАЛЬНО-СТРОИТЕЛЬНЫЕ ГРУЗЫ',
                        'УДОБРЕНИЯ': '08_УДОБРЕНИЯ',
                        'ХЛЕБНЫЕ ГРУЗЫ': '09_ХЛЕБНЫЕ ГРУЗЫ',
                        'ОСТАЛЬНЫЕ ГРУЗЫ': '10_ОСТАЛЬНЫЕ ГРУЗЫ'}

        index = 0
        for vid_otch_ru_short in vid_otch_dict.keys():
            for period_type in vid_otch_dict[vid_otch_ru_short].keys():
                sheet = book[f'ИД_{vid_otch_ru_short}_{period_type}']
                sheet_for_perc = book[f'Ф_{vid_otch_ru_short}_{period_type}']

                ## Назначаем Вид отчета
                if period_type == 'с н.м.':
                    period = start_end_dates[index][1].strftime('%d.%m.%Y') + " С Н.М."
                    period_appg = start_end_appg[index][1].strftime('%d.%m.%Y') + " С Н.М."
                    period_pptg = start_end_pptg[index][1].strftime('%d.%m.%Y') + " С Н.М."
                elif period_type == 'месяцы':
                    period = start_end_dates[index][0].strftime('%d.%m.%Y') + " - " + (start_end_dates[index][1]).strftime('%d.%m.%Y')
                    period_appg = start_end_appg[index][0].strftime('%d.%m.%Y') + " - " + (start_end_appg[index][1]).strftime('%d.%m.%Y')
                    period_pptg = start_end_pptg[index][0].strftime('%d.%m.%Y') + " - " + (start_end_pptg[index][1]).strftime('%d.%m.%Y')
                elif period_type == 'сутки':
                    period = start_end_dates[index][0].strftime('%d.%m.%Y')
                    period_appg = start_end_appg[index][0].strftime('%d.%m.%Y')
                    period_pptg = start_end_pptg[index][0].strftime('%d.%m.%Y')
                else:
                    period = start_end_dates[index][0].strftime('%d.%m.%Y') + " - " + (start_end_dates[index][1]).strftime('%d.%m.%Y')
                    period_appg = start_end_appg[index][0].strftime('%d.%m.%Y') + " - " + (start_end_appg[index][1]).strftime('%d.%m.%Y')
                    period_pptg = start_end_pptg[index][0].strftime('%d.%m.%Y') + " - " + (start_end_pptg[index][1]).strftime('%d.%m.%Y')

                # собираем показатели, которые хотим вывести в отчет
                values_list = main_pok_dict[tuple([vid_otch_ru_short, period_type])]

                # назначаем Единицу измерени
                if mean_or_sum == 'mean':
                    ed_izm = ['Тыс. тонн в среднем в сутки' if vag_or_t == 't' else 'Вагонов в среднем в сутки'][0]
                elif mean_or_sum == 'sum':
                    # ed_izm = ['Млн. тонн абс' if vag_or_t == 't' else 'Тыс. вагонов абс'][0]
                    ed_izm = ['Тыс. тонн абс' if vag_or_t == 't' else 'Вагонов абс'][0]

                base_start_row = 1
                header_start_row = 6
                start_col_index = 1

                a1_cell = f'Форма анализа погрузки железных дорог на {pd.to_datetime(otch_date).strftime("%d.%m.%Y")} ({", ".join([vid_otch_ru_short, vid_otch_ru[index].lower(), ed_izm.lower()])} по группам грузов{ros_sng})'
                a1_cell = a1_cell.replace('_adm',' с выделением администраций стран назначения')
                sheet.cell(row=base_start_row, column=start_col_index, value=a1_cell)
                sheet.cell(row=base_start_row+1, column=start_col_index, value=f'{datetime.now().strftime("%d.%m.%Y %H:%M:%S")}')

                temp_df = df_list[index]
                temp_df['Группа груза'] = temp_df['Группа груза'].apply(lambda x: gr_sort_dict[x])
                for value in values_list:
                    value_base = value
                    temp_df = temp_df[temp_df['Группа груза'] != '00_ВСЕГО']
                    temp_df_total = temp_df.copy()
                    temp_df_total['Группа груза'] = '00_ВСЕГО'
                    if value_base == '(Факт - ТП) / ТП':
                        temp_df_total = temp_df_total.groupby(['road_code_pogr', 'Дорога погрузки', 'road_code_nazn', 'Дорога назначения', 'Группа груза'], as_index=False).mean()
                    else:
                        temp_df_total = temp_df_total.groupby(['road_code_pogr', 'Дорога погрузки', 'road_code_nazn', 'Дорога назначения', 'Группа груза'], as_index=False).sum()
                    temp_df = pd.concat([temp_df, temp_df_total], axis=0)

                    to_file = (temp_df.pivot(index=['road_code_pogr','Дорога погрузки','Группа груза'], columns=['road_code_nazn','Дорога назначения'], values=[value])
                               .reorder_levels([1,2,0], axis=1)
                               .sort_index(level=[0,1], ascending=[True, False], axis=1)
                               .droplevel(level=0, axis=1)
                               .droplevel(level=0, axis=0))
                    to_file.index = pd.MultiIndex.from_arrays([to_file.index.get_level_values('Дорога погрузки'), to_file.index.get_level_values('Группа груза').map(lambda x: x[3:])], names=to_file.index.names)
                    to_file = to_file.reset_index()
                    ## Загружаем его в копию шаблона
                    sheet.cell(row=base_start_row+2, column=start_col_index, value=vid_otch_ru[index])
                    if value in ['ШБО','ТП','Факт']:
                        value = value + " (" + period + ")"
                    elif value in ['АППГ']:
                        value = value + " (" + period_appg + ")"
                    elif value in ['ППТГ']:
                        value = value + " (" + period_pptg + ")"
                    sheet.cell(row=base_start_row+3, column=start_col_index, value=value)
                    sheet.cell(row=base_start_row+4, column=start_col_index, value=ed_izm)

                    # Начальные строки для заголовков
                    start_row = header_start_row + to_file.columns.nlevels  # Отступаем на число уровней MultiIndex
                    # Пишем MultiIndex в заголовок
                    for level in range(to_file.columns.nlevels):
                        for col, val in enumerate(to_file.columns.get_level_values(level), start=start_col_index):
                            sheet.cell(row=header_start_row + level, column=col, value=val)
                    # Пишем данные DataFrame, начиная с нужной строки
                    for r_idx, row in enumerate(to_file.itertuples(), start=start_row):
                        for c_idx, val in enumerate(row[1:], start=start_col_index):
                            sheet.cell(row=r_idx, column=c_idx, value=val)

                    if value_base == '(Факт - ТП) / ТП':
                        for r_idx, row in enumerate(to_file.itertuples(), start=start_row):
                            for c_idx, val in enumerate(row[1:], start=start_col_index):
                                # if c_idx == 3:
                                #     sheet_for_perc.cell(row=r_idx, column=c_idx, value=val)
                                if c_idx >= 3:
                                    col_letter = get_column_letter(c_idx)
                                    val_formula = (
                                        f'=IF(AND(SUMIFS({col_letter}:{col_letter},B:B,B{r_idx},A:A,A{r_idx},AY:AY,"ТП")=0,'
                                        f'SUMIFS({col_letter}:{col_letter},B:B,B{r_idx},A:A,A{r_idx},AY:AY,"Фа")=0),"П&Ф=0",'
                                        f'IF(AND(SUMIFS({col_letter}:{col_letter},B:B,B{r_idx},A:A,A{r_idx},AY:AY,"ТП")=0,'
                                        f'SUMIFS({col_letter}:{col_letter},B:B,B{r_idx},A:A,A{r_idx},AY:AY,"Фа")>0),"П=0",'
                                        f'IF(AND(SUMIFS({col_letter}:{col_letter},B:B,B{r_idx},A:A,A{r_idx},AY:AY,"ТП")>0,'
                                        f'SUMIFS({col_letter}:{col_letter},B:B,B{r_idx},A:A,A{r_idx},AY:AY,"Фа")=0),"Ф=0",'
                                        f'IFERROR((SUMIFS({col_letter}:{col_letter},B:B,B{r_idx},A:A,A{r_idx},AY:AY,"Фа")-'
                                        f'SUMIFS({col_letter}:{col_letter},B:B,B{r_idx},A:A,A{r_idx},AY:AY,"ТП"))/'
                                        f'SUMIFS({col_letter}:{col_letter},B:B,B{r_idx},A:A,A{r_idx},AY:AY,"ТП"),0))))'
                                    )
                                    sheet_for_perc.cell(row=r_idx, column=c_idx, value=val_formula)

                    base_start_row += 270
                    header_start_row += 270

                index += 1
                # Сохраняем изменения
        book.save(new_file)
        logging.info(f"Generated file: {new_file_name}")
    except Exception as e:
        raise Exception(f"Не удалось завершить функцию shah_vert_gruz: {e}")

@retry(no_att=True)
def shah_hor_short(otch_date, vag_or_t = 'vag', mean_or_sum = 'mean', file_path = '', shablon_file_name = None):
    try:
        ## Импорты
        import pandas as pd
        import numpy as np
        import matplotlib.pyplot as plt
        import os
        from datetime import datetime, timedelta, date
        from dateutil.relativedelta import relativedelta
        import shutil
        from openpyxl import load_workbook
        from sqlalchemy import create_engine
        import logging

        vid_otch_dict = {
            'сутки': 'Суточный анализ',

            'срез 3 дн.': 'Анализ накопительно 3 дня',
            'срез 7 дн.': 'Анализ накопительно 7 дней',
            'срез 10 дн.': 'Анализ накопительно 10 дней',

            'с н.м.': 'Исполнение с начала месяца',
        }

        def form_shah(period_type, otch_date, vag_or_t = vag_or_t, mean_or_sum = mean_or_sum, vid_otch_dict = vid_otch_dict): # vag_or_t -> 'vag' | 't'
            # задаем параметры для выгрузки тонн или вагонов
            if vag_or_t == 'vag':
                table = 'sis_skpp_gruz_w_sng'
            elif vag_or_t == 't':
                table = 'ih_skpp_gruz'

            # подключение к базе
            try:
                if os.getlogin() == 'musinrm':
                    user_host = 'localhost'
                else:
                    user_host = 'localhost'
            except:
                user_host = 'localhost'

            db_config = {
                'user': os.getenv('DB_USER', ''),
                'pwd': os.getenv('DB_PASSWORD', ''),
                'host': os.getenv('DB_HOST', user_host),
                'port': os.getenv('DB_PORT', '5432'),
                'db': os.getenv('DB_NAME', 'cd'),
            }
            engine = create_engine('postgresql+psycopg2://{}:{}@{}:{}/{}'.format(db_config['user'], db_config['pwd'],
                                                                                 db_config['host'],
                                                                                 db_config['port'], db_config['db']))

            ## Определяем интервал дат. АППГ, ППТГ теперь только в snm
            def otch_dates(period_type='', date=None):
                def is_last_day_of_month(date):
                    date = pd.to_datetime(date)
                    next_day = date + timedelta(days=1)
                    return next_day.month != date.month

                if period_type == 'с н.м.':
                    end_date = pd.to_datetime(date)
                    start_date = end_date.replace(day=1)
                elif period_type == 'сутки':
                    start_date = pd.to_datetime(date)
                    end_date = pd.to_datetime(date)

                elif period_type == 'срез 3 дн.':
                    end_date = pd.to_datetime(date)
                    start_date = end_date - timedelta(days=3)
                elif period_type == 'срез 7 дн.':
                    end_date = pd.to_datetime(date)
                    start_date = end_date - timedelta(days=7)
                elif period_type == 'срез 10 дн.':
                    end_date = pd.to_datetime(date)
                    start_date = end_date - timedelta(days=10)

                elif period_type == 'interval':
                    start_date = pd.to_datetime(date[0])
                    end_date = pd.to_datetime(date[1])
                else:
                    raise ValueError('No such period_type!')

                if is_last_day_of_month(pd.to_datetime(date)):
                    start_pptg = start_date - relativedelta(months=1)
                    end_pptg = end_date - relativedelta(months=1)
                else:
                    start_pptg = start_date - relativedelta(months=1)
                    end_pptg = (end_date - relativedelta(months=1)).replace(day=1) + relativedelta(months=1) - timedelta(days=1)
                start_appg = start_date - relativedelta(years=1)
                end_appg = end_date - relativedelta(years=1)

                return start_date, end_date, start_appg, end_appg, start_pptg, end_pptg

            start_date, end_date, start_appg, end_appg, start_pptg, end_pptg = otch_dates(period_type, otch_date)

            vid_otch_ru = vid_otch_dict[period_type]

            if period_type == 'с н.м.':
                print(
                    f'Дата начала ТП   {start_date}',
                    f'Дата конца  ТП   {end_date}',
                    f'Дата начала АППГ {start_appg}',
                    f'Дата конца  АППГ {end_appg}',
                    f'Дата начала ППТГ {start_pptg}',
                    f'Дата конца  ППТГ {end_pptg}',
                    sep='\n')
            else:
                print(
                    f'Дата начала ТП   {start_date}',
                    f'Дата конца  ТП   {end_date}',
                    sep='\n')

            shadow_cols_t = ['--' if vag_or_t != 't' else ''][0]
            shadow_cols_vag = ['--' if vag_or_t != 'vag' else ''][0]

            t_skpp = pd.read_sql(f'''
                SELECT
                    date "Дата",
                    dor_pogr "Дорога погрузки",
                    CASE
                        WHEN rc1.s_name = 'ЖДЯ' THEN 100 + 700
                        WHEN rc1.s_name = 'РУБ' THEN 101 + 700
                        WHEN rc1.s_name = 'КРМ' THEN 102 + 700
                        WHEN rc1.s_name = 'ЖДН' THEN 103 + 700
                        WHEN rc1.s_name = 'БЕЛ' THEN 104 + 700
                        WHEN rc1.s_name = 'УКР' THEN 105 + 700
                        WHEN rc1.s_name = 'МЛД' THEN 106 + 700
                        WHEN rc1.s_name = 'АЗБ' THEN 107 + 700
                        WHEN rc1.s_name = 'АРМ' THEN 108 + 700
                        WHEN rc1.s_name = 'ГРЗ' THEN 109 + 700
                        WHEN rc1.s_name = 'КЗХ' THEN 110 + 700
                        WHEN rc1.s_name = 'УЗБ' THEN 111 + 700
                        WHEN rc1.s_name = 'ТРК' THEN 112 + 700
                        WHEN rc1.s_name = 'КРГ' THEN 113 + 700
                        WHEN rc1.s_name = 'ТДЖ' THEN 114 + 700
                        WHEN rc1.s_name = 'ЭСТ' THEN 115 + 700
                        WHEN rc1.s_name = 'ЛАТ' THEN 116 + 700
                        WHEN rc1.s_name = 'ЛИТ' THEN 117 + 700
                        ELSE rc1.road_code + 700
                    END road_code_pogr,
                    dor_nazn "Дорога назначения",
                    CASE
                        WHEN rc2.s_name = 'ЖДЯ' THEN 100 + 700
                        WHEN rc2.s_name = 'РУБ' THEN 101 + 700
                        WHEN rc2.s_name = 'КРМ' THEN 102 + 700
                        WHEN rc2.s_name = 'ЖДН' THEN 103 + 700
                        WHEN rc2.s_name = 'БЕЛ' THEN 104 + 700
                        WHEN rc2.s_name = 'УКР' THEN 105 + 700
                        WHEN rc2.s_name = 'МЛД' THEN 106 + 700
                        WHEN rc2.s_name = 'АЗБ' THEN 107 + 700
                        WHEN rc2.s_name = 'АРМ' THEN 108 + 700
                        WHEN rc2.s_name = 'ГРЗ' THEN 109 + 700
                        WHEN rc2.s_name = 'КЗХ' THEN 110 + 700
                        WHEN rc2.s_name = 'УЗБ' THEN 111 + 700
                        WHEN rc2.s_name = 'ТРК' THEN 112 + 700
                        WHEN rc2.s_name = 'КРГ' THEN 113 + 700
                        WHEN rc2.s_name = 'ТДЖ' THEN 114 + 700
                        WHEN rc2.s_name = 'ЭСТ' THEN 115 + 700
                        WHEN rc2.s_name = 'ЛАТ' THEN 116 + 700
                        WHEN rc2.s_name = 'ЛИТ' THEN 117 + 700
                        ELSE rc2.road_code + 700
                    END road_code_nazn,
                    gruz "Группа груза",
    --                 plan_ish "Ш_без_огр",
                    plan "ТП",
                    plan_{vag_or_t} "ИСКПП",
                    sogl_{vag_or_t} "ССКПП"
                    {shadow_cols_vag},sutki "Факт"
                    {shadow_cols_t},CASE WHEN date < '2024-09-01' THEN fact_otch_t ELSE sutki END "Факт" 
                FROM {table}
                LEFT JOIN sp_road_code rc1 on rc1.s_name = {table}.dor_pogr
                LEFT JOIN sp_road_code rc2 on rc2.s_name = {table}.dor_nazn
                WHERE 1=1
                    and (dor_pogr in ('ОКТ','КЛГ','МСК','ГОР','СЕВ','СКВ','ЮВС','ПРВ','КБШ','СВР','ЮУР','ЗСБ','КРС','ВСБ','ЗАБ','ДВС','ЖДЯ','РУБ','КРМ','ЖДН') and 
                         dor_nazn in ('ОКТ','КЛГ','МСК','ГОР','СЕВ','СКВ','ЮВС','ПРВ','КБШ','СВР','ЮУР','ЗСБ','КРС','ВСБ','ЗАБ','ДВС','ЖДЯ','РУБ','КРМ','ЖДН','БЕЛ','УКР','МЛД','АЗБ','АРМ','ГРЗ','КЗХ','УЗБ','ТРК','КРГ','ТДЖ','ЭСТ','ЛАТ','ЛИТ'))                         
                    and (
                        (date >= '{start_date}' and date <= '{end_date}')
                    )
            ''', engine, parse_dates='date')

            ## Добавляем строки с разными группировками
            def add_groupped_rows(df):
                group_dict = {
                    'itog': {
                        '100_Итого': ['ОКТ','КЛГ','МСК','ГОР','СЕВ','СВР','СКВ','ЮВС','ПРВ','КБШ','ЮУР','ЗСБ','КРС','ВСБ','ЗАБ','ДВС','ЖДЯ','РУБ','КРМ','ЖДН','БЕЛ','УКР','МЛД','АЗБ','АРМ','ГРЗ','КЗХ','УЗБ','ТРК','КРГ','ТДЖ','ЭСТ','ЛАТ','ЛИТ'],
                    },
                    'napr': { # СЗ	ЮЗ	Восток
                        '301_СЗ': ['ОКТ','КЛГ','МСК','СЕВ'],
                        '302_ЮЦ': ['ГОР','СКВ','ЮВС','ПРВ','КБШ','СВР','ЮУР','ЗСБ'],
                        '303_В': ['КРС','ВСБ','ЗАБ','ДВС','ЖДЯ','РУБ'],
                        '304_УДАЛИТЬ': ['КРМ','ЖДН','БЕЛ','УКР','МЛД','АЗБ','АРМ','ГРЗ','КЗХ','УЗБ','ТРК','КРГ','ТДЖ','ЭСТ','ЛАТ','ЛИТ']
                    },
                }
                # словарь для переименования для дальнейшего merge
                rename_dict ={
                    'Направление погрузки': 'Дорога погрузки',
                    'napr_code_pogr': 'road_code_pogr',
                    'Направление назначения': 'Дорога назначения',
                    'napr_code_nazn': 'road_code_nazn',

                    'Итог погрузки': 'Дорога погрузки',
                    'itog_code_pogr': 'road_code_pogr',
                    'Итог назначения': 'Дорога назначения',
                    'itog_code_nazn': 'road_code_nazn',
                }
                # столбцы для правильного concat
                final_columns = ['Дата','Дорога погрузки','road_code_pogr','Дорога назначения','road_code_nazn','Группа груза','ТП','ИСКПП','ССКПП','Факт']

                def get_group(road, group_dict, group_type = ''):
                    dict = group_dict[group_type]
                    for group, roads in dict.items():
                        if road in roads:
                            return group
                    raise ValueError(f'No road "{road}" in group_dict.')

                for pogr_dot_ru, pogr_dot_en in zip(['погрузки','назначения'], ['pogr','nazn']):
                    df[f'Направление {pogr_dot_ru}'] = df[f'Дорога {pogr_dot_ru}'].apply(lambda x: get_group(x, group_dict, 'napr'))
                    df[f'napr_code_{pogr_dot_en}'], df[f'Направление {pogr_dot_ru}'] = df[f'Направление {pogr_dot_ru}'].apply(lambda x: int(x.split('_')[0])), df[f'Направление {pogr_dot_ru}'].apply(lambda x: x.split('_')[1])

                    df[f'Итог {pogr_dot_ru}'] = df[f'Дорога {pogr_dot_ru}'].apply(lambda x: get_group(x, group_dict, 'itog'))
                    df[f'itog_code_{pogr_dot_en}'], df[f'Итог {pogr_dot_ru}'] = df[f'Итог {pogr_dot_ru}'].apply(lambda x: int(x.split('_')[0])), df[f'Итог {pogr_dot_ru}'].apply(lambda x: x.split('_')[1])

                conc_df = pd.concat([df[final_columns]], axis=0)
                for comb in [
                    ['Дата','Итог погрузки','itog_code_pogr','Итог назначения','itog_code_nazn','Группа груза'],
                    ['Дата','Направление погрузки','napr_code_pogr','Итог назначения','itog_code_nazn','Группа груза'],
                ]:
                    conc_df = pd.concat([conc_df,
                                         (df[comb + ['ТП','ИСКПП','ССКПП','Факт']].groupby(comb, as_index=False).sum().rename(rename_dict, axis=1))[final_columns]],
                                        axis=0)

                conc_df = conc_df[~conc_df.eq('УДАЛИТЬ').any(axis=1)]
                conc_df = conc_df[(conc_df['road_code_pogr'] < 700) & (conc_df['road_code_nazn'] < 700)]

                return conc_df

            t_skpp = add_groupped_rows(t_skpp)

            ## Группируем и считаем mean и std и добавляем столбцы АППГ, ППТГ
            def pivot_appg_pptg(df, start_date, end_date, start_appg, end_appg, start_pptg, end_pptg):

                tg = df[(df['Дата'] >= start_date) & (df['Дата'] <= end_date)]

                tg = tg.groupby(['road_code_pogr','Дорога погрузки','road_code_nazn','Дорога назначения','Группа груза'], as_index=False).agg(
                    ТП = ('ТП',mean_or_sum),
                    ИСКПП = ('ИСКПП',mean_or_sum),
                    ССКПП = ('ССКПП',mean_or_sum),
                    Факт = ('Факт',mean_or_sum),
                )

                return tg
            t_skpp = pivot_appg_pptg(t_skpp, start_date, end_date, start_appg, end_appg, start_pptg, end_pptg)

            # Считаем проценты отклонения или абс. разницу
            pok_dict = {
                'ССКПП - ТП': ['ССКПП','ТП'],
                'Факт - ССКПП': ['Факт','ССКПП'],
                'Факт - ТП': ['Факт','ТП']
            }
            for key in pok_dict:
                t_skpp[key] = t_skpp[f'{pok_dict[key][0]}'] - t_skpp[f'{pok_dict[key][1]}']

            return [t_skpp, [start_date, end_date], [start_appg, end_appg], [start_pptg, end_pptg], vid_otch_ru, user_host]

        df_list = []
        start_end_dates = []
        vid_otch_ru = []
        user_host = []


        for period_type in vid_otch_dict.keys():
            result = form_shah(period_type, otch_date, vag_or_t = vag_or_t, mean_or_sum = mean_or_sum, vid_otch_dict=vid_otch_dict)
            df_list.append(result[0])
            start_end_dates.append(result[1])
            vid_otch_ru.append(result[4])
            user_host.append(result[5])

        for vo, per in zip(vid_otch_ru, [[j.strftime('%d.%m.%Y') for j in i] for i in start_end_dates]):
            print(f'{vo} {per}')

        user_host = list(set(user_host))[0]

        def copy_excel_file(user_host, otch_date, vag_or_t, file_path, shablon_file_name):
            if user_host.startswith('localhost'):
                if file_path == '':
                    shablon_file = os.path.join(os.getcwd(), shablon_file_name)
                else:
                    shablon_file = os.path.join(fr"C:\form_shah", shablon_file_name)
            else:
                shablon_file = os.path.join('/home/telaveli87/BIG_SHAH/', shablon_file_name)

            new_file_name =  f'Шахматка (горизонтальная) new {otch_date}_{vag_or_t}_{mean_or_sum}.xlsx'
            new_file_name = new_file_name.replace('_t','_тонны').replace('_vag','_вагоны').replace('_sum','_абс').replace('_mean','_средн')
            if user_host.startswith('localhost'):
                if file_path == '':
                    new_file = os.path.join(os.getcwd(), new_file_name)
                else:
                    new_file = os.path.join(file_path, new_file_name)
            else:
                new_file = os.path.join('/home/telaveli87/BIG_SHAH_OTCH/', new_file_name)

            shutil.copy(shablon_file, new_file)
            return new_file, new_file_name

        new_file, new_file_name = copy_excel_file(user_host, otch_date, vag_or_t, file_path, shablon_file_name)

        book = load_workbook(new_file)

        index = 0
        for period_type in vid_otch_dict.keys():
            sheet = book[f'ИД_{period_type}']

            ## Назначаем Вид отчета
            if period_type == 'с н.м.':
                period = start_end_dates[index][1].strftime('%d.%m.%Y') + " С Н.М."
            elif period_type == 'месяцы':
                period = start_end_dates[index][0].strftime('%d.%m.%Y') + " - " + (start_end_dates[index][1]).strftime('%d.%m.%Y')
            elif period_type == 'сутки':
                period = start_end_dates[index][0].strftime('%d.%m.%Y')
            else:
                period = start_end_dates[index][0].strftime('%d.%m.%Y') + " - " + (start_end_dates[index][1]).strftime('%d.%m.%Y')

            # собираем показатели, которые хотим вывести в отчет
            values_list = ['ТП','ИСКПП','ССКПП','ССКПП - ТП','Факт','Факт - ССКПП','Факт - ТП']
            excluded_cols = {'АППГ','ППТГ'}
            if period_type == 'с н.м.':
                values_list = values_list
            else:
                values_list = [item for item in values_list if not any(substr in item for substr in excluded_cols )]


            # назначаем Единицу измерени
            if mean_or_sum == 'mean':
                ed_izm = ['Тыс. тонн в среднем в сутки' if vag_or_t == 't' else 'Вагонов в среднем в сутки'][0]
            elif mean_or_sum == 'sum':
                ed_izm = ['Тыс. тонн абс' if vag_or_t == 't' else 'Вагонов абс'][0]

            base_start_row = 1
            header_start_row = 6
            start_col_index = 1

            a1_cell = f'Краткая форма анализа погрузки железных дорог на {pd.to_datetime(otch_date).strftime("%d.%m.%Y")}\n({", ".join([vid_otch_ru[index].lower(), ed_izm.lower()])})'
            sheet.cell(row=base_start_row, column=start_col_index, value=a1_cell)
            sheet.cell(row=base_start_row+1, column=start_col_index, value=f'{datetime.now().strftime("%d.%m.%Y %H:%M:%S")}')

            gr_sort_dict = {'УГОЛЬ': '01_УГОЛЬ',
                            'КОКС': '02_КОКС',
                            'НЕФТЬ': '03_НЕФТЬ',
                            'РУДЫ': '04_РУДЫ',
                            'ЧЕРНЫЕ МЕТАЛЛЫ': '05_ЧЕРНЫЕ МЕТАЛЛЫ',
                            'ЛЕСНЫЕ ГРУЗЫ': '06_ЛЕСНЫЕ ГРУЗЫ',
                            'МИНЕРАЛЬНО-СТРОИТЕЛЬНЫЕ ГРУЗЫ': '07_МИНЕРАЛЬНО-СТРОИТЕЛЬНЫЕ ГРУЗЫ',
                            'УДОБРЕНИЯ': '08_УДОБРЕНИЯ',
                            'ХЛЕБНЫЕ ГРУЗЫ': '09_ХЛЕБНЫЕ ГРУЗЫ',
                            'ОСТАЛЬНЫЕ ГРУЗЫ': '10_ОСТАЛЬНЫЕ ГРУЗЫ'}

            for value in [values_list]:
                to_file = df_list[index]
                to_file['Группа груза'] = to_file['Группа груза'].apply(lambda x: gr_sort_dict[x])
                to_file = (to_file.pivot(index=['road_code_pogr','Дорога погрузки','Группа груза'], columns=['road_code_nazn','Дорога назначения'], values=value)
                           .droplevel(level=[1,2], axis=1)
                           .droplevel(level=0, axis=0)
                           )
                to_file.index = pd.MultiIndex.from_arrays([to_file.index.get_level_values('Дорога погрузки'), to_file.index.get_level_values('Группа груза').map(lambda x: x[3:])], names=to_file.index.names)
                to_file = to_file.reset_index()
                ## Загружаем его в копию шаблона
                sheet.cell(row=base_start_row+2, column=start_col_index, value=vid_otch_ru[index])
                if period_type == 'с н.м.':
                    period = f'Тек. пер. {period}'
                sheet.cell(row=base_start_row+3, column=start_col_index, value=period)
                sheet.cell(row=base_start_row+4, column=start_col_index, value=ed_izm)

                # Начальные строки для заголовков
                start_row = header_start_row + to_file.columns.nlevels  # Отступаем на число уровней MultiIndex
                # Пишем MultiIndex в заголовок
                for level in range(to_file.columns.nlevels):
                    for col, val in enumerate(to_file.columns.get_level_values(level), start=start_col_index):
                        sheet.cell(row=header_start_row + level, column=col, value=val)
                # Пишем данные DataFrame, начиная с нужной строки
                for r_idx, row in enumerate(to_file.itertuples(), start=start_row):
                    for c_idx, val in enumerate(row[1:], start=start_col_index):
                        sheet.cell(row=r_idx, column=c_idx, value=val)

            index += 1
            # Сохраняем изменения
        book.save(new_file)
        logging.info(f"Generated file: {new_file_name}")
    except Exception as e:
        print(e)


if __name__ == '__main__':
    import sys
    import os
    from datetime import datetime, timedelta, date
    from sqlalchemy import create_engine
    import pandas as pd
    import subprocess
    import time
    import shutil

    db_config = {
        'user': os.getenv('DB_USER', ''),  # имя пользователя
        'password': os.getenv('DB_PASSWORD', ''),  # пароль
        'host': os.getenv('DB_HOST', 'localhost'),  # адрес сервера
        'port': os.getenv('DB_PORT', '48911'),  # порт подключения
        'dbname': os.getenv('DB_NAME', 'cd'),  # название базы данных
    }
    connection_string = 'postgresql+psycopg2://{}:{}@{}:{}/{}'.format(db_config['user'], db_config['password'],
                                                                      db_config['host'],
                                                                      db_config['port'], db_config['dbname'])
    # проверка наличия соединения и запуск bat, если его нет
    try:
        engine = create_engine(connection_string)
        engine.connect()
    except Exception as e:
        print(e)
        subprocess.Popen(conn_bat_file_path, creationflags=subprocess.CREATE_NEW_CONSOLE)
        time.sleep(10)
        engine = create_engine(connection_string)
        engine.connect()

    # yesterday = (datetime.now() - timedelta(days=1)).strftime("%Y.%m.%d")

    for i in range(1,2):
        yesterday_dt = date.today()-timedelta(days=i) #закомментить
        yesterday = yesterday_dt.strftime("%Y.%m.%d")
        print('------------------------------------------------------------------------------------------------')
        print(yesterday, datetime.now())
        print('------------------------------------------------')

        dop_path2 = os.getenv('FORM_SHAH_SERVER_DATE', fr"Z:\\4_SMA\\19.ML\\8. Шахматки\\form_shah\\daily_shah\\{yesterday[:7]}\\{yesterday}") #!!!!!!!!!!!!!!!!!!!!
        dop_path_new2 = os.path.join(dop_path2, 'Новые шахматки')
        
        main_path = os.getenv('FORM_SHAH_ROOT', fr'C:\\form_shah\\{yesterday+""}')
        main_path_new = os.path.join(main_path, 'Новые шахматки')

        if not os.path.exists(main_path_new):
            print(f'Создаю папку для новых шахматок')
            os.makedirs(main_path_new)

        all_loaded = False
        max_att = 4
        curr_att = 0
        total_loads = 2
        while not all_loaded == True and curr_att < max_att:
            vag_or_t_list = []
            vag_big_shah = 0
            t_big_shah = 0

            for folder in os.listdir(main_path_new):
                for filename in os.listdir(os.path.join(main_path_new, folder)):
                    if 'вагоны' in filename:
                        vag_big_shah += 1
            print(f'Файлов по вагонам: {vag_big_shah}')

            fls_base = 4 * 2 #8
            fls_mod = 1 * 2 #2
            fls_adm = 3 * 2 #6
            # vag_files = 10
            vag_files = fls_base + fls_mod
            # t_files = 8
            t_files = fls_base + fls_adm + fls_mod
            try:
                temp_sis_effect_itogo_max_date = ((pd.read_sql("SELECT distinct date FROM temp_sis_effect_itogo ORDER BY date DESC LIMIT 100", con=engine)[i-1:]).max().iloc[0]).date()
                temp_sis_effect_gruz_max_date = ((pd.read_sql("SELECT distinct date FROM temp_sis_effect_gruz ORDER BY date DESC LIMIT 100", con=engine)[i-1:]).max().iloc[0]).date()
                if temp_sis_effect_gruz_max_date == yesterday_dt and temp_sis_effect_itogo_max_date == yesterday_dt:
                    print('Даты по СИС соответствуют ожидаемым')
                    if vag_big_shah != vag_files: # False - не надо грузить, True - надо
                        print('Файлов по СИС не хватает')
                        vag_or_t_list.append('vag')
                        database_v = True
                    else:
                        print('Файлы по СИС есть')
                else:
                    print('Даты по СИС не соответствуют ожидаемым')
            except Exception as e:
                database_v = False
                print(f'Ошибка при получении максимальных дат по СИС: {e}')

            for folder in os.listdir(main_path_new):
                for filename in os.listdir(os.path.join(main_path_new, folder)):
                    if 'тонны' in filename:
                        t_big_shah += 1
            print(f'Файлов по тоннам: {t_big_shah}')

            try:
                temp_ih_itogo_max_date = ((pd.read_sql("SELECT distinct date FROM temp_ih_gp WHERE gruz = 'ИТОГО.' ORDER BY date DESC LIMIT 100", con=engine)[i-1:]).max().iloc[0]).date()
                temp_ih_gruz_max_date = ((pd.read_sql("SELECT distinct date FROM temp_ih_gp WHERE gruz != 'ИТОГО.' ORDER BY date DESC LIMIT 100", con=engine)[i-1:]).max().iloc[0]).date()
                temp_ih_itogo_adm_max_date = ((pd.read_sql("SELECT distinct date FROM temp_ih_gp_adm WHERE gruz = 'ИТОГО.' ORDER BY date DESC LIMIT 100", con=engine)[i-1:]).max().iloc[0]).date()
                temp_ih_gruz_adm_max_date = ((pd.read_sql("SELECT distinct date FROM temp_ih_gp_adm WHERE gruz != 'ИТОГО.' ORDER BY date DESC LIMIT 100", con=engine)[i-1:]).max().iloc[0]).date()
                if temp_ih_itogo_max_date == yesterday_dt and temp_ih_gruz_max_date == yesterday_dt and temp_ih_itogo_adm_max_date == yesterday_dt and temp_ih_gruz_adm_max_date == yesterday_dt: # False - не надо грузить, True - надо
                    print('Даты по ИХ соответствуют ожидаемым')
                    if t_big_shah != t_files: # False - не надо грузить, True - надо
                        print('Файлов по ИХ не хватает')
                        vag_or_t_list.append('t')
                        database_t = True
                    else:
                        print('Файлы по ИХ есть')
                else:
                    print('Даты по ИХ не соответствуют ожидаемым')
            except Exception as e:
                database_t = False
                print(f'Ошибка при получении максимальных дат по ИХ: {e}')

            if vag_big_shah == vag_files and t_big_shah == t_files:
                all_loaded = True
                print('Все шахматки сформированы!')
                break

            if vag_big_shah == vag_files or t_big_shah == t_files:
                total_loads -= 1
                print('Половина шахматок сформированы!')

            print(f'Приступаю к формированию шахматок по: {vag_or_t_list}')
            if len(vag_or_t_list) != 0:
                if os.path.exists(main_path) and os.path.exists(main_path_new):
                    print(f'Папка для шахматок {yesterday[:7]} имеется')

                    # for vag_or_t in ['vag','t']:
                    for vag_or_t in vag_or_t_list:
                        for mean_or_sum in ['mean','sum']:
                            try:
                                print('------------------------------------------------')
                                for ros_sng in ['','_adm']:
                                    print(vag_or_t, mean_or_sum, ros_sng, 'shah_hor_new')
                                    if vag_or_t == 'vag' and ros_sng == '_adm':
                                        pass
                                    else:
                                        file_path = os.path.join(main_path_new, f'Шахматки горизонтальные{ros_sng}')
                                        file_path = file_path.replace('_adm','_Т_АДМ_Н')
                                        if not os.path.exists(file_path):
                                            print(f'Создаю папку для горизонтальных шахматок {ros_sng}')
                                            os.makedirs(file_path)
                                        shah_hor_new(yesterday, vag_or_t, mean_or_sum, file_path, ros_sng, shablon_file_name = f'NEW NEW Шаблон (гор) sng.xlsx')
                                print('------------------------------------------------')
                                for ros_sng in ['','_adm']:
                                    print(vag_or_t, mean_or_sum, ros_sng, 'shah_vert')
                                    if vag_or_t == 'vag' and ros_sng == '_adm':
                                        pass
                                    else:
                                        file_path = os.path.join(main_path_new, f'Шахматки вертикальные{ros_sng}')
                                        file_path = file_path.replace('_adm','_Т_АДМ_Н')
                                        if not os.path.exists(file_path):
                                            print(f'Создаю папку для вертикальных шахматок {ros_sng}')
                                            os.makedirs(file_path)
                                        shah_vert(yesterday, vag_or_t, mean_or_sum, file_path, ros_sng, shablon_file_name = f'NEW NEW Шаблон (верт.) sng.xlsx')
                                if (vag_or_t == 'vag' or vag_or_t == 't') and mean_or_sum == 'mean':
                                    print(vag_or_t, mean_or_sum, ros_sng, 'shah_vert_MOD')
                                    ros_sng = ''
                                    file_path = os.path.join(main_path_new, 'Шахматки вертикальные MOD')
                                    if not os.path.exists(file_path):
                                        print(f'Создаю папку для вертикальных шахматок MOD')
                                        os.makedirs(file_path)
                                    shah_vert(yesterday, vag_or_t, mean_or_sum, file_path, ros_sng, shablon_file_name = f'NEW NEW Шаблон (верт.) sng MOD.xlsx')
                                print('------------------------------------------------')
                                for ros_sng in ['','_adm']:
                                    print(vag_or_t, mean_or_sum, ros_sng, 'shah_vert_gruz')
                                    if vag_or_t == 'vag' and ros_sng == '_adm':
                                        pass
                                    else:
                                        file_path = os.path.join(main_path_new, f'Шахматки вертикальные с грузами{ros_sng}')
                                        file_path = file_path.replace('_adm','_Т_АДМ_Н')
                                        if not os.path.exists(file_path):
                                            print(f'Создаю папку для вертикальных с грузами шахматок {ros_sng}')
                                            os.makedirs(file_path)
                                        shah_vert_gruz(yesterday, vag_or_t, mean_or_sum, file_path, ros_sng, shablon_file_name = f'NEW NEW Шаблон (верт.) sng gruz.xlsx')
                                if (vag_or_t == 'vag' or vag_or_t == 't') and mean_or_sum == 'mean':
                                    print(vag_or_t, mean_or_sum, ros_sng, 'shah_vert_gruz_MOD')
                                    ros_sng = ''
                                    file_path = os.path.join(main_path_new, 'Шахматки вертикальные с грузами MOD')
                                    if not os.path.exists(file_path):
                                        print(f'Создаю папку для вертикальных с грузами шахматок MOD')
                                        os.makedirs(file_path)
                                    shah_vert_gruz(yesterday, vag_or_t, mean_or_sum, file_path, ros_sng, shablon_file_name = f'NEW NEW Шаблон (верт.) sng gruz MOD.xlsx')
                                print('------------------------------------------------')
                                file_path = os.path.join(main_path_new, 'Шахматки краткие горизонтальные')
                                print(vag_or_t, mean_or_sum, ros_sng, 'shah_hor_short')
                                if not os.path.exists(file_path):
                                    print(f'Создаю папку для горизонтальных кратких шахматок')
                                    os.makedirs(file_path)
                                shah_hor_short(yesterday, vag_or_t, mean_or_sum, file_path, shablon_file_name = f'NEW NEW Шаблон (гор) short.xlsx')
                                print('------------------------------------------------')
                            except Exception as e:
                                print(e)
                        total_loads-=1
                        print('------------------------------------------------------------------------------------------------')
            else:
                print('Список vag_or_t_list пустой')
            if total_loads == 0:
                print('Все шахматки сформированы!')
                all_loaded = True
            else:
                curr_att += 1
                print('Жду полчаса')
                time.sleep(1800)

        shutil.copytree(main_path_new, dop_path_new2, dirs_exist_ok=True)
