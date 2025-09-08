"""
Формирование шахматок на основе данных СИС Эффект.

Назначение:
    Парсинг данных из системы СИС Эффект через HTTP-запросы и формирование шахматок по вагонам.
    Обрабатывает отчёты по грузам и создаёт Excel-файлы с анализом погрузки.

Переменные окружения:
    SIS_LOGIN, SIS_PASSWORD - учётные данные для СИС Эффект
    DB_USER, DB_PASSWORD, DB_HOST, DB_PORT, DB_NAME - параметры PostgreSQL
    FORM_SHAH_ROOT - корневая директория для шаблонов
    FORM_SHAH_SERVER_MONTH - путь к серверной директории для архива

Использование:
    python formirovanie_shahmatok_sis_new_new_final.py
"""

import logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

def final_func(yesterday_dt, yesterday_str, path, path_v, path_sis, server_date_path, excel, database, engine):
    import requests
    import pandas as pd
    import xmltodict as xd
    import numpy as np
    from openpyxl import load_workbook
    import psycopg2
    import os
    import shutil
    import time
    from functools import wraps

    # заголовки для парсинга сис всегда одинаковые
    headers = {
        'User-Agent': 'Mozilla/4.0 (compatible; MSIE 7.0; Windows NT 10.0; WOW64; Trident/7.0; .NET4.0C; .NET4.0E; .NET CLR 2.0.50727; .NET CLR 3.0.30729; .NET CLR 3.5.30729; Tablet PC 2.0)',
        'Accept': 'image/gif, image/jpeg, image/pjpeg, application/x-ms-application, application/xaml+xml, application/x-ms-xbap, application/vnd.ms-excel, application/vnd.ms-powerpoint, application/msword, */*',
        'Accept-Language': 'ru-RU',
        'Content-Type': 'application/vnd.ms-excel',
        'Cookie': f"login={os.getenv('SIS_LOGIN','')}; password={os.getenv('SIS_PASSWORD','')}",
        'Host': os.getenv('SIS_HOST', 'effect.gvc.oao.rzd'),
        'Connection': 'Keep-Alive'
        }
    sis_host = os.getenv('SIS_HOST', 'effect.gvc.oao.rzd')
    # словарь для итерации по грузам и сложения из нескольких групп груза одной
    gr_gr_dict = {
        'УГОЛЬ':{'КАМЕННЫЙ УГОЛЬ': 21},
        'КОКС':{'КОКС':22},
        'НЕФТЬ':{'НЕФТЬ И НЕФТЕПРОДУКТЫ':23},
        'РУДЫ':{'РУДА ЖЕЛЕЗНАЯ И МАРГАНЦЕВАЯ':27,
                'РУДА ЦВ. И СЕРНОЕ СЫРЬЕ':28},
        'ЧЕРНЫЕ МЕТАЛЛЫ':{'ЧЕРНЫЕ МЕТАЛЛЫ':29},
        'ЛЕСНЫЕ ГРУЗЫ':{'ЛЕСНЫЕ ГРУЗЫ':44},
        'МИНЕРАЛЬНО-СТРОИТЕЛЬНЫЕ ГРУЗЫ':{'СТРОИТЕЛЬНЫЕ ГРУЗЫ': 39,
                                         'ПРОМ.СЫРЬЕ И ФОРМ. МАТ-ЛЫ': 40,
                                         'ГРАНУЛИРОВАННЫЕ ШЛАКИ': 41,
                                         'ОГНЕУПОРЫ': 42,
                                         'ЦЕМЕНТ': 43},
        'УДОБРЕНИЯ':{'ХИМИЧЕСКИЕ И МИН. УДОБРЕНИЯ': 37},
        'ХЛЕБНЫЕ ГРУЗЫ':{'ЗЕРНО': 54,
                         'ПРОДУКТЫ ПЕРЕМОЛА': 55},
        'ОСТАЛЬНЫЕ ГРУЗЫ':{'ТОРФ И ТОРФЯНАЯ ПРОДУКЦИЯ': 24,
                           'СЛАНЦЫ ГОРЮЧИЕ': 25,
                           'ФЛЮСЫ': 26,
                           'МАШИНЫ, СТАНКИ, ДВИГАТЕЛИ': 30,
                           'МЕТАЛЛИЧЕСКИЕ КОНСТРУКЦИИ': 31,
                           'МЕТИЗЫ': 32,
                           'ЛОМ ЧЕРНЫХ МЕТАЛЛОВ': 33,
                           'СЕЛЬСКОХОЗЯЙСТВЕННЫЕ МАШИНЫ': 34,
                           'ЦВЕТНЫЕ МЕТАЛЛЫ,ЛОМ ЦВ.МЕТАЛЛОВ': 36,
                           'ХИМИКАТЫ И СОДА': 38,
                           'САХАР': 45,
                           'МЯСО И МАСЛО ЖИВОТНОЕ': 46,
                           'РЫБА': 47,
                           'КАРТОФЕЛЬ, ОВОЩИ И ФРУКТЫ': 48,
                           'СОЛЬ': 49,
                           'ОСТАЛЬНЫЕ ПРОД. ТОВАРЫ': 50,
                           'ПРОМ.ТОВАРЫ НАР.ПОТРЕБЛЕНИЯ': 51,
                           'ХЛОПОК': 52,
                           'САХАРНАЯ СВЕКЛА И СЕМЕНА': 53,
                           'КОМБИКОРМА': 56,
                           'ЖИВНОСТЬ': 57,
                           'ЖМЫХИ': 58,
                           'БУМАГА': 59,
                           'ПЕРЕВАЛКА ГРУЗ. С ВОДНОГО ТРАНСПОРТА': 60,
                           'ИМПОРТНЫЕ ГРУЗЫ': 61,
                           'ГРУЗЫ В КОНТЕЙНЕРАХ': 62,
                           'ОСТАЛЬНЫЕ И СБОРНЫЕ ГРУЗЫ': 63,
                           'АВТОМОБИЛИ': 35}
        }

    # в ас ссп по строкам и столбцам дороги называются не так как в сис и их гп поэтому их нужно переименовать прежде чем запихивать в индекс. этот словарь для переименовывания
    as_spp_dict = {'clmns': {'Показатель': 'Показатель',
                             'Дорога назначения / Дорога погрузки': 'ДОР',
                             'ОКТ ж. д.': 'ОКТ',
                             'КЛНГ ж. д.': 'КЛГ',
                             'МОСК ж. д.': 'МСК',
                             'ГОРЬК ж. д.': 'ГОР',
                             'СЕВ ж. д.': 'СЕВ',
                             'С-КАВ ж. д.': 'СКВ',
                             'Ю-ВОСТ ж. д.': 'ЮВС',
                             'ПРИВ ж. д.': 'ПРВ',
                             'КБШ ж. д.': 'КБШ',
                             'СВЕРД ж. д.': 'СВР',
                             'Ю-УР ж. д.': 'ЮУР',
                             'З-СИБ ж.д.': 'ЗСБ',
                             'КРАС ж. д.': 'КРС',
                             'В-СИБ ж. д.': 'ВСБ',
                             'ЗАБ ж.д.': 'ЗАБ',
                             'ДВОСТ ж. д.': 'ДВС',
                             'РОС': 'РОС',
                             'РОССИЯ': 'РОС', # для февраля
                             'ЖДЯ': 'ЖДЯ',
                             'ООО "РУБИКОН"': 'РУБ',
                             'ВСЕГО': 'ВСЕГО',
                             'Белоруссия': 'БЕЛ',
                             'Украина': 'УКР',
                             'Молдавия': 'МЛД',
                             'Азербайджан': 'АЗБ',
                             'Армения': 'АРМ',
                             'Грузия': 'ГРЗ',
                             'Казахстан': 'КЗХ',
                             'Узбекистан': 'УЗБ',
                             'Туркмения': 'ТРК',
                             'Киргизия': 'КРГ',
                             'Таджикистан': 'ТДЖ',
                             'ИТОГО': 'ИТОГО',
                             'Эстония': 'ЭСТ',
                             'Латвия': 'ЛАТ',
                             'Литва': 'ЛИТ',
                             'СНГ и Балтия': 'СНГ и Балтия',
                             'СЕТЬ': 'СЕТЬ',
                             'в т.ч. Восточный полигон': 'ВОСТОЧНЫЙ ПОЛИГОН'},
                   'rws': {
                       'ОКТ ЖД': 'ОКТ',
                       'КЛНГ ЖД': 'КЛГ',
                       'МОСК ЖД': 'МСК',
                       'ГОРЬК ЖД': 'ГОР',
                       'СЕВ ЖД': 'СЕВ',
                       'С-КАВ ЖД': 'СКВ',
                       'Ю-ВОСТ ЖД': 'ЮВС',
                       'ПРИВ ЖД': 'ПРВ',
                       'КБШ ЖД': 'КБШ',
                       'СВЕРД ЖД': 'СВР',
                       'Ю-УР ЖД': 'ЮУР',
                       'З-СИБ ЖД': 'ЗСБ',
                       'КРАС ЖД': 'КРС',
                       'В-СИБ ЖД': 'ВСБ',
                       'ЗАБ ЖД': 'ЗАБ',
                       'ДВОСТ ЖД': 'ДВС',
                       'РОССИЯ': 'РОС',
                       'РОС': 'РОС', # для февраля
                       'АО АК "Железные дороги Якутии"': 'ЖДЯ',
                       'ООО "РУБИКОН"': 'РУБ',
                       'ВСЕГО по инфраструктуре ОАО "РЖД" и АО"АК"ЖДЯ"': 'ВСЕГО',
                       'Белоруссия': 'БЕЛ',
                       'Украина': 'УКР',
                       'Молдавия': 'МЛД',
                       'Азербайджан': 'АЗБ',
                       'Армения': 'АРМ',
                       'Грузия': 'ГРЗ',
                       'Казахстан': 'КЗХ',
                       'Узбекистан': 'УЗБ',
                       'Туркмения': 'ТРК',
                       'Киргизия': 'КРГ',
                       'Таджикистан': 'ТДЖ',
                       'ИТОГО': 'ИТОГО',
                       'Эстония': 'ЭСТ',
                       'Латвия': 'ЛАТ',
                       'Литва': 'ЛИТ',
                       'СНГ и Балтия': 'СНГ и Балтия',
                       'СЕТЬ': 'СЕТЬ',
                       'в т.ч. Восточный полигон': 'ВОСТОЧНЫЙ ПОЛИГОН'
                   }}

    sng_dict = {
        'АЗ':'АЗБ',
        'БЧ':'БЕЛ',
        'ЧФМ':'МЛД',
        'УТИ':'УЗБ',
        'УЗ':'УКР',
        'ГР':'ГРЗ',
        'ЛДЗ':'ЛАТ',
        'ЛГ':'ЛИТ',
        'ЭВР':'ЭСТ',
        }


    def reindex_ros_df(df):
        rus_columns = ['ОКТ', 'КЛГ', 'МСК', 'ГОР', 'СЕВ', 'СКВ', 'ЮВС', 'ПРВ', 'КБШ', 'СВР', 'ЮУР', 'ЗСБ', 'КРС', 'ВСБ', 'ЗАБ', 'ДВС', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН']
        sng_columns = ['БЕЛ', 'УКР', 'МЛД', 'АЗБ', 'АРМ', 'ГРЗ', 'КЗХ', 'УЗБ', 'ТРК', 'КРГ', 'ТДЖ', 'ЭСТ', 'ЛАТ', 'ЛИТ']

        all_columns = rus_columns + sng_columns
        subcols = ['ПЛАН', 'С НМ', 'СУТ']
        all_index = [(col, sub) for col in rus_columns for sub in subcols]
        df_reindexed = df.reindex(index=all_index, columns=all_columns, fill_value=0)
        return df_reindexed

    def reindex_sng_df(df):
        rus_columns = ['ОКТ', 'КЛГ', 'МСК', 'ГОР', 'СЕВ', 'СКВ', 'ЮВС', 'ПРВ', 'КБШ', 'СВР', 'ЮУР', 'ЗСБ', 'КРС', 'ВСБ', 'ЗАБ', 'ДВС', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН']
        sng_index = ['АЗ','АРМ','БЧ','КЗХ','КРГ','ЧФМ','ТДЖ','ТРК','УТИ','УЗ','ГР','ЛДЗ','ЛГ','ЭВР']

        all_columns = rus_columns
        subcols = ['ПЛАН', 'С НМ', 'СУТ']
        all_index = [(col, sub) for col in sng_index for sub in subcols]
        df_reindexed = df.reindex(index=all_index, columns=all_columns, fill_value=0)
        return df_reindexed

    def reindex_asspp(df):
        rus_columns = ['ОКТ', 'КЛГ', 'МСК', 'ГОР', 'СЕВ', 'СКВ', 'ЮВС', 'ПРВ', 'КБШ', 'СВР', 'ЮУР', 'ЗСБ', 'КРС', 'ВСБ', 'ЗАБ', 'ДВС', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН']
        sng_columns = ['БЕЛ', 'УКР', 'МЛД', 'АЗБ', 'АРМ', 'ГРЗ', 'КЗХ', 'УЗБ', 'ТРК', 'КРГ', 'ТДЖ', 'ЭСТ', 'ЛАТ', 'ЛИТ']
        all_columns = rus_columns + sng_columns
        all_index = all_columns
        df_reindexed = df.reindex(index=all_index, columns=all_columns, fill_value=0)
        return df_reindexed

    def check_and_prepare_columns_indexes_in_df(df, page, url):
        # Извлекаем колонки и индексы из датафрейма
        df.columns = [i.replace('ИФР','РУБ') if i == 'ИФР' else i for i in list(df.columns)]
        df.index = df.index.set_levels(df.index.levels[0].str.replace('ИФР', 'РУБ', regex=False),level = 0)
        df.columns = [i.replace('КРЫМ','КРМ') if i == 'КРЫМ' else i for i in list(df.columns)]
        df.index = df.index.set_levels(df.index.levels[0].str.replace('КРЫМ', 'КРМ', regex=False),level = 0)

        df.index = df.index.set_levels((df.index.levels[1].str.replace('СУТКИ', 'СУТ', regex=False)).str.replace('С Н.М.', 'С НМ', regex=False),level = 1)

        df_columns = list(df.columns)
        df_indexes = [i[0] for i in df.index]
        if url.startswith('http://effect.gvc.oao.rzd/effect/table/GO3_05'):
            # Определяем ожидаемые наборы колонок в зависимости от страницы
            if page == 0:
                expected_columns_options = [['ОКТ', 'КЛГ', 'МСК', 'ГОР', 'СЕВ', 'СКВ', 'ЮВС', 'ПРВ', 'КБШ', 'СВР', 'ЮУР', 'ЗСБ', 'КРС', 'ВСБ', 'ЗАБ', 'ДВС', 'РЖД', 'ЖДЯ',
                                             'РУБ',
                                             'КРМ', 'ЖДН', 'РОС']]
            elif page == 1:
                expected_columns_options = [['БЕЛ', 'ЮЗП', 'ЛЬВ', 'ОДС', 'ЮЖН', 'ПДН', 'ДОН', 'УКР', 'МЛД', 'АЗБ', 'АРМ', 'ГРЗ', 'КЗХ', 'УЗБ', 'ТРК', 'КРГ', 'ТДЖ', 'ЭСТ', 'ЛАТ', 'ЛИТ', 'Не РФ', 'ВСЕГО']]
            else:
                raise ValueError("Неизвестная страница для GO3_05")
            # Ожидаемые индексы для GO3_05 (оба варианта для страниц 0 и 1)
            expected_indexes_options = [['ОКТ', 'ОКТ', 'ОКТ', 'КЛГ', 'КЛГ', 'КЛГ', 'МСК', 'МСК', 'МСК', 'ГОР', 'ГОР', 'ГОР', 'СЕВ', 'СЕВ', 'СЕВ', 'СКВ', 'СКВ', 'СКВ', 'ЮВС', 'ЮВС', 'ЮВС', 'ПРВ', 'ПРВ', 'ПРВ',
                                         'КБШ', 'КБШ', 'КБШ', 'СВР', 'СВР', 'СВР', 'ЮУР', 'ЮУР', 'ЮУР', 'ЗСБ', 'ЗСБ', 'ЗСБ', 'КРС', 'КРС', 'КРС', 'ВСБ', 'ВСБ', 'ВСБ', 'ЗАБ', 'ЗАБ', 'ЗАБ', 'ДВС', 'ДВС', 'ДВС',
                                         'РЖД', 'РЖД', 'РЖД', 'ЖДЯ', 'ЖДЯ', 'ЖДЯ',
                                         'РУБ', 'РУБ', 'РУБ',
                                         'КРМ', 'КРМ', 'КРМ', 'РОС', 'РОС', 'РОС']]

        elif url.startswith('http://effect.gvc.oao.rzd/effect/table/SNG0006'):
            # Для SNG0006 проверяем индексы и колонки

            if page == 0:
                expected_indexes_options = [['АЗ', 'АЗ', 'АЗ', 'АРМ', 'АРМ', 'АРМ', 'БЧ', 'БЧ', 'БЧ', 'ЗКЗ', 'ЗКЗ', 'ЗКЗ', 'ЦЛН', 'ЦЛН', 'ЦЛН', 'АЛМ', 'АЛМ', 'АЛМ', 'КЗХ', 'КЗХ', 'КЗХ', 'КРГ', 'КРГ', 'КРГ',
                                             'ЧФМ', 'ЧФМ', 'ЧФМ', 'РЖД', 'РЖД', 'РЖД', 'ЖДЯ', 'ЖДЯ', 'ЖДЯ', 'ИФР', 'ИФР', 'ИФР', 'КРМ', 'КРМ', 'КРМ', 'ТДЖ', 'ТДЖ', 'ТДЖ', 'ТРК', 'ТРК', 'ТРК', 'УТИ', 'УТИ', 'УТИ'],
                                            ['АЗ', 'АЗ', 'АЗ', 'АРМ', 'АРМ', 'АРМ', 'БЧ', 'БЧ', 'БЧ', 'ЗКЗ', 'ЗКЗ', 'ЗКЗ', 'ЦЛН', 'ЦЛН', 'ЦЛН', 'АЛМ', 'АЛМ', 'АЛМ', 'КЗХ', 'КЗХ', 'КЗХ', 'КРГ', 'КРГ', 'КРГ',
                                             'ЧФМ', 'ЧФМ', 'ЧФМ', 'РЖД', 'РЖД', 'РЖД', 'ЖДЯ', 'ЖДЯ', 'ЖДЯ', 'РУБ', 'РУБ', 'РУБ', 'КРМ', 'КРМ', 'КРМ', 'ТДЖ', 'ТДЖ', 'ТДЖ', 'ТРК', 'ТРК', 'ТРК', 'УТИ', 'УТИ', 'УТИ']]
            elif page == 1:
                expected_indexes_options = [['ЮЗП', 'ЮЗП', 'ЮЗП', 'ЛЬВ', 'ЛЬВ', 'ЛЬВ', 'ОДС', 'ОДС', 'ОДС', 'ЮЖН', 'ЮЖН', 'ЮЖН', 'ПДН', 'ПДН', 'ПДН', 'ДОН', 'ДОН', 'ДОН',
                                             'УЗ', 'УЗ', 'УЗ', 'ГР', 'ГР', 'ГР', 'ЛДЗ', 'ЛДЗ', 'ЛДЗ', 'ЛГ', 'ЛГ', 'ЛГ', 'ЭВР', 'ЭВР', 'ЭВР', 'ИТОГО', 'ИТОГО', 'ИТОГО']]
            else:
                raise ValueError("Неизвестная страница для SNG0006")
            # Ожидаемые колонки для SNG0006 (один набор для всех страниц)
            expected_columns_options = [['ОКТ', 'КЛГ', 'МСК', 'ГОР', 'СЕВ', 'СКВ', 'ЮВС', 'ПРВ', 'КБШ', 'СВР', 'ЮУР', 'ЗСБ', 'КРС', 'ВСБ', 'ЗАБ', 'ДВС', 'РЖД', 'ЖДЯ',
                                         'РУБ',
                                         'КРМ', 'ЖДН']]

        else:
            raise ValueError("Формат URL не поддерживается")
        # Проверка колонок
        if not any(df_columns == expected for expected in expected_columns_options):
            raise ValueError(f"Набор колонок не соответствует ожидаемым. Получено: {df_columns}. Ожидалось одно из: {expected_columns_options}")
        # Проверка индексов
        if not any(df_indexes == expected for expected in expected_indexes_options):
            raise ValueError(f"Набор индексов не соответствует ожидаемым. Получено: {df_indexes}. Ожидалось одно из: {expected_indexes_options}")

    dropped_rows = [
        'РОС','РЖД','Не РФ','ВСЕГО','ИТОГО','ДР. ИНФ.', 'СЕТЬ', 'СНГ и Балтия', 'ВОСТОЧНЫЙ ПОЛИГОН', 'АЛМ','ЦЛН'
        ]

    # декоратор ретрай задать количество попыток в макс аттемптс
    def retry(no_att = False, max_attempts = 10, delay = 2):
        if no_att:
            def decorator(func):
                @wraps(func)
                def wrapper(*args, **kwargs):
                    while True:
                        try:
                            return func(*args, **kwargs)
                        except Exception as e:
                            logging.warning(f"Ошибка: {e}. Повторная попытка...")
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
                            logging.warning(f"Ошибка: {e}. Попытка {attempts} из {max_attempts}...")
                            time.sleep(delay)
                    raise Exception(f"Ошибка: Превышено максимальное количество попыток ({max_attempts}).")
                return wrapper
            return decorator

    @retry(no_att = False)
    def read_response(url, path_sis, page, gruz, excel = True):
        response = requests.get(url, headers = headers)
        if response.status_code == 200:
            if excel:
                with open(path_sis + f'/{gruz}_{yesterday_str}_СИС_ЭФФЕКТ.xls', 'wb') as f:
                    f.write(response.content)
                with open(path_sis + f'/{gruz}_{yesterday_str}_СИС_ЭФФЕКТ.xls') as fd:
                    doc = xd.parse(fd.read())
            else:
                with open(os.path.join(os.getenv('FORM_SHAH_ROOT', r"C:\form_shah"), 'zaglushka.xls'), 'wb') as f:
                    f.write(response.content)
                with open(os.path.join(os.getenv('FORM_SHAH_ROOT', r"C:\form_shah"), 'zaglushka.xls')) as fd:
                    doc = xd.parse(fd.read())

            cols_len = len(doc['Workbook']['ss:Worksheet'][page]['ss:Table']['ss:Row'][4]['ss:Cell'])
            cols = [doc['Workbook']['ss:Worksheet'][page]['ss:Table']['ss:Row'][4]['ss:Cell'][i]['ss:Data'].get('#text','') for i in range(cols_len)]
            data = []
            for i in doc['Workbook']['ss:Worksheet'][page]['ss:Table']['ss:Row'][5:]:
                data.append([i['ss:Cell'][col_num]['ss:Data'].get('#text','') for col_num in range(cols_len)])
            cols[0:2] = ['ДОР', 'ТИП']
            df = pd.DataFrame(data, columns = cols)
            df = df.replace('', np.nan)
            df['ДОР'] = df['ДОР'].ffill()
            df = df.set_index(['ДОР', 'ТИП'],drop = True)
            df = df.replace('-', 0).apply(pd.to_numeric)
            return df
        else:
            raise Exception(f"Response code: {response.status_code}")

    def fill_excel(book,sheet_name, df, gruz):
        sheet = book[sheet_name]
        sheet['B1'] = yesterday_str
        sheet['B2'] = gruz
        start_row = 6
        start_col_index = 1

        for r_idx, row in enumerate(df.itertuples(), start = start_row):
            for c_idx, value in enumerate(row[1:], start = start_col_index):
                sheet.cell(row = r_idx, column = c_idx, value = value)

    def copy_file_asspp(src, path):
        file_path = path+'АС СПП'
        if not os.path.exists(file_path):
            os.makedirs(file_path)
        shutil.copy(src, file_path)

    def find_asspp(path, gruz, papka, otch_month, copy=True):
        for filename in os.listdir(papka):  # возвращает список всех файлов и поддиректорий в указанной директории papka
            if gruz.lower() in filename.lower() and otch_month in filename:
                file_path = os.path.join(papka, filename)
                if copy:
                    copy_file_asspp(file_path, path)
                return file_path
        return 'Нет такого файла (поиск АС СПП)'

    def read_asspp(path, gruz, papka, yesterday_dt):
        file_plan = find_asspp(path, gruz, os.path.join(os.getenv('FORM_SHAH_ROOT', r"C:\form_shah"), papka), otch_month = yesterday_dt.strftime('%Y_%m'))  # поиск в директории папки АС СПП
        as_spp = pd.read_excel(file_plan, sheet_name = 'Ф')  # считываем excel с листа Ф
        as_spp.columns = list(as_spp[(as_spp.eq('Показатель').any(axis = 1)) & ~(as_spp.eq('rng_msg').any(axis = 1))].values[0])  # поиск на листе названия 'Показатель'
        as_spp = as_spp[as_spp.eq('Предъявление грузов (вагонов в среднем в сутки)').any(axis = 1)]  # Поиск на листе 'Предъявление грузов (вагонов в среднем в сутки)'
        as_spp = as_spp[[x for x in as_spp.columns if pd.notna(x) and x != 'Уровень формирования']]
        as_spp[as_spp.columns[2:]] = as_spp[as_spp.columns[2:]].fillna(0).apply(pd.to_numeric)  # данные выбираются, начиная с 3-го столбца, замена Nan на 0, преобразование в числовой формат
        logging.info('План АС СПП прочитан %s', file_plan)
        return as_spp

    # Функция которая превращает шахматный порядок ас спп с некорректными названиями в строках и столбцах в вариант дор назн- дор приб -план
    def melt_as_spp(as_spp, type_plan):
        if list(as_spp.columns) == list(as_spp_dict['clmns']):
            pass
        elif set(as_spp.columns).issubset(set(list(as_spp_dict['clmns']))):
            pass
        else:

            raise ValueError(f"Колонки в плане не соответствуют ожидаемым: {list(as_spp.columns)} {list(as_spp_dict['clmns'])}")

        if list(as_spp['Дорога назначения / Дорога погрузки']) == list(as_spp_dict['rws']):
            pass
        elif set(list(as_spp['Дорога назначения / Дорога погрузки'])).issubset(set(list(as_spp_dict['rws']))):
            pass
        else:
            raise ValueError(f"Строки в плане не соответствуют ожидаемым: {list(as_spp['Дорога назначения / Дорога погрузки'])} {list(as_spp_dict['rws'])}")
        logging.info("Колонки и строки в плане соответствуют ожидаемым")
        as_spp['Дорога назначения / Дорога погрузки'] = as_spp['Дорога назначения / Дорога погрузки'].apply(lambda x: as_spp_dict['rws'].get(x, x))
        as_spp.columns = list(map(lambda x: x.replace(x, as_spp_dict['clmns'].get(x, 0)), as_spp.columns))
        as_spp = as_spp.set_index('ДОР')
        as_spp = reindex_asspp(as_spp).reset_index()
        as_spp['ТИП'] = type_plan
        as_spp = as_spp.fillna(0)
        as_spp = as_spp.melt(id_vars = ['ДОР','ТИП'], value_vars = as_spp.columns.tolist()[1:], var_name = 'dor_nazn', value_name = 'cnt_vag').pivot(index = ['ДОР','dor_nazn'], columns = 'ТИП', values = 'cnt_vag').reset_index()
        as_spp = as_spp.rename(columns = {'ДОР': 'dor_pogr'})
        as_spp[type_plan] = round(as_spp[type_plan], 3)
        return as_spp

    def vag_itogo(path, path_v, yesterday_dt, yesterday_str, excel = True):
        itogo_ros_page1 = pd.DataFrame()
        itogo_ros_page2 = pd.DataFrame()
        itogo_sng_page1 = pd.DataFrame()
        itogo_sng_page2 = pd.DataFrame()

        logging.info("Начинаю формирование шахматки за %s по вагонам", yesterday_str)
        if excel and database:
            logging.info("Выгрузка происходит в базу и в эксель шахматки")
        elif not excel and database:
            logging.info("Выгрузка происходит напрямую в базу, эксель шахматки формироваться не будут")
        elif excel and not database:
            logging.info("Выгрузка происходит напрямую в шахматки, в базу данные направляться не будут")

        if excel:
            existing_file = os.path.join(os.getenv('FORM_SHAH_ROOT', r"C:\form_shah"), 'образцы', 'NEW шаблон шахматка вагоны итого.xlsx')
            new_file = os.path.join(path_v, f'ИТОГО ВАГОНЫ Шахматка {yesterday_str}.xlsx')
            shutil.copy(existing_file, new_file)
            book = load_workbook(new_file)

        url = f'http://{sis_host}/effect/table/GO3_0520.XLS?DAT={yesterday_str}&LOGIN=&PASSWORD='

        for page in range(2):
            dff = read_response(url, path_sis, page, 'ИТОГО_РПС', excel = excel)
            check_and_prepare_columns_indexes_in_df(dff, page, url)
            if page == 0:
                itogo_ros_page1 = dff
            elif page == 1:
                itogo_ros_page2 = dff
            dff = dff.reset_index()
            if excel:
                sheet_name = f'стр{page+1}'
                fill_excel(book, sheet_name, dff, 0)
        # объединяем по горизонтали
        df_ros = itogo_ros_page1.join(itogo_ros_page2, how='left')
        df_ros = reindex_ros_df(df_ros).reset_index()

        find_asspp(path, gruz = 'ИТОГО.', papka = os.path.join(os.getenv('FORM_SHAH_ROOT', r"C:\form_shah"), 'АС СПП'), otch_month = yesterday_dt.strftime('%Y_%m'))

        as_spp_ish = read_asspp(path, gruz = '4.0_ИТОГО.', papka = 'АС СПП ИСХОДНЫЙ', yesterday_dt = yesterday_dt)
        as_spp_ish_melt = melt_as_spp(as_spp_ish, type_plan = 'plan_ish')

        as_spp_itogo = read_asspp(path, gruz = 'ИТОГО', papka = 'АС СПП', yesterday_dt = yesterday_dt)
        as_spp_itogo_melt = melt_as_spp(as_spp_itogo, type_plan = 'plan')

        if excel:
            sheet_name = f'План АС СПП'
            sheet = book[sheet_name]
            start_row = 2
            start_col_index = 1
            for r_idx, row in enumerate(as_spp_itogo.itertuples(), start = start_row):
                for c_idx, value in enumerate(row[1:], start = start_col_index):
                    sheet.cell(row = r_idx, column = c_idx, value = value)

        try:
            df_itogo_ros = df_ros
            df_itogo_ros = df_itogo_ros.melt(id_vars = ['ДОР','ТИП'], value_vars = df_itogo_ros.columns.tolist()[2:], var_name = 'dor_nazn', value_name = 'cnt_vag').pivot(index = ['ДОР','dor_nazn'], columns = 'ТИП', values = 'cnt_vag').reset_index()
            df_itogo_ros['date'] = yesterday_dt
            df_itogo_ros = df_itogo_ros.rename(columns = {'ДОР': 'dor_pogr', 'ПЛАН': 'plan','С НМ': 'snm','СУТ': 'sutki'})

            df_itogo_ros = df_itogo_ros.drop(columns = ['plan'])
            df_itogo_ros = df_itogo_ros.merge(as_spp_itogo_melt, how = 'left', on = ['dor_pogr','dor_nazn'])

            df_itogo_ros = df_itogo_ros.merge(as_spp_ish_melt, how = 'left', on = ['dor_pogr','dor_nazn'])
            df_itogo_ros = df_itogo_ros[~((df_itogo_ros['dor_pogr'].isin(dropped_rows)) | (df_itogo_ros['dor_nazn'].isin(dropped_rows)))]
            if database:
                df_itogo_ros.to_sql('temp_sis_effect_itogo', con = engine, if_exists = 'append', index = False)

        except Exception as e:
            logging.error("Не удалось загрузить в базу сегменты РОС на РОС и РОС на СНГ: %s", e)

        if excel:
            book.save(new_file)
        logging.info("Информация по РПС добавлена")

        if excel:
            book = load_workbook(new_file)

        df_sng = pd.DataFrame()
        url = f'http://{sis_host}/effect/table/SNG0006.XLS?DAT={yesterday_str}&LOGIN=&PASSWORD='
        for page in range(2):
            dff = read_response(url, path_sis, page, 'ИТОГО_СНГ_НА_РОС', excel = excel)
            check_and_prepare_columns_indexes_in_df(dff, page, url)
            if page == 0:
                itogo_sng_page1 = dff
            elif page == 1:
                itogo_sng_page2 = dff
            dff = dff.reset_index()
            if excel:
                sheet_name = f'{page+1}. СНГ на РФ'
                fill_excel(book, sheet_name, dff, 0)
        df_sng = pd.concat([itogo_sng_page1, itogo_sng_page2], axis = 0)
        df_sng = reindex_sng_df(df_sng).reset_index()

        try:
            df_itogo_sng = df_sng
            df_itogo_sng = df_itogo_sng.melt(id_vars = ['ДОР','ТИП'], value_vars = df_itogo_sng.columns.tolist()[2:], var_name = 'dor_nazn', value_name = 'cnt_vag').pivot(index = ['ДОР','dor_nazn'], columns = 'ТИП', values = 'cnt_vag').reset_index()
            df_itogo_sng['date'] = yesterday_dt
            df_itogo_sng = df_itogo_sng.rename(columns = {'ДОР': 'dor_pogr', 'ПЛАН': 'plan','С НМ': 'snm','СУТ': 'sutki'})
            df_itogo_sng['dor_pogr'] = df_itogo_sng['dor_pogr'].apply(lambda x: sng_dict.get(x, x))

            df_itogo_sng = df_itogo_sng.drop(columns = ['plan'])
            df_itogo_sng = df_itogo_sng.merge(as_spp_itogo_melt, how = 'left', on = ['dor_pogr','dor_nazn'])

            df_itogo_sng = df_itogo_sng.merge(as_spp_ish_melt, how = 'left', on = ['dor_pogr','dor_nazn'])
            df_itogo_sng = df_itogo_sng[~((df_itogo_sng['dor_pogr'].isin(dropped_rows)) | (df_itogo_sng['dor_nazn'].isin(dropped_rows)))]
            if database:
                df_itogo_sng.to_sql('temp_sis_effect_itogo', con = engine, if_exists = 'append', index = False)

                as_spp_itogo_melt_gr = as_spp_itogo_melt.merge(df_itogo_ros[['dor_pogr', 'dor_nazn']], on=['dor_pogr', 'dor_nazn'], how='left', indicator=True).query('_merge == "left_only"').drop(columns='_merge')
                as_spp_itogo_melt_gr = as_spp_itogo_melt_gr.merge(df_itogo_sng[['dor_pogr', 'dor_nazn']], on=['dor_pogr', 'dor_nazn'], how='left', indicator=True).query('_merge == "left_only"').drop(columns='_merge')
                as_spp_itogo_melt_gr = as_spp_itogo_melt_gr[~((as_spp_itogo_melt_gr['dor_pogr'].isin(dropped_rows)) | (as_spp_itogo_melt_gr['dor_nazn'].isin(dropped_rows)))]
                as_spp_itogo_melt_gr = as_spp_itogo_melt_gr.assign(
                                                                   snm=np.nan,
                                                                   sutki=np.nan,
                                                                   # gruz=gruz,
                                                                   date=yesterday_dt,
                                                                   # plan_ish = ,
                                                                   )[['dor_pogr', 'dor_nazn', 'plan', 'snm', 'sutki', 'date']]
                as_spp_itogo_melt_gr = as_spp_itogo_melt_gr.merge(as_spp_ish_melt, how='left', on=['dor_pogr', 'dor_nazn'])

                as_spp_itogo_melt_gr.to_sql('temp_sis_effect_itogo', con=engine, if_exists='append', index=False)

        except Exception as e:
            logging.error("Не удалось дописать шахматки в базу: %s", e)

        if excel:
            book.save(new_file)
            logging.info("Шахматка ИТОГО по сети сформирована")
        logging.info("Информация по СНГ добавлена")

    @retry(no_att = False)
    def form_po_gruzam(path, path_v, yesterday_dt, yesterday_str, excel = True):
        vag_itogo(path, path_v, yesterday_dt, yesterday_str, excel = excel)

        logging.info("Начинаю формирование шахматки по группам груза")

        for gruz, gruz_small_dict in gr_gr_dict.items():
            logging.info("Обрабатывается группа груза: %s", gruz)
            time.sleep(3)

            as_spp_gruz = read_asspp(path, gruz = gruz, papka = 'АС СПП', yesterday_dt = yesterday_dt)

            if excel:
                existing_file = os.path.join(os.getenv('FORM_SHAH_ROOT', r"C:\form_shah"), 'образцы', 'NEW шаблон шахматка вагоны грузы.xlsx')
                new_file = os.path.join(path_v, f'{gruz} ВАГОНЫ Шахматка {yesterday_str}.xlsx')
                shutil.copy(existing_file, new_file)
                book = load_workbook(new_file)
                sheet_name = f'План АС СПП'
                sheet = book[sheet_name]
                start_row = 2
                start_col_index = 1
                for r_idx, row in enumerate(as_spp_gruz.itertuples(), start = start_row):
                    for c_idx, value in enumerate(row[1:], start = start_col_index):
                        sheet.cell(row = r_idx, column = c_idx, value = value)

            as_spp_gruz_melt = melt_as_spp(as_spp_gruz, type_plan = 'plan')

            page1_df = pd.DataFrame()
            page2_df = pd.DataFrame()
            for gruz_small, gruz_small_code in gruz_small_dict.items():
                logging.info("Подгруппа груза: %s", gruz_small)
                url = f'http://{sis_host}/effect/table/GO3_05{gruz_small_code}.XLS?DAT={yesterday_str}&LOGIN=&PASSWORD='
                for page in range(2):
                    dff = read_response(url, path_sis, page, gruz_small, excel = excel)
                    check_and_prepare_columns_indexes_in_df(dff, page, url)
                    if page == 0:
                        if page1_df.empty:
                            page1_df = dff
                        else:
                            page1_df = page1_df.add(dff, fill_value = 0)
                    else:
                        if page2_df.empty:
                            page2_df = dff
                        else:
                            page2_df = page2_df.add(dff, fill_value = 0)

            if excel:
                sheet_name = f'стр1'
                fill_excel(book, sheet_name, page1_df.reset_index(), gruz)
                sheet_name = f'стр2'
                fill_excel(book, sheet_name, page2_df.reset_index(), gruz)

            df_gruz = page1_df.join(page2_df, how='left')
            df_gruz = reindex_ros_df(df_gruz).reset_index()


            df_gruz = df_gruz.melt(id_vars = ['ДОР','ТИП'], value_vars = df_gruz.columns.tolist()[2:], var_name = 'dor_nazn', value_name = 'cnt_vag').pivot(index = ['ДОР','dor_nazn'], columns = 'ТИП', values = 'cnt_vag').reset_index()
            df_gruz['date'] = yesterday_dt
            df_gruz['gruz'] = gruz
            df_gruz = df_gruz.rename(columns = {'ДОР': 'dor_pogr', 'ПЛАН': 'plan','С НМ': 'snm','СУТ': 'sutki'})
            df_gruz = df_gruz.drop(columns = ['plan'])
            df_gruz = df_gruz.merge(as_spp_gruz_melt, how = 'left', on = ['dor_pogr','dor_nazn'])
            df_gruz = df_gruz[~((df_gruz['dor_pogr'].isin(dropped_rows)) | (df_gruz['dor_nazn'].isin(dropped_rows)))]
            if database:
                df_gruz.to_sql('temp_sis_effect_gruz', con = engine, if_exists = 'append', index = False)

                as_spp_gruz_melt_gr = as_spp_gruz_melt.merge(df_gruz[['dor_pogr', 'dor_nazn']], on=['dor_pogr', 'dor_nazn'], how='left', indicator=True).query('_merge == "left_only"').drop(columns='_merge')
                as_spp_gruz_melt_gr = as_spp_gruz_melt_gr[~((as_spp_gruz_melt_gr['dor_pogr'].isin(dropped_rows)) | (as_spp_gruz_melt_gr['dor_nazn'].isin(dropped_rows)))]
                as_spp_gruz_melt_gr = as_spp_gruz_melt_gr.assign(
                                                                snm=np.nan,
                                                                sutki=np.nan,
                                                                date=yesterday_dt,
                                                                gruz=gruz,
                                                                # plan_ish = ,
                                                                )[['dor_pogr', 'dor_nazn', 'snm', 'sutki', 'date', 'gruz', 'plan']]

                as_spp_gruz_melt_gr.to_sql('temp_sis_effect_gruz', con=engine, if_exists='append', index=False)

            if excel:
                book.save(new_file)
            logging.info("Обработка группы груза '%s' успешно завершена.", gruz)

        logging.info("Обработка всех групп грузов завершена.")
        logging.info("Шахматки по вагонам сформированы")

    form_po_gruzam(path, path_v, yesterday_dt, yesterday_str, excel)

    sql_query_sis_itogo = '''
        TRUNCATE sis_effect_itogo;
        insert into sis_effect_itogo (dor_pogr, dor_nazn, plan, snm, sutki, date, vid_per, plan_ish)
        with foo as (Select distinct dor_pogr,dor_nazn,plan,snm,sutki,date,plan_ish from temp_sis_effect_itogo)
        --good as (Select dor_pogr, dor_nazn, date_trunc('Month', foo.date::timestamp) date from foo group by dor_pogr, dor_nazn, date_trunc('Month', foo.date::timestamp) having ((sum(plan) is not null or sum(plan)!= 0) and (sum(snm) is not null or sum(snm)!= 0) and (sum(sutki) is not null or sum(sutki)!= 0)) or date_trunc('Month', foo.date::timestamp) >= '2025-03-01')
        --good as (Select dor_pogr, dor_nazn, date_trunc('Month', foo.date::timestamp) as date from foo group by dor_pogr, dor_nazn, date_trunc('Month', foo.date::timestamp) having (sum(plan) is not null or sum(plan)!= 0) and (sum(snm) is not null or sum(snm)!= 0) and (sum(sutki) is not null or sum(sutki)!= 0))
            --Select distinct foo.dor_pogr, foo.dor_nazn,  max(plan) over (partition by dor_pogr, dor_nazn, date_trunc('Month', foo.date::timestamp)) plan, foo.snm,
            Select distinct foo.dor_pogr, foo.dor_nazn,  max(plan) over (partition by foo.dor_pogr, foo.dor_nazn, date_trunc('Month', foo.date::timestamp) order by foo.date desc) plan, foo.snm,
                foo.sutki, foo.date::timestamp AS date,
                (case when foo.dor_nazn in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') and
                        foo.dor_pogr in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') then 'Внутр.перевозки'
                    when foo.dor_nazn in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') and
                        foo.dor_pogr not in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') then 'Импорт'
                    when foo.dor_nazn not in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') and
                        foo.dor_pogr in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') then 'Экспорт'
                    when foo.dor_nazn not in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') and
                        foo.dor_pogr not in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') then 'Транзит' end) vid_per,
                --max(plan_ish) over (partition by dor_pogr, dor_nazn, date_trunc('Month', foo.date::timestamp)) plan_ish
                max(plan_ish) over (partition by foo.dor_pogr, foo.dor_nazn, date_trunc('Month', foo.date::timestamp) order by foo.date desc) plan_ish
        from foo --inner join good on good.dor_pogr = foo.dor_pogr and good.dor_nazn = foo.dor_nazn and date_trunc('Month', foo.date::timestamp) = date_trunc('Month', good.date::timestamp);
        '''

    sql_query_sis_gruz = '''
        TRUNCATE sis_effect_gruz;
        insert into sis_effect_gruz (dor_pogr, dor_nazn, plan, snm, sutki, date, gruz, vid_per)
        with foo as (Select distinct dor_pogr,dor_nazn,plan,snm,sutki,date,gruz from temp_sis_effect_gruz)
            --Select distinct foo.dor_pogr, foo.dor_nazn,  max(plan) over (partition by dor_pogr, dor_nazn, gruz, date_trunc('Month', foo.date)) plan, foo.snm,
            Select distinct foo.dor_pogr, foo.dor_nazn,  max(plan) over (partition by dor_pogr, dor_nazn, gruz, date_trunc('Month', foo.date) order by foo.date desc) plan, foo.snm,
            foo.sutki, foo.date, foo.gruz,
            (case when foo.dor_nazn in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') and
                    foo.dor_pogr in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') then 'Внутр.перевозки'
                when foo.dor_nazn in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') and
                    foo.dor_pogr not in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') then 'Импорт'
                when foo.dor_nazn not in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') and
                    foo.dor_pogr in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') then 'Экспорт'
                when foo.dor_nazn not in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') and
                    foo.dor_pogr not in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') then 'Транзит' end) vid_per
        from foo;
        '''

    mv_scripts = '''
        REFRESH MATERIALIZED VIEW sis_skpp;
        REFRESH MATERIALIZED VIEW sis_skpp_gruz_w_sng;
        REFRESH MATERIALIZED VIEW sis_skpp_w_sng;
    '''

    sql_query_sis_itogo_distinct = '''
        WITH cte AS (SELECT CTID,
        row_number() OVER (PARTITION BY dor_pogr,dor_nazn,plan,snm,sutki,date,plan_ish ORDER BY date) AS row_num FROM temp_sis_effect_itogo)
        DELETE FROM temp_sis_effect_itogo where CTID in (Select CTID FROM cte where row_num >1)
        '''
    sql_query_sis_gruz_distinct = '''
        WITH cte AS (SELECT CTID,
        row_number() OVER (PARTITION BY dor_pogr,dor_nazn,snm,sutki,date,gruz,plan ORDER BY date) AS row_num FROM temp_sis_effect_gruz)
        DELETE FROM temp_sis_effect_gruz where CTID in (Select CTID FROM cte where row_num >1)
        '''

    # выполнение скриптов
    try:
        # Подключение к базе данных
        connection = psycopg2.connect(**db_config)
        cursor = connection.cursor()

        # Выполнение запросов
        logging.info("Приступаю к исполнению скрипта 1")
        cursor.execute(sql_query_sis_itogo_distinct)
        logging.info("Приступаю к исполнению скрипта 2")
        cursor.execute(sql_query_sis_gruz_distinct)
        logging.info("Приступаю к исполнению скрипта 3")
        cursor.execute(sql_query_sis_itogo)
        logging.info("Приступаю к исполнению скрипта 4")
        cursor.execute(sql_query_sis_gruz)
        logging.info("Приступаю к исполнению скрипта 5")
        cursor.execute(mv_scripts)

        # Фиксируем изменения
        connection.commit()
        logging.info("SQL скрипты выполнены успешно, изменения зафиксированы.")
    except Exception as e:
        logging.error("Ошибка при выполнении SQL скриптов: %s", e)
        # Откатываем изменения в случае ошибки
        connection.rollback()

    finally:
        # Закрываем курсор и соединение
        cursor.close()
        connection.close()

    if excel:
        shutil.copytree(path, server_date_path, dirs_exist_ok=True)

    logging.info("Шахматки по вагонам сформированы")

if __name__ == "__main__":
    from datetime import datetime, date, timedelta
    import os
    from sqlalchemy import create_engine
    import pandas as pd
    import subprocess
    import time

    logging.info("Создаю подсоединение к базе")
    db_config = {
        'user': os.getenv('DB_USER', ''),
        'password': os.getenv('DB_PASSWORD', ''),
        'host': os.getenv('DB_HOST', 'localhost'),
        'port': os.getenv('DB_PORT', '48911'),
        'dbname': os.getenv('DB_NAME', 'cd'),
        }
    connection_string = 'postgresql+psycopg2://{}:{}@{}:{}/{}'.format(db_config['user'], db_config['password'],
                                                                      db_config['host'],
                                                                      db_config['port'], db_config['dbname'])
    conn_bat_file_path = os.getenv('DB_CONNECT_BAT','')
    # проверка наличия соединения и запуск bat, если его нет
    try:
        engine = create_engine(connection_string)
        engine.connect()
    except Exception as e:
        logging.error("Ошибка подключения к базе: %s", e)
        if conn_bat_file_path:
            subprocess.Popen(conn_bat_file_path, creationflags = subprocess.CREATE_NEW_CONSOLE)
            time.sleep(10)
            engine = create_engine(connection_string)
            engine.connect()

    for i in range(1, 2):
        yesterday_dt = date.today()-timedelta(days = i)
        yesterday_str = yesterday_dt.strftime('%Y.%m.%d')

        path_ = os.getenv('FORM_SHAH_ROOT', r"C:\form_shah")
        path = path_+'\\'+yesterday_str + '' +'\\'
        path_v = path+'ВАГОНЫ'
        path_sis = path+'СИС ЭФФЕКТ'

        server_month_path = os.getenv('FORM_SHAH_SERVER_MONTH', fr"Z:\\4_SMA\\19.ML\\8. Шахматки\\form_shah\\daily_shah\\{yesterday_str[:7]}")

        server_date_path = os.path.join(server_month_path, yesterday_str,'')

        if not os.path.exists(server_month_path):
            logging.info("Создаю на сервере новую папку для шахматок %s", yesterday_str[:7])
            os.makedirs(server_month_path)

        ceu_cuu_folder_ex = os.path.exists(server_date_path)
        len_vag_folder = len(os.listdir(os.path.join(server_date_path, 'ВАГОНЫ'))) if os.path.exists(os.path.join(server_date_path, 'ВАГОНЫ')) else 0
        len_sis_folder = len(os.listdir(os.path.join(server_date_path, 'СИС ЭФФЕКТ'))) if os.path.exists(os.path.join(server_date_path, 'СИС ЭФФЕКТ')) else 0
        if ceu_cuu_folder_ex and len_vag_folder > 0 and len_sis_folder > 0:
            excel = False
        else:
            excel = True
        logging.info("1")

        try:
            temp_sis_effect_itogo_max_date = ((
            pd.read_sql('SELECT distinct date FROM temp_sis_effect_itogo ORDER BY date DESC LIMIT 100', con=engine)[
            i - 1:]).max().iloc[0]).date()
            temp_sis_effect_gruz_max_date = ((
            pd.read_sql('SELECT distinct date FROM temp_sis_effect_gruz ORDER BY date DESC LIMIT 100', con=engine)[
            i - 1:]).max().iloc[0]).date()

            sis_effect_itogo_max_date = ((
            pd.read_sql('SELECT distinct date FROM sis_effect_itogo ORDER BY date DESC LIMIT 100', con=engine)[
            i - 1:]).max().iloc[0]).date()
            sis_effect_gruz_max_date = ((
            pd.read_sql('SELECT distinct date FROM sis_effect_gruz ORDER BY date DESC LIMIT 100', con=engine)[
            i - 1:]).max().iloc[0]).date()

            if (temp_sis_effect_itogo_max_date == yesterday_dt and temp_sis_effect_gruz_max_date == yesterday_dt and
                    sis_effect_itogo_max_date == yesterday_dt and sis_effect_gruz_max_date == yesterday_dt  # and
            ):
                database = False
            else:
                database = True

        except Exception as e:
            logging.error(f'Ошибка при проверке дат в базе {e}')
            database = False
        logging.info("2")

        if database == False and excel == False:
            print('Шахматки уже сформированы!')
            logging.info("Шахматки уже сформированы!")
        else:
            if excel:
                if not os.path.exists(path):
                    logging.info("Создаю локально новую папку для шахматок: %s", path)
                    os.makedirs(path)
                if not os.path.exists(path_sis):
                    os.makedirs(path_sis)
                if not os.path.exists(path_v):
                    os.makedirs(path_v)

            final_func(yesterday_dt, yesterday_str, path, path_v, path_sis, server_date_path, excel, database, engine)
            logging.info("Скрипт завершил выполнение. Шахматки успешно сформированы и сохранены в базу.")
        logging.info("Завершил исполнение скрипта!")
        logging.info("-----------------------------------------------------------------------------------------------")
