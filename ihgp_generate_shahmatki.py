"""
Формирование шахматок на основе данных ИХ ГП с автоматизацией через pyautogui.

Назначение:
    Автоматизация работы с системой ИХ ГП для получения отчётов по грузам.
    Использует pyautogui для взаимодействия с GUI и формирует шахматки по тоннам.

Переменные окружения:
    DB_USER, DB_PASSWORD, DB_HOST, DB_PORT, DB_NAME - параметры PostgreSQL
    FORM_SHAH_ROOT - корневая директория для шаблонов и скриншотов
    IH_GP_SASUSER_DIR - директория SAS пользователя
    IH_GP_LINK - путь к ярлыку ИХ ГП
    FORM_SHAH_SERVER_MONTH - путь к серверной директории

Использование:
    python formirovanie_shahmatok_ih_new_new_final.py
"""

import logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

def final_func(yesterday_dt, yesterday_str, path_, path, path_t, path_ih, server_date_path, excel, database, engine, ros_sng, file_to_use_date):
    import pandas as pd
    import numpy as np
    from openpyxl import load_workbook
    import psycopg2
    import os
    import shutil
    import pyautogui as pag
    import pyperclip
    import time
    from datetime import datetime
    import pathlib
    import keyboard
    from functools import wraps
    import subprocess

    pag.FAILSAFE = False

    # словарь для итерации по грузам и сложения из нескольких групп груза одной
    gr_gr_dict = {
        'ИТОГО.': {'ВСЕГО ПОГРУЖЕНО И НАЛИТО': 0},
        'УГОЛЬ': {'КАМЕННЫЙ УГОЛЬ': 21},
        'КОКС': {'КОКС': 22},
        'НЕФТЬ': {'НЕФТЬ И НЕФТЕПРОДУКТЫ': 23},
        'РУДЫ': {'РУДА ЖЕЛЕЗНАЯ И МАРГАНЦЕВАЯ': 27,
                 'РУДА ЦВ. И СЕРНОЕ СЫРЬЕ': 28},
        'ЧЕРНЫЕ МЕТАЛЛЫ': {'ЧЕРНЫЕ МЕТАЛЛЫ': 29},
        'ЛЕСНЫЕ ГРУЗЫ': {'ЛЕСНЫЕ ГРУЗЫ': 44},
        'МИНЕРАЛЬНО-СТРОИТЕЛЬНЫЕ ГРУЗЫ': {'СТРОИТЕЛЬНЫЕ ГРУЗЫ': 39,
                                          'ПРОМ.СЫРЬЕ И ФОРМ. МАТ-ЛЫ': 40,
                                          'ГРАНУЛИРОВАННЫЕ ШЛАКИ': 41,
                                          'ОГНЕУПОРЫ': 42,
                                          'ЦЕМЕНТ': 43},
        'УДОБРЕНИЯ': {'ХИМИЧЕСКИЕ И МИН. УДОБРЕНИЯ': 37},
        'ХЛЕБНЫЕ ГРУЗЫ': {'ЗЕРНО': 54,
                          'ПРОДУКТЫ ПЕРЕМОЛА': 55},
        'ОСТАЛЬНЫЕ ГРУЗЫ': {}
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
        'Российские ж.д.': 'РЖД',
        'Белорусская ж.д.': 'БЕЛ',
        'Украинские ж.д.': 'УКР',
        'ГП Ж.д. Молдовы': 'МЛД',
        'АОСН Литовские ж.д.': 'ЛИТ',
        'ГАО Латвийская ж.д.': 'ЛАТ',
        'ГП Эстонская ж.д.': 'ЭСТ',
        'Ж.д. Республики Каза': 'КЗХ',
        'Грузинская ж.д.': 'ГРЗ',
        'ГАО "Узбекские ж.д."': 'УЗБ',
        'Азербайджанская Гос.': 'АЗБ',
        'Армянская ж.д.': 'АРМ',
        'Кыргызская ж.д.': 'КРГ',
        'Таджикская ж.д.': 'ТДЖ',
        'Гос. ж.д. Туркменист': 'ТРК',
        'АО "НК "Казакстан Те': 'КЗХ',
        'АО "Грузинская ж.д."': 'ГРЗ',
        'АО "Узбекские ж.д."': 'УЗБ',
        'ЗАО "Азербайджанские': 'АЗБ',
        'ГП "НК "Кыргызская ж': 'КРГ',
        'ГУП "Таджикская ж.д.': 'ТДЖ',
        'Адм станц назн СНГ': 'Адм станц назн СНГ',
        'Дор назначения': 'Дор назначения',
        '#': 'РЖД',
        np.nan: 'Дороги погрузки'
        }

    def reindex_df(df, all_columns=None, all_index=None):
        if all_columns is None and all_index is None:
            rus_columns = ['ОКТ', 'КЛГ', 'МСК', 'ГОР', 'СЕВ', 'СКВ', 'ЮВС', 'ПРВ', 'КБШ', 'СВР', 'ЮУР', 'ЗСБ', 'КРС', 'ВСБ', 'ЗАБ', 'ДВС', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН']
            sng_columns = ['БЕЛ', 'УКР', 'МЛД', 'АЗБ', 'АРМ', 'ГРЗ', 'КЗХ', 'УЗБ', 'ТРК', 'КРГ', 'ТДЖ', 'ЭСТ', 'ЛАТ', 'ЛИТ']
            all_columns = rus_columns + sng_columns
            all_index = rus_columns
        df_reindexed = df.reindex(index=all_index, columns=all_columns, fill_value=0)
        return df_reindexed

    def reindex_asspp(df):
        rus_columns = ['ОКТ', 'КЛГ', 'МСК', 'ГОР', 'СЕВ', 'СКВ', 'ЮВС', 'ПРВ', 'КБШ', 'СВР', 'ЮУР', 'ЗСБ', 'КРС', 'ВСБ', 'ЗАБ', 'ДВС', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН']
        sng_columns = ['БЕЛ', 'УКР', 'МЛД', 'АЗБ', 'АРМ', 'ГРЗ', 'КЗХ', 'УЗБ', 'ТРК', 'КРГ', 'ТДЖ', 'ЭСТ', 'ЛАТ', 'ЛИТ']
        all_columns = rus_columns + sng_columns
        all_index = all_columns
        df_reindexed = df.reindex(index=all_index, columns=all_columns, fill_value=0)
        return df_reindexed

    def check_and_prepare_columns_indexes_in_df(df, file_name):
        ros_sng = 'adm' if 'adm' in file_name else ''
        # Проверяем массив на наличие столбцов РУБ/ИФР и меняем ИФР на РУБ, если такое возможно
        # если есть обе
        if df.columns.__contains__('ИФР') and df.columns.__contains__('РУБ'):
            col_list_base = list(df.columns.drop_duplicates())
            col_list_base.remove('ИФР')
            df.columns = [i.replace('ИФР', 'РУБ') if i == 'ИФР' else i for i in list(df.columns)]
        # если есть ИФР
        elif df.columns.__contains__('ИФР') and not df.columns.__contains__('РУБ'):
            col_list_base = [i.replace('ИФР', 'РУБ') if i == 'ИФР' else i for i in list(df.columns.drop_duplicates())]
            df.columns = [i.replace('ИФР', 'РУБ') if i == 'ИФР' else i for i in list(df.columns)]
        # если есть РУБ
        elif not df.columns.__contains__('ИФР') and df.columns.__contains__('РУБ'):
            col_list_base = list(df.columns.drop_duplicates())
        # если нет обеих
        elif not df.columns.__contains__('ИФР') and not df.columns.__contains__('РУБ'):
            col_list_base = list(df.columns.drop_duplicates())
        if ros_sng == '':
            expected_columns_options = ['Дор погрузки', 'ОТЧЕТНЫЕ СУТКИ', 'Группа груза', 'ОКТ', 'КЛГ', 'МСК', 'ГОР', 'СЕВ', 'СКВ', 'ЮВС', 'ПРВ', 'КБШ', 'СВР', 'ЮУР', 'ЗСБ', 'КРС', 'ВСБ', 'ЗАБ', 'ДВС', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН']
        elif ros_sng == 'adm':
            expected_columns_options = ['Дор погрузки', 'ОТЧЕТНЫЕ СУТКИ', 'Группа груза', 'ОКТ', 'КЛГ', 'МСК', 'ГОР', 'СЕВ', 'СКВ', 'ЮВС', 'ПРВ', 'КБШ', 'СВР', 'ЮУР', 'ЗСБ', 'КРС', 'ВСБ', 'ЗАБ', 'ДВС', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН', 'БЕЛ', 'УКР', 'МЛД', 'АЗБ', 'АРМ', 'ГРЗ', 'КЗХ', 'УЗБ', 'ТРК', 'КРГ', 'ТДЖ', 'ЭСТ', 'ЛАТ', 'ЛИТ']
        expected_indexes_options = ['ОКТ', 'КЛГ', 'МСК', 'ГОР', 'СЕВ', 'СКВ', 'ЮВС', 'ПРВ', 'КБШ', 'СВР', 'ЮУР', 'ЗСБ', 'КРС', 'ВСБ', 'ЗАБ', 'ДВС', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН']

        temp_columns = expected_columns_options.copy()
        for col in list(set(expected_columns_options) - set(df.columns.drop_duplicates())):
            temp_columns.remove(col)

        df = df.groupby(df.columns, axis=1).sum()[col_list_base]
        df = df[temp_columns]
        df_columns = list(df.columns)
        df_indexes = list(df['Дор погрузки'].drop_duplicates())

        if df_columns == expected_columns_options:
            logging.info("Колонки полностью соответствуют ожидаемому набору")
        elif set(df_columns).issubset(set(expected_columns_options)):
            logging.info("Колонки входят в ожидаемый набор")
        else:
            raise ValueError(f"Набор колонок не соответствует ожидаемым. Получено: {df_columns}. Ожидалось одно из: {expected_columns_options}")

        if df_indexes == expected_indexes_options:
            logging.info("Индексы полностью соответствуют ожидаемому набору")
        elif set(df_indexes).issubset(set(expected_indexes_options)):
            logging.info("Индексы входят в ожидаемый набор")
        else:
            raise ValueError(f"Набор индексов не соответствует ожидаемым. Получено: {df_indexes}. Ожидалось одно из: {expected_indexes_options}")
        return df

    dropped_rows = [
        'РОС', 'РЖД', 'Не РФ', 'ВСЕГО', 'ИТОГО', 'ДР. ИНФ.', 'СЕТЬ', 'СНГ и Балтия', 'ВОСТОЧНЫЙ ПОЛИГОН', 'АЛМ', 'ЦЛН'
    ]

    def modify_full_df(file_path, file_name):
        try:
            ros_sng = 'adm' if 'adm' in file_name else ''
            # получаем адрес csv файла
            ih_full_file_path = pathlib.Path(fr"{file_path}\{file_name}")

            if ros_sng == 'adm':
                try:
                    ih_full_file = pd.read_csv(ih_full_file_path, skiprows=4, encoding='windows-1251', sep=';', header=None, low_memory=False)
                except:
                    ih_full_file = pd.read_excel(ih_full_file_path, skiprows=4, header=None)
                new_cols = []
                for country, road in zip(list(ih_full_file.iloc[0, :].fillna('NO')), list(ih_full_file.iloc[1, :].fillna('NO'))):
                    if country.startswith('Российские ж.д.') or country.startswith('#'):
                        new_cols.append(road)
                    else:
                        try:
                            new_cols.append(sng_dict[country])
                        except:
                            new_cols.append(country)
                ih_full_file.columns = new_cols
                ih_full_file = ih_full_file.drop(axis=0, index=[0, 1, 2])

            elif ros_sng == '':
                pass
                # читаем csv файл
                try:
                    ih_full_file = pd.read_csv(ih_full_file_path, skiprows=4, encoding='windows-1251', sep=';')[1:]
                except:
                    ih_full_file = pd.read_excel(ih_full_file_path, skiprows=4)[1:]

            numeric_cols_start = max([i + 1 if (j == 'Дор назначения' or j == 'Адм станц назн СНГ') else -1 for i, j in enumerate(ih_full_file.columns)])
            ih_full_file.iloc[:, numeric_cols_start:] = ih_full_file.iloc[:, numeric_cols_start:].applymap(lambda x: str(x).replace(',', '.')).astype('float64') / 1000

            ih_full_file.columns = ['Дор погрузки', 'ОТЧЕТНЫЕ СУТКИ', 'Группа груза'] + ih_full_file.columns.tolist()[numeric_cols_start:]

            ih_full_file['ОТЧЕТНЫЕ СУТКИ'] = pd.to_datetime(ih_full_file['ОТЧЕТНЫЕ СУТКИ'], format="'%d/%m/%y").apply(lambda x: x.date())
            ih_full_file['Дор погрузки'] = ih_full_file['Дор погрузки'].str.replace("'", "")
            ih_full_file['Группа груза'] = ih_full_file['Группа груза'].str.replace("'", "")
            # # меняем в названии файла csv на xlsx
            file_name = file_name.replace('.csv', '.xlsx')
            # получаем адрес уже xlsx файла
            ih_full_file_path = pathlib.Path(fr"{file_path}\{file_name}")
            # сохраняем xlsx файл
            ih_full_file = check_and_prepare_columns_indexes_in_df(ih_full_file, file_name)
            ih_full_file = ih_full_file[~ih_full_file['Группа груза'].str.contains('Т.Ч.')]
            ih_full_file.to_excel(fr"{file_path}\{file_name}", index=False)
            # читаем уже xlsx файл и далее как обычно
            ih_full_file = pd.read_excel(ih_full_file_path)
            logging.info("DF модифицирован")
            return ih_full_file, ih_full_file_path, file_name
        except Exception as e:
            logging.error("Ошибка в функции modify_full_df: %s", e)
            raise Exception("Не удалось завершить функцию modify_full_df")

    def create_sep_gruz_files(file_path, ih_full_file, ih_full_file_path, file_name, gr_gr_dict):
        try:
            sub_gr_gr_dict = {
                sub: group
                for group, subdict in gr_gr_dict.items()
                for sub in subdict.keys()
                }
            ih_full_file['Группа груза'] = ih_full_file['Группа груза'].map(sub_gr_gr_dict).fillna('ОСТАЛЬНЫЕ ГРУЗЫ')
            ih_full_file = ih_full_file.groupby(['Дор погрузки', 'ОТЧЕТНЫЕ СУТКИ', 'Группа груза'], as_index=False).sum()

            for gr_gr in ih_full_file['Группа груза'].unique():
                ih_temp_file = ih_full_file[ih_full_file['Группа груза'] == gr_gr].copy()

                for sut_snm in ['snm', 'sut']:
                    ih_temp_file_per = ih_temp_file.copy()
                    if sut_snm == 'snm':
                        filter = ((ih_temp_file_per['ОТЧЕТНЫЕ СУТКИ']) <= pd.Timestamp(yesterday_dt)) & ((ih_temp_file_per['ОТЧЕТНЫЕ СУТКИ']) >= pd.Timestamp(yesterday_dt.replace(day=1)))
                    elif sut_snm == 'sut':
                        filter = ((ih_temp_file_per['ОТЧЕТНЫЕ СУТКИ']) == pd.Timestamp(yesterday_dt))

                    ih_temp_file_path = os.path.join(str(file_path), f"{file_name.replace('gr_new', f'gr_new_{sut_snm}').replace('.xlsx', f'_{gr_gr}.xlsx')}")
                    ih_temp_file_per = ih_temp_file_per[filter].drop(columns=['ОТЧЕТНЫЕ СУТКИ', 'Группа груза']).groupby('Дор погрузки').sum()
                    ih_temp_file_per = ih_temp_file_per.reset_index()

                    shutil.copy(ih_full_file_path, ih_temp_file_path)

                    book = load_workbook(ih_temp_file_path)
                    sheet = book.active
                    sheet.delete_rows(1, sheet.max_row)
                    book.save(ih_temp_file_path)
                    ih_temp_file_per.to_excel(ih_temp_file_path, startrow=6, index=False)
        except Exception as e:
            logging.error("Ошибка в функции create_sep_gruz_files: %s", e)
            raise Exception("Не удалось завершить функцию create_sep_gruz_files")

    # декоратор retry для повторных попыток
    def retry(no_att=False, max_attempts=10, delay=2):
        if no_att:
            def decorator(func):
                @wraps(func)
                def wrapper(*args, **kwargs):
                    while True:
                        try:
                            return func(*args, **kwargs)
                        except Exception as e:
                            logging.warning("Ошибка: %s. Повторная попытка...", e)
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
                            logging.warning("Ошибка: %s. Попытка %s из %s...", e, attempts, max_attempts)
                            time.sleep(delay)
                    raise Exception(f"Ошибка: Превышено максимальное количество попыток ({max_attempts}).")
                return wrapper
            return decorator


    def fill_excel(book, sheet_name, df, gruz):
        sheet = book[sheet_name]
        sheet['B1'] = yesterday_str
        sheet['B2'] = gruz
        start_row = 6
        start_col_index = 1

        for r_idx, row in enumerate(df.itertuples(), start=start_row):
            for c_idx, value in enumerate(row[1:], start=start_col_index):
                sheet.cell(row=r_idx, column=c_idx, value=value)

    def find_filel(gruz, papka, sut_snm=''):
        for filename in os.listdir(papka):
            if gruz.lower() in filename.lower() and sut_snm in filename:
                return os.path.join(papka, filename)
        return 'Нет такого файла (поиск ИХ ГП)'

    def copy_file_asspp(src, path):
        file_path = path + 'АС СПП'
        if not os.path.exists(file_path):
            os.makedirs(file_path)
        shutil.copy(src, file_path)

    def find_asspp(gruz, papka, otch_month, copy=True):
        for filename in os.listdir(papka):  # возвращает список файлов и поддиректорий
            if gruz.lower() in filename.lower() and otch_month in filename:
                file_path = os.path.join(papka, filename)
                if copy:
                    copy_file_asspp(file_path, path)
                return file_path
        return 'Нет такого файла (поиск АС СПП)'

    def read_asspp(path, gruz, papka, yesterday_dt):
        file_plan = find_asspp(gruz, os.path.join(os.getenv('FORM_SHAH_ROOT', r"C:\form_shah"), papka), otch_month=yesterday_dt.strftime('%Y_%m'))
        as_spp = pd.read_excel(file_plan, sheet_name='Ф')
        as_spp.columns = list(as_spp[(as_spp.eq('Показатель').any(axis=1)) & ~(as_spp.eq('rng_msg').any(axis=1))].values[0])
        as_spp = as_spp[as_spp.eq('Предъявление грузов (тыс. тонн в среднем в сутки)').any(axis=1)]
        as_spp = as_spp[[x for x in as_spp.columns if pd.notna(x) and x != 'Уровень формирования']]
        as_spp[as_spp.columns[2:]] = as_spp[as_spp.columns[2:]].fillna(0).apply(pd.to_numeric)
        logging.info("План АС СПП прочитан: %s", file_plan)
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
        as_spp = as_spp.melt(id_vars=['ДОР', 'ТИП'], value_vars=as_spp.columns.tolist()[1:], var_name='dor_nazn', value_name='cnt_vag').pivot(index=['ДОР', 'dor_nazn'], columns='ТИП', values='cnt_vag').reset_index()
        as_spp = as_spp.rename(columns={'ДОР': 'dor_pogr'})
        as_spp[type_plan] = round(as_spp[type_plan], 3)
        return as_spp

    @retry()
    def ih_gp(yesterday_dt, path_ih, path_, ros_sng, file_to_use_date):
        if len(os.listdir(path_ih)) == 0:
            mb_file_ex_file_name = f'po_nom_gr_new_total{ros_sng}_{file_to_use_date.day}_{file_to_use_date.month}_{file_to_use_date.year}.csv'
            # mb_file_ex_file_name = f'po_nom_gr_new_total{ros_sng}_{file_to_use_date.day}_{file_to_use_date.month}_{file_to_use_date.year}.xlsx'
            mb_file_ex_path_main = os.path.join(path_, str(file_to_use_date.strftime('%Y.%m.%d')+''), f'ИХ ГП{ros_sng.replace("_adm","_Т_АДМ_Н")}')
            mb_file_ex_path = os.path.join(path_, str(file_to_use_date.strftime('%Y.%m.%d')+''), f'ИХ ГП{ros_sng.replace("_adm","_Т_АДМ_Н")}', mb_file_ex_file_name)
            print(f'Адрес файла для копирования: {mb_file_ex_path}')
            if pathlib.Path(mb_file_ex_path).exists():
                print(f'Файл за более позднюю дату имеется: {mb_file_ex_path}')
                shutil.copy(mb_file_ex_path, str(os.path.join(path_ih, f'po_nom_gr_new_total{ros_sng}_{yesterday_dt.day}_{yesterday_dt.month}_{yesterday_dt.year}.csv')))
                # shutil.copy(mb_file_ex_path, str(os.path.join(path_ih, f'po_nom_gr_new_total{ros_sng}_{yesterday_dt.day}_{yesterday_dt.month}_{yesterday_dt.year}.xlsx')))
                print(f'Скопировал и переименовал')
        else:
            pass

        if len(os.listdir(path_ih)) <= 2:
            mb_file_ex_date = yesterday_dt
            mb_file_ex_file_name = f'po_nom_gr_new_total{ros_sng}_{mb_file_ex_date.day}_{mb_file_ex_date.month}_{mb_file_ex_date.year}.csv'
            # mb_file_ex_file_name = f'po_nom_gr_new_total{ros_sng}_{mb_file_ex_date.day}_{mb_file_ex_date.month}_{mb_file_ex_date.year}.xlsx'
            mb_file_ex_path_main = os.path.join(path_, str(mb_file_ex_date.strftime('%Y.%m.%d')+''), f'ИХ ГП{ros_sng.replace("_adm","_Т_АДМ_Н")}')
            mb_file_ex_path = os.path.join(path_, str(mb_file_ex_date.strftime('%Y.%m.%d')+''), f'ИХ ГП{ros_sng.replace("_adm","_Т_АДМ_Н")}', mb_file_ex_file_name)
            if pathlib.Path(mb_file_ex_path).exists():
                start_ih_gp = False
                file_path_base = mb_file_ex_path_main
                file_path_new = mb_file_ex_path_main
                logging.info('Есть уже загруженный файл ИХ ГП')
            else:
                start_ih_gp = True
                file_path_base = os.getenv('IH_GP_SASUSER_DIR', r'C:\dw-cl8-un\sasuser_client')
                file_path_new = path_ih
        else:
            file_path_base = os.getenv('IH_GP_SASUSER_DIR', r'C:\dw-cl8-un\sasuser_client')
            file_path_new = path_ih
            start_ih_gp = True
        if start_ih_gp:
            logging.info('Нет уже загруженного файла ИХ ГП')

            try:
                logging.info("Запускаю ИХ ГП %s", datetime.now())
                os.startfile(os.getenv('IH_GP_LINK', r"C:\dw-cl8-un\ИХ-Грузовые перевозки.lnk"))
                logging.info("Запустил ИХ ГП %s", datetime.now())
                time.sleep(5)

                logging.info("Нажимаю ОК %s", datetime.now())
                pag.press('enter')
                logging.info("Нажал ОК %s", datetime.now())
                time.sleep(6)

                logging.info("Ввожу логин %s", datetime.now())
                pyperclip.copy('mps3598')
                time.sleep(2)
                keyboard.send('ctrl+v')
                logging.info("Ввел логин %s", datetime.now())

                pag.press('tab')
                logging.info("Ввожу пароль %s", datetime.now())
                pyperclip.copy('BoyT3JhNAe')
                keyboard.send('ctrl+v')
                logging.info("Ввел пароль %s", datetime.now())

                logging.info("Нажимаю Соединение %s", datetime.now())
                keyboard.send('shift+tab')
                # pag.hotkey('shift','tab')
                pag.press('enter')
                logging.info("Нажал Соединение %s", datetime.now())
                time.sleep(20)

                logging.info("Нажимаю Персональные отчеты %s", datetime.now())
                pag.click(pag.locateCenterOnScreen(os.path.join(os.getenv('FORM_SHAH_ROOT', r"C:\form_shah"), 'ih_gp_pyautogui', 'start_pers_otch_button.png')))
                # pag.click(pag.locateCenterOnScreen(fr"{path_}\ih_gp_pyautogui\start_pers_otch_button.png"))
                time.sleep(3)
                logging.info("Нажал Персональные отчеты %s", datetime.now())

                logging.info("Нажимаю Папку 1 %s", datetime.now())
                screenshot = os.path.join(os.getenv('FORM_SHAH_ROOT', r"C:\form_shah"), 'ih_gp_pyautogui', 'po.png')
                pag.doubleClick(pag.locateCenterOnScreen(screenshot))
                time.sleep(3)
                logging.info("Нажал Папку 1 %s", datetime.now())

                nom_gr_list = [
                    f'po_nom_gr_new_total{ros_sng}.png',
                    ]

                logging.info("Нажимаю Папку 2 %s", datetime.now())
                screenshot = os.path.join(os.getenv('FORM_SHAH_ROOT', r"C:\form_shah"), 'ih_gp_pyautogui', 'po_nom_gr_NEW.png')
                logging.info("Скриншот для Папки 2: %s", screenshot)
                pag.doubleClick(pag.moveTo(pag.locateOnScreen(screenshot)[0], pag.locateOnScreen(screenshot)[1]), interval=0.2)

                time.sleep(3)
                logging.info("Нажал Папку 2 %s", datetime.now())

                for nom_gr in nom_gr_list:
                    logging.info("Обрабатываю: %s", nom_gr)
                    time.sleep(3)
                    screenshot = os.path.join(os.getenv('FORM_SHAH_ROOT', r"C:\form_shah"), 'ih_gp_pyautogui', f"{nom_gr}")
                    logging.info("Скриншот: %s", screenshot)
                    pag.doubleClick(pag.moveTo(pag.locateOnScreen(screenshot)[0], pag.locateOnScreen(screenshot)[1]), interval=0.2)

                    time.sleep(20)
                    # выбор даты
                    pag.rightClick(pag.locateCenterOnScreen(os.path.join(os.getenv('FORM_SHAH_ROOT', r"C:\form_shah"), 'ih_gp_pyautogui', 'po_nom_gr_blanc.png')))
                    [pag.press('up') for i in range(8)]
                    time.sleep(1)
                    pag.press('enter')
                    time.sleep(3)

                    pag.click(pag.locateCenterOnScreen(os.path.join(os.getenv('FORM_SHAH_ROOT', r"C:\form_shah"), 'ih_gp_pyautogui', 'otch_choose_button.png')))
                    time.sleep(1)
                    keyboard.send('shift+tab')
                    time.sleep(1)
                    [keyboard.send('page down') for i in range(2)]
                    time.sleep(1)
                    pag.doubleClick(pag.locateCenterOnScreen(os.path.join(os.getenv('FORM_SHAH_ROOT', r"C:\form_shah"), 'ih_gp_pyautogui', 'otch_mes2.png')))
                    time.sleep(1)

                    pag.press('tab')
                    time.sleep(1)
                    [pag.press('left') for i in range(5)]
                    time.sleep(1)
                    pag.click(pag.locateCenterOnScreen(os.path.join(os.getenv('FORM_SHAH_ROOT', r"C:\form_shah"), 'ih_gp_pyautogui', 'otch_unchoose_button.png')))
                    time.sleep(1)
                    [pag.press('tab') for i in range(2)]
                    time.sleep(1)
                    pag.press('space')
                    time.sleep(1)

                    logging.info("%s %s", nom_gr, str(yesterday_dt.year) + '/' + str(yesterday_dt.month).zfill(2))
                    pyperclip.copy(str(yesterday_dt.year) + '/' + str(yesterday_dt.month).zfill(2))
                    time.sleep(3)
                    keyboard.send('ctrl+v')
                    time.sleep(3)
                    pag.press('enter')
                    time.sleep(3)
                    pag.click(pag.locateCenterOnScreen(os.path.join(os.getenv('FORM_SHAH_ROOT', r"C:\form_shah"), 'ih_gp_pyautogui', 'msg_ok.png')))


                    time.sleep(15)

                    # выгрузка отчета
                    pag.rightClick(pag.locateCenterOnScreen(os.path.join(os.getenv('FORM_SHAH_ROOT', r"C:\form_shah"), 'ih_gp_pyautogui', 'po_nom_gr_blanc.png')))
                    time.sleep(1)
                    pag.press('up')
                    time.sleep(1)
                    pag.press('up')

                    time.sleep(2)
                    pag.press('enter')
                    time.sleep(2)
                    pag.click(pag.locateCenterOnScreen(os.path.join(os.getenv('FORM_SHAH_ROOT', r"C:\form_shah"), 'ih_gp_pyautogui', 'otch_galka.png')))
                    time.sleep(2)
                    pag.click(pag.locateCenterOnScreen(os.path.join(os.getenv('FORM_SHAH_ROOT', r"C:\form_shah"), 'ih_gp_pyautogui', 'start_msg_ok.png')))
                    time.sleep(3)

                    # вставка имени файла
                    file_name = (nom_gr.split('.')[0] +
                                 '_' + str(yesterday_dt.day) +
                                 '_' + str(yesterday_dt.month) +
                                 '_' + str(yesterday_dt.year) +
                                 # '.xlsx')
                                 '.csv') #TODO: убрать слияние с диктом + протестировать, работает ли xlsx
                    pyperclip.copy(file_name)
                    time.sleep(1)
                    keyboard.send('ctrl+a')
                    time.sleep(1)
                    keyboard.send('ctrl+v')
                    time.sleep(1)
                    pag.press('enter')
                    time.sleep(10)

                    for file in os.listdir(file_path_base):
                        if file.startswith('TMPREP_') and (file.endswith('.csv') or file.endswith('.xlsx')):
                            shutil.copy(os.path.join(file_path_base, file), os.path.join(file_path_base, file_name))

                    ih_full_file, ih_full_file_path, file_name = modify_full_df(file_path_base, file_name)
                    create_sep_gruz_files(file_path_new, ih_full_file, ih_full_file_path, file_name, gr_gr_dict)

                    [pag.hotkey('ctrl', 'F4') for i in range(1)]
                [pag.hotkey('ctrl', 'F4') for i in range(1)]
                time.sleep(1)

                subprocess.run("taskkill /F /IM sas.exe", shell=True)  # Закрываем ИХ ГП

                #По умолчанию файлы сохраняются в сосисере поэтому переносим их потом в рабочую папку
                for file in os.listdir(file_path_base):
                    if file.startswith('po_nom_gr') and (file.endswith('.xls') or file.endswith('.xlsx') or file.endswith('.csv')):
                        shutil.move(os.path.join(file_path_base, file), os.path.join(file_path_new, file))
                    if file.startswith('TMPREP_') and (file.endswith('.csv') or file.endswith('.xlsx')):
                        os.remove(os.path.join(file_path_base, file))
            except Exception as e:
                subprocess.run("taskkill /F /IM sas.exe", shell=True)  # Закрываем Excel
                for file in os.listdir(file_path_base):
                    if file.startswith('po_nom_gr') and (file.endswith('.xls') or file.endswith('.xlsx') or file.endswith('.csv')):
                        os.remove(os.path.join(file_path_base, file))
                    if file.startswith('TMPREP_') and (file.endswith('.csv') or file.endswith('.xlsx')):
                        os.remove(os.path.join(file_path_base, file))
                logging.error("Ошибка в функции ih_gp: %s", e)
                raise Exception("Не удалось завершить загрузку из ИХ ГП")
        else:
            ih_full_file_path = mb_file_ex_path_main
            file_name = mb_file_ex_file_name
            ih_full_file, ih_full_file_path, file_name = modify_full_df(file_path_base, file_name)
            create_sep_gruz_files(file_path_base, ih_full_file, ih_full_file_path, file_name, gr_gr_dict)

    logging.info(f"Начинаю формирование шахматки за %s по тоннам {ros_sng}", yesterday_str)
    if excel and database:
        logging.info("Выгрузка происходит в базу и в эксель шахматки")
    elif not excel and database:
        logging.info("Выгрузка происходит напрямую в базу, эксель шахматки формироваться не будут")
    elif excel and not database:
        logging.info("Выгрузка происходит напрямую в шахматки, в базу данные направляться не будут")

    if len(os.listdir(path_ih)) == 23 or len(os.listdir(path_ih)) == 24:
        logging.info("Исходные файлы ИХ ГП уже подготовлены")
    else:
        for file in os.listdir(path_ih):
            if not (file.startswith('po_nom_gr_new_total_') and (file.endswith('.xlsx') or file.endswith('.csv'))):
                os.remove(os.path.join(path_ih, file))
        shutil.rmtree(path_t)
        os.makedirs(path_t)
        ih_gp(yesterday_dt, path_ih, path_, ros_sng, file_to_use_date)

    def ih_gp_to_shah_and_base(gr_gr_dict, dropped_rows, ros_sng):
        logging.info("Начинаю формирование шахматки за %s по тоннам", yesterday_str)

        for gruz, gruz_small_dict in gr_gr_dict.items():
            snm_sql = pd.DataFrame()
            sut_sql = pd.DataFrame()

            as_spp_gruz = read_asspp(path, gruz=gruz, papka='АС СПП', yesterday_dt=yesterday_dt)
            if excel:
                if gruz == 'ИТОГО.':
                    existing_file = os.path.join(os.getenv('FORM_SHAH_ROOT', r"C:\form_shah"), 'образцы', 'NEW шаблон шахматка тонны итого.xlsx')
                else:
                    existing_file = os.path.join(os.getenv('FORM_SHAH_ROOT', r"C:\form_shah"), 'образцы', 'NEW шаблон шахматка тонны грузы.xlsx')
                rs_in_filename = ros_sng.replace('_adm', ' с адм.н')
                new_file = os.path.join(path_t, f'{gruz} ТОННЫ Шахматка {yesterday_str} по тоннам{rs_in_filename}.xlsx')
                shutil.copy(existing_file, new_file)
                book = load_workbook(new_file)
                sheet_name = f'План АС СПП'
                sheet = book[sheet_name]
                start_row = 2
                start_col_index = 1
                for r_idx, row in enumerate(as_spp_gruz.itertuples(), start=start_row):
                    for c_idx, value in enumerate(row[1:], start=start_col_index):
                        sheet.cell(row=r_idx, column=c_idx, value=value)

            as_spp_gruz_melt = melt_as_spp(as_spp_gruz, type_plan='plan')

            as_spp_ish = read_asspp(path, gruz='4.0_ИТОГО.', papka='АС СПП ИСХОДНЫЙ', yesterday_dt=yesterday_dt)
            as_spp_ish_melt = melt_as_spp(as_spp_ish, type_plan='plan_ish')
            try:
                for sut_snm in ['sut', 'snm']:
                    ih_temp_file_path = find_filel(gruz, path_ih, sut_snm=sut_snm)
                    logging.info("Найден файл для %s: %s", sut_snm, ih_temp_file_path)
                    if sut_snm == 'sut':
                        ih_temp_file = pd.read_excel(ih_temp_file_path, skiprows=6)
                    elif sut_snm == 'snm':
                        ih_temp_file = pd.read_excel(ih_temp_file_path, skiprows=6)
                        days = yesterday_dt.day
                        ih_temp_file[ih_temp_file.columns[1:]] = ih_temp_file[ih_temp_file.columns[1:]].applymap(lambda x: float(x)/float(days))

                    ih_temp_file_reindexed = reindex_df(ih_temp_file.set_index('Дор погрузки'))

                    ih_temp_file_reindexed = round(ih_temp_file_reindexed, 3)
                    ih_temp_file_reindexed_res = ih_temp_file_reindexed.reset_index()

                    if sut_snm == 'snm':
                        if excel:
                            fill_excel(book, 'стр1', ih_temp_file_reindexed_res, gruz)
                        snm_sql = ih_temp_file_reindexed_res.melt(id_vars=['Дор погрузки'],
                                                              value_vars=ih_temp_file_reindexed_res.columns.tolist()[1:],
                                                              var_name='dor_nazn',
                                                              value_name='snm')
                    elif sut_snm == 'sut':
                        if excel:
                            fill_excel(book, 'стр2', ih_temp_file_reindexed_res, gruz)
                        sut_sql = ih_temp_file_reindexed_res.melt(id_vars=['Дор погрузки'],
                                                              value_vars=ih_temp_file_reindexed_res.columns.tolist()[1:],
                                                              var_name='dor_nazn',
                                                              value_name='sut')
                    if excel:
                        book.save(new_file)

                try:
                    tonn_sql = snm_sql.merge(sut_sql, on=['Дор погрузки', 'dor_nazn']).rename(columns={'Дор погрузки': 'dor_pogr'})
                    tonn_sql = tonn_sql.merge(as_spp_gruz_melt, how='left', on=['dor_pogr', 'dor_nazn'])
                    tonn_sql[['gruz', 'date']] = gruz, yesterday_dt
                    if gruz == 'ИТОГО.':
                        tonn_sql = tonn_sql.merge(as_spp_ish_melt, how='left', on=['dor_pogr', 'dor_nazn'])
                    else:
                        tonn_sql['plan_ish'] = np.nan
                    tonn_sql = tonn_sql[~((tonn_sql['dor_nazn'].isin(dropped_rows)) | (tonn_sql['dor_pogr'].isin(dropped_rows)))]
                    if database:
                        tonn_sql.to_sql(f'temp_ih_gp{ros_sng}', con=engine, if_exists='append', index=False)

                        # dropped_rows = ['СЕТЬ','СНГ и Балтия','ВОСТОЧНЫЙ ПОЛИГОН','ВСЕГО по инфраструктуре ОАО "РЖД" и АО"АК"ЖДЯ"']
                        as_spp_gruz_melt_gr = as_spp_gruz_melt.merge(tonn_sql[['dor_pogr', 'dor_nazn']], on=['dor_pogr', 'dor_nazn'], how='left', indicator=True).query('_merge == "left_only"').drop(columns='_merge')
                        as_spp_gruz_melt_gr = as_spp_gruz_melt_gr[~((as_spp_gruz_melt_gr['dor_pogr'].isin(dropped_rows)) | (as_spp_gruz_melt_gr['dor_nazn'].isin(dropped_rows)))]
                        as_spp_gruz_melt_gr = as_spp_gruz_melt_gr.assign(snm=np.nan,sut=np.nan,
                                                                        # plan_ish = ,
                                                                        gruz=gruz, date=yesterday_dt)[['dor_pogr', 'dor_nazn', 'snm', 'sut', 'plan', 'gruz', 'date']]
                        as_spp_gruz_melt_gr = as_spp_gruz_melt_gr.merge(as_spp_ish_melt, how='left', on=['dor_pogr', 'dor_nazn'])

                        as_spp_gruz_melt_gr.to_sql(f'temp_ih_gp{ros_sng}', con=engine, if_exists='append', index=False)

                        logging.info(f"Данные по тоннам занесены в temp_ih_gp{ros_sng}")
                except Exception as e:
                    logging.error("Не получилось сформировать df для загрузки в базу: %s", e)

            except Exception as e:
                logging.error("Не получилось сформировать big_ih: %s", e)
                pass
            if excel:
                book.save(new_file)

    ih_gp_to_shah_and_base(gr_gr_dict, dropped_rows, ros_sng)

    # скл запрос который после дописывания шахматок в базу обновляет страницу
    sql_query_ih_gp_itogo = f'''
        TRUNCATE ih_gp_itogo{ros_sng};
        insert into ih_gp_itogo{ros_sng} (dor_pogr, dor_nazn, plan, snm, sutki, date, vid_per, plan_ish)
        with foo as (Select distinct dor_pogr,dor_nazn,plan,snm,sut,gruz,date,plan_ish from temp_ih_gp{ros_sng})
            --Select distinct foo.dor_pogr, foo.dor_nazn,  max(plan) over (partition by dor_pogr, dor_nazn, gruz, date_trunc('Month', foo.date)) plan, foo.snm,
            Select distinct foo.dor_pogr, foo.dor_nazn, max(plan) over (partition by dor_pogr, dor_nazn, gruz, date_trunc('Month', foo.date) order by foo.date desc) plan, foo.snm,
                foo.sut as sutki, foo.date,
                (case when foo.dor_nazn in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') and
                        foo.dor_pogr in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') then 'Внутр.перевозки'
                    when foo.dor_nazn in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') and
                        foo.dor_pogr not in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') then 'Импорт'
                    when foo.dor_nazn not in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') and
                        foo.dor_pogr in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') then 'Экспорт'
                    when foo.dor_nazn not in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') and
                        foo.dor_pogr not in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') then 'Транзит' end) vid_per,
                --max(plan_ish) over (partition by dor_pogr, dor_nazn, gruz, date_trunc('Month', foo.date)) plan_ish
                max(plan_ish) over (partition by dor_pogr, dor_nazn, gruz, date_trunc('Month', foo.date) order by foo.date desc) plan_ish
        from foo
        WHERE gruz = 'ИТОГО.';
             '''

    sql_query_ih_gp_gruz = f'''
        TRUNCATE ih_gp_gruz{ros_sng};
        insert into ih_gp_gruz{ros_sng} (dor_pogr, dor_nazn, plan, snm, sutki, date, gruz, vid_per, plan_ish)
        with foo as (Select distinct dor_pogr,dor_nazn,plan,snm,sut,gruz,date,plan_ish from temp_ih_gp{ros_sng})
            --Select distinct foo.dor_pogr, foo.dor_nazn,  max(plan) over (partition by dor_pogr, dor_nazn, gruz, date_trunc('Month', foo.date)) plan, foo.snm,
            Select distinct foo.dor_pogr, foo.dor_nazn, max(plan) over (partition by dor_pogr, dor_nazn, gruz, date_trunc('Month', foo.date) order by foo.date desc) plan, foo.snm,
            foo.sut as sutki, foo.date, foo.gruz,
            (case when foo.dor_nazn in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') and
                    foo.dor_pogr in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') then 'Внутр.перевозки'
                when foo.dor_nazn in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') and
                    foo.dor_pogr not in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') then 'Импорт'
                when foo.dor_nazn not in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') and
                    foo.dor_pogr in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') then 'Экспорт'
                when foo.dor_nazn not in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') and
                    foo.dor_pogr not in ('ДВС','ЗСБ','ГОР','ЗАБ','КБШ','КЛГ','КРС','МСК','ОКТ','ПРВ','СВР','СЕВ','СКВ','ЮВС','ЮУР','ВСБ', 'ЖДЯ', 'РУБ', 'КРМ', 'ЖДН') then 'Транзит' end) vid_per,
            --max(plan_ish) over (partition by dor_pogr, dor_nazn, gruz, date_trunc('Month', foo.date)) plan_ish
            max(plan_ish) over (partition by dor_pogr, dor_nazn, gruz, date_trunc('Month', foo.date) order by foo.date desc) plan_ish
        from foo
        WHERE gruz != 'ИТОГО.'
             '''

    mv_scripts = f'''
        REFRESH MATERIALIZED VIEW ih_skpp{ros_sng};
        REFRESH MATERIALIZED VIEW ih_skpp_gruz{ros_sng};
    '''

    # drop_duplicates queries
    sql_query_ih_distinct = f'''
        WITH cte AS (SELECT CTID,
                            row_number() OVER (PARTITION BY dor_pogr,dor_nazn,snm,sut,plan,gruz,date,plan_ish ORDER BY date) AS row_num FROM temp_ih_gp{ros_sng})
        DELETE FROM temp_ih_gp{ros_sng} where CTID in (Select CTID FROM cte where row_num >1)
        -- SELECT COUNT(*) FROM temp_ih_gp{ros_sng} where CTID in (Select CTID FROM cte where row_num >1);
        '''

    # выполнение скриптов
    try:
        # Подключение к базе данных
        connection = psycopg2.connect(**db_config)
        cursor = connection.cursor()

        # Выполнение запросов
        logging.info("Приступаю к исполнению скрипта 1")
        cursor.execute(sql_query_ih_distinct)
        logging.info("Приступаю к исполнению скрипта 2")
        cursor.execute(sql_query_ih_gp_itogo)
        logging.info("Приступаю к исполнению скрипта 3")
        cursor.execute(sql_query_ih_gp_gruz)
        logging.info("Приступаю к исполнению скрипта 4")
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

    logging.info("Шахматки по тоннам сформированы")

if __name__ == "__main__":
    from datetime import datetime, date, timedelta
    import os
    from sqlalchemy import create_engine
    import pandas as pd
    import subprocess
    import time

    logging.info("Создаю подсоединение к базе")
    db_config = {
        'user': os.getenv('DB_USER',''),  # имя пользователя
        'password': os.getenv('DB_PASSWORD',''),  # пароль
        'host': os.getenv('DB_HOST','localhost'),  # адрес сервера
        'port': os.getenv('DB_PORT','48911'),  # порт подключения
        'dbname': os.getenv('DB_NAME','cd'),  # название базы данных
        }
    connection_string = 'postgresql+psycopg2://{}:{}@{}:{}/{}'.format(db_config['user'], db_config['password'],
                                                                      db_config['host'],
                                                                      db_config['port'], db_config['dbname'])
    conn_bat_file_path = os.getenv('DB_CONNECT_BAT','')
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
    def is_last_day_of_month(date):
        date = pd.to_datetime(date)
        next_day = date + timedelta(days=1)
        return next_day.month != date.month
    for i in range(1, 2): 
        yesterday_dt = date.today() - timedelta(days=i) #закомментить
        yesterday_str = yesterday_dt.strftime('%Y.%m.%d')
        if i == 1 or is_last_day_of_month(yesterday_dt) == True:
            file_to_use_date = yesterday_dt
        else:
            file_to_use_date = date.today() - timedelta(days=1)
        print(f'Дата для проверки имеющегося файла: {file_to_use_date}')
        for ros_sng in ['','_adm']:
            # адреса
            path_ = r"C:\form_shah"
            path = path_ + '\\' + yesterday_str + '' + '\\'
            path_t = path + 'ТОННЫ' + ros_sng
            path_t = path_t.replace('_adm','_Т_АДМ_Н')
            path_ih = path + 'ИХ ГП' + ros_sng
            path_ih = path_ih.replace('_adm','_Т_АДМ_Н')

            server_month_path = fr"Z:\4_SMA\19.ML\8. Шахматки\form_shah\daily_shah\{yesterday_str[:7]}"
            
            server_date_path = os.path.join(server_month_path, yesterday_str, '')

            if not os.path.exists(server_month_path):
                logging.info("Создаю на сервере новую папку для шахматок %s", yesterday_str[:7])
                os.makedirs(server_month_path)

            # проверяем наличие файлов на сервере
            ceu_cuu_folder_ex = os.path.exists(server_date_path)
            len_t_folder = len(os.listdir(os.path.join(server_date_path, f'ТОННЫ{ros_sng}'))) if os.path.exists(os.path.join(server_date_path, f'ТОННЫ{ros_sng}')) else 0
            len_ih_folder = len(os.listdir(os.path.join(server_date_path, f'ИХ ГП{ros_sng}'))) if os.path.exists(os.path.join(server_date_path, f'ИХ ГП{ros_sng}')) else 0

            if ceu_cuu_folder_ex and len_t_folder > 0 and len_ih_folder > 0: # False - не надо грузить, True - надо
                excel = False
            else:
                excel = True

            try:
                temp_ih_itogo_max_date = ((pd.read_sql(
                    f"SELECT distinct date FROM temp_ih_gp{ros_sng} WHERE gruz = 'ИТОГО.' ORDER BY date DESC LIMIT 100",
                    con=engine)[i - 1:]).max().iloc[0]).date()
                temp_ih_gruz_max_date = ((pd.read_sql(
                    f"SELECT distinct date FROM temp_ih_gp{ros_sng} WHERE gruz != 'ИТОГО.' ORDER BY date DESC LIMIT 100",
                    con=engine)[i - 1:]).max().iloc[0]).date()
                ih_itogo_max_date = ((
                pd.read_sql(f"SELECT distinct date FROM ih_gp_itogo{ros_sng} ORDER BY date DESC LIMIT 100", con=engine)[
                i - 1:]).max().iloc[0]).date()
                ih_gruz_max_date = ((
                pd.read_sql(f"SELECT distinct date FROM ih_gp_gruz{ros_sng} ORDER BY date DESC LIMIT 100", con=engine)[
                i - 1:]).max().iloc[0]).date()

                if (temp_ih_itogo_max_date == yesterday_dt and ih_itogo_max_date == yesterday_dt and
                        temp_ih_gruz_max_date == yesterday_dt and ih_gruz_max_date == yesterday_dt  # and
                ):  # False - не надо грузить, True - надо
                    database = False
                else:
                    database = True
            except Exception as e:
                logging.error("Ошибка при проверке дат в базе: %s", e)
                database = False


            if database == False and excel == False:
                logging.info("Шахматки уже сформированы!")
            else:
                if excel:
                    if not os.path.exists(path):
                        logging.info("Создаю локально новую папку для шахматок: %s", path)
                        os.makedirs(path)
                    if not os.path.exists(path_ih):
                        os.makedirs(path_ih)
                    if not os.path.exists(path_t):
                        os.makedirs(path_t)
                final_func(yesterday_dt, yesterday_str, path_, path, path_t, path_ih, server_date_path, excel, database, engine, ros_sng, file_to_use_date)
            logging.info(f"Завершил тип отчета: {ros_sng}!")
            logging.info("------------------------------------------------")
        logging.info("Завершил исполнение скрипта!")
        logging.info("------------------------------------------------------------------------------------------------")
