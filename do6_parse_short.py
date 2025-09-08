"""
Парсер данных с коротким интервалом обработки.

Назначение:
    Парсинг данных с использованием Selenium Chrome с коротким интервалом ожидания.
    Оптимизирован для быстрой обработки небольших объёмов данных.

Переменные окружения:
    DB_USER, DB_PASSWORD, DB_HOST, DB_PORT, DB_NAME - параметры PostgreSQL
    CHROMEDRIVER_PATH - путь к chromedriver

Использование:
    python do_parcing_6_short.py
"""

print('---------------------------------------------------------------------------------------------------------------')

from datetime import datetime, timedelta
print('Импортирую библиотеки '+str(datetime.now()))

# Импорты
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import Select
from selenium.webdriver.chrome.options import Options
# from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.chrome.service import Service as ChromeService
from datetime import datetime, timedelta
import time
import pandas as pd
import numpy as np
from sqlalchemy import create_engine
from datetime import datetime
import multiprocess as mp
import os
from io import StringIO

print('Импортировал библиотеки '+str(datetime.now()))

# Подготовка

print('Создаю подключение к базе, объявляю функции '+str(datetime.now()))

# Создание подключения по протоколу sqlalqchemy
db_config = {
    'user': os.getenv('DB_USER',''),  # имя пользователя
    'pwd': os.getenv('DB_PASSWORD',''),  # пароль
    'host': os.getenv('DB_HOST','localhost'),  # адрес сервера
    'port': os.getenv('DB_PORT','5432'),  # порт подключения
    'db': os.getenv('DB_NAME','cd'),  # название базы данных
}
DO_BASE_URL = os.getenv('DO_BASE_URL', '')
connection_string = 'postgresql+psycopg2://{}:{}@{}:{}/{}'.format(db_config['user'], db_config['pwd'],
                                                                  db_config['host'],
                                                                  db_config['port'], db_config['db'])

def date_check(table_name):
    while True:
        try:
            engine.connect()
            print('Соединение с базой данных установлено')
            max_date = pd.read_sql(f"Select max(date::date)::date From {table_name}", engine).iloc[0, 0]
            max_date = str(max_date)
            break
        except Exception as e:
            print(f'Ошибка соединения с базой данных: {e}')
            time.sleep(5)  # Задержка перед повторной попыткой подключения
    return max_date
print('Задал функцию проверки дат '+str(datetime.now()))

engine = create_engine(connection_string)
while True:
    try:
        engine.connect()
        print('Соединение с базой данных установлено')
        slovar = pd.read_sql(f"""
        SELECT table_name, column_name, ordinal_position
        FROM information_schema.columns
        WHERE table_schema = 'public'
        ORDER BY table_name, ordinal_position
        """, engine)
        break
    except Exception as e:
        print(f'Ошибка соединения с базой данных: {e}')
        time.sleep(5)  # Задержка перед повторной попыткой подключения
print('Получил slovar '+str(datetime.now()))


print('Приступаю к загрузке ДО-6ВЦ '+str(datetime.now()))
## ДО-6ВЦ

# задаем период загрузки
start_date = date_check('do_6vc_main_os')
end_date = str(datetime.now().date())
# end_date = str(datetime.now().date() + timedelta(1))
start = datetime.strptime(start_date, '%Y-%m-%d')+timedelta(1)
end = datetime.strptime(end_date, '%Y-%m-%d')
# end = datetime.strptime(end_date, '%Y-%m-%d')-timedelta(1)
print('Задал даты загрузки '+str(datetime.now()))

def doc_type():
    doc_dropdown = driver.find_element(By.NAME, 'outtype')
    select_doc = Select(doc_dropdown)
    # select_doc.select_by_value('1') # excel
    select_doc.select_by_value('0') # html

def p_t_name_func(i):
    # задаем тип периода
    period_dropdown = driver.find_element(By.NAME, 'period')
    select_period = Select(period_dropdown)
    select_period.select_by_value(i)  # отчетные сутки

# Открываем браузер и переходим на страницу
cService = webdriver.ChromeService(executable_path=f'c:\\do\\chromedriver124.exe')
options = Options()
options.add_argument('--headless')
options.add_argument('--no-sandbox')
options.add_argument('--disable-gpu')
options.add_argument('--disable-extensions')
options.add_argument('--disable-feature=smooth-scrolling')
options.add_argument('--hide-scrollbars')
driver = webdriver.Chrome(service=cService, options=options)

print('Задал driver '+str(datetime.now()))


print(f'Приступаю к do_6vc_main: {datetime.now()}')
table_name = 'do_6vc_main'

while True:
    try:
        driver.get(f"{DO_BASE_URL}/DO6VC/index.jsp?home=http%3a%2f%2f{DO_BASE_URL}%2findex.jsp&userLogin=")
        break
    except:
        print('Драйвер.гет не сработал, ждем')
        time.sleep(100)
        continue
while not driver.title.startswith('ДО-6'):
    print('driver.title != ДО-6')
    time.sleep(100)
    driver.get(f"{DO_BASE_URL}/DO6VC/index.jsp?home=http%3a%2f%2f{DO_BASE_URL}%2findex.jsp&userLogin=")

driver.switch_to.frame(driver.find_element(By.NAME, 'menu'))
driver.find_element(By.XPATH, '/html/body/ul/li[1]/a').click()
driver.find_element(By.XPATH, '/html/body/ul/li[1]/ul/li[1]/a').click()
driver.switch_to.default_content()
driver.switch_to.frame(driver.find_element(By.NAME, 'top'))

print('Получил driver по URL '+str(datetime.now()))

road_values = ['01', '10', '17', '24', '28', '51', '58', '61', '63', '76', '80', '83', '88', '92', '94', '96']

for p_t,p_t_name in zip(['1'],['os']):
    for road in road_values:
        counter=1
        current_date = start

        road_dropdown = driver.find_element(By.NAME, 'road')
        select_road = Select(road_dropdown)
        select_road.select_by_value(road)

        p_t_name_func(p_t)
        while current_date <= end:
            formatted_date = f"{str(current_date.year)},{str(current_date.month).zfill(1)},{str(current_date.day).zfill(1)}"
            print(f"Отчет_ДО_6ВЦ_/{counter}/{formatted_date}/{p_t_name}/{road}")

            driver.find_element(By.NAME, 'popcal').click()

            time.sleep(1)

            all_windows = driver.window_handles
            driver.switch_to.window(all_windows[-1])

            js_code = f"window.opener.CP_tmpReturnFunction({formatted_date});window.opener.CP_hideCalendar('0');"
            driver.execute_script(js_code)

            driver.switch_to.window(all_windows[0])

            driver.switch_to.frame(driver.find_element(By.NAME, 'top'))

            time.sleep(1)

            driver.find_element(By.XPATH, '/html/body/form/table/tbody/tr[2]/td[13]/input').click()

            time.sleep(1)

            driver.switch_to.default_content()
            driver.switch_to.frame(driver.find_element(By.NAME, 'content'))

            try:
                table_element = driver.find_element(By.XPATH, '/html/body/table/tbody/tr/td/div/table[2]')
                table_html = table_element.get_attribute("outerHTML")

                table_html = StringIO(table_html)

                df = pd.read_html(table_html, thousands='', decimal=',')[0]
                df.columns = [i[-1] for i in df.columns.values]
                df = df.assign(road_code = lambda x: int(road),
                               date = lambda x: current_date)
                df = df[df['1']!="Всего"]

                df.columns = slovar[slovar['table_name']==(table_name+'_'+p_t_name)]['column_name']

                while True:
                    try:
                        engine.connect()
                        print('Соединение с базой данных установлено')
                        df.to_sql(table_name+'_'+p_t_name, engine, if_exists='append', index=False)
                        break
                    except Exception as e:
                        print(f'Ошибка соединения с базой данных: {e}')
                        time.sleep(5)  # Задержка перед повторной попыткой подключения

            except:
                pass

            while True:
                try:
                    engine.connect()
                    print('Соединение с базой данных установлено')
                    pd.DataFrame(zip([table_name],[p_t_name],[counter],[formatted_date],[datetime.now()]
                                     ), columns=['table', 'p_t_name','counter','date','current_time']).to_sql('logs_do_6vc', engine, if_exists='append', index=False)
                    break
                except Exception as e:
                    print(f'Ошибка соединения с базой данных: {e}')
                    time.sleep(5)  # Задержка перед повторной попыткой подключения


            current_date += timedelta(days=1)
            counter+=1

            driver.switch_to.default_content()
            driver.switch_to.frame(driver.find_element(By.NAME, 'top'))

driver.quit()

print(f'Приступаю к temp_do_6vc_main: {datetime.now()}')

cService = webdriver.ChromeService(executable_path=f'c:\\do\\chromedriver124.exe')
options = Options()
options.add_argument('--headless')
options.add_argument('--no-sandbox')
options.add_argument('--disable-gpu')
options.add_argument('--disable-extensions')
options.add_argument('--disable-feature=smooth-scrolling')
options.add_argument('--hide-scrollbars')
driver = webdriver.Chrome(service=cService, options=options)

print('Задал driver '+str(datetime.now()))

table_name = 'temp_do_6vc_main'

# задаем период загрузки
start_date = date_check('logs_temp_do_6vc')
end_date = str(datetime.now().date())
# end_date = str(datetime.now().date() + timedelta(1))
start = datetime.strptime(start_date, '%Y-%m-%d')+timedelta(1)
end = datetime.strptime(end_date, '%Y-%m-%d')
# end = datetime.strptime(end_date, '%Y-%m-%d')-timedelta(1)
print('Задал даты загрузки '+str(datetime.now()))

while True:
    try:
        driver.get(f"{DO_BASE_URL}/DO6VC/index.jsp?home=http%3a%2f%2f{DO_BASE_URL}%2findex.jsp&userLogin=")
        break
    except:
        print('Драйвер.гет не сработал, ждем')
        time.sleep(100)
        continue
while not driver.title.startswith('ДО-6'):
    print('driver.title != ДО-6')
    time.sleep(100)
    driver.get(f"{DO_BASE_URL}/DO6VC/index.jsp?home=http%3a%2f%2f{DO_BASE_URL}%2findex.jsp&userLogin=")

driver.switch_to.frame(driver.find_element(By.NAME, 'menu'))
driver.find_element(By.XPATH, '/html/body/ul/li[1]/a').click()
driver.find_element(By.XPATH, '/html/body/ul/li[1]/ul/li[1]/a').click()
driver.switch_to.default_content()
driver.switch_to.frame(driver.find_element(By.NAME, 'top'))

print('Получил driver по URL '+str(datetime.now()))

p_t = '1'
p_t_name = 'os'

current_date = start
while current_date <= end:
    formatted_date = f"{str(current_date.year)},{str(current_date.month).zfill(1)},{str(current_date.day).zfill(1)}"

    for road, stans in zip(['24','51','58','61','63','83','94','96'],[['269601','269506'],['511404','511508'],['592100','592204','592308'],['625501','625408','621002','625605','625431','612003','612107'],['648202','648700'],['840005','841116'],['950101','950008'],['911408','911605','911501']]):
        stan_list = stans
        driver.switch_to.default_content()
        driver.switch_to.frame(driver.find_element(By.NAME, 'top'))

        road_dropdown = driver.find_element(By.NAME, 'road')
        select_road = Select(road_dropdown)
        select_road.select_by_value(road)

        # выбор даты
        driver.find_element(By.NAME, 'popcal').click()
        all_windows = driver.window_handles
        driver.switch_to.window(all_windows[-1])
        js_code = f"window.opener.CP_tmpReturnFunction({formatted_date});window.opener.CP_hideCalendar('0');"
        driver.execute_script(js_code)
        driver.switch_to.window(all_windows[0])
        driver.switch_to.default_content()
        driver.switch_to.frame(driver.find_element(By.NAME, 'top'))

        counter = 1
        for stan in stan_list:
            print(f"Отчет_ДО_6ВЦ_/{counter}/{formatted_date}/{p_t_name}/{road}/{stan}")

            stan_dropdown = driver.find_element(By.NAME, 'kodStanList')
            select_stan = Select(stan_dropdown)
            select_stan.select_by_value(stan)

            driver.find_element(By.XPATH, '/html/body/form/table/tbody/tr[2]/td[13]/input').click()

            driver.switch_to.default_content()
            driver.switch_to.frame(driver.find_element(By.NAME, 'content'))

            try:
                table_element = driver.find_element(By.XPATH, '/html/body/table/tbody/tr/td/div/table[2]')
                table_html = table_element.get_attribute("outerHTML")

                table_html = StringIO(table_html)

                df = pd.read_html(table_html, thousands='', decimal=',')[0]
                df.columns = [i[-1] for i in df.columns.values]
                df = df.assign(road_code = lambda x: int(road),
                               date = lambda x: current_date)
                df = df[df['1']!="Всего"]

                df.columns = slovar[slovar['table_name']==(table_name+'_'+p_t_name)]['column_name']

                while True:
                    try:
                        engine.connect()
                        print('Соединение с базой данных установлено')
                        df.to_sql(table_name+'_'+p_t_name, engine, if_exists='append', index=False)
                        break
                    except Exception as e:
                        print(f'Ошибка соединения с базой данных: {e}')
                        time.sleep(5)  # Задержка перед повторной попыткой подключения

                table_ex=True
            except:
                table_ex=False
                pass

            while True:
                try:
                    engine.connect()
                    print('Соединение с базой данных установлено')
                    pd.DataFrame(zip([table_name],[p_t_name],[counter],[formatted_date],[datetime.now()],[stan],[table_ex],
                                     ), columns=['table', 'p_t_name','counter','date','current_time', 'stan', 'table_ex']).to_sql('logs_temp_do_6vc', engine, if_exists='append', index=False)
                    break
                except Exception as e:
                    print(f'Ошибка соединения с базой данных: {e}')
                    time.sleep(5)  # Задержка перед повторной попыткой подключения

            driver.switch_to.default_content()
            driver.switch_to.frame(driver.find_element(By.NAME, 'top'))
            counter += 1
    current_date += timedelta(days=1)


print('Приступаю к трансферу '+str(datetime.now()))
if pd.read_sql('SELECT COUNT(*) FROM temp_do_6vc_main_os', con=engine).values[0][0] > 0:
    try:
        print('Трансфер temp_do_6vc_main_os начался ' + str(datetime.now()))
        engine.execute('''
        INSERT INTO do_6vc_main_os (stan_name,trans_vag_bper,trans_vagh_bper,trans_prost_bper,trans_vag_per,trans_vagh_per,trans_prost_per,trans_vag_all,trans_vagh_all,trans_prost_all,trans_vag_bper_zad,trans_vagh_bper_zad,trans_prost_bper_zad,trans_vag_bper_bzad,trans_vagh_bper_bzad,trans_prost_bper_bzad,trans_vag_all_bzad,trans_vagh_all_bzad,trans_prost_all_bzad,mest_vag_all,mest_vagh_all,mest_prost_all,mest_vag_resprzd,mest_vagh_resprzd,mest_prost_resprzd,mest_vag_obs,mest_vagh_obs,mest_prost_obs,mest_vag_neobs,mest_vagh_neobs,mest_prost_neobs,mest_vag_obs_resprzd,mest_vagh_obs_resprzd,mest_prost_obs_resprzd,mest_vag_obs_respsobs,mest_vagh_obs_respsobs,mest_prost_obs_respsobs,mest_vag_obs_otst,mest_vagh_obs_otst,mest_prost_obs_otst,mest_vag_neobs_resprzd,mest_vagh_neobs_resprzd,mest_prost_neobs_resprzd,mest_vag_neobs_respsobs,mest_vagh_neobs_respsobs,mest_prost_neobs_respsobs,road_code,date)
        SELECT *
        FROM temp_do_6vc_main_os
        ON CONFLICT (stan_name, road_code, date)
        DO UPDATE SET
                      trans_vag_bper = EXCLUDED.trans_vag_bper,
                      trans_vagh_bper = EXCLUDED.trans_vagh_bper,
                      trans_prost_bper = EXCLUDED.trans_prost_bper,
                      trans_vag_per = EXCLUDED.trans_vag_per,
                      trans_vagh_per = EXCLUDED.trans_vagh_per,
                      trans_prost_per = EXCLUDED.trans_prost_per,
                      trans_vag_all = EXCLUDED.trans_vag_all,
                      trans_vagh_all = EXCLUDED.trans_vagh_all,
                      trans_prost_all = EXCLUDED.trans_prost_all,
                      trans_vag_bper_zad = EXCLUDED.trans_vag_bper_zad,
                      trans_vagh_bper_zad = EXCLUDED.trans_vagh_bper_zad,
                      trans_prost_bper_zad = EXCLUDED.trans_prost_bper_zad,
                      trans_vag_bper_bzad = EXCLUDED.trans_vag_bper_bzad,
                      trans_vagh_bper_bzad = EXCLUDED.trans_vagh_bper_bzad,
                      trans_prost_bper_bzad = EXCLUDED.trans_prost_bper_bzad,
                      trans_vag_all_bzad = EXCLUDED.trans_vag_all_bzad,
                      trans_vagh_all_bzad = EXCLUDED.trans_vagh_all_bzad,
                      trans_prost_all_bzad = EXCLUDED.trans_prost_all_bzad,
                      mest_vag_all = EXCLUDED.mest_vag_all,
                      mest_vagh_all = EXCLUDED.mest_vagh_all,
                      mest_prost_all = EXCLUDED.mest_prost_all,
                      mest_vag_resprzd = EXCLUDED.mest_vag_resprzd,
                      mest_vagh_resprzd = EXCLUDED.mest_vagh_resprzd,
                      mest_prost_resprzd = EXCLUDED.mest_prost_resprzd,
                      mest_vag_obs = EXCLUDED.mest_vag_obs,
                      mest_vagh_obs = EXCLUDED.mest_vagh_obs,
                      mest_prost_obs = EXCLUDED.mest_prost_obs,
                      mest_vag_neobs = EXCLUDED.mest_vag_neobs,
                      mest_vagh_neobs = EXCLUDED.mest_vagh_neobs,
                      mest_prost_neobs = EXCLUDED.mest_prost_neobs,
                      mest_vag_obs_resprzd = EXCLUDED.mest_vag_obs_resprzd,
                      mest_vagh_obs_resprzd = EXCLUDED.mest_vagh_obs_resprzd,
                      mest_prost_obs_resprzd = EXCLUDED.mest_prost_obs_resprzd,
                      mest_vag_obs_respsobs = EXCLUDED.mest_vag_obs_respsobs,
                      mest_vagh_obs_respsobs = EXCLUDED.mest_vagh_obs_respsobs,
                      mest_prost_obs_respsobs = EXCLUDED.mest_prost_obs_respsobs,
                      mest_vag_obs_otst = EXCLUDED.mest_vag_obs_otst,
                      mest_vagh_obs_otst = EXCLUDED.mest_vagh_obs_otst,
                      mest_prost_obs_otst = EXCLUDED.mest_prost_obs_otst,
                      mest_vag_neobs_resprzd = EXCLUDED.mest_vag_neobs_resprzd,
                      mest_vagh_neobs_resprzd = EXCLUDED.mest_vagh_neobs_resprzd,
                      mest_prost_neobs_resprzd = EXCLUDED.mest_prost_neobs_resprzd,
                      mest_vag_neobs_respsobs = EXCLUDED.mest_vag_neobs_respsobs,
                      mest_vagh_neobs_respsobs = EXCLUDED.mest_vagh_neobs_respsobs,
                      mest_prost_neobs_respsobs = EXCLUDED.mest_prost_neobs_respsobs
        ''')
        engine.execute('''
        TRUNCATE TABLE temp_do_6vc_main_os;
        ''')
        print('Трансфер temp_do_6vc_main_os завершился ' + str(datetime.now()))
    except Exception as e:
        print(f'Ошибка: {e}')
else:
    print('Таблица temp_do_6vc_main_os пустая ' + str(datetime.now()))

driver.quit()
engine.dispose()

print('Завершил всю работу '+str(datetime.now()))

print()
print('---------------------------------------------------------------------------------------------------------------')
