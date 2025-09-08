"""
Базовый парсер данных с использованием Selenium Chrome.

Назначение:
    Основной парсер для обработки данных с использованием Selenium Chrome.
    Включает базовую функциональность для авторизации и извлечения данных.

Переменные окружения:
    DB_USER, DB_PASSWORD, DB_HOST, DB_PORT, DB_NAME - параметры PostgreSQL
    CHROMEDRIVER_PATH - путь к chromedriver

Использование:
    python do_parcing.py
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
# URLы для ДО-24ВЦ берём из окружения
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


print('Создал подключение к базе, объявил функции '+str(datetime.now()))

print('Приступаю к загрузке ДО-24ВЦ '+str(datetime.now()))

# ДО-24ВЦ

## ДО-24ВЦ раздел 1

# задаем период загрузки
start_date = date_check('do_24vc_r1_os')
end_date = str(datetime.now().date())
start = datetime.strptime(start_date, '%Y-%m-%d')+timedelta(1)
end = datetime.strptime(end_date, '%Y-%m-%d')
# end = datetime.strptime(end_date, '%Y-%m-%d')-timedelta(1)
start, end

table_name = 'do_24vc_r1'

# Открываем браузер и переходим на страницу
cService = webdriver.ChromeService(executable_path=f'c:\\do\\chromedriver124.exe')
options = Options()
options.add_argument('--headless')
options.add_argument('--no-sandbox')
options.add_argument('--disable-gpu')
options.add_argument('--disable-extensions')
options.add_argument('--disable-feature=smooth-scrolling')
options.add_argument('--hide-scrollbars')
try:
    driver = webdriver.Chrome(service=cService, options=options)
except:
    try:
        driver = webdriver.Chrome(service=ChromeService(ChromeDriverManager().install()), options=options)
    except:
        driver = webdriver.Chrome(options=options)

while True:
    try:
        driver.get(f"{DO_BASE_URL}/DO24VC/index.jsp?home=http%3a%2f%2f{DO_BASE_URL}%2findex.jsp&userLogin=")
        break
    except:
        pass
while not driver.title.startswith('ДО-24'):
    time.sleep(100)
    driver.get(f"{DO_BASE_URL}/DO24VC/index.jsp?home=http%3a%2f%2f{DO_BASE_URL}%2findex.jsp&userLogin=")





# переключаемся на левый фрейм
frame_1 = driver.find_element(By.NAME, 'menu')
driver.switch_to.frame(frame_1)

# нажимаем на кнопку отчет
otch_button = driver.find_element(By.XPATH, '//*[@id="treemenu"]/li[1]/a')
otch_button.click()

# переключаемся на исходный фрейм
driver.switch_to.default_content()

# переключаемся на верхний фрейм
frame_2 = driver.find_element(By.NAME, 'top')
driver.switch_to.frame(frame_2)

# задаем тип документа
def doc_type():
    doc_dropdown = driver.find_element(By.NAME, 'docType')
    select_doc = Select(doc_dropdown)
    select_doc.select_by_value('1') # html
doc_type()

# в цикле пробегаемся по видам периода
for i,p_t_name in zip(['1','2'],['os','snm']):
    period_dropdown = driver.find_element(By.NAME, 'period')
    select_period = Select(period_dropdown)
    select_period.select_by_value(i)  # отчетные сутки
    doc_type()

    # спим
    time.sleep(1)

    # создаем считалку
    counter=1
    current_date = start

    # пока загружаемая дата меньше конца периода загрузки
    while current_date <= end:
        formatted_date = f"{str(current_date.year)},{str(current_date.month).zfill(1)},{str(current_date.day).zfill(1)}"
        # formatted_date = current_date.strftime('%Y,%m,%d')
        print(f"Отчет_ДО_24ВЦ_r1/{counter}/{formatted_date}/{p_t_name}")


        cal_button = driver.find_element(By.NAME, 'anchor1')
        cal_button.click()

        time.sleep(0.5)

        all_windows = driver.window_handles
        new_window = all_windows[-1]
        driver.switch_to.window(new_window)

        js_code = f"window.opener.CP_tmpReturnFunction({formatted_date});window.opener.CP_hideCalendar('0');"
        driver.execute_script(js_code)

        driver.switch_to.window(all_windows[0])

        driver.switch_to.frame(frame_2)

        time.sleep(0.5)

        final_button = driver.find_element(By.XPATH, '/html/body/form/table/tbody/tr[2]/td[8]/input')
        final_button.click()

        driver.switch_to.default_content()
        driver.switch_to.frame(driver.find_element(By.NAME, 'content'))

        try:
            table_element = driver.find_element(By.XPATH, '(//*[@id="scrollableTable"])[2]')
            table_html = table_element.get_attribute("outerHTML")

            table_html = StringIO(table_html)

            df = pd.read_html(table_html, thousands='', decimal=',')[0]
            df.columns = [i[-1] for i in df.columns.values]
            df = df.assign(date = lambda x: current_date)

            df.columns = slovar[slovar['table_name']==(table_name+'_'+p_t_name)]['column_name']

            while True:
                try:
                    engine.connect()
                    print('Соединение с базой данных установлено')
                    df.to_sql(table_name + '_' + p_t_name, engine, if_exists='append', index=False)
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
                                 ), columns=['table', 'p_t_name', 'counter', 'date', 'current_time']).to_sql('logs_do_24vc', engine,
                                                                                                             if_exists='append',
                                                                                                             index=False)
                break
            except Exception as e:
                print(f'Ошибка соединения с базой данных: {e}')
                time.sleep(5)  # Задержка перед повторной попыткой подключения

        driver.switch_to.default_content()
        driver.switch_to.frame(frame_2)
        current_date += timedelta(days=1)
        counter+=1


print('Приступаю к загрузке ДО-24ВЦ р2 '+str(datetime.now()))

## ДО-24ВЦ раздел 2

# задаем период загрузки
start_date = date_check('do_24vc_r2')
end_date = str(datetime.now().date())
start = datetime.strptime(start_date, '%Y-%m-%d')+timedelta(1)
end = datetime.strptime(end_date, '%Y-%m-%d')
start, end

table_name = 'do_24vc_r2'
p_t_name = 'os'
# Открываем браузер и переходим на страницу
options = Options()
options.add_argument('--headless')
options.add_argument('--no-sandbox')
options.add_argument('--disable-gpu')
options.add_argument('--disable-extensions')
options.add_argument('--disable-feature=smooth-scrolling')
options.add_argument('--hide-scrollbars')
try:
    driver = webdriver.Chrome(service=cService, options=options)
except:
    try:
        driver = webdriver.Chrome(service=ChromeService(ChromeDriverManager().install()), options=options)
    except:
        driver = webdriver.Chrome(options=options)

while True:
    try:
        driver.get(f"{DO_BASE_URL}/DO24VC/index.jsp?home=http%3a%2f%2f{DO_BASE_URL}%2findex.jsp&userLogin=")
        break
    except:
        pass
while not driver.title.startswith('ДО-24'):
    time.sleep(100)
    driver.get(f"{DO_BASE_URL}/DO24VC/index.jsp?home=http%3a%2f%2f{DO_BASE_URL}%2findex.jsp&userLogin=")

frame_1 = driver.find_element(By.NAME, 'menu')
driver.switch_to.frame(frame_1)

otch_button = driver.find_element(By.XPATH, '//*[@id="treemenu"]/li[1]/a')
otch_button.click()

otch_button = driver.find_element(By.XPATH, '//*[@id="treemenu"]/li[1]/ul/li[6]/a')
otch_button.click()

driver.switch_to.default_content()

frame_2 = driver.find_element(By.NAME, 'top')
driver.switch_to.frame(frame_2)

def doc_type():
    doc_dropdown = driver.find_element(By.NAME, 'docType')
    select_doc = Select(doc_dropdown)
    # select_doc.select_by_value('3') # excel
    select_doc.select_by_value('1') # html

doc_type()

time.sleep(1)

counter=1
current_date = start
while current_date <= end:
    formatted_date = f"{str(current_date.year)},{str(current_date.month).zfill(1)},{str(current_date.day).zfill(1)}"
    print(f"Отчет_ДО_24ВЦ_r2/{counter}/{formatted_date}")


    cal_button = driver.find_element(By.NAME, 'anchor1')
    cal_button.click()

    time.sleep(1)

    all_windows = driver.window_handles
    new_window = all_windows[-1]
    driver.switch_to.window(new_window)

    js_code = f"window.opener.CP_tmpReturnFunction({formatted_date});window.opener.CP_hideCalendar('0');"
    driver.execute_script(js_code)

    driver.switch_to.window(all_windows[0])

    driver.switch_to.frame(frame_2)

    time.sleep(1)

    final_button = driver.find_element(By.XPATH, '/html/body/form/table/tbody/tr/td[3]/input')
    final_button.click()

    driver.switch_to.default_content()
    driver.switch_to.frame(driver.find_element(By.NAME, 'content'))
    try:
        table_element = driver.find_element(By.XPATH, '(//*[@id="scrollableTable"])')
        table_html = table_element.get_attribute("outerHTML")

        table_html = StringIO(table_html)

        df = pd.read_html(table_html)[0]
        df.columns = [i[-1] for i in df.columns.values]
        df = df.assign(date = lambda x: current_date)

        df.columns = slovar[slovar['table_name']==(table_name)]['column_name']

        while True:
            try:
                engine.connect()
                print('Соединение с базой данных установлено')
                df.to_sql(table_name, engine, if_exists='append', index=False)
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
                             ), columns=['table', 'p_t_name', 'counter', 'date', 'current_time']).to_sql('logs_do_24vc', engine,
                                                                                                         if_exists='append', index=False)
            break
        except Exception as e:
            print(f'Ошибка соединения с базой данных: {e}')
            time.sleep(5)  # Задержка перед повторной попыткой подключения

    driver.switch_to.default_content()
    driver.switch_to.frame(frame_2)
    current_date += timedelta(days=1)
    counter+=1


driver.quit()
engine.dispose()

print('Завершил всю работу '+str(datetime.now()))

print()
print('---------------------------------------------------------------------------------------------------------------')
