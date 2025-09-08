"""
Парсинг данных RailFlow для СКПП с использованием Selenium.

Назначение:
    Специализированный парсер для извлечения данных RailFlow для системы СКПП.
    Использует Selenium для автоматизации веб-интерфейса.

Переменные окружения:
    RAILFLOW_USERNAME, RAILFLOW_PASSWORD - учётные данные RailFlow
    CHROMEDRIVER_PATH - путь к chromedriver

Использование:
    python railflow_parsing_skpp.py
"""

def final_final(row):
    import pandas as pd
    from selenium import webdriver
    from selenium.webdriver.common.keys import Keys
    from selenium.webdriver.common.by import By
    import time
    from selenium.webdriver.chrome.options import Options
    from selenium.webdriver.chrome.service import Service
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.webdriver.common.action_chains import ActionChains
    import os
    from functools import wraps
    from datetime import timedelta, datetime, date
    from dateutil.relativedelta import relativedelta

    # Входные данные
    # Указываем URL адрес для взаимодействия с системой railflow.
    # Обратите внимание, что URL может быть изменен в зависимости от среды развертывания (здесь используется локальный IP-адрес и порт).
    railflow_url = os.getenv('RAILFLOW_URL', '')
    
    rn = row[0]
    row = row[1]

    load_date = pd.to_datetime(row[0]).date()
    load_otch = row[1]
    download_path_main = row[2]
    wbdrvr_path = row[3]
    print(rn, load_date, load_otch, download_path_main)

    # если загружается текщий месяц - загрузится до сегодня - 1 день, если предыдщие месяцы - загрузится все до конца месяца
    start_date = load_date
    end_date = (load_date + relativedelta(months=1) - timedelta(days=1)) if (load_date + relativedelta(months=1) - timedelta(days=1)) < datetime.now().date() else (datetime.now().date() - timedelta(days=1))

    download_path = download_path_main + '\\' + str(start_date.year) + '\\' + load_date.strftime("%Y-%m")
    
    try:
        os.makedirs(download_path)
    except:
        pass
    
    def retry(no_att=False, max_attempts=3, delay=2):
        """
        Декоратор для повторного выполнения функции в случае возникновения исключения.
    
        Args:
            no_att: Если True, то количество попыток не ограничено.
                            Если False, то используются max_attempts и delay.
            max_attempts: Максимальное количество попыток выполнения функции (если no_att=False).
            delay: Задержка в секундах между попытками (если no_att=False).
    
        Returns:
            Результат выполнения декорируемой функции, если она выполнилась успешно,
            иначе None.
        """
        if no_att:
            def decorator(func):
                @wraps(func)
                def wrapper(*args, **kwargs):
                    while True:
                        try:
                            # Пытаемся выполнить функцию
                            return func(*args, **kwargs)
                        except Exception as e:
                            # Если возникло исключение, выводим сообщение об ошибке и повторяем попытку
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
                            # Пытаемся выполнить функцию
                            return func(*args, **kwargs)
                        except Exception as e:
                            attempts += 1
                            # Если возникло исключение, увеличиваем счетчик попыток и выводим сообщение об ошибке
                            print(f"Ошибка: {e}. Попытка {attempts} из {max_attempts}...")
                            time.sleep(delay)
                    # Если превышено максимальное количество попыток, выводим сообщение и возвращаем None
                    raise Exception(f"Ошибка: Превышено максимальное количество попыток ({max_attempts}).")
                    return None
                return wrapper
            return decorator
    
    # Функция с декоратором @retry, который предположительно перезапускает функцию при определенных условиях, если они указаны.
    @retry(no_att=False, max_attempts=10)
    # Определение функции 'webdriver_wait' с параметрами: driver_or (это веб-драйвер), param (локатор элемента), и все (опциональный параметр, который по умолчанию равен None).
    def webdriver_wait(driver_or, param, all=None):
        # Если параметр 'all' не установлен или равен None.
        if all is None:
            # Возвращаем элемент после ожидания его появления на странице.
            # Используем WebDriverWait для ожидания, передаем веб-драйвер и время ожидания (100 секунд).
            # EC.presence_of_element_located - это ожидание появления элемента на странице по переданному локатору.
            element = WebDriverWait(driver_or, 10000).until(EC.presence_of_element_located(param))
        # Если параметр 'all' установлен и не равен None.
        else:
            # Возвращаем список всех найденных элементов после ожидания их появления на странице.
            # EC.presence_of_all_elements_located - это ожидание появления всех элементов на странице по переданному локатору.
            element = WebDriverWait(driver_or, 10000).until(EC.presence_of_all_elements_located(param))
        if not element:
            raise Exception(f"Не удалось найти элемент по параметру: {param}")
        return element
    
    # Параметры webdriver
    chrome_options = Options()
    chrome_options.add_argument('--headless')
    chrome_options.add_argument("--no-first-run")
    chrome_options.add_argument("--disable-default-apps")
    chrome_options.add_argument("--disable-popup-blocking")
    chrome_options.add_argument("--disable-notifications")
    chrome_options.add_argument("--no-default-browser-check")
    chrome_options.add_argument("--no-default-browser")
    chrome_options.add_argument("--no-default-search-check")
    chrome_options.add_argument(f"--unsafely-treat-insecure-origin-as-secure={railflow_url}")
    chrome_options.add_experimental_option("prefs", {
        "download.default_directory": download_path,
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "safebrowsing.enabled": False
    })

    service = Service(executable_path=wbdrvr_path)

    # Погнали
    @retry(no_att=True)
    def driver_start():
        # задаем драйвер
        driver = webdriver.Chrome(service=service, options=chrome_options)
        driver.get(railflow_url)
        # логинимся
        element = webdriver_wait(driver, (By.XPATH, '//input[@placeholder="Логин"]'))
        element.send_keys("МУСИН_РМ")
        element = webdriver_wait(driver, (By.XPATH, '//input[@placeholder="Пароль"]'))
        element.send_keys("cdRECEIVERcrx-040040040")
        element.send_keys(Keys.RETURN)
        # выбираем отчеты
        webdriver_wait(driver, (By.XPATH, '//a[@href="/WebShell/Аналитика"]')).click()
    
        time.sleep(2)

        # выбираем вид отчета
        element = webdriver_wait(driver, (By.XPATH, '//*[text() = "Планирование грузоотправителем"]'))
        element.click()
    
        return driver
    
    # Начинается цикличность
    @retry(no_att=True)
    def final_parsing(start_date, end_date, load_otch):
        try:
            driver.quit()
        except:
            pass
        repeats = 0
        current_date = start_date
        while current_date <= end_date and len(os.listdir(download_path)) <= ((end_date - start_date).days):
            try:
                start_secs = time.time()

                print(f"{rn} {load_otch} {load_date} Задаю driver {datetime.now()}")
                driver = driver_start()

                print(f"{rn} {load_otch} {load_date} Начинаю месяц {current_date} {datetime.now()}") # Выводим repeats + 1 для отображения порядкового номера

                print(f"{rn} {load_otch} {load_date} Цикл запущен, повторение {repeats + 1} {datetime.now()}") # Выводим repeats + 1 для отображения порядкового номера

                print(current_date)
                print(end_date)

                while current_date <= end_date: #and inner_repeats <= (end_date - start_date).days:
                    start_now = current_date
                    file_name_loaded = f"etr_skpp__{start_now.strftime('%Y.%m.%d')}.xls"
                    print(file_name_loaded)
                    if file_name_loaded in os.listdir(download_path):
                        print(f"{rn} {load_otch} {load_date} Файл загружен {datetime.now()}")
                        current_date = current_date + timedelta(days = 1)
                    else:
                        start_secs_day = time.time()
                        formatted_date_start = start_now.strftime('%d.%m.%Y')
                        print(f'{rn} {load_otch} {load_date} Начинаю: {formatted_date_start} {datetime.now()}')
                        print(f'{rn} {load_otch} {load_date} 0. Запускаю отчет {datetime.now()}')
                        # # выбираем конкретный отчет
                        action = ActionChains(driver)
                        action.double_click(webdriver_wait(driver, (By.XPATH, '//*[text() = "Отчет об исполнении суточного клиентского плана погрузки"]')))
                        action.perform()

                        print(f'{rn} {load_otch} {load_date} 1. Подставляю даты {datetime.now()}')
                        element = webdriver_wait(driver, (By.XPATH, '//div[@class="xm-object input-group date"]//input[@class="xm-datepicker form-control js-datepicker"]'))
                        driver.execute_script(f"arguments[0].value = '{formatted_date_start}'; arguments[0].dispatchEvent(new Event('change'));", element)
                        element.send_keys(Keys.TAB)

                        print(f'{rn} {load_otch} {load_date} 2. Проставляю чекбоксы {datetime.now()}')
                        checkboxes = [
                            'Детализация по станции отправления',
                            # 'Детализация по грузоотправителям',
                            'Детализация по РПС',
                            'Детализация по виду сообщения',
                            'Детализация по регионам',
                            'Детализация по группе груза',
                            'Детализация по виду дополнительной услуги',
                            'Детализация по дороге назначения',
                            'Детализация по станции назначения',
                            'Детализация по наименованию пункта перевалки',
                            # 'Детализация по грузополучателям',
                            'Детализация по всем группам причин невыполнения',
                            # 'Формирование без итогов'
                        ]
                        for checkbox in checkboxes:
                            checkbox_label = webdriver_wait(driver, (By.XPATH, f'//*[text() = "{checkbox}"]'))
                            checkbox_mark = webdriver_wait(checkbox_label, (By.XPATH, "./following-sibling::div//span[@class='xm-checkbox__mark']"))
                            checkbox_mark.click()

                        print(f'{rn} {load_otch} {load_date} 3. Выгружаю отчет {datetime.now()}')
                        webdriver_wait(driver, (By.XPATH, '//button[span[text()="ОК"]]')).click()
                        # ждем завершения загрузки отчета
                        time.sleep(3)
                        WebDriverWait(driver, 10000).until(EC.invisibility_of_element((By.XPATH, '//div[@class="lock lock-active"]')))
                        time.sleep(5)

                        while True:
                            files = os.listdir(download_path)
                            files.sort(key=lambda x: os.path.getmtime(os.path.join(download_path, x)), reverse=True)
                            latest_file = files[0]
                            if latest_file.startswith('Отчет об исполнении') and latest_file.endswith('xls'):
                                break
                            else:
                                raise Exception(f"Ошибка: файл не найден.")

                        try:
                            new_file_name = f"etr_skpp__{start_now.strftime('%Y.%m.%d')}.xls"
                            latest_file_path = os.path.join(download_path, latest_file)
                            os.rename(latest_file_path, download_path + '\\' + new_file_name)
                        except:
                            pass

                        try:
                            latest_file_path = os.path.join(download_path, new_file_name)

                            month_dict = {'янв':1,'фев':2,'мар':3,'апр':4,'мая':5,'июн':6,'июл':7,'авг':8,'сен':9,'окт':10,'ноя':11,'дек':12}
                            df = pd.read_excel(latest_file_path, sheet_name='Отчет', nrows=1)
                            date_in_file = df['Unnamed: 1'][0].strip().split(' ')
                            date_in_file = datetime(
                                int(date_in_file[-2]),
                                int(month_dict[date_in_file[-3][0:3]]),
                                int(date_in_file[-4])).date()
                            date_in_name = datetime(
                                int(new_file_name[:-4].split('__')[1].split('.')[0]),
                                int(new_file_name[:-4].split('__')[1].split('.')[1]),
                                int(new_file_name[:-4].split('__')[1].split('.')[2])).date()
                            if date_in_name == date_in_file:
                                print(f'{rn} {load_otch} {load_date} Дата в файле соответствует ожидаемой {datetime.now()}')
                                os.rename(latest_file_path, download_path+f"\\etr_skpp__{start_now.strftime('%Y.%m.%d')}.xls")
                            else:
                                print(f'{rn} {load_otch} {load_date} Дата в файле НЕ соответствует ожидаемой {datetime.now()}')
                                os.remove(latest_file_path)
                                break
                        except Exception as e:
                            print(e)
                            continue

                        end_secs_day = time.time()
                        print(f'{rn} {load_otch} {load_date} Закончил день: {formatted_date_start} {datetime.now()}. Ушло: {end_secs_day - start_secs_day}')

                        current_date = current_date + timedelta(days = 1)

            except Exception as e:
                print(f'{rn} {load_otch} {load_date} Произошла ошибка: {e}')
                print(f'{rn} {load_otch} {load_date} Приступаю к перезапуску')
                driver.quit()
                continue

            end_secs = time.time()

            print(f'{rn} {load_otch} {load_date} Закончил месяц: {current_date.strftime("%Y.%m")} {datetime.now()}. Ушло: {end_secs - start_secs}')

            repeats += 1  # Увеличиваем общий счетчик повторений после внутреннего цикла

            print(f"{rn} {load_otch} {load_date} Все даты обработаны, цикл завершен")
            try:
                driver.quit()
            except:
                pass

        print(f"{rn} {load_otch} {load_date} Нет дат для обработки")
    
    final_parsing(start_date, end_date, load_otch)



if __name__ == '__main__':
    import pandas as pd
    import multiprocess as mp
    from datetime import datetime, timedelta, date
    from dateutil.relativedelta import relativedelta

    download_path_main = rf'C:\form_shah\railflow_skpp_new'
    wbdrvr_path = rf'C:\form_shah\wbdrvr\chromedriver.exe'
    print('webdriver', wbdrvr_path)

    start_date = datetime(date.today().year, date.today().month, 1) - relativedelta(months=1)
    end_date = date.today() + relativedelta(months=1)

    print(start_date, end_date)

    dates = pd.date_range(start_date, end_date, freq='m')
    df = pd.concat([
                            pd.DataFrame({
                              'dates':dates,
                              'otch':'etr_skpp',
                              'download_path_main':download_path_main,
                              'wbdrvr_path':wbdrvr_path
                            })
                          ], axis=0).sort_values(['dates','otch']).reset_index(drop=True)
    df['dates'] = df['dates'].apply(lambda x: datetime(x.year, x.month, 1))
    df = df.sort_values('dates', ascending=False).reset_index(drop=True)
    data_to_process = [row for row in df.iterrows()]

    cpu = 1
    with mp.Pool(cpu) as p:
        results = list(p.imap(final_final, data_to_process))
        for res in results:
            print(res)
