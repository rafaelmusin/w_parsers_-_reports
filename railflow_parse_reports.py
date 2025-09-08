"""
Парсер отчётов RailFlow с автоматической авторизацией и загрузкой данных.

Назначение:
    Автоматизированный парсинг отчётов из системы RailFlow с использованием Selenium.
    Поддерживает множественные типы отчётов (etr_main_1, etr_main_2, etr_main_3, etr_main_4_vag, etr_main_4_cont).
    Включает проверку целостности данных и retry-логику.

Переменные окружения:
    RAILFLOW_USERNAME, RAILFLOW_PASSWORD - учётные данные для авторизации
    RAILFLOW_DOWNLOAD_DIR - директория для сохранения CSV-файлов
    CHROMEDRIVER_PATH - путь к исполняемому файлу chromedriver
    RAILFLOW_PRIEM_RASKR - режим обработки ('raskr' или 'priem')

Использование:
    python railflow_parsing_final_new5.py
"""

import os
import time
import logging
from datetime import datetime, timedelta, date
import pandas as pd
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import WebDriverException
from functools import wraps
from dateutil.relativedelta import relativedelta
import json
from contextlib import contextmanager
import glob

# Настройка логирования: вывод информации об ошибках, предупреждениях и процессе
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s %(levelname)s %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S'
    )
logger = logging.getLogger(__name__)

# Константы для авторизации
USERNAME = os.getenv("RAILFLOW_USERNAME", "")
PASSWORD = os.getenv("RAILFLOW_PASSWORD", "")
if not USERNAME or not PASSWORD:
    logger.warning("Переменные окружения RAILFLOW_USERNAME/RAILFLOW_PASSWORD не заданы. Авторизация может не сработать.")

##############################################
# ЧЕКПОИНТЫ
##############################################
def load_checkpoint(checkpoint_path):
    """Загружает чекпоинты из JSON-файла, если он существует, иначе возвращает пустой словарь."""
    if os.path.exists(checkpoint_path):
        with open(checkpoint_path, 'r', encoding='utf-8') as f:
            return json.load(f)
    return {}

def update_checkpoint(checkpoint_path, key, value=True):
    """Обновляет чекпоинт: добавляет/обновляет запись и сохраняет файл."""
    checkpoint = load_checkpoint(checkpoint_path)
    checkpoint[key] = value
    with open(checkpoint_path, 'w', encoding='utf-8') as f:
        json.dump(checkpoint, f, ensure_ascii=False, indent=2)

##############################################
# ДЕКОРАТОР RETRY
##############################################
def retry(no_limit=False, max_attempts=5, initial_delay=2, backoff_factor=2, retry_on=(Exception,)):
    """
    Декоратор для повторного выполнения функции при возникновении заданных исключений.
    Реализует экспоненциальное увеличение задержки между попытками и подробное логирование.
    """
    def decorator(func):
        @wraps(func)
        def wrapper(*args, **kwargs):
            attempts = 0
            delay = initial_delay
            while True:
                try:
                    return func(*args, **kwargs)
                except retry_on as e:
                    attempts += 1
                    logger.error(
                        f"Ошибка в {func.__name__}: {e}. Попытка {attempts}" +
                        ("" if no_limit else f" из {max_attempts}") +
                        f", задержка {delay} сек."
                        )
                    time.sleep(delay)
                    delay *= backoff_factor  # экспоненциальный backoff
                    if not no_limit and attempts >= max_attempts:
                        raise Exception(f"Превышено число попыток ({max_attempts}) в {func.__name__}")
        return wrapper
    return decorator

##############################################
# ФУНКЦИИ ДЛЯ РАБОТЫ С ФАЙЛАМИ И ДРАЙВЕРОМ
##############################################
def search_latest_file(download_path):
    # Поиск последнего загруженного файла
    files = os.listdir(download_path)
    if not files:
        raise Exception("Нет загруженных файлов в папке")
    files.sort(key=lambda x: os.path.getmtime(os.path.join(download_path, x)), reverse=True)
    latest_file = files[0]
    return latest_file

def setup_driver(service, options, download_path, railflow_url):
    """
    Инициализирует и настраивает экземпляр ChromeDriver.
    """
    # Настройка предпочтений для скачивания
    prefs = {
        "download.default_directory": download_path,
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "safebrowsing.enabled": False
        }
    options.add_experimental_option("prefs", prefs)
    driver = webdriver.Chrome(service=service, options=options)
    driver.get(railflow_url)
    return driver

@contextmanager
def get_driver(service, options, download_path, railflow_url):
    """
    Контекстный менеджер для управления жизненным циклом ChromeDriver.
    Создает драйвер и гарантирует вызов driver.quit() после выхода.
    """
    driver = setup_driver(service, options, download_path, railflow_url)
    try:
        yield driver
    finally:
        driver.quit()
        logger.info("Драйвер успешно закрыт.")

def wait_for_element(driver, locator, multiple=False, timeout=300):
    """
    Ожидает появления элемента (или элементов) по заданному локатору.
    Если multiple=False – возвращает первый найденный элемент,
    иначе – список всех найденных элементов.
    """
    if not multiple:
        element = WebDriverWait(driver, timeout).until(
            EC.presence_of_element_located(locator)
            )
    else:
        element = WebDriverWait(driver, timeout).until(
            EC.presence_of_all_elements_located(locator)
            )
    if not element:
        raise Exception(f"Элемент не найден: {locator}")
    return element

def is_driver_alive(driver):
    """
    Проверяет, активен ли драйвер (браузер не закрыт).
    """
    try:
        # Пробуем получить текущий URL. Если драйвер закрыт, вызов выдаст ошибку.
        _ = driver.current_url
        return True
    except (WebDriverException, AttributeError):
        return False

##############################################
# ФУНКЦИЯ ДЛЯ ПРОВЕРКИ НАЛИЧИЯ ОБЩИХ ИДЕНТИФИКАТОРОВ
##############################################
def extract_report_type(filename: str):
    """
    Извлекает тип отчёта из имени файла.
    Ожидаемый формат: <date>__<number>__<start>__<end>__<report_type>.csv
    """
    base = os.path.basename(filename)
    parts = base.split('__')
    if len(parts) < 5:
        logger.warning(f"Невозможно определить тип отчёта для файла {base}")
        return None
    return parts[-1].replace('.csv', '')
def group_and_read_files(file_list: list, priem_raskr:str):
    """
    Группирует файлы по типу отчёта и объединяет их (конкатенирует), затем удаляет дубликаты.
    """
    grouped_dfs = {}
    groups = {}
    for f in file_list:
        rtype = extract_report_type(f)
        if not rtype:
            continue
        groups.setdefault(rtype, []).append(f)
    for rtype, files in groups.items():
        files.sort()
        df_list = []
        for file in files:
            logger.info(f"Чтение файла: {os.path.basename(file)} для отчёта {rtype}")
            df = read_csv_by_type(file, rtype, priem_raskr)
            if df.empty:
                raise Exception(f"Файл {os.path.basename(file)} пустой.")
            df_list.append(df)
        combined_df = pd.concat(df_list, ignore_index=True) if len(df_list) > 1 else df_list[0]
        # logger.info(f"Отчёт {rtype}: {len(combined_df)} записей после объединения.")
        grouped_dfs[rtype] = combined_df.drop_duplicates().reset_index(drop=True)
    return grouped_dfs

def verify_common_identifiers(grouped_dfs, download_path):
    """
    Гарантирует, что наборы 'Идентификатор накладной' во всех
    корректно загруженных отчётах совпадают.
    Если в каком-то отчёте идентификаторов меньше – удаляем
    только связанные с ним файлы и (опционально) чистим чекпоинт.
    """
    import logging, json, os
    logger = logging.getLogger(__name__)
    REPORT_KEYS = [
        "etr_main_1",
        "etr_main_2",
        "etr_main_2_gr_gr",
        "etr_main_3",
        "etr_main_4_vag",
        "etr_main_4_cont",
        "etr_main_4_cont_length",
    ]
    # --- Словарь «отчёт → множество id» ---
    ids_by_report: dict[str, set] = {}
    for key in REPORT_KEYS:
        df = grouped_dfs.get(key)
        if df is None or df.empty:
            logger.info("Отчёт %s отсутствует или пуст – пропускаю", key)
            continue
        if "Идентификатор накладной" not in df.columns:
            logger.warning("В %s нет колонки 'Идентификатор накладной' – пропускаю", key)
            continue
        ids_by_report[key] = set(df["Идентификатор накладной"].unique())
    if not ids_by_report:
        logger.warning("Нет ни одного отчёта с идентификаторами – проверка пропущена")
        return
    # --- Объединённое множество и его размер ---
    union_ids: set[str] = set().union(*ids_by_report.values())
    union_size = len(union_ids)
    logger.info("Всего уникальных идентификаторов: %d", union_size)
    # --- Матрица присутствия id (пригодна для отладки/аналитики) ---
    df_ids = pd.DataFrame({"Идентификатор накладной": list(union_ids)})
    for key, ids in ids_by_report.items():
        df_ids[key] = df_ids["Идентификатор накладной"].isin(ids)
    # --- Поиск «кривых» отчётов ---
    inconsistent_reports: list[str] = []
    for key, ids in ids_by_report.items():
        if len(ids) != union_size:
            missing = union_size - len(ids)
            logger.error("В отчёте %s не хватает %d идентификаторов", key, missing)
            inconsistent_reports.append(key)
    # --- Если всё хорошо ---
    if not inconsistent_reports:
        logger.info("Идентификаторы во всех отчётах совпадают")
        return
    # --- Удаляем только файлы с кривыми отчётами ---
    for bad in inconsistent_reports:
        for file in os.listdir(download_path):
            if bad in file:                     # признак «своего» файла
                os.remove(os.path.join(download_path, file))
                logger.warning("Удалён файл %s из-за неполных id", file)
    # --- Завершаем ошибкой для внешней логики ретрая ---
    raise RuntimeError(
        f"Неполные идентификаторы в отчётах: {', '.join(inconsistent_reports)}"
    )



##############################################
# ФУНКЦИИ ДЛЯ РАБОТЫ С CSV-ФАЙЛАМИ
##############################################
def export_report_to_csv(driver, load_otch):
    """
    Нажимает кнопки для экспорта отчёта в CSV.
    """
    time.sleep(2)

    logger.info(f"{load_otch} Экспортирую отчет.")
    wait_for_element(driver, (By.CSS_SELECTOR, "div[data-button-id='actions']")).click()
    time.sleep(1)
    wait_for_element(driver, (By.XPATH, '//*[text()="Экспортировать в CSV"]')).click()
    time.sleep(3)
    # Если требуется выйти из режима детализации – вернуть в режим редактирования
    wait_for_element(driver, (By.XPATH, '//div[@data-button-id="toggle-edit-filter-from-details"]')).click()
    time.sleep(5)

def read_csv_by_type(filepath: str, report_type: str, priem_raskr: str):
    """Чтение CSV файла с нужными параметрами в зависимости от типа отчёта."""
    try:
        if priem_raskr == 'raskr':
            if report_type == 'etr_main_1':
                df = pd.read_csv(
                    filepath, sep=';',
                    parse_dates=['Дата погрузки/завоза', 'Дата приемосд. (действующие док-ты)',
                                 'Дата приема с инодороги', 'Дата сдачи на инодорогу',
                                 'Дата прибытия', 'Дата уведомления', 'Дата раскр. (действующие док-ты)'],
                    dayfirst=True, decimal=','
                )
            elif report_type in ['etr_main_2', 'etr_main_2_gr_gr', 'etr_main_3', "etr_main_4_cont_length"]:
                df = pd.read_csv(
                    filepath, sep=';',
                    parse_dates=['Дата раскр. (действующие док-ты)'],
                    dayfirst=True
                )
            elif report_type in ['etr_main_4_vag', 'etr_main_4_cont']:
                df = pd.read_csv(
                    filepath, sep=';', decimal=',',
                    parse_dates=['Дата раскр. (действующие док-ты)'],
                    dayfirst=True
                )
        elif priem_raskr == 'priem':
            if report_type == 'etr_main_1':
                df = pd.read_csv(
                    filepath, sep=';',
                    parse_dates=['Дата погрузки/завоза', 'Дата приемосд. (действующие док-ты)',
                                 'Дата приема с инодороги', 'Дата сдачи на инодорогу',
                                 'Дата прибытия', 'Дата уведомления', 'Дата раскр. (действующие док-ты)'],
                    dayfirst=True, decimal=','
                )
            elif report_type in ['etr_main_2', 'etr_main_2_gr_gr', 'etr_main_3', "etr_main_4_cont_length"]:
                df = pd.read_csv(
                    filepath, sep=';',
                    parse_dates=['Дата приемосд. (действующие док-ты)'],
                    dayfirst=True
                )
            elif report_type in ['etr_main_4_vag', 'etr_main_4_cont']:
                df = pd.read_csv(
                    filepath, sep=';', decimal=',',
                    parse_dates=['Дата приемосд. (действующие док-ты)'],
                    dayfirst=True
                )

        df.columns = [col.replace('   ', ' ') for col in df.columns]

    except Exception as e:
        raise Exception(f"Ошибка чтения файла {filepath}: {e}") from e
    return df

def check_csv_file(latest_file_path, load_otch, priem_raskr, interval_start, interval_end):
    """
    Проверяет, что CSV-файл не пустой и что все документы имеют дату в пределах заданного интервала.
    """
    try:
        df_temp = read_csv_by_type(latest_file_path, load_otch, priem_raskr)
    except Exception as e:
        raise Exception(f"Ошибка чтения файла {latest_file_path}: {e}")

    if df_temp.empty:
        raise Exception("Получен пустой CSV-файл")

    tolerance = timedelta(seconds=1)
    # Проверяем, что каждая дата в файле находится в пределах [interval_start - tolerance, interval_end + tolerance]
    if priem_raskr == 'raskr':
        condition = (df_temp['Дата раскр. (действующие док-ты)'] >= (interval_start - tolerance)) & \
                    (df_temp['Дата раскр. (действующие док-ты)'] <= (interval_end + tolerance))
    elif priem_raskr == 'priem':
        condition = (df_temp['Дата приемосд. (действующие док-ты)'] >= (interval_start - tolerance)) & \
                    (df_temp['Дата приемосд. (действующие док-ты)'] <= (interval_end + tolerance))
    if not condition.all():
        raise Exception(f"Некоторые документы имеют дату вне допустимого интервала: {interval_start} - {interval_end} - MIN{df_temp['Дата раскр. (действующие док-ты)'].min()} MAX{df_temp['Дата раскр. (действующие док-ты)'].max()}")
    return True

##############################################
# ФУНКЦИЯ ДЛЯ ПРОВЕРКИ СТРАНИЦЫ ДЛЯ АВТОРИЗАЦИИ
##############################################
@retry(no_limit=False, max_attempts=5, initial_delay=2)
def check_page_state(driver):
    """
    Проверяет, присутствует ли на странице поле логина и ссылка "Произвольные_отчеты".
    Возвращает кортеж (login_field_present, arbitrary_reports_present).
    """
    login_field_present = False
    arbitrary_reports_present = False

    try:
        WebDriverWait(driver, 5).until(
            EC.presence_of_element_located((By.XPATH, '//input[@placeholder="Логин"]'))
            )
        login_field_present = True
    except Exception:
        login_field_present = False

    try:
        WebDriverWait(driver, 5).until(
            EC.presence_of_element_located((By.XPATH, '//a[@href="/WebShell/Произвольные_отчеты"]'))
            )
        arbitrary_reports_present = True
    except Exception:
        arbitrary_reports_present = False

    return login_field_present, arbitrary_reports_present

##############################################
# ФУНКЦИЯ ИНИЦИАЛИЗАЦИИ ДРАЙВЕРА
##############################################
@retry(no_limit=False, max_attempts=5, initial_delay=2)
def driver_start(driver, railflow_url, load_otch, priem_raskr, rn, load_date, service, options):
    """
    Инициализирует драйвер:
      1. Если драйвер не активен, закрывает старый экземпляр и создаёт новый.
      2. Загружает railflow_url.
      3. Проверяет наличие поля логина и ссылки "Произвольные_отчеты":
         - Если ни поле логина, ни ссылка не обнаружены, перезапускает драйвер.
      4. Если поле логина найдено, выполняет авторизацию.
      5. Нажимает на ссылку "Произвольные_отчеты" и ждёт, пока исчезнет блокирующий элемент.
      6. Раскрывает раздел "Накладная", выбирает нужный отчёт (load_otch) и нажимает кнопку "Изменить".
      7. Скрывает сервисное окно, если оно присутствует.
    """
    # 1. Если драйвер не активен, перезапускаем его.
    if not is_driver_alive(driver):
        logger.info(f"{rn} {load_otch} {load_date.strftime('%Y.%m.%d')} Драйвер не активен. Перезапускаю драйвер.")
        try:
            driver.quit()
        except Exception:
            pass
        driver = webdriver.Chrome(service=service, options=options)

    driver.get(railflow_url)

    # 2. Проверяем состояние страницы (наличие поля логина и ссылки "Произвольные_отчеты")
    login_field_present, arbitrary_reports_present = check_page_state(driver)

    # 3. Если ни поле логина, ни ссылка не обнаружены – перезапускаем драйвер.
    if not login_field_present and not arbitrary_reports_present:
        logger.info(f"{rn} {load_otch} {load_date.strftime('%Y.%m.%d')} Ни поле логина, ни ссылка 'Произвольные_отчеты' не обнаружены. Перезапускаю драйвер.")
        try:
            driver.quit()
        except Exception:
            pass
        driver = webdriver.Chrome(service=service, options=options)
        driver.get(railflow_url)
        login_field_present, arbitrary_reports_present = check_page_state(driver)
        if not login_field_present and not arbitrary_reports_present:
            raise Exception(f"{rn} {load_otch} {load_date.strftime('%Y.%m.%d')} После перезапуска ни поле логина, ни ссылка 'Произвольные_отчеты' не обнаружены.")

    # 4. Если найдено поле логина, выполняем авторизацию.
    if login_field_present:
        logger.info(f"{rn} {load_otch} {load_date.strftime('%Y.%m.%d')} Поле логина найдено. Выполняю авторизацию.")
        login_input = wait_for_element(driver, (By.XPATH, '//input[@placeholder="Логин"]'))
        login_input.clear()
        login_input.send_keys(USERNAME)
        password_input = wait_for_element(driver, (By.XPATH, '//input[@placeholder="Пароль"]'))
        password_input.clear()
        password_input.send_keys(PASSWORD)
        password_input.send_keys(Keys.RETURN)
        time.sleep(2)  # Задержка для завершения авторизации

    # 5. Нажимаем на ссылку "Произвольные_отчеты"
    try:
        arbitrary_reports_link = wait_for_element(driver, (By.XPATH, '//a[@href="/WebShell/Произвольные_отчеты"]'))
        arbitrary_reports_link.click()
        time.sleep(2)
    except Exception as e:
        logger.error(f"{rn} {load_otch} {load_date.strftime('%Y.%m.%d')} Не удалось кликнуть по ссылке 'Произвольные_отчеты': {e}")
        raise

    # 6. Ожидаем исчезновения блокирующего элемента
    try:
        WebDriverWait(driver, 10).until(
            EC.invisibility_of_element_located((By.XPATH, '//div[@class="lock lock-active"]'))
            )
    except Exception as e:
        logger.error(f"{rn} {load_otch} {load_date.strftime('%Y.%m.%d')} Ошибка ожидания исчезновения блокирующего элемента: {e}")
        raise

    # 7. Раскрываем раздел "Накладная" и выбираем нужный отчёт
    try:
        report_span = wait_for_element(driver, (By.XPATH, '//span[text()="Накладная"]'))
        parent = wait_for_element(report_span, (By.XPATH, './parent::*'))
        expander = wait_for_element(parent, (By.CLASS_NAME, 'c-tree-grid-expander'))
        expander.click()
    except Exception as e:
        logger.error(f"{rn} {load_otch} {load_date.strftime('%Y.%m.%d')} Ошибка при раскрытии раздела 'Накладная': {e}")
        raise


    if priem_raskr == 'priem':
        load_otch_local = load_otch + '_otpr'
    elif priem_raskr == 'raskr':
        load_otch_local = load_otch

    try:
        report_elem = wait_for_element(driver, (By.XPATH, f'//*[text()="{load_otch_local}"]'))
        report_elem.click()
    except Exception as e:
        logger.error(f"{rn} {load_otch} {load_date.strftime('%Y.%m.%d')} Ошибка при выборе отчёта {load_otch}: {e}")
        raise

    # 8. Нажимаем кнопку "Изменить"
    try:
        modify_button = wait_for_element(driver, (By.XPATH, '//*[text()="Изменить"]'))
        modify_button.click()
    except Exception as e:
        logger.error(f"{rn} {load_otch} {load_date.strftime('%Y.%m.%d')} Ошибка при клике на кнопку 'Изменить': {e}")
        raise

    # 9. Скрываем сервисное окно (если присутствует)
    try:
        driver.execute_script("""
            var element = document.querySelector('.hint-player-menu');
            if (element) {
                element.style.display = 'none';
            }
        """)
    except Exception as e:
        logger.error(f"Не удалось скрыть сервисное окно: {e}")

    return driver

##############################################
# ФУНКЦИЯ ОБРАБОТКИ ИНТЕРВАЛА
##############################################
def process_interval(driver, interval_start, interval_end, file_name, file_path,
                     load_otch, priem_raskr, load_date, rn, railflow_url, service, options, download_path):
    """
    Обрабатывает один временной интервал до успешного завершения.
    При любой ошибке повторяет попытку обработки данного интервала.
    """
    success = False
    while not success:
        try:
            logger.info(f"{rn} {load_otch} {load_date.strftime('%Y.%m.%d')} Обработка интервала: {interval_start} - {interval_end}")

            # Форматирование дат для заполнения полей отчёта
            formatted_start = interval_start.strftime('%d.%m.%Y %H:%M:%S')
            formatted_end = interval_end.strftime('%d.%m.%Y %H:%M:%S')

            # Используем driver_start для проверки/переинициализации драйвера (без вызова setup_driver)
            driver = driver_start(driver, railflow_url, load_otch, priem_raskr, rn, load_date, service, options)
            time.sleep(1)

            # Установка дат в поля отчёта
            date_input_1 = wait_for_element(driver, (
                By.XPATH, '//div[contains(@class, "js-control-container-1") and contains(@class, "cr-restriction-value__input-container")]//input[contains(@class, "doc-filter-restriction-value-input")]'
                ))
            driver.execute_script(
                "arguments[0].value = arguments[1]; arguments[0].dispatchEvent(new Event('change'));",
                date_input_1, formatted_start
                )
            date_input_1.send_keys(Keys.TAB)
            time.sleep(1)

            date_input_2 = wait_for_element(driver, (
                By.XPATH, '//div[contains(@class, "js-control-container-2") and contains(@class, "cr-restriction-value__input-container")]//input[contains(@class, "doc-filter-restriction-value-input")]'
                ))
            driver.execute_script(
                "arguments[0].value = arguments[1]; arguments[0].dispatchEvent(new Event('change'));",
                date_input_2, formatted_end
                )
            date_input_2.send_keys(Keys.TAB)
            time.sleep(1)

            # Запуск отчёта
            logger.info(f"{rn} {load_otch} {load_date.strftime('%Y.%m.%d')} Запускаю отчет")
            wait_for_element(driver, (By.CSS_SELECTOR, ".button.button--primary.execute-list.js-perform")).click()
            try:
                WebDriverWait(driver, 10).until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, ".button.dialog-button.js-dialog-button.button--primary"))
                ).click()

            except:
                pass
            time.sleep(3)
            WebDriverWait(driver, 1000).until(
                EC.invisibility_of_element((By.XPATH, '//div[@class="lock lock-active"]'))
                )
            time.sleep(3)

            # Экспорт отчёта в CSV
            export_report_to_csv(driver, load_otch)

            # Поиск последнего загруженного файла
            latest_file = search_latest_file(download_path)
            if latest_file.endswith(f'{load_otch}.csv'):
                raise Exception(f"Файл {latest_file} не соответствует шаблону для отчёта {load_otch}")

            latest_file_path = os.path.join(download_path, latest_file)

            # Проверка корректности CSV-файла
            if check_csv_file(latest_file_path, load_otch, priem_raskr, interval_start, interval_end):
                logger.info(f"{rn} {load_otch} {load_date.strftime('%Y.%m.%d')} CSV-файл корректен")
                os.rename(latest_file_path, file_path)
                success = True  # Интервал успешно обработан

        except Exception as e:
            logger.error(f"{rn} {load_otch} {load_date.strftime('%Y.%m.%d')} Ошибка при обработке интервала {interval_start}: {e}. Повторная попытка.")
            # Если файл был скачан, но содержит ошибку, пробуем его удалить
            try:
                if 'latest_file_path' in locals() and os.path.exists(latest_file_path):
                    os.remove(latest_file_path)
            except Exception as rm_e:
                logger.error(f"{rn} {load_otch} Ошибка удаления файла {latest_file_path}: {rm_e}")
            time.sleep(3)
    return driver

##############################################
# ФУНКЦИЯ ГРУППИРОВКИ И ОБРАБОТКИ ДНЯ
##############################################
@retry(no_limit=False, max_attempts=5, initial_delay=2)
def final_parsing(df, load_date, download_path, service, options, railflow_url, rn):
    import traceback, sys
    try:
        """
        Обрабатывает все интервалы для каждого отчёта (каждой строки DataFrame) в пределах одного дня.
        Для каждого отчёта (report type) интервал вычисляется с использованием его собственного значения load_interval.
        Если файл для интервала отсутствует (или запись в чекпоинте устарела), интервал добавляется для обработки.
        После обработки интервала обновляется чекпоинт.
        """
        start_date = load_date
        end_date = load_date + timedelta(days=1)
        df = df.reset_index(drop=True)
        logger.info(f"{rn} {load_date.strftime('%Y.%m.%d')} Начинаю обработку отчётов")
        # Читаем или создаем чекпоинт
        checkpoint_path = os.path.join(download_path, 'checkpoint.json')
        checkpoint = load_checkpoint(checkpoint_path)
        # Список интервалов для обработки, собранный по каждому отчету (каждой строке DataFrame)
        intervals_to_process = []  # список кортежей (idx, interval_start, interval_end, file_name, file_path, load_otch)
        # Для каждой строки (каждого отчёта) вычисляем интервалы в течение дня
        for idx, row in df.iterrows():
            load_otch = row['otch']
            priem_raskr = row['priem_raskr']
            load_interval = int(row['interval'])
            current_date = start_date  # для каждого отчёта начинаем с начала дня
            while current_date < end_date:
                interval_start = current_date
                interval_end = current_date + timedelta(hours=load_interval)
                file_name = f"{interval_start.strftime('%Y.%m.%d')}__{idx}__{interval_start.strftime('%Y.%m.%d_%H-%M-%S')}__{interval_end.strftime('%Y.%m.%d_%H-%M-%S')}__{load_otch}.csv"
                file_path = os.path.join(download_path, file_name)
                interval_key = f"{load_otch}_{interval_start.isoformat()}"
                # Если чекпоинт установлен, но файла нет, сбрасываем запись
                if checkpoint.get(interval_key, False):
                    if file_name not in os.listdir(download_path):
                        logger.info(f"{rn} {load_otch} Запись {interval_key} есть в чекпоинте, но файла {file_name} нет. Сбрасываю запись.")
                        checkpoint.pop(interval_key, None)
                        with open(checkpoint_path, 'w', encoding='utf-8') as f:
                            json.dump(checkpoint, f, ensure_ascii=False, indent=2)
                    else:
                        logger.info(f"{rn} {load_otch} Интервал {interval_key} уже обработан, пропускаю.")
                        current_date += timedelta(hours=load_interval)
                        continue
                # Если файл уже существует, считаем интервал обработанным
                if file_name in os.listdir(download_path):
                    logger.info(f"{rn} {load_otch} {load_date.strftime('%Y.%m.%d')} Файл уже существует: {file_name}")
                    update_checkpoint(checkpoint_path, interval_key)
                else:
                    intervals_to_process.append((idx, interval_start, interval_end, file_name, file_path, load_otch, priem_raskr))
                current_date += timedelta(hours=load_interval)
        if not intervals_to_process:
            logger.info(f"{rn} {load_date.strftime('%Y.%m.%d')} Все интервалы обработаны, драйвер не запускается.")
            return "Все интервалы обработаны"
        # Запускаем драйвер только если есть интервалы для обработки
        with get_driver(service, options, download_path, railflow_url) as driver:
            for (idx, interval_start, interval_end, file_name, file_path, load_otch, priem_raskr) in intervals_to_process:
                logger.info(f"{rn} {load_otch} {load_date.strftime('%Y.%m.%d')} Обработка интервала: {interval_start} - {interval_end}")
                driver = process_interval(driver, interval_start, interval_end, file_name, file_path,
                                          load_otch, priem_raskr, load_date, rn, railflow_url, service, options, download_path)
                # После успешной обработки обновляем чекпоинт
                interval_key = f"{load_otch}_{interval_start.isoformat()}"
                update_checkpoint(checkpoint_path, interval_key)

        # После завершения обработки дня
        logger.info("Проверяю общие идентификаторы во всех файлах...")
        file_list = glob.glob(os.path.join(download_path, '*.csv'))
        grouped_dfs = group_and_read_files(file_list, priem_raskr)
        verify_common_identifiers(grouped_dfs, download_path)

        logger.info(f"{load_date.strftime('%Y.%m.%d')} Обработка даты завершена")

    except Exception:
        logger.exception("stacktrace:")
        raise

@retry(no_limit=False, max_attempts=5, initial_delay=2)
def final_final(part):
    """
    Основная функция.
    Принимает дату загрузки и DataFrame с настройками, формирует путь для сохранения,
    и запускает процесс парсинга.
    """
    load_date = part[0]
    df = part[1]

    # Извлекаем пути из первой строки DataFrame
    download_path_main = df.iloc[0]['download_path_main']
    wbdrvr_path = df.iloc[0]['wbdrvr_path']

    # Формирование пути для сохранения с помощью os.path.join
    download_path = os.path.join(download_path_main, str(load_date.year), load_date.strftime('%Y-%m-%d'))
    os.makedirs(download_path, exist_ok=True)

    # URL системы
    railflow_url = os.getenv('RAILFLOW_URL', '')

    # Идентификатор для логирования (замените на реальный при необходимости)
    rn = df.index[0]

    # Настройки веб-драйвера Chrome
    options = Options()
    # Для работы в headless-режиме можно раскомментировать следующую строку:
    # options.add_argument('--headless')
    options.add_argument('--headless=new')
    options.add_argument('--no-sandbox')
    options.add_argument('--disable-gpu')
    options.add_argument('--disable-extensions')
    options.add_argument('--disable-feature=smooth-scrolling')
    options.add_argument('--hide-scrollbars')
    options.add_argument("--allow-running-insecure-content")
    options.add_argument(f"--unsafely-treat-insecure-origin-as-secure={railflow_url}")

    options.add_argument("--log-level=3")
    options.add_argument('--disable-infobars')
    options.add_argument('--disable-notifications')
    options.add_experimental_option("excludeSwitches", ["enable-automation"])

    prefs = {
        "download.default_directory": download_path,
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "safebrowsing.enabled": False,
        }
    options.add_experimental_option("prefs", prefs)
    service = Service(executable_path=wbdrvr_path)
    final_parsing(df, load_date, download_path, service, options, railflow_url, rn)
    return f"Обработка завершена для {load_date.strftime('%Y.%m.%d')}"

##############################################
# Точка входа
##############################################
if __name__ == '__main__':
    import multiprocess as mp  # можно заменить на multiprocessing, если требуется

    # Пример диапазона дат для обработки
    start_date = datetime.strptime('2024-12-01', '%Y-%m-%d')
    end_date = datetime.strptime('2025-07-31', '%Y-%m-%d')
    download_path_main = os.getenv('RAILFLOW_DOWNLOAD_DIR', r'C:\Users\musinrm\Downloads\railflow_parsing_5_forms_new_2024.12-2025.07')
    os.makedirs(download_path_main, exist_ok=True)

    priem_raskr = os.getenv('RAILFLOW_PRIEM_RASKR', 'raskr')

    wbdrvr_path = os.getenv('CHROMEDRIVER_PATH', r"C:\do\chromedriver132.exe")

    dates = pd.date_range(start_date, end_date)
    df = pd.concat([
        pd.DataFrame({'dates': dates, 'otch': 'etr_main_1', 'interval': 12, 'download_path_main': download_path_main, 'wbdrvr_path': wbdrvr_path, 'priem_raskr': priem_raskr}),
        pd.DataFrame({'dates': dates, 'otch': 'etr_main_2', 'interval': 8, 'download_path_main': download_path_main, 'wbdrvr_path': wbdrvr_path, 'priem_raskr': priem_raskr}),
        pd.DataFrame({'dates': dates, 'otch': 'etr_main_2_gr_gr', 'interval': 24, 'download_path_main': download_path_main, 'wbdrvr_path': wbdrvr_path, 'priem_raskr': priem_raskr}),
        pd.DataFrame({'dates': dates, 'otch': 'etr_main_4_cont_length', 'interval': 24, 'download_path_main': download_path_main, 'wbdrvr_path': wbdrvr_path, 'priem_raskr': priem_raskr}),
        pd.DataFrame({'dates': dates, 'otch': 'etr_main_3', 'interval': 24, 'download_path_main': download_path_main, 'wbdrvr_path': wbdrvr_path, 'priem_raskr': priem_raskr}),
        pd.DataFrame({'dates': dates, 'otch': 'etr_main_4_vag', 'interval': 24, 'download_path_main': download_path_main, 'wbdrvr_path': wbdrvr_path, 'priem_raskr': priem_raskr}),
        pd.DataFrame({'dates': dates, 'otch': 'etr_main_4_cont', 'interval': 24, 'download_path_main': download_path_main, 'wbdrvr_path': wbdrvr_path, 'priem_raskr': priem_raskr})

        ], axis=0).sort_values(['dates', 'otch']).reset_index(drop=True)

    # Группируем данные по дате для параллельной обработки
    data_to_process = [[date, group] for date, group in df.groupby(['dates'])]

    cpu = 5  # Количество процессов (можно увеличить при необходимости)
    with mp.Pool(cpu) as pool:
        results = list(pool.imap(final_final, data_to_process))
        for res in results:
            logger.info(res)