## Парсеры и отчёты

Этот репозиторий содержит набор Python‑скриптов для автоматизации сбора данных из внутренних систем (RailFlow, ДО‑6/24, СИС Эффект, ИХ ГП), загрузки результатов в PostgreSQL и формирования аналитических «шахматок» в Excel.

### Ключевые возможности
- **Парсинг веб-интерфейсов** (Selenium Chrome/Edge) с ретраями и таймаутами
- **Загрузка данных в БД** (SQLAlchemy/psycopg2) с базовой валидацией
- **Формирование отчётов Excel** (pandas, openpyxl) с преднастроенными шаблонами
- **Параллельная обработка** (multiprocess) для ускорения задач
- **Параметризация окружения** — без хардкода паролей и адресов

### Структура скриптов
- Парсинг RailFlow:
  - `railflow_parse_reports.py` — выгрузка отчётов RailFlow
  - `railflow_parse_skpp.py` — выгрузка отчётов RailFlow для СКПП
- Загрузка в PostgreSQL:
  - `railflow_load_to_postgres.py` — загрузка отчётов RailFlow в БД
  - `railflow_load_skpp_to_postgres.py` — загрузка отчётов RailFlow (СКПП) в БД
- Формирование шахматок:
  - `shahmatki_generate_excel.py` — генерация шахматок (общие шаблоны)
  - `sis_effect_generate_shahmatki.py` — шахматки на основе СИС Эффект
  - `ihgp_generate_shahmatki.py` — шахматки на основе ИХ ГП (GUI‑автоматизация)
- Парсинг ДО‑6/24:
  - `do24_parse.py` — парсинг ДО‑24
  - `do6_parse_short.py`, `do6_parse_medium.py`, `do6_parse_long.py` — парсинг ДО‑6 с разными профилями ожидания
- Утилиты:
  - `db_tables_transfer.py` — перенос/трансформация данных между таблицами

### Требования
- Python 3.10+
- Google Chrome / Microsoft Edge (для Selenium)
- Драйверы браузера в `PATH` (chromedriver/msedgedriver)
- PostgreSQL (для загрузки в БД)

### Установка
```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

### Переменные окружения
Используйте файл `.env` (см. `env.example`). Основные ключи:
- Доступ к системам: `RAILFLOW_USERNAME`, `RAILFLOW_PASSWORD`, `SIS_LOGIN`, `SIS_PASSWORD`
- Хосты/URL: `RAILFLOW_URL`, `SIS_HOST`, `DO_BASE_URL`, `DO6_URL`, `DO6_REF_URL*`
- База данных: `DB_USER`, `DB_PASSWORD`, `DB_HOST`, `DB_PORT`, `DB_NAME`, `DB_CONNECT_BAT`
- Пути/шаблоны: `FORM_SHAH_ROOT`, `FORM_SHAH_SERVER_MONTH`, `FORM_SHAH_SERVER_DATE`, `CHROMEDRIVER_PATH`, `RAILFLOW_DOWNLOAD_DIR`

Создать `.env`:
```bash
cp env.example .env
# отредактируйте значения под вашу среду
```
Загрузить переменные:
```bash
# Linux/macOS
export $(cat .env | xargs)
```

### Типовые сценарии запуска
```bash
# Парсинг RailFlow
python railflow_parse_reports.py
# Загрузка в БД
python railflow_load_to_postgres.py
# Шахматки из СИС Эффект
python sis_effect_generate_shahmatki.py
```

### Рекомендации по безопасности
- Не храните пароли и приватные URL в коде — используйте `.env`
- `.env` уже исключён из репозитория (`.gitignore`)

### Автоматизация
Для удобства есть `Makefile`:
```bash
make help          # список команд
make install       # установка зависимостей
make setup-env     # создать .env из env.example
make run-railflow  # пример запуска парсинга RailFlow с подгрузкой .env
```

### Лицензия
По запросу работодателя/заказчика. В текущей версии лицензия не указана.
