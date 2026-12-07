# ИИ-практикум: автоматизация Excel и отчётов на Python + Pandas (без VPN)

[![Python 3.12](https://img.shields.io/badge/Python-3.12+-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![Pandas](https://img.shields.io/badge/Pandas-2.2+-150458?logo=pandas&logoColor=white)](https://pandas.pydata.org/)
[![openpyxl](https://img.shields.io/badge/openpyxl-3.1+-217346)](https://openpyxl.readthedocs.io/)
[![pytest](https://img.shields.io/badge/pytest-21%20passed-0A9EDC?logo=pytest&logoColor=white)](https://docs.pytest.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)

Открытый инженерный репозиторий к серии практических курсов **«ИИ-практикум»** на Stepik. Внутри лежат реальные «кривые» Excel/CSV-выгрузки учебного стенда торговой сети **«Вектор-Снаб»**, заготовки для учеников, эталонные решения на `Python + Pandas + openpyxl`, автотесты `pytest` и библиотека боевых промптов. Оба курса полностью проходятся **за 0 ₽ на встроенных сильных бесплатных моделях OpenCode** (при желании подключить платные модели из РФ без VPN прямо в OpenCode добавляется API-ключ `polza.ai`).

![Реальная таблица W43 и график из openpyxl](assets/real_excel_w43_branches.png)

---

## Быстрый старт за 3 минуты

```bash
# 1. Клонируйте репозиторий
git clone https://github.com/OWNER/ai-praktikum-excel.git
cd ai-praktikum-excel

# 2. Создайте виртуальное окружение и установите зависимости
python -m venv .venv
# Windows (PowerShell):
.\.venv\Scripts\Activate.ps1
# macOS / Linux:
# source .venv/bin/activate
pip install -r requirements.txt

# 3. Запустите аудит Курса №1 (стенд W42, 4 филиала)
python course1_magnet/solutions/02_evening_audit_and_summary.py

# 4. Запустите полный конвейер Курса №2 (стенд W43, 12 филиалов)
python course2_flagship/solutions/run_weekly_report.py

# 5. Прогоните 21 автотест pytest (3 в Курсе №1 + 18 в Курсе №2)
pytest -v
```

*(Все `.xlsx` и `.csv` файлы уже сгенерированы и лежат в папках `data/`. При желании пересоздать стенд с нуля запустите `python scripts/generate_datasets.py`.)*

---

## Навигация по двум курсам серии

![Карта серии ИИ-практикум](assets/04_series_roadmap.png)

### 1. Курс №1 (Бесплатный, 0 ₽, ~1,5 часа)
**ИИ-практикум: автоматизация Excel и рутины за 1 вечер (без VPN)**
- **Объём:** 3 модуля, 11 уроков, 14 автопроверяемых задач на Stepik.
- **Стенд:** `course1_magnet/data/` (неделя W42, 4 филиала: `msk`, `spb`, `ekb`, `kzn`).
- **Что внутри файлов:**
  - `filial_msk.xlsx` — объединённая шапка в 4 строках, точный дубль `MSK-1003`, строка `ИТОГО` и **Ловушка №1** на границе скидки (`MSK-1005`: 100 шт посчитаны без оптовой скидки 10%, завышение `+15 000 ₽`).
  - `filial_spb.xlsx` — данные на втором листе «Отгрузки», неразрывный пробел в цене и **Ловушка №2** (`SPB-2004`: ручная правка суммы, занижение `-24 000 ₽`).
  - `filial_ekb.xlsx` — пустой файл (0 строк данных).
  - `filial_kzn.xlsx` — файл пропал, хотя филиал есть в `branches_registry.csv`.
- **Контрольный итог W42 после очистки:** `900 950.00 ₽`.

### 2. Курс №2 (Флагман #1, ~8–10 часов практики)
**ИИ-практикум: автоматизация Excel и отчётов на Python + Pandas с ИИ**
- **Объём:** 5 модулей, 26 уроков (2 открытых бесплатных демо-урока), 40 автопроверяемых задач (`code`, `dataset`, `number`, `string`, `choice`).
- **Стенд:** `course2_flagship/data/` (неделя W43, 12 филиалов: микс `.xlsx` и `.csv` в кодировках `cp1251` и `utf-8-sig`, разделители `;` и `,`, 4 формата дат включая Excel serial).
- **Результат работы `run_weekly_report.py`:**
  - `143` подтверждённые строки (включая `3` легальных возврата), чистая выручка **`11 595 610.00 ₽`**.
  - `5` автоматически снятых точных дублей и `12` спорных строк на листе **«На проверку»** (конфликтные дубли `order_id`, ошибки порога `99 vs 100`, ручные правки сумм, отрицательные цены).
  - Явный контроль полноты: `vrn` (`ПУСТОЙ ФАЙЛ`), `smr` (`ПРОПАЛ ФАЙЛ`).
  - Чистовая книга `output/weekly_report_W43.xlsx` (4 листа, формулы `=SUM(...)`, автоширина, подсветка, график `BarChart`) + запуск 1 кнопкой (`run_report.bat`) и планировщик (`schedule_task_windows.ps1` / `crontab_example.txt`).

![Архитектура конвейера Pandas](assets/02_pandas_pipeline_architecture.png)

---

## Структура репозитория

```text
ai-praktikum-excel/
├── assets/                          # Схемы и визуальные превью для README и уроков
├── prompts/                         # Библиотека из 4 проверенных промптов для ИИ-агентов
│   ├── 01_excel_audit_prompt.md     # Аудит кривых Excel до написания кода
│   ├── 02_pandas_pipeline_spec.md   # Инженерное ТЗ на Pandas-конвейер
│   ├── 03_ai_code_review_and_tests.md # Враждебное ревью кода и генерация pytest
│   └── 04_openpyxl_formatting_prompt.md # Оформление книги openpyxl
├── course1_magnet/                  # Материалы бесплатного Курса №1 (W42)
│   ├── data/                        # filial_msk.xlsx, filial_spb.xlsx, filial_ekb.xlsx, branches_registry.csv
│   ├── starter/                     # Заготовки для самостоятельного старта
│   ├── solutions/                   # Эталонные скрипты аудита и сводки
│   └── tests/                       # pytest-тесты Курса №1
├── course2_flagship/                # Материалы платного Курса №2 (W43, 12 филиалов)
│   ├── data/                        # branches_master.csv + exports_w43/ (11 файлов xlsx/csv)
│   ├── starter/                     # Заготовки по модулям 1–4
│   ├── solutions/                   # Боевой пакет src/ (loader, cleaner, validator, reporter) + .bat/.ps1/cron
│   └── tests/                       # 18 регрессионных pytest-тестов на все краевые случаи
├── scripts/
│   ├── generate_datasets.py         # Детерминированный генератор всех таблиц стенда
│   └── ground_truth_manifest.json   # Контрольные эталонные цифры обоих стендов
├── requirements.txt
└── LICENSE
```

![Реальный диалог в OpenCode на бесплатной модели DeepSeek V4.1 Flash Free](assets/real_opencode_audit_w42.png)

---

## FAQ: работа с ИИ-агентом за 0 ₽ (без зарубежных карт и VPN)

**1. Нужно ли платить за API или искать зарубежную карту?**
Нет. Главный маршрут обоих курсов — **OpenCode** (`opencode.ai/download`):
- Внутри **OpenCode** уже есть встроенные **сильные бесплатные модели** (`DeepSeek V4.1 Flash Free`, `GLM-5.3 Flash Free`, `MiniMax M3.1 Flash Free`, `Beam Free`, `MiMo-V2.6-Flash Free`, `SubQ Savant 1.4 Free`) — открываете папку проекта и работаете **за 0 ₽** без карты и API-ключей. Если одна бесплатная модель упёрлась в дневной лимит, просто переключаетесь на соседнюю `Free`-модель.
- Если позже для больших рабочих проектов захочется подключить платные флагманские модели из РФ без VPN — прямо внутрь **`Настройки → Провайдеры`** в OpenCode добавляется ключ российского агрегатора **`polza.ai`** (оплата в рублях / СБП).
- Другие альтернативы на рынке: локальные модели (**Ollama / LM Studio**) или агентские среды **Codex** и **Antigravity**. Весь Python-код (`pandas`, `openpyxl`, `pytest`) исполняется локально на вашем компьютере.

**2. Зачем использовать OpenCode вместо копирования таблиц в веб-чат?**
В веб-чате модель видит обрезанный фрагмент текста и теряет скрытые листы, кодировку `cp1251` и неразрывные пробелы `\u00a0`. OpenCode читает реальные файлы в папке, сам запускает Python-скрипты в терминале и сразу проверяет результат через `pytest`.

**3. Подойдёт ли код под мои рабочие отчёты?**
Да. Весь код распространяется под лицензией MIT. Модули `loader.py`, `cleaner.py`, `validator.py` и `reporter.py` разделены по ролям: достаточно поменять словарь колонок `COLUMN_ALIASES` и правила проверки в `validator.py`.

---

## Продолжение и вся серия «ИИ-практикум»

- **Шаг 1 (Бесплатный старт, 0 ₽):** [ИИ-практикум: автоматизация Excel и рутины за 1 вечер (без VPN)](https://stepik.org/course/COURSE1_ID/promo) — 3 модуля, 11 уроков, 14 задач.
- **Шаг 2 (Полный практикум, 40 автопроверяемых задач + 2 открытых демо-урока):** [ИИ-практикум: автоматизация Excel и отчётов на Python + Pandas с ИИ](https://stepik.org/a/COURSE2_ID) — используйте промокод **`PRAKTIKUM2490`** (или действующую скидку на странице курса) для старта за **2 490 ₽** вместо 3 490 ₽.

> *Примечание для автора репозитория: перед публикацией замените плейсхолдеры `OWNER`, `COURSE1_ID` и `COURSE2_ID` (используя внешнюю `a-ссылку` из раздела `Цена и промокоды` Stepik для комиссии 7%).*
