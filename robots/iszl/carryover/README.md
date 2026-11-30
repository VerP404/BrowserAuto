# Перенос плана ДН в ИСЗЛ («нет в текущем — есть в прошлых»)

Робот открывает Firefox, входит в ИСЗЛ, ищет пациента по ЕНП, выбирает строку по `ldwID`/`pID`, подставляет врача по СНИЛС и добавляет месяц плана.

Папка: `robots/iszl/carryover/`

Поддержаны **GP3** (`--org gp3`) и **GP22** (`--org gp22`) — разные учётки, можно параллельно.

---

## Что нужно на компьютере

| Компонент | Зачем |
|-----------|--------|
| **Windows 10/11** | Проверено на Win |
| **Python 3.10+** | Скрипт |
| **Mozilla Firefox** | Браузер для Selenium |
| **geckodriver.exe** | В корне `BrowserAuto/` (рядом с `run_carryover_plan.py`) |
| **Tesseract OCR** | Распознавание капчи ИСЗЛ |
| **Сеть до ИСЗЛ** | Обычно `http://10.36.29.2:8088` |
| **Excel ready** | `data/iszl_carryover_gp3_*_ready.xlsx` / `gp22_*_ready.xlsx` |

Скачать geckodriver: https://github.com/mozilla/geckodriver/releases  
Tesseract: `winget install UB-Mannheim.TesseractOCR`

---

## Быстрая установка на новый ПК

1. Клонируйте/обновите репозиторий: `git pull` в `BrowserAuto`.
2. Скопируйте в корень `geckodriver.exe` (в git не лежит).
3. PowerShell:

```powershell
cd D:\Projects\BrowserAuto
python -m venv .venv
.\.venv\Scripts\pip install -r robots\iszl\carryover\requirements.txt
```

4. **Секреты только локально** (в `.gitignore`, в репозиторий не пушить):

```powershell
# GP3
copy robots\iszl\carryover\credentials.env.example robots\iszl\carryover\credentials.env
notepad robots\iszl\carryover\credentials.env
```

Для **GP22** создайте/скопируйте  
`D:\Projects\MosaicMedProject\scripts\дн исзл\gp22\.env`  
с `ISZL_LOGIN` / `ISZL_PASSWORD` / `ISZL_BASE_URL` (логин вида `521@…`).

Можно также корневой `BrowserAuto/.env` для GP3 — **не коммитить**.

5. **Excel с ЕНП в git не кладём** (`*.xlsx`, `data/**`). Скопируйте вручную в  
`robots\iszl\carryover\data\`:
- `iszl_carryover_gp3_YYYYMMDD_ready.xlsx`
- `iszl_carryover_gp22_YYYYMMDD_ready.xlsx`

Или соберите: `build_gp3_replacements.py --apply` / `build_gp22_replacements.py --apply`.

---

## Запуск GP3 / GP22

**Один логин = один Firefox.** Несколько процессов на один логин ломают поиск врача.  
GP3 и GP22 вместе — нормально (разные учётки).

```powershell
cd D:\Projects\BrowserAuto

# GP3
.\.venv\Scripts\python run_carryover_plan.py `
  --org gp3 `
  --file robots\iszl\carryover\data\iszl_carryover_gp3_20261130_ready.xlsx `
  --month 12 --snils-only --worker gp3_m12

# GP22
.\.venv\Scripts\python run_carryover_plan.py `
  --org gp22 `
  --file robots\iszl\carryover\data\iszl_carryover_gp22_20261130_ready.xlsx `
  --month 12 --snils-only --worker gp22_m12
```

Продолжить с середины: `--offset N`.

### Полезные ключи

| Ключ | Описание |
|------|----------|
| `--org gp3\|gp22` | Учётка ИСЗЛ (по умолчанию `gp3`) |
| `--snils-only` | Врач только по СНИЛС из файла (после справочника) |
| `--file PATH` | Excel со списком |
| `--offset N` | Пропустить первые N строк |
| `--limit N` | Только N строк (`0` = все) |
| `--month M` | Месяц плана (1–12) |
| `--worker NAME` | Метка воркера (капча/CSV) |
| `--captcha-attempts N` | Попыток капчи (по умолчанию 5) |
| `--keep-open N` | Секунд держать браузер после конца |

Результаты: `robots/iszl/carryover/data/carryover_result_<worker>_o<offset>_<дата>.csv`

---

## Справочник врачей (замены)

| Скрипт | Что делает |
|--------|------------|
| `verify_doctors.py --org gp3\|gp22` | Проверка СНИЛС в FindDoct |
| `build_gp3_replacements.py --apply` | ОНКО→онколог, БСК/СД→Голландцев → `*_ready.xlsx` |
| `build_gp22_replacements.py --apply` | ОНКО→Пастернак, БСК/СД→Рыжкова → `*_ready.xlsx` |
| `apply_doctor_catalog.py` | Прогон Excel через catalog |

СНИЛС в поиске — **только цифры** (без `XXX-XXX-XXX XX`).

---

## Параллельный запуск

Только с **разными** логинами (GP3 + GP22).  
Несколько воркеров на один логин — не использовать.

Пример двух МО:

```powershell
Start-Process .\.venv\Scripts\python.exe -ArgumentList @(
  'run_carryover_plan.py','--org','gp3','--file','robots\iszl\carryover\data\iszl_carryover_gp3_20261130_ready.xlsx',
  '--month','12','--snils-only','--worker','gp3_m12'
) -WorkingDirectory D:\Projects\BrowserAuto

Start-Process .\.venv\Scripts\python.exe -ArgumentList @(
  'run_carryover_plan.py','--org','gp22','--file','robots\iszl\carryover\data\iszl_carryover_gp22_20261130_ready.xlsx',
  '--month','12','--snils-only','--worker','gp22_m12'
) -WorkingDirectory D:\Projects\BrowserAuto
```

---

## Ожидания и подвисания

| Шаг | Потолок | Поведение |
|-----|---------|-----------|
| blockUI | ~3–12 с | После timeout идёт дальше |
| Поиск врача | ~4.5 с | Нет `ibtAdd` → error, следующая строка |
| Капча | до `--captcha-attempts` | Потом error по строке |

Строки со статусом `error` можно перегнать отдельно (фильтр CSV → новый Excel + `--file`).

Типичный темп: **~7 с/строка** на один Firefox.

---

## Формат Excel

Лист `carryover`, колонки минимум:

`ЕНП`, `МКБ`, `ldwID`, `pID`, `СНИЛС врача (цифры)`, `Год плана`

Опционально: `pdwID`, `Группа 168н`, `Причина`, `ФИО врача ДН`.

---

## Структура

```
BrowserAuto/
  run_carryover_plan.py          ← launcher (ASCII-путь)
  geckodriver.exe                ← локально, не в git
  robots/iszl/carryover/
    add_carryover_plan.py
    verify_doctors.py
    build_gp3_replacements.py
    build_gp22_replacements.py
    apply_doctor_catalog.py
    credentials.env.example
    credentials.env              ← секреты, не в git
    data/                        ← Excel/CSV локально, не в git
    requirements.txt
    README.md
```

---

## Частые ошибки

1. **`Задайте ISZL_LOGIN…`** — нет `credentials.env` / `gp22/.env`.
2. **Врач не найден** — СНИЛС не в FindDoct для профиля ДН (на онко-карте нет терапевта — это норма) или битая сессия (два Firefox на один логин).
3. **Капча** — OCR; строки с error перегнать позже.
4. **Нет `tbWEditFindDoct`** — форма edit не открылась; чаще после сбоя капчи/сессии.
