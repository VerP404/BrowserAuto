# Цель 3 (БСК) — Web.ОМС ambulatory, несколько услуг на талон.

Путь: `robots/oms/cel_3/` (как `cel_307`, но два Excel: талоны + услуги).

## Учётки МО (логин / пароль)

Для каждой МО — свой файл (в `.gitignore`, на GitHub не попадает):

| МО | Файл | Пример |
|----|------|--------|
| ГП №3 | `credentials.gp3.env` | `credentials.gp3.env.example` |
| ГП №22 | `credentials.gp22.env` | `credentials.gp22.env.example` |

```powershell
cd D:\Projects\BrowserAuto
copy robots\oms\cel_3\credentials.gp3.env.example  robots\oms\cel_3\credentials.gp3.env
copy robots\oms\cel_3\credentials.gp22.env.example robots\oms\cel_3\credentials.gp22.env
# отредактируйте OMS_LOGIN / OMS_PASSWORD в каждом файле
```

На другом компе для ГП22 достаточно заполнить `credentials.gp22.env` и запускать с `-Org gp22`.

## Запуск

```powershell
cd D:\Projects\BrowserAuto

# один процесс (smoke), МО = ГП3
.\.venv\Scripts\python run_3.py --org gp3 `
  --talons robots\oms\cel_3\data\талоны.xlsx `
  --services robots\oms\cel_3\data\услуги.xlsx `
  --category БСК --limit 1

# 5 воркеров ГП3 — все категории
.\robots\oms\cel_3\run_parallel.ps1 -Workers 5 -Org gp3 `
  -Talons "D:\Projects\BrowserAuto\robots\oms\cel_3\data\талоны.xlsx" `
  -Services "D:\Projects\BrowserAuto\robots\oms\cel_3\data\услуги.xlsx"

# ГП22 на другом компе:
.\robots\oms\cel_3\run_parallel.ps1 -Workers 4 -Org gp22 `
  -Talons "...\талоны.xlsx" -Services "...\услуги.xlsx"

# только БСК:
.\robots\oms\cel_3\run_parallel.ps1 -Workers 5 -Org gp3 -Category BSK
```

По умолчанию **org=gp3**, **все категории**.  
Результат: `robots/oms/cel_3/data/oms_3_result_*.csv`.  
Логи: `robots/oms/cel_3/data/logs/w*.err.log`.

## Долгие прогоны (таймаут сессии ОМС ~2–3 ч)

Воркеры сами каждые **120 мин** закрывают Firefox и логинятся заново, продолжая со следующего талона:

```powershell
.\robots\oms\cel_3\run_parallel.ps1 -Workers 4 -Org gp3 -ReloginEveryMin 120 `
  -Talons "...\талоны.xlsx" -Services "...\услуги.xlsx"
```

- `--skip-done` (по умолчанию): при рестарте процесса пропускаются `talon_id` уже со `status=ok`
- `-ReloginEveryMin 0` — отключить перелогин
- `-NoSkipDone` — не пропускать уже ok
