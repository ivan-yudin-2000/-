# ЛР: Веб-скрапинг и разведочный анализ данных — вариант 8 (реки мира по длине)

Источник: https://en.wikipedia.org/wiki/List_of_rivers_by_length
(дата сбора — в `data/metadata.json`).

## Структура
| Файл / папка | Назначение |
|---|---|
| `scraper.py` | парсер (requests + BeautifulSoup): robots.txt, легенда цветов континентов, разворот rowspan/colspan, очистка сносок и чисел |
| `eda.py` | вычисленные признаки, приведение типов, `data/rivers.csv`, EDA, графики, гипотезы |
| `make_report.py` | сборка отчёта `reports/Отчет_ЛР_веб-скрапинг_вариант8.docx` |
| `data/rivers_raw.csv` | сырые данные парсера |
| `data/rivers.csv` | итоговый датасет |
| `data/metadata.json` | адрес источника и дата/время сбора |
| `figures/` | графики EDA (12 шт.) |
| `reports/eda_results.md` | полный вывод EDA (все таблицы) |

## Запуск (PyCharm: интерпретатор — `.venv`)
```
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python scraper.py
python eda.py
python make_report.py
```
Параметры парсера: `--url`, `--delay 1.0`, `--out data/rivers_raw.csv`.
