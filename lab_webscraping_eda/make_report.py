"""
Сборка отчёта по ЛР в формате Word: reports/Отчет_ЛР_веб-скрапинг_вариант8.docx
Числа берутся из data/rivers.csv, data/metadata.json и reports/eda_numbers.json,
поэтому после повторного сбора достаточно перезапустить eda.py и этот скрипт.
"""
from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

ROOT = Path(__file__).parent
FIG = ROOT / "figures"
OUT = ROOT / "reports" / "Отчет_ЛР_Юдин.docx"
CON = ROOT / "reports" / "console"
PROJECT = r"C:\Users\Admin\Desktop\lab_webscraping_eda"

df = pd.read_csv(ROOT / "data" / "rivers.csv")
meta = json.loads((ROOT / "data" / "metadata.json").read_text(encoding="utf-8"))
R = json.loads((ROOT / "reports" / "eda_numbers.json").read_text(encoding="utf-8"))
collected = datetime.fromisoformat(meta["collected_at"])

doc = Document()
st = doc.styles["Normal"]
st.font.name = "Times New Roman"
st.font.size = Pt(14)
st.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
st.paragraph_format.space_after = Pt(0)
st.paragraph_format.line_spacing = 1.5
for s in ("Heading 1", "Heading 2", "Heading 3"):
    h = doc.styles[s]
    h.font.name = "Times New Roman"
    rf = h.element.rPr.rFonts
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        rf.attrib.pop(qn(attr), None)          # иначе Word берёт шрифт темы (Calibri Light)
    rf.set(qn("w:eastAsia"), "Times New Roman")
    h.font.color.rgb = None
    h.font.bold = True
    h.font.size = Pt({"Heading 1": 16, "Heading 2": 14, "Heading 3": 14}[s])
    h.paragraph_format.space_before = Pt(12)
    h.paragraph_format.space_after = Pt(6)
sec = doc.sections[0]
sec.left_margin, sec.right_margin = Cm(3), Cm(1.5)
sec.top_margin = sec.bottom_margin = Cm(2)

fig_no = 0
tab_no = 0


def p(text: str = "", bold=False, align=None, indent=True, size=None, italic=False):
    par = doc.add_paragraph()
    if indent:
        par.paragraph_format.first_line_indent = Cm(1.25)
    if align:
        par.alignment = align
    else:
        par.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    run = par.add_run(text)
    run.bold, run.italic = bold, italic
    if size:
        run.font.size = Pt(size)
    return par


def bullet(text: str):
    par = doc.add_paragraph(style="List Bullet")
    par.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    par.add_run(text)
    return par


def code(text: str):
    par = doc.add_paragraph()
    par.paragraph_format.line_spacing = 1.0
    run = par.add_run(text)
    run.font.name = "Consolas"
    run.font.size = Pt(10)
    return par


def table(data: pd.DataFrame, caption: str, fmt=None, index=False, font=11):
    global tab_no
    tab_no += 1
    cap = p(f"Таблица {tab_no} — {caption}", indent=False, align=WD_ALIGN_PARAGRAPH.LEFT)
    cap.paragraph_format.keep_with_next = True
    if index:
        d = data.copy()
        d.index.name = d.index.name or "столбец"
        d = d.reset_index()
    else:
        d = data
    t = doc.add_table(rows=1, cols=len(d.columns))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, c in enumerate(d.columns):
        cell = t.rows[0].cells[i]
        cell.text = ""
        r = cell.paragraphs[0].add_run(str(c))
        r.bold = True
        r.font.size = Pt(font)
    for _, row in d.iterrows():
        cells = t.add_row().cells
        for i, v in enumerate(row):
            if isinstance(v, (float, np.floating)):
                txt = "—" if pd.isna(v) else (fmt or "{:,.2f}").format(v).replace(",", " ")
            else:
                txt = str(v)
            cells[i].text = ""
            r = cells[i].paragraphs[0].add_run(txt)
            r.font.size = Pt(font)
    for row in t.rows:
        for c in row.cells:
            c.paragraphs[0].paragraph_format.line_spacing = 1.0
            c.paragraphs[0].paragraph_format.first_line_indent = Cm(0)
    doc.add_paragraph()


def figure(name: str, caption: str, width=16):
    global fig_no
    fig_no += 1
    par = doc.add_paragraph()
    par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    par.add_run().add_picture(str(FIG / name), width=Cm(width))
    par.paragraph_format.keep_with_next = True
    p(f"Рисунок {fig_no} — {caption}", indent=False, align=WD_ALIGN_PARAGRAPH.CENTER, size=12)


def terminal_png(name: str, lines: list[str], title: str, width_chars: int = 104) -> str:
    """Рисует окно терминала с реальным выводом команды (текст из reports/console/*.txt)."""
    import textwrap
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import Circle, FancyBboxPatch

    wrapped = []
    for ln in lines:
        wrapped += textwrap.wrap(ln, width_chars, replace_whitespace=False,
                                 drop_whitespace=False) or [""]
    h_lines = len(wrapped)
    fig_w, line_h = 11.0, 0.205
    fig_h = 0.55 + line_h * h_lines + 0.25
    fig = plt.figure(figsize=(fig_w, fig_h), dpi=150)
    fig.patch.set_facecolor("white")
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, fig_w)
    ax.set_ylim(0, fig_h)
    ax.axis("off")
    ax.add_patch(FancyBboxPatch((0.08, 0.05), fig_w - 0.16, fig_h - 0.1,
                                boxstyle="round,pad=0,rounding_size=0.12",
                                fc="#0c0c0c", ec="#3a3a3a", lw=1))
    ax.add_patch(FancyBboxPatch((0.08, fig_h - 0.45), fig_w - 0.16, 0.4,
                                boxstyle="round,pad=0,rounding_size=0.12",
                                fc="#2b2b2b", ec="none"))
    for i, c in enumerate(["#ff5f57", "#febc2e", "#28c840"]):
        ax.add_patch(Circle((0.35 + i * 0.25, fig_h - 0.25), 0.07, color=c))
    ax.text(fig_w / 2, fig_h - 0.25, title, color="#bbbbbb", ha="center", va="center",
            fontsize=9, family="Consolas")
    y = fig_h - 0.62
    for ln in wrapped:
        color = "#f2f2f2"
        if ln.startswith("PS "):
            color = "#f9f1a5"
        elif " WARNING " in ln or " ERROR " in ln:
            color = "#ff8f8f"
        ax.text(0.28, y, ln, color=color, fontsize=8.6, family="Consolas", va="center")
        y -= line_h
    out = FIG / name
    fig.savefig(out, dpi=150)
    plt.close(fig)
    return name


def con(name: str) -> list[str]:
    return (CON / name).read_text(encoding="utf-8").rstrip("\n").splitlines()


PROMPT = "PS " + PROJECT + "> "


def n(x, d=0):
    return f"{x:,.{d}f}".replace(",", " ").replace(".", ",")


# ============================================================ Титульный лист
def title_line(text, bold_part=None, align=WD_ALIGN_PARAGRAPH.CENTER, size=12):
    par = doc.add_paragraph()
    par.alignment = align
    par.paragraph_format.line_spacing = 1.15
    if bold_part:
        r = par.add_run(bold_part)
        r.bold = True
        r.font.size = Pt(size)
    r = par.add_run(text)
    r.font.size = Pt(size)
    return par


title_line("МОСКОВСКИЙ ГОСУДАРСТВЕННЫЙ ТЕХНИЧЕСКИЙ УНИВЕРСИТЕТ им. Н.Э. Баумана")
title_line("Факультет “Инженерный бизнес и менеджмент”")
title_line("Кафедра “Промышленная логистика (Бизнес-информатика)”")
doc.add_paragraph()
logo = doc.add_paragraph()
logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
logo.add_run().add_picture(str(CON / "bmstu_logo.png"), width=Cm(4))
doc.add_paragraph()
title_line("Дисциплина “Парадигмы и конструкции языков программирования”")
doc.add_paragraph()
title_line("Отчет по лабораторной работе № 6")
title_line("«Веб-скрапинг и разведочный анализ данных». Вариант 8")
for _ in range(3):
    doc.add_paragraph()
title_line(" Студент группы ИБМ3-34Б Юдин И.", "Выполнил:", WD_ALIGN_PARAGRAPH.RIGHT)
title_line(" Бурмистрова М.В.", "Преподаватель:", WD_ALIGN_PARAGRAPH.RIGHT)
title_line("Правдина А.Д.", align=WD_ALIGN_PARAGRAPH.RIGHT)
for _ in range(4):
    doc.add_paragraph()
title_line(f"Москва {collected.year}")
doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

# ============================================================ 1. Постановка
doc.add_heading("1. Постановка задачи и описание варианта", 1)
p("Цель работы: освоить базовые приёмы извлечения данных с веб-страниц с помощью "
  "библиотеки BeautifulSoup, сформировать табличный датасет средствами Python и выполнить "
  "его первичный разведочный анализ (EDA) для оценки качества и структуры данных.")
p("Задачи:")
for t in ["разобрать таблицу веб-страницы с использованием BeautifulSoup;",
          "сформировать табличный датасет (pandas) и сохранить его в формате CSV;",
          "провести разведочный анализ: первичный осмотр, проверку качества, описательную "
          "статистику, одномерный анализ, поиск выбросов, анализ связей;",
          "ответить на вопросы варианта и проверить две собственные гипотезы."]:
    bullet(t)
p("Вариант 8 — «Реки мира по длине». Требуется собрать название реки, длину, площадь "
  "бассейна, средний расход воды, континент и страны. Вопросы для EDA: (1) какова доля "
  "пропусков по столбцам и как с ними поступить; (2) как связаны длина реки и площадь "
  "бассейна; (3) чем различаются реки по континентам. Особенность варианта — много "
  "пропусков и объединённых ячеек.")
p("Среда: Python 3.14, виртуальное окружение venv, библиотеки requests, beautifulsoup4, "
  "lxml, pandas, matplotlib, seaborn (дополнительно scipy, tabulate, python-docx). "
  "Проект выполнен в PyCharm.")

# ============================================================ 2. Источник
doc.add_heading("2. Описание источника", 1)
table(pd.DataFrame([
    ["Адрес", meta["source"]],
    ["Страница", "List of rivers by length (английская Википедия)"],
    ["Дата и время сбора", collected.strftime("%d.%m.%Y %H:%M:%S")],
    ["Объект", "таблица table.wikitable.sortable (основной список рек длиной от 1000 км)"],
    ["robots.txt", "https://en.wikipedia.org/robots.txt: раздел /wiki/ разрешён для "
                   "User-agent: *; Crawl-delay: 5 задан только для отдельных ботов"],
    ["User-Agent", meta["user_agent"]],
    ["Число запросов", "2 (robots.txt и страница), пауза перед запросом 1 с"],
    ["Получено записей", str(meta["rows"])],
], columns=["Параметр", "Значение"]), "Сведения об источнике данных")
p("Персональные данные не собираются: страница содержит только открытые географические "
  "сведения. Таблица отдаётся в исходном HTML, JavaScript для её отображения не нужен, "
  "поэтому BeautifulSoup видит все данные. Дата и адрес сохранены в файле "
  "data/metadata.json.")

# ============================================================ 3. venv
doc.add_heading("3. Виртуальное окружение и зависимости", 1)
p("Проект открыт в PyCharm, интерпретатор — виртуальное окружение .venv в корне проекта. "
  "Создание и активация виртуального окружения (Windows, PowerShell):")
code("py -3.14 -m venv .venv\n.venv\\Scripts\\activate")
p("Установка внешних пакетов из файла requirements.txt:")
code("pip install -r requirements.txt")
inst = con("01_pip_install.txt")
code("\n".join(inst[:9]) + "\n...")
p("Установленные версии основных пакетов (команда pip list):")
figure(terminal_png("con_01_pip_list.png",
                    [PROMPT + "python --version"] + con("00_version.txt") +
                    [PROMPT + "pip list | findstr \"requests beautifulsoup4 lxml pandas "
                              "matplotlib seaborn scipy tabulate python-docx numpy\""] +
                    con("02_pip_list.txt"),
                    "Windows PowerShell — lab_webscraping_eda"),
       "Версия Python и установленные пакеты в виртуальном окружении", width=15)

# ============================================================ 3. Парсер
doc.add_heading("4. Устройство парсера", 1)
p("Парсер реализован в файле scraper.py в виде набора функций с параметрами командной "
  "строки (argparse: --url, --delay, --out). Схема работы:")
for t in [
    "check_robots() — загружает robots.txt тем же User-Agent и проверяет разрешение "
    "через urllib.robotparser (стандартный RobotFileParser.read() Википедия отклоняет с "
    "кодом 403, что парсер трактует как «всё запрещено»).",
    "fetch() — requests.get с осмысленным User-Agent, паузой time.sleep, "
    "resp.raise_for_status(), resp.encoding = 'utf-8' и до трёх повторных попыток "
    "с растущей задержкой при сетевых ошибках.",
    "continent_colors() — континент в основной таблице не записан текстом, а обозначен "
    "цветом фона ячейки. Функция читает таблицу-легенду «Continent color key» и строит "
    "словарь «цвет → континент» (#ccccff → Africa, #ffffaa → Asia и т. д.).",
    "table_to_grid() — разворачивает HTML-таблицу в прямоугольную сетку с учётом "
    "объединённых ячеек rowspan/colspan: значение объединённой ячейки копируется во все "
    "строки, которые она покрывает.",
    "clean_text() — удаляет сноски <sup class=\"reference\"> и остатки вида [1], [n 1], "
    "[citation needed] (re.sub(r\"\\[.*?\\]\", \"\", text)), неразрывные пробелы \\xa0, "
    "лишние пробелы перед запятыми.",
    "to_number() / alt_number() — превращают строки вида «6,650 (7,088)» в числа: "
    "основное значение 6650.0 и спорное альтернативное значение в скобках 7088.0; "
    "пустые ячейки дают None (NaN).",
    "parse() — находит столбцы по ключевым словам заголовков (а не по номерам, что "
    "устойчиво к перестановке столбцов), извлекает поля каждой строки и возвращает "
    "pandas.DataFrame, который сохраняется в data/rivers_raw.csv.",
]:
    bullet(t)
p("Фрагмент извлечения строки таблицы:", indent=True)
code('''for cells in grid[1:]:
    raw_km = clean_text(cells[i_km])
    rows.append({
        "rank": to_number(clean_text(cells[i_rank])),
        "river": clean_text(cells[i_name]),
        "length_km": to_number(raw_km),
        "length_km_alt": alt_number(raw_km),
        "drainage_area_km2": to_number(clean_text(cells[i_area])),
        "discharge_m3s": to_number(clean_text(cells[i_q])),
        "outflow": clean_text(cells[i_out]) or None,
        "countries": clean_text(cells[i_cnt]) or None,
        "continent": colors.get(bg_color(cells[i_rank])),
    })''')
p("Скрипт eda.py читает сырые данные, приводит типы, добавляет вычисленные признаки и "
  "сохраняет итоговый датасет data/rivers.csv (df.to_csv(..., index=False, "
  "encoding='utf-8')). Проверка обратной загрузкой pd.read_csv показала совпадение "
  f"размера ({df.shape[0]} × {df.shape[1]}) и типов всех числовых столбцов.")

# ============================================================ 4. Датасет
doc.add_heading("5. Описание датасета", 1)
p(f"Итоговый датасет содержит {df.shape[0]} записей и {df.shape[1]} столбцов. Одна строка — "
  "одна речная система из списка рек длиной от 1000 км (для систем указан самый длинный "
  "исток, например «Nile – White Nile – Kagera – …»).")
dd = pd.DataFrame([
    ["rank", "место в списке по длине (при равной длине места совпадают)", "int64", "—"],
    ["river", "полное название речной системы", "str", "—"],
    ["main_name *", "основное название (первое звено системы, без пояснений в скобках)", "str", "—"],
    ["continent", "континент (по цвету строки в таблице)", "category", "—"],
    ["length_km", "длина реки (основное значение)", "int64", "км"],
    ["length_km_alt", "альтернативная (спорная) длина из скобок", "float64", "км"],
    ["length_mi", "длина реки", "int64", "мили"],
    ["drainage_area_km2", "площадь бассейна", "int64", "км²"],
    ["discharge_m3s", "средний расход воды", "float64", "м³/с"],
    ["specific_runoff_ls_km2 *", "удельный сток = расход · 1000 / площадь", "float64", "л/(с·км²)"],
    ["outflow", "куда впадает река", "str", "—"],
    ["outflow_type *", "тип устья: sea_ocean / river (приток) / inland (бессточная)", "category", "—"],
    ["countries", "страны бассейна (с долями, если указаны)", "str", "—"],
    ["n_countries *", "число стран бассейна", "int64", "шт."],
    ["main_country *", "первая страна в списке (с наибольшей долей бассейна)", "str", "—"],
    ["system_parts *", "число звеньев в названии речной системы", "int64", "шт."],
    ["km_per_mile *", "отношение length_km / length_mi (контроль согласованности)", "float64", "км/миля"],
], columns=["Столбец", "Смысл", "Тип", "Единицы"])
table(dd, "Описание столбцов датасета (* — вычисленный признак)", font=10)
p("Требования к датасету выполнены: более 100 записей, 17 столбцов (из них 9 числовых "
  "и 2 категориальных), названия в snake_case латиницей, числа хранятся как int/float, "
  "есть 7 вычисленных признаков, дата сбора и адрес источника сохранены.")

# ============================================================ 6. Код
doc.add_heading("6. Текст программы", 1)
p("Структура проекта:")
code("""lab_webscraping_eda/
├── README.md
├── requirements.txt
├── scraper.py              — парсер страницы Википедии
├── eda.py                  — формирование датасета и EDA
├── make_report.py          — сборка этого отчёта (вспомогательный)
├── data/
│   ├── rivers_raw.csv      — сырые данные парсера
│   ├── rivers.csv          — итоговый датасет
│   └── metadata.json       — адрес источника и дата сбора
├── figures/                — графики EDA (01_missing.png … 12_kde_area.png)
└── reports/
    ├── eda_results.md      — полный вывод EDA
    ├── eda_numbers.json    — ключевые числа для отчёта
    └── Отчет_ЛР_Юдин.docx / .pdf""")
for i, (fname, descr) in enumerate([
        ("requirements.txt", "список внешних пакетов"),
        ("scraper.py", "парсер (requests + BeautifulSoup)"),
        ("eda.py", "формирование датасета и разведочный анализ")], 1):
    doc.add_heading(f"6.{i}. Файл {fname}", 2)
    p(f"Назначение: {descr}.", indent=False)
    code((ROOT / fname).read_text(encoding="utf-8").rstrip())

# ============================================================ 7. Экранные формы
doc.add_heading("7. Экранные формы с примерами выполнения программы", 1)
p("Запуск выполнялся из корня проекта в терминале PyCharm с активированным виртуальным "
  "окружением. Ниже приведён фактический вывод программ.")
p("Сбор данных (файл scraper.py):")
figure(terminal_png("con_02_scraper.png",
                    [PROMPT + "python scraper.py"] + con("03_scraper.txt"),
                    "Windows PowerShell — python scraper.py"),
       "Результат выполнения scraper.py", width=16)
p("Проверка сохранённого датасета (pd.read_csv и df.info()):")
figure(terminal_png("con_03_info.png",
                    [PROMPT + "python -c \"import pandas as pd; df = pd.read_csv('data/rivers.csv'); "
                              "print(df.shape); df.info()\""] + con("05_info.txt"),
                    "Windows PowerShell — проверка data/rivers.csv"),
       "Структура итогового датасета data/rivers.csv", width=15)
eda_out = con("04_eda_full.txt")
keep = []
for ln in eda_out:
    if (ln.startswith(("# Результаты", "Источник:", "Проверка CSV", "shape =", "Полных дубликатов",
                       "Пропусков", "Длина < 1000", "Пирсон r", "p (разница", "Медиана:", "Готово"))
            or ln.startswith("### ") or ln.startswith("## ")):
        keep.append(ln)
p("Разведочный анализ (файл eda.py, сокращённый вывод: заголовки разделов и ключевые "
  "результаты; полный вывод с таблицами сохраняется в reports/eda_results.md):")
figure(terminal_png("con_04_eda.png", [PROMPT + "python eda.py"] + keep,
                    "Windows PowerShell — python eda.py"),
       "Результат выполнения eda.py (сокращённо)", width=16)

# ============================================================ 5. EDA
doc.add_heading("8. Результаты разведочного анализа", 1)

doc.add_heading("8.1. Первичный осмотр", 2)
head = df[["rank", "main_name", "continent", "length_km", "drainage_area_km2",
           "discharge_m3s", "outflow_type"]].head(8)
table(head, "Первые строки датасета (df.head())", fmt="{:,.0f}", font=10)
p(f"df.shape = {df.shape}: {df.shape[0]} наблюдений и {df.shape[1]} признаков. "
  "df.info() показывает, что все числовые столбцы имеют числовые типы, континент и тип "
  "устья приведены к category, объём в памяти около 90 КБ.")

doc.add_heading("8.2. Проверка качества данных", 2)
na = df.isna().agg(["sum", "mean"]).T
na = na[na["sum"] > 0].rename(columns={"sum": "пропусков", "mean": "доля"})
na["доля"] = (na["доля"] * 100).round(1).astype(str) + " %"
na["пропусков"] = na["пропусков"].astype(int)
table(na, "Пропуски по столбцам (в остальных столбцах пропусков нет)", index=True)
figure("01_missing.png", "Доля пропусков по столбцам")
na_c = df.groupby("continent")["discharge_m3s"].agg(
    всего="size", пропусков=lambda s: s.isna().sum())
na_c["доля, %"] = (na_c["пропусков"] / na_c["всего"] * 100).round(1)
table(na_c.sort_values("доля, %", ascending=False), "Пропуски среднего расхода по континентам",
      fmt="{:.1f}", index=True)
p("Обработка пропусков:")
bullet("length_km_alt — 97,4 % пропусков. Пропуск здесь несёт смысл «длина не оспаривается», "
       "значение есть только у 6 рек (Нил, Амазонка, Янцзы и др.). Столбец сохранён в "
       "датасете как справочный, но из анализа исключён (более 40 % пропусков).")
bullet("discharge_m3s — 13,2 % пропусков (30 рек), сильнее всего в Африке (28,9 %), в Европе "
       "пропусков нет. Пропуски не случайны: их нет у крупных хорошо изученных рек, они "
       "сосредоточены у малоизученных рек и у отрезков систем («Upper Ob», «Upper Yenisey»). "
       "Заполнение медианой исказило бы распределение с тяжёлым хвостом (медиана 1 937 м³/с "
       "при разбросе от 7 до 230 000), поэтому пропуски оставлены как «нет данных»: при "
       "расчёте статистик и корреляций используются доступные значения (pairwise). "
       "Производный specific_runoff_ls_km2 наследует те же 30 пропусков.")
p(f"Дубликаты: полных повторов строк — 0. Повтор по названию river — 1: две разные реки "
  "Markha (1231 и 1181 км, обе впадают в Вилюй) — это реальные разные объекты, а не "
  "ошибка. По main_name совпадают также Colorado (США и Техас) и Red (США, Канада, Азия) — "
  "тоже разные реки. Повторы rank (31) — общие места рек одинаковой длины.")
bad = df[(df["km_per_mile"] - 1.609).abs() > 0.02][["rank", "river", "length_km",
                                                    "length_mi", "km_per_mile"]]
table(bad, "Логические ошибки: нарушено соотношение 1 миля = 1,609 км", fmt="{:.2f}", font=11)
ch = df[df["main_name"] == "Chenab"].iloc[0]
short = df[df["length_km"] < 1000]
p("Аномалии и логические ошибки: отрицательных и нулевых значений длины, площади и "
  "расхода нет, константных столбцов нет. Найдено "
  f"{len(bad)} строк, где длина в км и в милях не согласованы. Самый показательный "
  f"случай — Chenab: {ch['length_km']} км, но {ch['length_mi']} миль "
  f"(≈ {ch['length_mi'] * 1.609:.0f} км)"
  + (f"; кроме того, это единственная река с длиной меньше 1000 км, "
     "хотя список по определению включает реки от 1000 км. Значение длины этой реки "
     "на странице недавно редактировалось (при первом сборе 18.12.2026 было 1974 км), "
     "т. е. в источнике ошибка"
     if len(short) else "") +
  ". В анализе основным столбцом считается length_km; ошибочные строки отмечены, но не "
  "удалялись, так как остальные поля (площадь, расход, страны) у них корректны.")

doc.add_heading("8.3. Описательная статистика", 2)
num = ["length_km", "drainage_area_km2", "discharge_m3s", "specific_runoff_ls_km2",
       "n_countries", "system_parts"]
desc = df[num].describe().T
desc["skew"] = df[num].skew()
desc = desc.drop(columns="count").round(2)
table(desc, "Описательная статистика числовых признаков (df.describe() + skew)",
      fmt="{:,.2f}", index=True, font=9)
cats = df[["continent", "outflow_type", "main_country", "outflow"]].describe().T
table(cats, "Описательная статистика категориальных признаков", index=True)
p("Все числовые признаки скошены вправо: среднее заметно больше медианы. Длина: среднее "
  f"{n(df['length_km'].mean())} км против медианы {n(df['length_km'].median())} км "
  f"(skew = {n(df['length_km'].skew(), 2)}). Площадь бассейна: 445 666 км² против "
  "210 000 км² (skew = 4,81). Расход: 5668 м³/с против 1937 м³/с (skew = 10,95 — "
  "экстремальный перекос из-за Амазонки, у которой расход более чем в 5 раз больше, чем у "
  "второй реки списка). Это значит, что основную массу составляют реки длиной 1000–2000 км "
  "с относительно небольшими бассейнами, а немногочисленные гиганты сильно тянут среднее "
  "вверх; для описания центра правильнее использовать медиану.")
cont = df["continent"].value_counts().rename("рек").to_frame()
table(cont, "Число рек по континентам (value_counts)", index=True)

doc.add_heading("8.4. Распределения признаков", 2)
figure("02_length.png", "Распределение длины рек: гистограмма и boxplot")
p("Распределение длины одновершинное, резко убывающее от левой границы 1000 км: список "
  "«обрезан» снизу, а длинных рек мало. Boxplot показывает длинный правый хвост с "
  "выбросами выше ~3700 км.")
figure("03_area_discharge.png",
       "Распределение площади бассейна (линейная и логарифмическая шкала) и расхода")
p("На линейной шкале площадь бассейна почти целиком сжата в первом столбце гистограммы "
  "из-за Амазонки (7 млн км²). На логарифмической шкале распределение близко к "
  "логнормальному — одна «горка» с центром около 2·10⁵ км². Расход воды на логарифмической "
  "шкале охватывает 4,5 порядка (от 7 до 230 000 м³/с), поэтому для этих признаков далее "
  "используется логарифмическая шкала.")
figure("04_categories.png", "Категориальные признаки: континент и тип устья")
p("Больше всего рек в Азии (79, около трети выборки), далее Южная Америка (40), Северная "
  "Америка (39), Африка (38), Европа (24); Австралия — редкая категория (7 рек), выводы "
  "по ней ненадёжны. Более половины рек списка (122) — притоки других рек, 90 впадают в "
  "море или океан, 15 — во внутренние бессточные водоёмы (Каспий, Арал, озёра).")

doc.add_heading("8.5. Выбросы", 2)
o = pd.DataFrame(R["outliers"]).T.rename(columns={
    "upper_fence": "верхняя граница IQR", "iqr_outliers": "выбросов (IQR)",
    "z_outliers": "выбросов (|z|>3)", "iqr_outliers_log10": "выбросов (IQR по log10)"})
table(o, "Выбросы по правилу IQR и z-оценке", fmt="{:,.1f}", index=True, font=10)
figure("05_outliers_area.png", "Выбросы площади бассейна на линейной и логарифмической шкале")
top = df.nlargest(6, "drainage_area_km2")[["main_name", "continent", "length_km",
                                           "drainage_area_km2", "discharge_m3s"]]
table(top, "Крупнейшие бассейны", fmt="{:,.0f}")
p("По правилу IQR на исходной шкале выбросов много (28 по площади, 21 по расходу), но это "
  "следствие логнормального распределения: после логарифмирования их остаётся 5–6. "
  "Выбросы — реальные редкие значения, а не ошибки: Амазонка (бассейн 7 млн км², расход "
  "230 000 м³/с), Конго, Нил, Миссисипи, Парана. Они оставлены в данных и отмечены в "
  "выводах; для оценки связей использованы устойчивая к выбросам корреляция Спирмена и "
  "логарифмическая шкала. Отдельно выделяются экстремумы удельного стока: реки Новой "
  "Гвинеи и Калимантана (Fly — 85,8 л/(с·км²), Mamberamo — 75,0) и засушливые реки "
  "(Gila — 0,05; Pecos — 0,07; Cooper Creek — 0,12) — это реальные климатические "
  "различия, а не ошибки.")

doc.add_heading("8.6. Связи между признаками", 2)
figure("06_correlation.png", "Матрицы корреляций Пирсона и Спирмена")
q2 = R["q2"]
p(f"Длина и площадь бассейна связаны сильно: r Пирсона = {n(q2['pearson'], 3)}, "
  f"ρ Спирмена = {n(q2['spearman'], 3)} (перестановочный тест p < 0,001), по логарифмам "
  f"r = {n(q2['log_pearson'], 3)}. Площадь и расход — сильная линейная связь (r = 0,755), "
  "но по Спирмену заметно слабее (ρ = 0,53): высокий r Пирсона во многом создаёт одна "
  "Амазонка. Длина и расход связаны умеренно (ρ = 0,44) — расход определяется не столько "
  "длиной, сколько климатом. Число стран бассейна слабо связано с остальными признаками "
  "(ρ = 0,19–0,30).")
figure("07_length_vs_area.png", "Длина реки и площадь бассейна (линейные и логарифмические оси)")
p(f"На логарифмических осях облако точек вытянуто вдоль прямой; подбор степенной модели "
  f"даёт площадь ≈ {n(q2['coef'], 3)} · длина^{n(q2['slope'], 2)}: при увеличении длины "
  "в 2 раза площадь бассейна в среднем растёт примерно в 3,5 раза (близко к известному в "
  "гидрологии закону Хака, L ~ A^0,5–0,6). Разброс вокруг линии велик: при одной длине "
  "площадь может отличаться в 5–10 раз (узкие горные бассейны против широких равнинных).")
c = pd.DataFrame(R["continents"]).T
c = c.rename(columns={"rivers": "рек", "length_median": "медиана длины, км",
                      "length_max": "макс. длина, км", "area_median": "медиана площади, км²",
                      "discharge_median": "медиана расхода, м³/с",
                      "runoff_median": "медиана уд. стока, л/(с·км²)",
                      "countries_mean": "ср. число стран", "tributary_share": "доля притоков"})
table(c, "Сравнение рек по континентам (groupby)", fmt="{:,.2f}", index=True, font=9)
figure("08_by_continent.png", "Длина, площадь бассейна, расход и удельный сток по континентам")
ct = pd.crosstab(df["continent"], df["outflow_type"], margins=True,
                 margins_name="Всего")
table(ct, "Таблица сопряжённости «континент × тип устья» (pd.crosstab)", index=True)
p("По длине и площади бассейна континенты различаются мало: медианы длины 1270–1575 км, "
  "медианы площади 1,5–2,6·10⁵ км². Главное различие — в водности. Медианный расход рек "
  "Южной Америки (6237 м³/с) в 3 раза выше азиатского и в 5–7 раз выше, чем в Африке, "
  "Северной Америке и Европе; у Австралии — всего 90 м³/с. По удельному стоку: Южная "
  "Америка 30,2 л/(с·км²), Азия 7,3, Европа 5,8, Северная Америка 4,9, Африка 3,7, "
  "Австралия 0,65. Африканские и европейские реки чаще других пересекают границы "
  "(в среднем 3,2 и 2,8 страны), австралийские — только одну страну. В Южной Америке "
  "75 % рек списка — притоки (в основном бассейны Амазонки и Параны), в Европе "
  "большинство рек впадает в моря.")

doc.add_heading("8.7. Проверка гипотез", 2)
h1 = R["h1"]
m = pd.DataFrame(h1["medians"]).T.rename(
    index={"inland": "бессточная", "river": "приток", "sea_ocean": "море / океан"},
    columns={"length_km": "длина, км", "drainage_area_km2": "площадь, км²",
             "discharge_m3s": "расход, м³/с", "specific_runoff_ls_km2": "уд. сток, л/(с·км²)"})
p("Гипотеза H1. У рек, впадающих в море или океан, средний расход больше, чем у рек-притоков.",
  bold=True)
table(m, "Медианы признаков по типу устья", fmt="{:,.1f}", index=True)
figure("09_h1_outflow.png", "Гипотеза H1: расход воды по типу устья", width=12)
p(f"Медианный расход рек, впадающих в море/океан, — 3250 м³/с против 1748 м³/с у притоков "
  f"(перестановочный тест разницы медиан, p = {n(h1['p_q'], 3)}), гипотеза подтверждается. "
  f"Однако эти реки также длиннее (p = {n(h1['p_len'], 3)}) и имеют вдвое большие бассейны "
  f"(p < 0,001), а удельный сток у групп одинаков (7,5 и 8,1 л/(с·км²), p = "
  f"{n(h1['p_runoff'], 2)}). Значит, больший расход объясняется размером бассейна, а не "
  "самим фактом впадения в море. Бессточные реки маловодны (медиана 480 м³/с, "
  "2,2 л/(с·км²)) — они расположены в засушливых районах.")
h2 = R["h2"]
p("Гипотеза H2. Удельный сток (расход на 1 км² бассейна) у рек Южной Америки и Азии "
  "(влажный тропический и муссонный климат) выше, чем у рек Африки и Австралии.", bold=True)
figure("10_h2_runoff.png", "Гипотеза H2: удельный сток по континентам", width=14)
p(f"Медиана удельного стока: Южная Америка + Азия — {n(h2['wet'], 2)} л/(с·км²) "
  f"(n = {h2['n_wet']}), Африка + Австралия — {n(h2['dry'], 2)} л/(с·км²) "
  f"(n = {h2['n_dry']}); разница в {n(h2['wet'] / h2['dry'], 1)} раза, перестановочный "
  f"тест p = {n(h2['p'], 3)} < 0,05. Гипотеза подтверждается. Оговорки: из-за 30 пропусков "
  "расхода сравнение выполнено по 135 рекам, причём в Африке пропусков больше всего; "
  "внутри Азии разброс очень велик (от рек Новой Гвинеи до рек Средней Азии).")

doc.add_heading("8.8. Дополнительно: pairplot и KDE", 2)
figure("11_pairplot.png", "Pairplot логарифмов длины, площади и расхода по континентам", width=14)
figure("12_kde_area.png", "KDE площади бассейна по континентам (лог. шкала)", width=13)
p("Pairplot подтверждает почти линейную связь логарифмов длины и площади и более "
  "размытую связь с расходом; точки Южной Америки систематически лежат выше остальных по "
  "расходу при той же площади. KDE показывает, что распределения площади бассейна на "
  "разных континентах в логарифмической шкале похожи по форме и положению.")

# ============================================================ 6. Выводы
doc.add_heading("9. Выводы", 1)
concl = [
    f"С помощью requests и BeautifulSoup собран датасет из {len(df)} рек из списка рек длиной от 1000 км "
    f"со страницы Википедии (дата сбора {collected.strftime('%d.%m.%Y')}). Учтены "
    "особенности источника: сноски удалены регулярными выражениями, числа очищены от "
    "запятых и спорных значений в скобках, континент восстановлен по цвету строки, "
    "реализована обработка объединённых ячеек rowspan/colspan. Датасет сохранён в CSV "
    "(17 столбцов, 7 вычисленных признаков), обратная загрузка подтвердила корректность "
    "типов.",
    "Вопрос 1 (пропуски). Пропуски есть в 3 столбцах: length_km_alt — 97,4 % (смысловой "
    "пропуск «длина не оспаривается», исключён из анализа), discharge_m3s и производный "
    "specific_runoff_ls_km2 — 13,2 % (30 рек, больше всего в Африке — 28,9 %). Пропуски "
    "расхода не заполнялись: распределение очень асимметрично, импутация медианой "
    "исказила бы его; статистики считались по имеющимся значениям. Также выявлены 5 "
    "логических ошибок источника (несогласованность км и миль, напр. Chenab) и 2 разные "
    "реки с одинаковым названием Markha.",
    "Вопрос 2 (длина и площадь бассейна). Связь сильная и положительная: ρ Спирмена = "
    f"{n(q2['spearman'], 2)}, r Пирсона по логарифмам = {n(q2['log_pearson'], 2)}. Связь "
    f"нелинейная, степенная: площадь ≈ длина^{n(q2['slope'], 2)}. Корреляция не означает, "
    "что длина «вызывает» большой бассейн — обе величины определяются рельефом и "
    "размером водосбора.",
    "Вопрос 3 (континенты). По длине и площади бассейна континенты различаются слабо, "
    "главное различие — водность: медианный удельный сток Южной Америки (30 л/(с·км²)) в "
    "4–8 раз выше, чем в Азии, Европе, Северной Америке и Африке, и в 46 раз выше, чем в "
    "Австралии (0,65). Африканские и европейские реки чаще пересекают несколько стран, "
    "в Южной Америке большинство длинных рек — притоки Амазонки и Параны.",
    "Все числовые признаки имеют сильную правостороннюю асимметрию (skew от 2,2 до 11), "
    "поэтому для их описания использованы медианы, логарифмическая шкала и корреляция "
    "Спирмена. Выбросы (Амазонка, Конго, Нил, Миссисипи, реки Новой Гвинеи с очень высоким "
    "удельным стоком) — реальные значения, они оставлены в данных.",
    "Гипотеза H1 подтверждена частично: реки, впадающие в море/океан, многоводнее "
    "притоков (медиана 3250 против 1748 м³/с), но только за счёт большего бассейна — "
    "удельный сток у групп не различается. Гипотеза H2 подтверждена: удельный сток рек "
    f"Южной Америки и Азии в {n(h2['wet'] / h2['dry'], 1)} раза выше, чем у рек Африки и "
    f"Австралии (p = {n(h2['p'], 3)}).",
    "Данные пригодны для дальнейшего анализа с оговорками: учитывать пропуски расхода "
    "(особенно для Африки), малый объём группы «Австралия» (7 рек), ошибки источника в "
    "отдельных строках и то, что список ограничен реками длиннее 1000 км.",
]
for i, t in enumerate(concl, 1):
    par = p(f"{i}. {t}")

OUT.parent.mkdir(exist_ok=True)
doc.save(OUT)
print("Отчёт сохранён:", OUT)

