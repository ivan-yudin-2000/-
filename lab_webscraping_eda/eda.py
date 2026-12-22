
from __future__ import annotations

import json
import re
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import seaborn as sns

ROOT = Path(__file__).parent
RAW = ROOT / "data" / "rivers_raw.csv"
CLEAN = ROOT / "data" / "rivers.csv"
FIG = ROOT / "figures"
REP = ROOT / "reports"
FIG.mkdir(exist_ok=True)
REP.mkdir(exist_ok=True)

sns.set_theme(style="whitegrid")
plt.rcParams["figure.dpi"] = 110
RNG = np.random.default_rng(42)
CONT_ORDER = ["Asia", "South America", "North America", "Africa", "Europe", "Australia"]
PALETTE = dict(zip(CONT_ORDER, sns.color_palette("tab10", 6)))

out: list[str] = []
results: dict = {}          # ключевые числа -> reports/eda_numbers.json (для отчёта)


def md(text: str = "") -> None:
    print(text)
    out.append(text)


def table(df, floatfmt: str = ".2f") -> None:
    if isinstance(df, pd.Series):
        df = df.to_frame()
    md(df.to_markdown(floatfmt=floatfmt))
    md()


def savefig(name: str, caption: str) -> None:
    plt.tight_layout()
    plt.savefig(FIG / name, bbox_inches="tight")
    plt.close("all")
    md(f"![{caption}](../figures/{name})")
    md(f"*{caption}*")
    md()


def perm_p_corr(x, y, n=10000) -> float:
    """Перестановочный тест для ρ Спирмена (двусторонний p-value)."""
    rx, ry = pd.Series(x).rank().values, pd.Series(y).rank().values
    obs = np.corrcoef(rx, ry)[0, 1]
    null = np.array([np.corrcoef(rx, RNG.permutation(ry))[0, 1] for _ in range(n)])
    return float((np.abs(null) >= abs(obs)).mean())


def perm_p_median(a, b, n=10000) -> float:
    """Перестановочный тест разницы медиан."""
    a, b = np.asarray(a), np.asarray(b)
    obs = abs(np.median(a) - np.median(b))
    pooled = np.concatenate([a, b])
    cnt = 0
    for _ in range(n):
        RNG.shuffle(pooled)
        cnt += abs(np.median(pooled[:len(a)]) - np.median(pooled[len(a):])) >= obs
    return cnt / n


def outflow_type(text: str) -> str:
    t = text.lower()
    if re.search(r"lake|lop nur|aral|caspian|okavango", t):
        return "inland"                     # бессточная область / озеро
    if re.search(r"ocean|sea\b|gulf|bay|channel|estuary|río de la plata|mediterranean", t):
        return "sea_ocean"
    return "river"                          # приток другой реки


# =================================================== Формирование ===
raw = pd.read_csv(RAW)
df = raw.copy()

# --- вычисленные признаки
df["main_name"] = df["river"].str.split(r"\s[–-]\s").str[0].str.replace(r"\s*\(.*\)", "", regex=True)
df["system_parts"] = df["river"].str.count(r"\s[–-]\s") + 1
df["n_countries"] = df["countries"].str.split(",").str.len()
df["main_country"] = (df["countries"].str.split(",").str[0]
                      .str.replace(r"\s*\(.*\)", "", regex=True).str.strip())
df["outflow_type"] = df["outflow"].map(outflow_type)
df["specific_runoff_ls_km2"] = (df["discharge_m3s"] * 1000 / df["drainage_area_km2"]).round(2)
df["km_per_mile"] = (df["length_km"] / df["length_mi"]).round(4)

# --- типы
df["rank"] = df["rank"].astype("int64")
for c in ["length_km", "length_mi", "drainage_area_km2"]:
    df[c] = df[c].astype("int64")
df["system_parts"] = df["system_parts"].astype("int64")
df["n_countries"] = df["n_countries"].astype("int64")
for c in ["continent", "outflow_type"]:
    df[c] = df[c].astype("category")

cols = ["rank", "river", "main_name", "continent", "length_km", "length_km_alt", "length_mi",
        "drainage_area_km2", "discharge_m3s", "specific_runoff_ls_km2", "outflow",
        "outflow_type", "countries", "n_countries", "main_country", "system_parts",
        "km_per_mile"]
df = df[cols]
df.to_csv(CLEAN, index=False, encoding="utf-8")
back = pd.read_csv(CLEAN)
dfp = df.assign(continent=df["continent"].astype(str))   # для графиков

meta = json.loads((ROOT / "data" / "metadata.json").read_text(encoding="utf-8"))
md("# Результаты EDA — вариант 8 «Реки мира по длине» (сгенерировано eda.py)")
md()
md(f"Источник: {meta['source']}; дата сбора: {meta['collected_at']}.")
md()
md(f"Проверка CSV: до записи {df.shape}, после чтения {back.shape}; "
   f"числовые типы совпадают: "
   f"{all(back[c].dtype == df[c].dtype for c in df.select_dtypes('number').columns)}")
md()

# =================================================== 3.1 Первичный осмотр
md("## 3.1 Первичный осмотр")
md(f"shape = {df.shape}; одна строка = одна речная система (река с самым длинным истоком).")
md()
table(df[["rank", "main_name", "continent", "length_km", "drainage_area_km2",
          "discharge_m3s", "outflow_type", "n_countries"]].head(10), ".1f")
info = pd.DataFrame({"dtype": df.dtypes.astype(str), "non_null": df.notna().sum(),
                     "unique": df.nunique()})
table(info)
md(f"Память: {df.memory_usage(deep=True).sum() / 1024:.1f} КБ")
md()

# =================================================== 3.2 Качество
md("## 3.2 Качество данных")
na = pd.DataFrame({"missing": df.isna().sum(), "share": df.isna().mean()})
table(na[na["missing"] > 0], ".3f")
results["na"] = na[na["missing"] > 0].round(3).to_dict()

md("Пропуски расхода по континентам:")
na_cont = df.groupby("continent", observed=True)["discharge_m3s"].agg(
    total="size", missing=lambda s: s.isna().sum())
na_cont["share"] = na_cont["missing"] / na_cont["total"]
table(na_cont, ".3f")
md("Реки без данных о расходе (первые 10 по длине):")
table(df.loc[df["discharge_m3s"].isna(), ["rank", "main_name", "continent", "length_km",
                                          "drainage_area_km2"]].head(10))
plt.figure(figsize=(7, 3.5))
s = df.isna().mean().sort_values(ascending=False)
s = s[s > 0]
sns.barplot(x=s.values * 100, y=s.index, color="#C44E52")
for i, v in enumerate(s.values):
    plt.text(v * 100 + 1, i, f"{v:.1%}", va="center")
plt.xlabel("Доля пропусков, %")
plt.ylabel("Столбец")
plt.xlim(0, 110)
plt.title("Доля пропусков по столбцам")
savefig("01_missing.png", "Рис. 1. Доля пропусков по столбцам")

md(f"Полных дубликатов: {df.duplicated().sum()}; дубликатов по river: "
   f"{df['river'].duplicated().sum()}; по main_name: {df['main_name'].duplicated().sum()}")
md()
table(df[df["main_name"].duplicated(keep=False)][["rank", "river", "length_km",
                                                    "outflow", "countries"]])
md(f"Повторяющихся значений rank (общие места при равной длине): "
   f"{df['rank'].duplicated().sum()}")
md()
md("Проверка согласованности: отношение км / мили (должно быть ≈ 1,609)")
table(df["km_per_mile"].describe())
bad = df[(df["km_per_mile"] - 1.609).abs() > 0.02]
md("Строки с нарушенным соотношением:")
table(bad[["rank", "river", "length_km", "length_mi", "km_per_mile"]])
results["bad_ratio"] = bad[["river", "length_km", "length_mi"]].to_dict("records")
md(f"Длина < 1000 км: {(df['length_km'] < 1000).sum()} (по определению списка все ≥ 1000 км); "
   f"неположительные площадь/расход: {(df['drainage_area_km2'] <= 0).sum()}/"
   f"{(df['discharge_m3s'] <= 0).sum()}")
md("Константные столбцы: " + str([c for c in df.columns if df[c].nunique(dropna=False) == 1]))
md()

# =================================================== 3.3 Описательная статистика
md("## 3.3 Описательная статистика")
num = ["length_km", "drainage_area_km2", "discharge_m3s", "specific_runoff_ls_km2",
       "n_countries", "system_parts"]
desc = df[num].describe().T
desc["skew"] = df[num].skew()
table(desc)
results["describe"] = desc.round(2).to_dict("index")
table(df[["continent", "outflow_type", "main_country", "outflow"]].describe().T)
md("Континенты:")
table(df["continent"].value_counts().rename("rivers"))
md("Тип устья:")
table(df["outflow_type"].value_counts().rename("rivers"))
md("Страна с наибольшей долей бассейна (топ-10):")
table(df["main_country"].value_counts().head(10).rename("rivers"))

# =================================================== 3.4 Распределения
md("## 3.4 Распределения признаков")
fig, ax = plt.subplots(1, 2, figsize=(11, 4))
sns.histplot(df["length_km"], bins=30, ax=ax[0], color="#4C72B0")
ax[0].set(title="Длина реки", xlabel="Длина, км", ylabel="Число рек")
sns.boxplot(x=df["length_km"], ax=ax[1], color="#4C72B0")
ax[1].set(title="Boxplot длины", xlabel="Длина, км")
savefig("02_length.png", "Рис. 2. Распределение длины рек")

fig, ax = plt.subplots(1, 3, figsize=(15, 4))
sns.histplot(df["drainage_area_km2"], bins=30, ax=ax[0], color="#55A868")
ax[0].set(title="Площадь бассейна (линейная шкала)", xlabel="Площадь, км²", ylabel="Число рек")
sns.histplot(df["drainage_area_km2"], bins=30, log_scale=True, ax=ax[1], color="#55A868")
ax[1].set(title="Площадь бассейна (лог. шкала)", xlabel="Площадь, км²", ylabel="Число рек")
sns.histplot(df["discharge_m3s"].dropna(), bins=30, log_scale=True, ax=ax[2], color="#8172B2")
ax[2].set(title="Средний расход (лог. шкала)", xlabel="Расход, м³/с", ylabel="Число рек")
savefig("03_area_discharge.png", "Рис. 3. Распределение площади бассейна и расхода воды")

fig, ax = plt.subplots(1, 2, figsize=(11, 4))
sns.countplot(y="continent", data=dfp, order=CONT_ORDER, ax=ax[0], hue="continent",
              palette=PALETTE, legend=False)
ax[0].set(title="Число рек по континентам", xlabel="Число рек", ylabel="Континент")
sns.countplot(y="outflow_type", data=df, ax=ax[1], color="#937860",
              order=df["outflow_type"].value_counts().index)
ax[1].set(title="Тип устья", xlabel="Число рек", ylabel="")
ax[1].set_yticks(range(3))
ax[1].set_yticklabels({"river": "приток реки", "sea_ocean": "море / океан",
                       "inland": "бессточная / озеро"}[t] for t in
                      df["outflow_type"].value_counts().index)
savefig("04_categories.png", "Рис. 4. Категориальные признаки: континент и тип устья")

# =================================================== 3.5 Выбросы
md("## 3.5 Выбросы")
rows = []
for c in ["length_km", "drainage_area_km2", "discharge_m3s", "specific_runoff_ls_km2"]:
    x = df[c].dropna()
    q1, q3 = x.quantile([.25, .75])
    iqr = q3 - q1
    lo, hi = q1 - 1.5 * iqr, q3 + 1.5 * iqr
    z = (x - x.mean()) / x.std()
    lx = np.log10(x)
    lq1, lq3 = lx.quantile([.25, .75])
    rows.append({"column": c, "Q1": q1, "Q3": q3, "upper_fence": hi,
                 "iqr_outliers": int(((x < lo) | (x > hi)).sum()),
                 "z_outliers": int((z.abs() > 3).sum()),
                 "iqr_outliers_log10": int(((lx < lq1 - 1.5 * (lq3 - lq1)) |
                                            (lx > lq3 + 1.5 * (lq3 - lq1))).sum())})
out_tab = pd.DataFrame(rows).set_index("column")
table(out_tab, ".1f")
results["outliers"] = out_tab.to_dict("index")
md("Топ-8 по площади бассейна:")
table(df.nlargest(8, "drainage_area_km2")[["main_name", "continent", "length_km",
                                           "drainage_area_km2", "discharge_m3s"]])
md("Топ-8 по расходу:")
table(df.nlargest(8, "discharge_m3s")[["main_name", "continent", "length_km",
                                       "drainage_area_km2", "discharge_m3s"]])
md("Экстремумы удельного стока:")
table(pd.concat([df.nlargest(5, "specific_runoff_ls_km2"),
                 df.nsmallest(5, "specific_runoff_ls_km2")])
      [["main_name", "continent", "drainage_area_km2", "discharge_m3s",
        "specific_runoff_ls_km2"]])
fig, ax = plt.subplots(1, 2, figsize=(12, 4))
sns.boxplot(x=df["drainage_area_km2"], ax=ax[0], color="#55A868")
ax[0].set(title="Площадь бассейна, линейная шкала", xlabel="Площадь, км²")
sns.boxplot(x=df["drainage_area_km2"], ax=ax[1], color="#55A868", log_scale=True)
ax[1].set(title="Площадь бассейна, лог. шкала", xlabel="Площадь, км²")
savefig("05_outliers_area.png", "Рис. 5. Выбросы площади бассейна на линейной и логарифмической шкале")

# =================================================== 3.6 Связи
md("## 3.6 Связи между признаками")
corr_cols = ["length_km", "drainage_area_km2", "discharge_m3s", "n_countries", "system_parts"]
pear = df[corr_cols].corr()
spear = df[corr_cols].corr(method="spearman")
logs = np.log10(df[["length_km", "drainage_area_km2", "discharge_m3s"]]).corr()
md("Пирсон (исходные значения):")
table(pear, ".3f")
md("Спирмен:")
table(spear, ".3f")
md("Пирсон по log10:")
table(logs, ".3f")
fig, ax = plt.subplots(1, 2, figsize=(13, 5))
sns.heatmap(pear, annot=True, fmt=".2f", cmap="coolwarm", vmin=-1, vmax=1, ax=ax[0])
ax[0].set_title("Корреляция Пирсона")
sns.heatmap(spear, annot=True, fmt=".2f", cmap="coolwarm", vmin=-1, vmax=1, ax=ax[1])
ax[1].set_title("Корреляция Спирмена")
savefig("06_correlation.png", "Рис. 6. Матрицы корреляций числовых признаков")

# --- Вопрос 2: длина и площадь бассейна
md("### Вопрос 2. Связь длины реки и площади бассейна")
r_p = df["length_km"].corr(df["drainage_area_km2"])
r_s = df["length_km"].corr(df["drainage_area_km2"], method="spearman")
r_log = np.corrcoef(np.log10(df["length_km"]), np.log10(df["drainage_area_km2"]))[0, 1]
b, a = np.polyfit(np.log10(df["length_km"]), np.log10(df["drainage_area_km2"]), 1)
p = perm_p_corr(df["length_km"], df["drainage_area_km2"])
md(f"Пирсон r = {r_p:.3f}; Спирмен ρ = {r_s:.3f} (p = {p:.4f}); Пирсон по log10 = {r_log:.3f}; "
   f"степенная модель: area ≈ {10 ** a:.3g} · length^{b:.2f}")
md()
results["q2"] = {"pearson": r_p, "spearman": r_s, "p": p, "log_pearson": r_log, "slope": b,
                 "coef": 10 ** a}
fig, ax = plt.subplots(1, 2, figsize=(13, 5))
sns.scatterplot(data=dfp, x="length_km", y="drainage_area_km2", hue="continent",
                hue_order=CONT_ORDER, palette=PALETTE, ax=ax[0], s=30)
ax[0].set(title="Линейные шкалы", xlabel="Длина, км", ylabel="Площадь бассейна, км²")
for _, r in df.nlargest(4, "drainage_area_km2").iterrows():
    ax[0].annotate(r["main_name"], (r["length_km"], r["drainage_area_km2"]), fontsize=8,
                   xytext=(-4, 4), textcoords="offset points", ha="right")
sns.scatterplot(data=dfp, x="length_km", y="drainage_area_km2", hue="continent",
                hue_order=CONT_ORDER, palette=PALETTE, ax=ax[1], s=30, legend=False)
xs = np.linspace(df["length_km"].min(), df["length_km"].max(), 100)
ax[1].plot(xs, 10 ** a * xs ** b, "r--", lw=1.2, label=f"area ~ length^{b:.2f}")
ax[1].set(xscale="log", yscale="log", title="Логарифмические шкалы",
          xlabel="Длина, км", ylabel="Площадь бассейна, км²")
ax[1].legend()
savefig("07_length_vs_area.png", "Рис. 7. Длина реки и площадь бассейна")

# --- Вопрос 3: континенты
md("### Вопрос 3. Чем различаются реки по континентам")
agg = df.groupby("continent", observed=True).agg(
    rivers=("rank", "size"),
    length_median=("length_km", "median"),
    length_max=("length_km", "max"),
    area_median=("drainage_area_km2", "median"),
    discharge_median=("discharge_m3s", "median"),
    runoff_median=("specific_runoff_ls_km2", "median"),
    countries_mean=("n_countries", "mean"),
    tributary_share=("outflow_type", lambda s: (s == "river").mean()),
).reindex(CONT_ORDER)
table(agg, ".2f")
results["continents"] = agg.round(2).to_dict("index")
md("Тип устья × континент:")
table(pd.crosstab(df["continent"], df["outflow_type"], margins=True).reindex(CONT_ORDER + ["All"]),
      ".0f")
fig, ax = plt.subplots(2, 2, figsize=(13, 9))
for axis, (c, title, lbl, log) in zip(ax.flat, [
        ("length_km", "Длина", "Длина, км", False),
        ("drainage_area_km2", "Площадь бассейна", "Площадь, км²", True),
        ("discharge_m3s", "Средний расход", "Расход, м³/с", True),
        ("specific_runoff_ls_km2", "Удельный сток", "Удельный сток, л/(с·км²)", True)]):
    sns.boxplot(data=dfp, x="continent", y=c, order=CONT_ORDER, ax=axis, hue="continent",
                palette=PALETTE, legend=False, log_scale=log)
    axis.set(title=title + (" (лог. шкала)" if log else ""), xlabel="", ylabel=lbl)
    axis.tick_params(axis="x", rotation=20)
savefig("08_by_continent.png", "Рис. 8. Распределение признаков рек по континентам")

# =================================================== Гипотезы
md("## Гипотезы")
md("### H1. У рек, впадающих в море/океан, расход больше, чем у рек-притоков")
sea = df[df["outflow_type"] == "sea_ocean"]
trib = df[df["outflow_type"] == "river"]
g = df.groupby("outflow_type", observed=True)[["length_km", "drainage_area_km2",
                                               "discharge_m3s", "specific_runoff_ls_km2"]].median()
table(g)
p_len = perm_p_median(sea["length_km"], trib["length_km"])
p_q = perm_p_median(sea["discharge_m3s"].dropna(), trib["discharge_m3s"].dropna())
p_a = perm_p_median(sea["drainage_area_km2"], trib["drainage_area_km2"])
p_r = perm_p_median(sea["specific_runoff_ls_km2"].dropna(),
                    trib["specific_runoff_ls_km2"].dropna())
md(f"p (разница медиан длины) = {p_len:.4f}; p (площади) = {p_a:.4f}; p (расхода) = {p_q:.4f}; "
   f"p (удельного стока) = {p_r:.4f}")
md()
results["h1"] = {"medians": g.round(2).to_dict("index"), "p_len": p_len, "p_area": p_a,
                 "p_q": p_q, "p_runoff": p_r}
plt.figure(figsize=(8, 4.5))
sns.boxplot(data=df[df["outflow_type"] != "inland"], x="outflow_type", y="discharge_m3s",
            order=["sea_ocean", "river"], log_scale=True, color="#8DA0CB")
plt.xticks([0, 1], ["море / океан", "приток реки"])
plt.xlabel("Тип устья")
plt.ylabel("Средний расход, м³/с (лог. шкала)")
plt.title("H1: расход воды по типу устья")
savefig("09_h1_outflow.png", "Рис. 9. Гипотеза H1: расход у рек, впадающих в море, и у притоков")

md("### H2. Удельный сток (расход на 1 км² бассейна) у рек Южной Америки и Азии выше, "
   "чем у рек Африки и Австралии")
wet = df[df["continent"].isin(["South America", "Asia"])]["specific_runoff_ls_km2"].dropna()
dry = df[df["continent"].isin(["Africa", "Australia"])]["specific_runoff_ls_km2"].dropna()
p_h2 = perm_p_median(wet, dry)
md(f"Медиана: Южная Америка + Азия = {wet.median():.2f} л/(с·км²) (n={len(wet)}); "
   f"Африка + Австралия = {dry.median():.2f} (n={len(dry)}); p = {p_h2:.4f}")
md()
results["h2"] = {"wet": wet.median(), "dry": dry.median(), "n_wet": len(wet),
                 "n_dry": len(dry), "p": p_h2}
plt.figure(figsize=(8, 4.5))
sns.stripplot(data=dfp, x="continent", y="specific_runoff_ls_km2", order=CONT_ORDER,
              hue="continent", palette=PALETTE, legend=False, alpha=.6, jitter=.25)
sns.pointplot(data=dfp, x="continent", y="specific_runoff_ls_km2", order=CONT_ORDER,
              estimator="median", errorbar=None, color="black", markers="D", linestyles="")
plt.yscale("log")
plt.xlabel("Континент")
plt.ylabel("Удельный сток, л/(с·км²), лог. шкала")
plt.title("H2: удельный сток по континентам (ромб — медиана)")
plt.xticks(rotation=20)
savefig("10_h2_runoff.png", "Рис. 10. Гипотеза H2: удельный сток по континентам")

# =================================================== Дополнительно
md("## Дополнительно: pairplot и KDE")
pp = df[["length_km", "drainage_area_km2", "discharge_m3s", "continent"]].dropna().copy()
for c in ["length_km", "drainage_area_km2", "discharge_m3s"]:
    pp["log10_" + c] = np.log10(pp.pop(c))
gp = sns.pairplot(pp, hue="continent", hue_order=CONT_ORDER, palette=PALETTE,
                  corner=True, plot_kws={"s": 15, "alpha": .7})
gp.figure.suptitle("Попарные распределения (log10)", y=1.02)
gp.savefig(FIG / "11_pairplot.png", bbox_inches="tight")
plt.close("all")
md("![Pairplot](../figures/11_pairplot.png)")
md("*Рис. 11. Pairplot логарифмов числовых признаков по континентам*")
md()
plt.figure(figsize=(8, 4.5))
sns.kdeplot(data=dfp, x="drainage_area_km2", hue="continent", hue_order=CONT_ORDER,
            palette=PALETTE, log_scale=True, common_norm=False)
plt.xlabel("Площадь бассейна, км² (лог. шкала)")
plt.ylabel("Плотность")
plt.title("KDE площади бассейна по континентам")
savefig("12_kde_area.png", "Рис. 12. Плотность распределения площади бассейна по континентам")

(REP / "eda_results.md").write_text("\n".join(out), encoding="utf-8")
(REP / "eda_numbers.json").write_text(json.dumps(results, ensure_ascii=False, indent=2,
                                                 default=float), encoding="utf-8")
print("\nГотово: data/rivers.csv, figures/, reports/eda_results.md")
