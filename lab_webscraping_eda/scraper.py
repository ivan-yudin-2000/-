
from __future__ import annotations

import argparse
import json
import logging
import re
import time
from datetime import datetime
from pathlib import Path
from urllib.robotparser import RobotFileParser

import pandas as pd
import requests
from bs4 import BeautifulSoup, Tag

ROOT = Path(__file__).resolve().parent          # папка проекта (не зависит от рабочей папки)
DEFAULT_URL = "https://en.wikipedia.org/wiki/List_of_rivers_by_length"
USER_AGENT = "StudentLab-WebScraping/1.0 (educational project; python-requests)"

log = logging.getLogger("scraper")


# ---------------------------------------------------------------- HTTP ----
def fetch(session: requests.Session, url: str, delay: float, retries: int = 3) -> str:
    """GET с паузой, проверкой кода ответа и повторными попытками."""
    for attempt in range(1, retries + 1):
        try:
            time.sleep(delay)
            resp = session.get(url, timeout=20)
            resp.raise_for_status()
            resp.encoding = "utf-8"
            return resp.text
        except requests.RequestException as exc:
            log.warning("Попытка %d/%d не удалась (%s): %s", attempt, retries, url, exc)
            if attempt == retries:
                raise
            time.sleep(3 * attempt)
    raise RuntimeError("unreachable")


def check_robots(session: requests.Session, url: str) -> bool:
    # RobotFileParser.read() ходит со стандартным User-Agent urllib, который
    # Википедия отклоняет (403 -> «всё запрещено»), поэтому качаем robots.txt сами
    resp = session.get("https://en.wikipedia.org/robots.txt", timeout=20)
    resp.raise_for_status()
    rp = RobotFileParser()
    rp.parse(resp.text.splitlines())
    allowed = rp.can_fetch(USER_AGENT, url)
    log.info("robots.txt: доступ к %s %s", url, "разрешён" if allowed else "ЗАПРЕЩЁН")
    return allowed


# -------------------------------------------------------------- очистка ---
def clean_text(cell: Tag) -> str:
    """Текст ячейки без сносок <sup class=reference>, с пробелами вместо \xa0."""
    for sup in cell.select("sup.reference, sup.noprint, span.sortkey, style"):
        sup.decompose()
    text = cell.get_text(" ", strip=True).replace("\xa0", " ")
    text = re.sub(r"\[.*?\]", "", text)          # оставшиеся [1], [citation needed]
    text = re.sub(r"\s+", " ", text)
    text = re.sub(r"\(\s+", "(", text)
    return re.sub(r"\s+([,;:)])", r"\1", text).strip()   # «Ethiopia , Somalia» -> «Ethiopia, Somalia»


def to_number(text: str) -> float | None:
    """'6,650 (7,088)' -> 6650.0; '~1 200' -> 1200.0; '' / 'n/a' -> None."""
    main = re.sub(r"\(.*?\)", "", text)           # спорное значение в скобках
    m = re.search(r"\d[\d,\s]*(?:\.\d+)?", main)
    if not m:
        return None
    return float(re.sub(r"[,\s]", "", m.group()))


def alt_number(text: str) -> float | None:
    """Альтернативное (спорное) значение из скобок: '6,650 (7,088)' -> 7088.0."""
    m = re.search(r"\((\d[\d,\s]*(?:\.\d+)?)\)", text)
    return float(re.sub(r"[,\s]", "", m.group(1))) if m else None


def bg_color(tag: Tag | None) -> str | None:
    if tag is None:
        return None
    m = re.search(r"background(?:-color)?\s*:\s*(#[0-9a-fA-F]{3,6})", tag.get("style", ""))
    return m.group(1).lower() if m else None


# --------------------------------------------------------- разбор HTML ----
def table_to_grid(table: Tag) -> list[list[Tag]]:
    """Разворачивает таблицу в прямоугольную сетку с учётом rowspan/colspan."""
    grid: list[list[Tag]] = []
    pending: dict[int, tuple[Tag, int]] = {}      # колонка -> (ячейка, сколько строк ещё)
    for tr in table.select("tr"):
        row: list[Tag] = []
        cells = iter(tr.find_all(["th", "td"], recursive=False))
        col = 0
        while True:
            if col in pending:
                cell, left = pending[col]
                row.append(cell)
                if left > 1:
                    pending[col] = (cell, left - 1)
                else:
                    del pending[col]
                col += 1
                continue
            cell = next(cells, None)
            if cell is None:
                break
            rs = int(cell.get("rowspan", 1) or 1)
            cs = int(cell.get("colspan", 1) or 1)
            for k in range(cs):
                row.append(cell)
                if rs > 1:
                    pending[col + k] = (cell, rs - 1)
            col += cs
        grid.append(row)
    return grid


def continent_colors(soup: BeautifulSoup) -> dict[str, str]:
    """Цвет фона -> континент по таблице 'Continent color key'."""
    mapping = {}
    for table in soup.select("table.wikitable"):
        if "color key" in table.get_text(" ", strip=True).lower():
            for cell in table.select("td, th"):
                color = bg_color(cell)
                if color:
                    mapping[color] = cell.get_text(strip=True)
    return mapping


def parse(html: str) -> pd.DataFrame:
    soup = BeautifulSoup(html, "lxml")
    colors = continent_colors(soup)
    log.info("Цвета континентов: %s", colors)

    table = soup.select_one("table.wikitable.sortable")
    grid = table_to_grid(table)
    header = [clean_text(c).lower() for c in grid[0]]
    log.info("Заголовки: %s", header)

    def col(*keys: str) -> int:
        for i, h in enumerate(header):
            if all(k in h for k in keys):
                return i
        raise KeyError(keys)

    i_rank, i_name = col("rank"), col("river")
    i_km, i_mi = col("length", "km"), col("length", "mile")
    i_area, i_q = col("drainage"), col("discharge")
    i_out, i_cnt = col("outflow"), col("countries")

    rows = []
    for cells in grid[1:]:
        if len(cells) < len(header):
            continue
        raw_km = clean_text(cells[i_km])
        rows.append({
            "rank": to_number(clean_text(cells[i_rank])),
            "river": clean_text(cells[i_name]),
            "length_km": to_number(raw_km),
            "length_km_alt": alt_number(raw_km),
            "length_mi": to_number(clean_text(cells[i_mi])),
            "drainage_area_km2": to_number(clean_text(cells[i_area])),
            "discharge_m3s": to_number(clean_text(cells[i_q])),
            "outflow": clean_text(cells[i_out]) or None,
            "countries": clean_text(cells[i_cnt]) or None,
            "continent": colors.get(bg_color(cells[i_rank]) or bg_color(cells[i_name])),
        })
    return pd.DataFrame(rows)


# ------------------------------------------------------------------ main --
def main() -> None:
    ap = argparse.ArgumentParser(description="Парсер списка рек мира по длине (Википедия)")
    ap.add_argument("--url", default=DEFAULT_URL)
    ap.add_argument("--delay", type=float, default=1.0, help="пауза перед запросом, с")
    ap.add_argument("--out", default=str(ROOT / "data" / "rivers_raw.csv"))
    args = ap.parse_args()
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")

    session = requests.Session()
    session.headers.update({"User-Agent": USER_AGENT})
    if not check_robots(session, args.url):
        raise SystemExit("robots.txt запрещает загрузку этой страницы")

    collected = datetime.now()
    df = parse(fetch(session, args.url, args.delay))

    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    df.to_csv(out, index=False, encoding="utf-8")
    meta = {
        "source": args.url,
        "robots_txt": "https://en.wikipedia.org/robots.txt — /wiki/ разрешён для User-agent: *; "
                      "Crawl-delay: 5 указан только для отдельных ботов",
        "collected_at": collected.isoformat(timespec="seconds"),
        "user_agent": USER_AGENT,
        "rows": len(df),
        "file": out.name,
    }
    (out.parent / "metadata.json").write_text(
        json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
    log.info("Сохранено %d записей в %s", len(df), out)


if __name__ == "__main__":
    main()
