#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
铂金 99.95%（元/克）日度价格抓取 / 记录 / 导出脚本

数据来源：金属资讯网首页 http://www.i001.com/index.shtml
           「贵金属」价格表 -> 分组「铂金 元/克 (月-日)」-> 品名 99.95% 行
字段：日期、最低价格、最高价格、当日综合价（页面「今综合价」）、较前日涨跌、记录时间
主口径：每日取「最低价格」（ratings 里 99.95% 行的最低价），趋势图、看板主卡片、
        「较前日涨跌」均按最低价计算；最高价与当日综合价作为参考列一并保留。

数据目录下生成：
  铂金价格_日度记录.csv   累计原始记录（UTF-8-SIG，按日期唯一，同日重跑覆盖）
  铂金价格.xlsx           「价格记录」表（全部历史）+「趋势图」表（全部历史，Excel 原生折线图）
  铂金价格趋势.png        最近 30 天折线图（横轴日期，纵轴当日最低价）
  铂金价格看板.html       离线看板：最新价卡片 + 可切 7/15/30 天的趋势图 + 全部历史表 + 导出按钮
  run.log                 运行日志

用法：
  python platinum_scraper.py [--data-dir 目录] [--rebuild] [--pages] [--push] [--force]
  --rebuild  不联网抓取，只用已有 CSV 重新生成导出文件（调样式/测试时用）
  --pages    额外输出一份 index.html（内容同看板，供 GitHub Pages 等静态托管）
  --push     本机定时任务用：先同步 origin/main 数据，抓取成功生成全部文件后提交并推送；
             抓取失败不推送，当日以仓库数据为准
  --force    手动调试用：绕过法定工作日判断，周末/节假日也强制抓取

法定工作日：--push / --pages 为定时模式，遇到周末或国务院公布的法定节假日（CN_HOLIDAYS）
           自动跳过（退出码 0，不抓取、不推送、保留旧数据）；普通手动运行不受限制。

数据目录优先级：--data-dir > 环境变量 PT_DATA_DIR > 脚本所在目录（若已有记录 CSV）> ~/Documents/铂金价格监测
退出码：0 成功；1 失败（抓取/解析失败时不写入任何数据，保留原有记录与文件）
"""
from __future__ import annotations

import argparse
import base64
import csv
import json
import math
import os
import re
import subprocess
import sys
import time
import traceback
from datetime import date, datetime, timedelta
from html import unescape
from pathlib import Path
from urllib.error import HTTPError
from urllib.parse import quote
from urllib.request import Request, urlopen

# 以下路径在 configure() 中按数据目录重设
BASE_DIR = Path(__file__).resolve().parent
CSV_PATH = BASE_DIR / "铂金价格_日度记录.csv"
XLSX_PATH = BASE_DIR / "铂金价格.xlsx"
PNG_PATH = BASE_DIR / "铂金价格趋势.png"
HTML_PATH = BASE_DIR / "铂金价格看板.html"
INDEX_PATH = BASE_DIR / "index.html"
LOG_PATH = BASE_DIR / "run.log"

URL = "http://www.i001.com/index.shtml"
GROUP_KEYWORD = "铂金"
GRADE = "99.95%"
CHART_MAX_DAYS = 30          # 看板/PNG 趋势图最多展示最近 30 天
CHART_WINDOWS = (7, 15, 30)  # 看板可选窗口

PRIMARY_KEY = "low"           # 每日主口径：最低价
PRIMARY_LABEL = "最低价"

# 法定节假日（国务院办公厅放假安排通知；2026 年版 2025-11-04 发布，2027 年版 2026-11-05 发布）
# 报价源只在法定工作日更新：定时任务（--push / --pages）遇到周末或下列节假日自动跳过，不抓取、不推送。
# 每年 11 月国务院公布下一年安排后，在此追加对应年份即可；未收录年份按「周一至周五」常规处理。
CN_HOLIDAYS: dict[int, list[tuple[str, str, str]]] = {
    2026: [
        ("2026-01-01", "2026-01-03", "元旦"),
        ("2026-02-15", "2026-02-23", "春节"),
        ("2026-04-04", "2026-04-06", "清明节"),
        ("2026-05-01", "2026-05-05", "劳动节"),
        ("2026-06-19", "2026-06-21", "端午节"),
        ("2026-09-25", "2026-09-27", "中秋节"),
        ("2026-10-01", "2026-10-07", "国庆节"),
    ],
    2027: [
        ("2027-01-01", "2027-01-03", "元旦"),
        ("2027-02-05", "2027-02-13", "春节"),
        ("2027-04-03", "2027-04-05", "清明节"),
        ("2027-05-01", "2027-05-05", "劳动节"),
        ("2027-06-09", "2027-06-09", "端午节"),
        ("2027-09-15", "2027-09-15", "中秋节"),
        ("2027-10-01", "2027-10-07", "国庆节"),
    ],
}
CSV_FIELDS = ["日期", "最低价格(元/克)", "最高价格(元/克)", "当日综合价(元/克)",
              "较前日涨跌(最低价)", "记录时间"]
CHANGE_HEADER_ALIASES = ("较前日涨跌(最低价)", "较前日涨跌")
HEADERS = {
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                   "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "zh-CN,zh;q=0.9",
    "Referer": "http://www.i001.com/",
}


class ScrapeError(RuntimeError):
    pass


def resolve_base_dir(cli_arg: str | None) -> Path:
    if cli_arg:
        return Path(cli_arg).expanduser().resolve()
    env = os.environ.get("PT_DATA_DIR")
    if env:
        return Path(env).expanduser().resolve()
    here = Path(__file__).resolve().parent
    if (here / "铂金价格_日度记录.csv").exists():
        return here
    return (Path.home() / "Documents" / "铂金价格监测").resolve()


def configure(base: Path) -> None:
    global BASE_DIR, CSV_PATH, XLSX_PATH, PNG_PATH, HTML_PATH, INDEX_PATH, LOG_PATH
    BASE_DIR = base
    BASE_DIR.mkdir(parents=True, exist_ok=True)
    CSV_PATH = BASE_DIR / "铂金价格_日度记录.csv"
    XLSX_PATH = BASE_DIR / "铂金价格.xlsx"
    PNG_PATH = BASE_DIR / "铂金价格趋势.png"
    HTML_PATH = BASE_DIR / "铂金价格看板.html"
    INDEX_PATH = BASE_DIR / "index.html"
    LOG_PATH = BASE_DIR / "run.log"


# --------------------------------------------------------------------------- #
# 日志
# --------------------------------------------------------------------------- #
def log(msg: str) -> None:
    try:
        with LOG_PATH.open("a", encoding="utf-8") as f:
            f.write(f"[{datetime.now():%Y-%m-%d %H:%M:%S}] {msg}\n")
    except OSError:
        pass


# --------------------------------------------------------------------------- #
# 法定工作日判断（定时任务遇到周末/法定节假日自动跳过）
# --------------------------------------------------------------------------- #
WEEKDAY_CN = ("周一", "周二", "周三", "周四", "周五", "周六", "周日")


def holiday_name(d: date) -> str | None:
    """d 落在法定节假日放假区间内则返回节日名称，否则 None。"""
    iso = d.isoformat()
    for start, end, name in CN_HOLIDAYS.get(d.year, []):
        if start <= iso <= end:
            return name
    return None


def workday_check(d: date) -> tuple[bool, str]:
    """按法定工作日口径判断 d 是否应执行抓取。返回 (是否执行, 原因说明)。"""
    if d.weekday() >= 5:
        return False, f"{WEEKDAY_CN[d.weekday()]}，周末非报价日"
    name = holiday_name(d)
    if name:
        return False, f"{name}假期，非法定工作日"
    if d.year not in CN_HOLIDAYS:
        return True, f"未收录 {d.year} 年放假安排，按周一至周五常规工作日处理"
    return True, "法定工作日"


# --------------------------------------------------------------------------- #
# 抓取与解析
# --------------------------------------------------------------------------- #
def fetch_html(retries: int = 3, timeout: int = 15) -> str:
    last_err = None
    for attempt in range(1, retries + 1):
        try:
            req = Request(URL, headers=HEADERS)
            with urlopen(req, timeout=timeout) as resp:
                raw = resp.read()
            for enc in ("utf-8", "gb18030"):
                try:
                    return raw.decode(enc)
                except UnicodeDecodeError:
                    continue
            raise ScrapeError("页面无法按 utf-8 / gb18030 解码")
        except Exception as e:  # noqa: BLE001 - 网络异常种类多，统一重试
            last_err = e
            if attempt < retries:
                time.sleep(2 * attempt)
    raise ScrapeError(f"请求首页失败（已重试 {retries} 次）：{last_err!r}")


def _strip_tags(fragment: str) -> str:
    s = re.sub(r"<!--.*?-->", "", fragment, flags=re.S)
    s = re.sub(r"<[^>]+>", "", s)
    return re.sub(r"\s+", " ", unescape(s).replace("\xa0", " ")).strip()


def parse_pt_price(html: str) -> dict:
    """从首页 HTML 解析「铂金 元/克 (月-日)」分组下 99.95% 的报价。"""
    tm = re.search(r'<table[^>]*class="[^"]*price-table[^"]*"[^>]*>(.*?)</table>', html, re.S)
    if not tm:
        raise ScrapeError("页面中找不到报价表 table.price-table，网站结构可能已改版")
    table = tm.group(1)

    chunks = re.split(r'<tr[^>]*class="[^"]*price-group-row[^"]*"[^>]*>(.*?)</tr>', table, flags=re.S)
    # chunks[0] 是表头，之后 (分组标题, 分组内容) 成对出现
    for i in range(1, len(chunks) - 1, 2):
        group_text = _strip_tags(chunks[i])
        if not group_text.startswith(GROUP_KEYWORD) or "元/克" not in group_text:
            continue
        dm = re.search(r"\((\d{1,2})-(\d{1,2})\)", group_text)
        if not dm:
            raise ScrapeError(f"铂金分组标题缺少日期：{group_text!r}")
        body = chunks[i + 1]
        for row in re.findall(r"<tr[^>]*>(.*?)</tr>", body, flags=re.S):
            cells = [_strip_tags(td) for td in re.findall(r"<td[^>]*>(.*?)</td>", row, flags=re.S)]
            if len(cells) < 5 or cells[0] != GRADE:
                continue
            try:
                low = float(cells[1].replace(",", ""))
                high = float(cells[2].replace(",", ""))
                comp = float(cells[4].replace(",", ""))
            except ValueError as e:
                raise ScrapeError(f"铂金 {GRADE} 行数值无法解析：{cells!r}") from e
            return {
                "month": int(dm.group(1)),
                "day": int(dm.group(2)),
                "grade": GRADE,
                "low": low,
                "high": high,
                "comp": comp,
                "change": cells[3] or "—",
                "group_title": group_text,
            }
        raise ScrapeError(f"找到分组「{group_text}」但没有 {GRADE} 这一行")
    raise ScrapeError("页面报价表中找不到「铂金 元/克」分组")


def resolve_date(month: int, day: int, ref: date) -> date:
    """页面只给「月-日」，按抓取当天补全年份（跨年：如 1 月 2 日抓到 12-31 归上一年）。"""
    for year in (ref.year, ref.year - 1):
        try:
            cand = date(year, month, day)
        except ValueError:
            continue
        if (cand - ref).days <= 60:
            return cand
    raise ScrapeError(f"无法确定日期 {month}-{day} 的年份（参考日 {ref}）")


def validate(data: dict) -> None:
    low, high, comp = data["low"], data["high"], data["comp"]
    for name, v in (("最低价", low), ("最高价", high), ("综合价", comp)):
        if not (50.0 <= v <= 5000.0):
            raise ScrapeError(f"{name} {v} 超出合理区间（50~5000 元/克），疑似解析错误")
    if high < low:
        raise ScrapeError(f"最高价 {high} 小于最低价 {low}，数据异常")
    if not (low * 0.92 <= comp <= high * 1.08):
        raise ScrapeError(f"综合价 {comp} 明显偏离区间 [{low}, {high}]，数据异常")


# --------------------------------------------------------------------------- #
# 记录存储（CSV）与时间窗口
# --------------------------------------------------------------------------- #
def load_records() -> dict:
    records: dict[str, dict] = {}
    if not CSV_PATH.exists():
        return records
    with CSV_PATH.open("r", encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            try:
                change = next((row[k] for k in CHANGE_HEADER_ALIASES if row.get(k) is not None), "")
                rec = {
                    "date": row["日期"].strip(),
                    "low": float(row["最低价格(元/克)"]),
                    "high": float(row["最高价格(元/克)"]),
                    "comp": float(row["当日综合价(元/克)"]),
                    "change": (change or "—").strip() or "—",
                    "fetched_at": (row.get("记录时间") or "").strip(),
                }
            except (KeyError, ValueError, AttributeError):
                continue
            if re.fullmatch(r"\d{4}-\d{2}-\d{2}", rec["date"]):
                records[rec["date"]] = rec
    return records


def fmt_change(delta: float) -> str:
    """涨跌格式化：+2.5 / -4 / +0（保留两位以内小数，去掉多余的 0）。"""
    v = round(delta, 2)
    if abs(v) < 0.005:
        return "+0"
    s = f"{v:+.2f}".rstrip("0").rstrip(".")
    return s


def apply_primary_change(rows: list[dict]) -> None:
    """按主口径（最低价）逐行重算「较前日涨跌」：首行保留原值，其余 = 当日最低价 - 前一日最低价。"""
    prev = None
    for i, r in enumerate(rows):
        if i > 0 and prev is not None:
            r["change"] = fmt_change(r[PRIMARY_KEY] - prev[PRIMARY_KEY])
        prev = r


def save_records(rows: list[dict]) -> None:
    with CSV_PATH.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(CSV_FIELDS)
        for r in rows:
            w.writerow([r["date"], f"{r['low']:.2f}", f"{r['high']:.2f}",
                        f"{r['comp']:.2f}", r["change"], r["fetched_at"]])


def _parse_ymd(s: str) -> date:
    return datetime.strptime(s, "%Y-%m-%d").date()


def window_rows(rows: list[dict], days: int) -> list[dict]:
    """返回最近 days 个自然日（含最新记录当天）内的记录；不修改原列表。"""
    if not rows:
        return []
    cutoff = _parse_ymd(rows[-1]["date"]) - timedelta(days=days - 1)
    return [r for r in rows if _parse_ymd(r["date"]) >= cutoff]


# --------------------------------------------------------------------------- #
# 导出 1：Excel（全部历史：价格记录 + 原生折线图 + 统计摘要）
# --------------------------------------------------------------------------- #
def _nice_step(raw: float) -> float:
    if raw <= 0:
        return 1.0
    exp = math.floor(math.log10(raw))
    base = raw / (10 ** exp)
    for m in (1, 2, 2.5, 5, 10):
        if base <= m:
            return m * (10 ** exp)
    return 10 ** (exp + 1)


def export_excel(rows: list[dict], now: str) -> None:
    from openpyxl import Workbook
    from openpyxl.chart import LineChart, Reference
    from openpyxl.chart.axis import ChartLines
    from openpyxl.chart.marker import Marker
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    n = len(rows)
    FONT = "微软雅黑"
    NAVY = "1F4E79"
    thin = Side(style="thin", color="C9D3E0")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()

    # ---------------- 价格记录 ----------------
    ws = wb.active
    ws.title = "价格记录"
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:F1")
    c = ws["A1"]
    c.value = "铂金 99.95% 日度价格记录（全部历史，单位：元/克）"
    c.font = Font(name=FONT, size=14, bold=True, color=NAVY)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 30

    headers = ["日期", "最低价格(元/克)", "最高价格(元/克)", "当日综合价(元/克)", "较前日涨跌(最低价)", "记录时间"]
    header_fill = PatternFill("solid", fgColor=NAVY)
    for col, h in enumerate(headers, start=1):
        cell = ws.cell(row=2, column=col, value=h)
        cell.font = Font(name=FONT, size=10.5, bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = center
        cell.border = border
    ws.row_dimensions[2].height = 24

    alt_fill = PatternFill("solid", fgColor="F3F7FB")
    for i, r in enumerate(rows):
        row_idx = 3 + i
        values = [_parse_ymd(r["date"]), r["low"], r["high"], r["comp"], r["change"], r["fetched_at"]]
        for col, v in enumerate(values, start=1):
            cell = ws.cell(row=row_idx, column=col, value=v)
            cell.font = Font(name=FONT, size=10.5, color="1B2B3A")
            cell.alignment = center
            cell.border = border
            if i % 2 == 1:
                cell.fill = alt_fill
        ws.cell(row=row_idx, column=1).number_format = "yyyy-mm-dd"
        for col in (2, 3, 4):
            ws.cell(row=row_idx, column=col).number_format = "0.00"
        ws.cell(row=row_idx, column=2).font = Font(name=FONT, size=10.5, bold=True, color=NAVY)
        ws.row_dimensions[row_idx].height = 21

    for col, width in zip("ABCDEF", (13, 15, 15, 17, 12, 19)):
        ws.column_dimensions[col].width = width

    last_row = 2 + n
    summary_row = last_row + 2
    ws.merge_cells(start_row=summary_row, start_column=1, end_row=summary_row, end_column=6)
    s = ws.cell(row=summary_row, column=1)
    first, last = rows[0], rows[-1]
    s.value = (f"累计记录 {n} 条 ｜ 起始 {first['date']} ｜ 最新 {last['date']} 最低价 {last['low']:.2f} 元/克"
               f" ｜ 记录截至 {now}")
    s.font = Font(name=FONT, size=9.5, color="5A6B80")
    s.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[summary_row].height = 20
    ws.freeze_panes = "A3"
    ws.print_area = f"A1:F{summary_row}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    # ---------------- 趋势图（全部历史） ----------------
    ws2 = wb.create_sheet("趋势图")
    ws2.sheet_view.showGridLines = False

    chart = LineChart()
    chart.title = "铂金 99.95% 当日最低价走势（全部历史，元/克）"
    chart.style = 2
    chart.width = 25.5
    chart.height = 11.8
    chart.y_axis.title = "当日最低价(元/克)"
    chart.x_axis.title = "日期"
    chart.y_axis.delete = False
    chart.x_axis.delete = False
    chart.y_axis.numFmt = "0.00"
    chart.y_axis.majorGridlines = ChartLines()
    chart.legend.position = "b"

    data = Reference(ws, min_col=2, min_row=2, max_row=last_row)
    cats = Reference(ws, min_col=1, min_row=3, max_row=last_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)

    s0 = chart.series[0]
    s0.marker = Marker(symbol="circle", size=7 if n <= 60 else 4)
    s0.graphicalProperties.line.solidFill = NAVY
    s0.graphicalProperties.line.width = 28575 if n <= 60 else 19050
    s0.smooth = False

    vals = [r["low"] for r in rows] + [r["high"] for r in rows] + [r["comp"] for r in rows]
    vmin, vmax = min(vals), max(vals)
    if vmax == vmin:
        vmin, vmax = vmin - 1, vmax + 1
    pad = max(0.4, (vmax - vmin) * 0.18)
    step = _nice_step((vmax - vmin + 2 * pad) / 5.0)
    chart.y_axis.scaling.min = math.floor((vmin - pad) / step) * step
    chart.y_axis.scaling.max = math.ceil((vmax + pad) / step) * step
    chart.y_axis.majorUnit = step
    if n > 12 and hasattr(chart.x_axis, "tickLblSkip"):
        chart.x_axis.tickLblSkip = max(1, math.ceil(n / 12))
        chart.x_axis.tickMarkSkip = chart.x_axis.tickLblSkip
    ws2.add_chart(chart, "A1")

    base = 25
    ws2.cell(row=base, column=1, value="统计摘要").font = Font(name=FONT, size=11.5, bold=True, color=NAVY)
    lows = [r["low"] for r in rows]
    stats = [
        ("累计记录", f"{n} 条"),
        ("起始日期", first["date"]),
        ("最新日期", last["date"]),
        ("最新最低价", f"{last['low']:.2f} 元/克"),
        ("区间最高最低价", f"{max(lows):.2f} 元/克"),
        ("区间最低最低价", f"{min(lows):.2f} 元/克"),
        ("区间最低价均价", f"{sum(lows) / n:.2f} 元/克"),
        ("数据更新于", now),
    ]
    for k, (label, value) in enumerate(stats):
        r_idx = base + 1 + k
        a = ws2.cell(row=r_idx, column=1, value=label)
        b = ws2.cell(row=r_idx, column=2, value=value)
        a.font = Font(name=FONT, size=10, color="5A6B80")
        b.font = Font(name=FONT, size=10, bold=True, color="1B2B3A")
        a.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        b.alignment = Alignment(horizontal="left", vertical="center")
    ws2.column_dimensions["A"].width = 17
    ws2.column_dimensions["B"].width = 22

    wb.active = 0
    wb.save(XLSX_PATH)


# --------------------------------------------------------------------------- #
# 导出 2：PNG 折线图（只画最近 30 天；更早历史只在 Excel / CSV 里）
# --------------------------------------------------------------------------- #
def _setup_matplotlib():
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib import font_manager

    candidates = [
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\msyhbd.ttc",
        r"C:\Windows\Fonts\simhei.ttf",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
        "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc",
        "/System/Library/Fonts/PingFang.ttc",
    ]
    names: list[str] = []
    for fp in candidates:
        if Path(fp).exists():
            try:
                font_manager.fontManager.addfont(fp)
                nm = font_manager.FontProperties(fname=fp).get_name()
                if nm not in names:
                    names.append(nm)
            except Exception:  # noqa: BLE001
                pass
    for nm in ("Microsoft YaHei", "SimHei", "Noto Sans CJK SC", "Noto Sans CJK JP",
               "WenQuanYi Micro Hei", "PingFang SC", "DejaVu Sans"):
        if nm not in names:
            names.append(nm)
    plt.rcParams["font.family"] = "sans-serif"
    plt.rcParams["font.sans-serif"] = names
    plt.rcParams["axes.unicode_minus"] = False
    return plt


def export_png(all_rows: list[dict], now: str) -> None:
    plt = _setup_matplotlib()
    from matplotlib.ticker import FormatStrFormatter

    rows = window_rows(all_rows, CHART_MAX_DAYS)
    n = len(rows)
    xs = list(range(n))
    lows = [r["low"] for r in rows]
    highs = [r["high"] for r in rows]
    dates = [r["date"] for r in rows]

    fig, ax = plt.subplots(figsize=(11.8, 5.6), dpi=180)
    fig.patch.set_facecolor("#FFFFFF")
    ax.set_facecolor("#FBFCFE")

    if n >= 2:
        ax.fill_between(xs, lows, highs, color="#8FB3DE", alpha=0.30, linewidth=0,
                        label="当日区间（最高–最低）", zorder=1)
    else:
        ax.vlines([0], lows, highs, color="#8FB3DE", alpha=0.45, linewidth=10, zorder=1)
        ax.plot([0], [highs[0]], marker="_", ms=18, color="#5B86B8", mew=2, zorder=2)

    ax.plot(xs, lows, color="#1F4E79", linewidth=2.4 if n <= 60 else 1.7,
            marker="o", markersize=6.5 if n <= 60 else 3.2, markerfacecolor="#FFFFFF",
            markeredgewidth=2.2 if n <= 60 else 1.2, zorder=3, label="当日最低价")

    for i in range(n):
        if n <= 12:
            ax.annotate(f"{lows[i]:.2f}", (xs[i], lows[i]), xytext=(0, 12), textcoords="offset points",
                        ha="center", fontsize=10, fontweight="bold", color="#1F4E79", zorder=4)
    if n > 12:
        ax.annotate(f"{lows[-1]:.2f}", (xs[-1], lows[-1]), xytext=(0, 12), textcoords="offset points",
                    ha="center", fontsize=10, fontweight="bold", color="#1F4E79", zorder=4)

    if n == 1:
        ax.annotate(f"最高 {highs[0]:.2f}", (0, highs[0]), xytext=(14, 0), textcoords="offset points",
                    va="center", ha="left", fontsize=9.5, color="#5B6B7F", zorder=4)
    elif n == 2:
        ax.annotate(f"最高 {highs[0]:.2f}", (0, highs[0]), xytext=(0, 9), textcoords="offset points",
                    ha="center", fontsize=9, color="#5B6B7F", zorder=4)
        ax.annotate(f"最低 {lows[0]:.2f}", (0, lows[0]), xytext=(0, -17), textcoords="offset points",
                    ha="center", fontsize=9, color="#5B6B7F", zorder=4)

    lo, hi = min(lows), max(highs)
    span = max(hi - lo, 0.5)
    pad = max(0.6, span * 0.24)
    ax.set_ylim(lo - pad, hi + pad)
    if n == 1:
        ax.set_xlim(-0.45, 0.45)
    else:
        ax.set_xlim(-0.3, n - 0.7)

    if n <= 10:
        tick_idx = list(range(n))
    else:
        tick_idx = sorted(set(round(i * (n - 1) / 9) for i in range(10)))
    ax.set_xticks(tick_idx)
    ax.set_xticklabels([dates[i] for i in tick_idx], rotation=0 if n <= 7 else 32,
                       ha="center" if n <= 7 else "right", fontsize=9.2, color="#4A5A6E")

    ax.yaxis.set_major_formatter(FormatStrFormatter("%.2f"))
    ax.yaxis.grid(True, linestyle="--", linewidth=0.8, alpha=0.45, color="#9FB3C8")
    ax.set_axisbelow(True)
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    for side in ("left", "bottom"):
        ax.spines[side].set_color("#C7D2DF")
    ax.tick_params(axis="y", labelsize=9.2, colors="#4A5A6E")
    ax.tick_params(axis="x", length=0)
    ax.set_xlabel("日期", fontsize=10, color="#4A5A6E", labelpad=8)
    ax.set_ylabel("当日最低价（元/克）", fontsize=10, color="#4A5A6E", labelpad=8)
    ax.legend(loc="upper left", frameon=False, fontsize=9.5, ncol=2 if n >= 2 else 1)

    fig.text(0.058, 0.952, "铂金 99.95% 当日最低价走势（近 30 天）", fontsize=16, fontweight="bold",
             color="#16283F", ha="left", va="center")
    fig.text(0.058, 0.902,
             f"展示窗口：{dates[0]} 至 {dates[-1]}（近 30 天共 {n} 条）｜ 累计 {len(all_rows)} 条，更早记录见 Excel"
             f" ｜ 单位：元/克 ｜ 更新于 {now}",
             fontsize=9, color="#6B7A90", ha="left", va="center")
    fig.subplots_adjust(left=0.078, right=0.976, top=0.835, bottom=0.165)

    fig.savefig(PNG_PATH, dpi=180, facecolor="#FFFFFF")
    plt.close(fig)


# --------------------------------------------------------------------------- #
# 导出 3：本地 HTML 看板（内联 SVG + 导出按钮，全部离线可用）
# --------------------------------------------------------------------------- #
def _change_meta(change: str) -> tuple[str, str]:
    c = (change or "").strip()
    if c.startswith("+"):
        try:
            v = float(c[1:])
        except ValueError:
            v = None
        if v == 0:
            return "flat", "持平"
        return "up", f"▲ {c}"
    if c.startswith("-"):
        try:
            v = float(c[1:])
        except ValueError:
            v = None
        if v == 0:
            return "flat", "持平"
        return "down", f"▼ {c}"
    return "flat", c or "—"


SVG_FONT = ("'Microsoft YaHei','PingFang SC','Hiragino Sans GB','Noto Sans CJK SC',"
            "'Source Han Sans SC','WenQuanYi Micro Hei',sans-serif")


def build_svg(rows: list[dict]) -> str:
    """把给定窗口的记录画成内联 SVG：横轴日期、纵轴当日最低价，浅蓝为最高–最低区间。"""
    W, H, L, R, T, B = 1000, 410, 78, 48, 34, 66
    pw, ph = W - L - R, H - T - B
    n = len(rows)
    if n == 0:
        return f'<svg viewBox="0 0 {W} {H}" width="100%" xmlns="http://www.w3.org/2000/svg"></svg>'
    lows = [r["low"] for r in rows]
    highs = [r["high"] for r in rows]
    dates = [r["date"] for r in rows]

    vals = lows + highs
    vmin, vmax = min(vals), max(vals)
    span = vmax - vmin
    if span <= 0:
        span = 2.0
    pad = max(0.6, span * 0.22)
    ylo, yhi = vmin - pad, vmax + pad
    step = _nice_step((yhi - ylo) / 4.5)

    def Y(v: float) -> float:
        return T + (yhi - v) / (yhi - ylo) * ph

    def X(i: int) -> float:
        return (L + pw / 2) if n == 1 else (L + i * pw / (n - 1))

    out = [f'<svg viewBox="0 0 {W} {H}" width="100%" preserveAspectRatio="xMidYMid meet" '
           f'font-family="{SVG_FONT}" role="img" aria-label="铂金 99.95% 当日最低价走势图" '
           f'xmlns="http://www.w3.org/2000/svg">']

    # 网格与 Y 轴刻度
    t = math.ceil(ylo / step - 1e-9) * step
    guard = 0
    while t <= yhi + 1e-9 and guard < 50:
        yy = Y(t)
        out.append(f'<line x1="{L}" y1="{yy:.1f}" x2="{W - R}" y2="{yy:.1f}" stroke="#E3EAF2" stroke-width="1"/>')
        out.append(f'<text x="{L - 10}" y="{yy + 4:.1f}" text-anchor="end" font-size="12" fill="#6B7A90">{t:.2f}</text>')
        t += step
        guard += 1
    out.append(f'<text x="{L - 10}" y="{T - 12}" text-anchor="end" font-size="11" fill="#8A97A8">元/克</text>')

    # 坐标轴
    out.append(f'<line x1="{L}" y1="{T}" x2="{L}" y2="{H - B}" stroke="#C7D2DF" stroke-width="1.2"/>')
    out.append(f'<line x1="{L}" y1="{H - B}" x2="{W - R}" y2="{H - B}" stroke="#C7D2DF" stroke-width="1.2"/>')

    # 最低–最高区间
    if n >= 2:
        top = " ".join(f"{X(i):.1f},{Y(highs[i]):.1f}" for i in range(n))
        bot = " ".join(f"{X(i):.1f},{Y(lows[i]):.1f}" for i in range(n - 1, -1, -1))
        out.append(f'<polygon points="{top} {bot}" fill="#8FB3DE" opacity="0.30"/>')
    else:
        cx, yh, yl = X(0), Y(highs[0]), Y(lows[0])
        out.append(f'<rect x="{cx - 5:.1f}" y="{yh:.1f}" width="10" height="{max(yl - yh, 8):.1f}" '
                   f'rx="5" fill="#8FB3DE" opacity="0.55"/>')

    # 最低价折线与数据点
    if n >= 2:
        pts = " ".join(f"{X(i):.1f},{Y(lows[i]):.1f}" for i in range(n))
        out.append(f'<polyline points="{pts}" fill="none" stroke="#1F4E79" stroke-width="3" '
                   f'stroke-linejoin="round" stroke-linecap="round"/>')
    rad = 6 if n == 1 else (4.8 if n <= 30 else (3.2 if n <= 90 else 2.0))
    for i in range(n):
        out.append(f'<circle cx="{X(i):.1f}" cy="{Y(lows[i]):.1f}" r="{rad}" fill="#FFFFFF" '
                   f'stroke="#1F4E79" stroke-width="{3 if n <= 60 else 2}"/>')

    # 最低价数值标签
    label_idx = list(range(n)) if n <= 12 else [n - 1]
    for i in label_idx:
        out.append(f'<text x="{X(i):.1f}" y="{Y(lows[i]) - 13:.1f}" text-anchor="middle" font-size="12.5" '
                   f'font-weight="700" fill="#1F4E79">{lows[i]:.2f}</text>')

    # 单点 / 两点时标注最高、最低
    if n <= 2:
        if n == 1:
            out.append(f'<text x="{X(0) + 16:.1f}" y="{Y(highs[0]) + 4:.1f}" font-size="11.5" fill="#6B7A90">最高 {highs[0]:.2f}</text>')
        else:
            out.append(f'<text x="{X(0):.1f}" y="{Y(highs[0]) - 9:.1f}" font-size="11" fill="#6B7A90" text-anchor="middle">最高 {highs[0]:.2f}</text>')
            out.append(f'<text x="{X(0):.1f}" y="{Y(lows[0]) + 18:.1f}" font-size="11" fill="#6B7A90" text-anchor="middle">最低 {lows[0]:.2f}</text>')

    # X 轴日期标签
    if n <= 10:
        idxs = list(range(n))
    else:
        idxs = sorted(set(round(i * (n - 1) / 9) for i in range(10)))
    rotated = n > 6
    for i in idxs:
        xx = X(i)
        if rotated:
            yy = H - B + 20
            out.append(f'<text x="{xx:.1f}" y="{yy:.1f}" text-anchor="end" font-size="11.5" fill="#5A6B80" '
                       f'transform="rotate(-28 {xx:.1f} {yy:.1f})">{dates[i]}</text>')
        else:
            yy = H - B + 24
            out.append(f'<text x="{xx:.1f}" y="{yy:.1f}" text-anchor="middle" font-size="11.5" fill="#5A6B80">{dates[i]}</text>')

    out.append("</svg>")
    return "\n".join(out)


CSS = """
:root{
  --ink:#16283f; --muted:#6b7a90; --line:#e3eaf2; --bg:#f3f6fa; --card:#ffffff;
  --accent:#1f4e79; --accent2:#2d6aa3; --up:#c0392b; --down:#1e8449;
}
*{box-sizing:border-box}
html,body{margin:0;padding:0}
body{
  background:var(--bg); color:var(--ink);
  font-family:"Microsoft YaHei","PingFang SC","Hiragino Sans GB","Segoe UI",system-ui,-apple-system,sans-serif;
  -webkit-font-smoothing:antialiased;
}
main{max-width:1100px;margin:0 auto;padding:30px 20px 46px}
header{display:flex;justify-content:space-between;align-items:flex-end;gap:16px;flex-wrap:wrap;margin-bottom:18px}
.eyebrow{margin:0;font-size:12px;letter-spacing:1.6px;font-weight:700;color:var(--accent)}
h1{margin:6px 0 8px;font-size:27px;letter-spacing:.5px;line-height:1.25}
.sub{margin:0;font-size:13px;color:var(--muted)}
.pill{align-self:center;background:#e6eff9;color:var(--accent);border-radius:999px;padding:7px 15px;font-size:13px;font-weight:600;white-space:nowrap}
.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:14px;margin-bottom:18px}
.card{background:var(--card);border:1px solid var(--line);border-radius:14px;padding:16px 18px;box-shadow:0 1px 2px rgba(22,40,63,.04)}
.card .label{font-size:12.5px;color:var(--muted);letter-spacing:.4px}
.card .value{margin-top:6px;font-size:30px;font-weight:700;letter-spacing:-.5px;line-height:1.15;font-variant-numeric:tabular-nums}
.card .value small{font-size:13px;font-weight:500;color:var(--muted);margin-left:5px;letter-spacing:0}
.card .note{margin-top:7px;font-size:12px;color:var(--muted)}
.card.main{background:linear-gradient(135deg,var(--accent),var(--accent2));border:none;color:#fff;box-shadow:0 6px 18px rgba(31,78,121,.22)}
.card.main .label{color:rgba(255,255,255,.80)}
.card.main .value small{color:rgba(255,255,255,.80)}
.delta{display:inline-block;margin-top:9px;padding:2px 10px;border-radius:999px;font-size:12.5px;font-weight:700;background:rgba(255,255,255,.18);color:#fff}
.delta.up{background:#c0392b;color:#fff}
.delta.down{background:#1e8449;color:#fff}
.delta.flat{background:rgba(255,255,255,.22);color:#fff}
.panel{background:var(--card);border:1px solid var(--line);border-radius:14px;padding:18px 20px 14px;margin-bottom:18px;box-shadow:0 1px 2px rgba(22,40,63,.04)}
.panel h2{margin:0 0 4px;font-size:16px;letter-spacing:.3px}
.panel .hint{margin:0 0 8px;font-size:12px;color:var(--muted)}
.panel-head{display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap;margin-bottom:2px}
.panel-head h2{margin:0}
.seg{display:inline-flex;background:#eef3f9;border-radius:10px;padding:3px;gap:2px}
.seg-btn{border:0;background:transparent;font:inherit;font-size:12.5px;font-weight:600;color:#5a6b80;padding:6px 13px;border-radius:8px;cursor:pointer;white-space:nowrap}
.seg-btn:hover{color:var(--accent)}
.seg-btn.active{background:#fff;color:var(--accent);box-shadow:0 1px 3px rgba(22,40,63,.14)}
.chart{padding:2px 0 0}
.chart svg{display:block;width:100%;height:auto}
.chart-view[hidden]{display:none}
.toolbar{display:flex;flex-wrap:wrap;gap:10px;align-items:center;margin-top:4px}
.btn{appearance:none;border:1px solid #c9d6e6;background:#fff;color:var(--accent);font:inherit;font-size:13px;font-weight:600;padding:9px 15px;border-radius:10px;cursor:pointer;text-decoration:none;display:inline-flex;align-items:center;line-height:1.2;white-space:nowrap}
.btn:hover{background:#f2f7fd;border-color:#9db9d8}
.btn.primary{background:var(--accent);border-color:var(--accent);color:#fff}
.btn.primary:hover{background:#173e62;border-color:#173e62}
.range{display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin-left:auto}
.range label,.range .sep{font-size:12.5px;color:var(--muted)}
.range input[type=date]{font:inherit;font-size:13px;padding:7px 9px;border:1px solid #c9d6e6;border-radius:9px;color:var(--ink);background:#fff}
.table-wrap{overflow-x:auto;-webkit-overflow-scrolling:touch}
table{width:100%;border-collapse:collapse;font-size:13.5px;font-variant-numeric:tabular-nums;min-width:640px}
th{padding:10px 12px;text-align:right;background:#f5f8fc;color:#44566c;font-weight:600;border-bottom:1px solid var(--line);white-space:nowrap}
th:first-child,td:first-child{text-align:left}
td{padding:9px 12px;text-align:right;border-bottom:1px solid #eef2f7;white-space:nowrap}
tbody tr:last-child td{border-bottom:none}
tbody tr.latest td{background:#f2f8ff;font-weight:600}
tbody tr.latest td:first-child{box-shadow:inset 3px 0 0 var(--accent)}
tbody tr.old td{color:#7b8899}
td.up{color:var(--up);font-weight:700}
td.down{color:var(--down);font-weight:700}
td.flat{color:var(--muted)}
td strong{color:var(--accent)}
footer{padding:2px 4px}
footer p{margin:5px 0;font-size:12px;line-height:1.8;color:var(--muted)}
.toast{position:fixed;left:50%;bottom:28px;transform:translate(-50%,12px);background:#16283f;color:#fff;font-size:13px;padding:9px 16px;border-radius:999px;opacity:0;pointer-events:none;transition:opacity .22s,transform .22s;z-index:9;box-shadow:0 6px 20px rgba(22,40,63,.25);white-space:nowrap}
.toast.show{opacity:1;transform:translate(-50%,0)}
@media (max-width:640px){
  main{padding:20px 14px 34px}
  h1{font-size:22px}
  .card .value{font-size:26px}
  .panel{padding:14px 12px 10px}
  .range{margin-left:0}
  .toolbar .btn{flex:1 1 auto;justify-content:center}
}
@media print{body{background:#fff}.card,.panel{box-shadow:none}.toolbar,.seg{display:none}}
"""

JS = r"""
(function () {
  "use strict";
  var DATA = JSON.parse(document.getElementById("price-data").textContent || "[]");
  var $ = function (id) { return document.getElementById(id); };
  var CSV_HEAD = ["日期", "最低价格(元/克)", "最高价格(元/克)", "当日综合价(元/克)", "较前日涨跌(最低价)", "记录时间"];
  var currentWindow = "30";

  function parseDate(s) { var p = s.split("-"); return Date.UTC(+p[0], +p[1] - 1, +p[2]); }
  function windowRows(days) {
    if (!DATA.length) return [];
    var last = parseDate(DATA[DATA.length - 1].d);
    var cutoff = last - (days - 1) * 86400000;
    return DATA.filter(function (r) { return parseDate(r.d) >= cutoff; });
  }
  function csvCell(v) {
    v = String(v == null ? "" : v);
    return /[",\r\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v;
  }
  function toCsv(rows) {
    var lines = [CSV_HEAD.join(",")];
    rows.forEach(function (r) {
      lines.push([r.d, Number(r.l).toFixed(2), Number(r.h).toFixed(2), Number(r.c).toFixed(2), r.ch || "", r.t || ""].map(csvCell).join(","));
    });
    return "\ufeff" + lines.join("\r\n") + "\r\n";
  }
  function downloadBlob(content, filename, mime) {
    var blob = content instanceof Blob ? content : new Blob([content], { type: mime });
    var url = URL.createObjectURL(blob);
    var a = document.createElement("a");
    a.href = url; a.download = filename; a.style.display = "none";
    document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(url); a.remove(); }, 1500);
  }
  var toastTimer = null;
  function toast(msg) {
    var t = $("toast"); if (!t) return;
    t.textContent = msg; t.classList.add("show");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { t.classList.remove("show"); }, 2800);
  }

  // 趋势图 7 / 15 / 30 天切换
  var segBtns = Array.prototype.slice.call(document.querySelectorAll(".seg-btn"));
  var views = Array.prototype.slice.call(document.querySelectorAll(".chart-view"));
  function showWindow(w) {
    currentWindow = String(w);
    segBtns.forEach(function (b) {
      var on = b.getAttribute("data-window") === currentWindow;
      b.classList.toggle("active", on);
      b.setAttribute("aria-pressed", on ? "true" : "false");
    });
    views.forEach(function (v) { v.hidden = v.getAttribute("data-window") !== currentWindow; });
    var cur = views.filter(function (v) { return v.getAttribute("data-window") === currentWindow; })[0];
    var info = $("winInfo");
    if (cur && info) {
      var rng = cur.getAttribute("data-range");
      info.textContent = "当前展示：近 " + currentWindow + " 天 · " + cur.getAttribute("data-count") + " 条记录" + (rng ? "（" + rng + "）" : "");
    }
  }
  segBtns.forEach(function (b) {
    b.addEventListener("click", function () { showWindow(b.getAttribute("data-window")); });
  });
  showWindow("30");

  // 导出近 30 天 CSV
  $("btnCsv30").addEventListener("click", function () {
    var rows = windowRows(30);
    if (!rows.length) { toast("暂无数据"); return; }
    downloadBlob(toCsv(rows), "铂金价格_近30天_" + rows[rows.length - 1].d + ".csv", "text/csv;charset=utf-8");
    toast("已导出近 30 天 CSV（" + rows.length + " 条）");
  });

  // 按日期区间导出 CSV
  $("btnRange").addEventListener("click", function () {
    var from = $("dateFrom").value, to = $("dateTo").value;
    if (!from || !to) { toast("请先选择起始和结束日期"); return; }
    if (from > to) { toast("起始日期不能晚于结束日期"); return; }
    var rows = DATA.filter(function (r) { return r.d >= from && r.d <= to; });
    if (!rows.length) { toast("该区间内没有记录"); return; }
    downloadBlob(toCsv(rows), "铂金价格_" + from + "_" + to + ".csv", "text/csv;charset=utf-8");
    toast("已导出 " + from + " 至 " + to + " 共 " + rows.length + " 条 CSV");
  });

  // 导出当前趋势图 PNG（把页面上可见的 SVG 转成图片）
  $("btnPng").addEventListener("click", function () {
    if (!DATA.length) { toast("暂无数据"); return; }
    var cur = views.filter(function (v) { return v.getAttribute("data-window") === currentWindow; })[0];
    var svg = cur ? cur.querySelector("svg") : null;
    if (!svg) { toast("当前没有可导出的趋势图"); return; }
    var W = 1000, H = 410, scale = 2;
    var clone = svg.cloneNode(true);
    clone.setAttribute("xmlns", "http://www.w3.org/2000/svg");
    clone.setAttribute("width", String(W));
    clone.setAttribute("height", String(H));
    var xml = new XMLSerializer().serializeToString(clone);
    var url = URL.createObjectURL(new Blob([xml], { type: "image/svg+xml;charset=utf-8" }));
    var img = new Image();
    img.onload = function () {
      var canvas = document.createElement("canvas");
      canvas.width = W * scale; canvas.height = H * scale;
      var ctx = canvas.getContext("2d");
      ctx.fillStyle = "#ffffff";
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
      URL.revokeObjectURL(url);
      canvas.toBlob(function (blob) {
        if (!blob) { toast("图片导出失败，请重试"); return; }
        downloadBlob(blob, "铂金价格趋势_近" + currentWindow + "天_" + DATA[DATA.length - 1].d + ".png");
        toast("已导出近 " + currentWindow + " 天趋势图 PNG");
      }, "image/png");
    };
    img.onerror = function () { URL.revokeObjectURL(url); toast("图片导出失败，请重试"); };
    img.src = url;
  });
})();
"""


def export_html(all_rows: list[dict], now: str, pages_copy: bool = False) -> None:
    n = len(all_rows)
    first, last = all_rows[0], all_rows[-1]
    delta_cls, delta_txt = _change_meta(last["change"])
    xlsx_b64 = base64.b64encode(XLSX_PATH.read_bytes()).decode("ascii")

    payload = [{"d": r["date"], "l": r["low"], "h": r["high"], "c": r["comp"],
                "ch": r["change"], "t": r["fetched_at"]} for r in all_rows]
    data_json = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")

    # 三个时间窗口的 SVG（默认只显示 30 天，其余隐藏由脚本切换）
    views_html = []
    for w in CHART_WINDOWS:
        wr = window_rows(all_rows, w)
        rng = f"{wr[0]['date']} 至 {wr[-1]['date']}" if wr else ""
        hidden = "" if w == CHART_MAX_DAYS else " hidden"
        views_html.append(f'<div class="chart-view" data-window="{w}" data-count="{len(wr)}" '
                          f'data-range="{rng}"{hidden}>\n{build_svg(wr)}\n</div>')

    seg_buttons = []
    for w in CHART_WINDOWS:
        active = " active" if w == CHART_MAX_DAYS else ""
        pressed = "true" if w == CHART_MAX_DAYS else "false"
        seg_buttons.append(f'<button type="button" class="seg-btn{active}" data-window="{w}" '
                           f'aria-pressed="{pressed}">近 {w} 天</button>')
    seg = '<div class="seg" role="group" aria-label="趋势图时间范围">' + "".join(seg_buttons) + "</div>"

    w30 = window_rows(all_rows, CHART_MAX_DAYS)
    win_info = (f"当前展示：近 {CHART_MAX_DAYS} 天 · {len(w30)} 条记录"
                f"（{w30[0]['date']} 至 {w30[-1]['date']}）" if w30 else "暂无数据")
    band_hint = "浅蓝色带：当日最低价–最高价区间" if len(w30) >= 2 else "浅蓝竖条：当日最低价–最高价区间"

    header = f"""<header>
  <div>
    <p class="eyebrow">金属资讯网 · 首页贵金属报价</p>
    <h1>铂金 99.95% 价格看板</h1>
    <p class="sub">最新数据日期 {last['date']} ｜ 单位：元/克 ｜ 页面生成于 {now}</p>
  </div>
  <span class="pill">累计 {n} 条记录</span>
</header>"""

    cards = f"""<section class="cards">
  <div class="card main">
    <div class="label">当日最低价</div>
    <div class="value">{last['low']:.2f}<small>元/克</small></div>
    <span class="delta {delta_cls}">较前日 {delta_txt}</span>
  </div>
  <div class="card">
    <div class="label">当日最高</div>
    <div class="value">{last['high']:.2f}<small>元/克</small></div>
    <div class="note">当日报价区间上沿</div>
  </div>
  <div class="card">
    <div class="label">当日综合价</div>
    <div class="value">{last['comp']:.2f}<small>元/克</small></div>
    <div class="note">页面「今综合价」，仅作参考</div>
  </div>
  <div class="card">
    <div class="label">累计记录</div>
    <div class="value">{n}<small>条</small></div>
    <div class="note">自 {first['date']} 起逐日累积</div>
  </div>
</section>"""

    chart_panel = f"""<section class="panel">
  <div class="panel-head">
    <h2>当日最低价走势</h2>
    {seg}
  </div>
  <p class="hint" id="winInfo">{win_info}</p>
  <p class="hint">横轴：日期 ｜ 纵轴：当日最低价（元/克） ｜ {band_hint} ｜ 趋势图最多展示最近 30 天，更早记录见下方表格与 Excel</p>
  <div class="chart">
{''.join(views_html)}
  </div>
</section>"""

    range_from = w30[0]["date"] if w30 else first["date"]
    export_panel = f"""<section class="panel">
  <h2>数据导出</h2>
  <p class="hint">全部按钮均为本地生成，离线可用；Excel 含完整历史（超过 30 天的记录只在这里和 CSV 里）。</p>
  <div class="toolbar">
    <a class="btn primary" href="data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,{xlsx_b64}" download="铂金价格.xlsx">导出 Excel（全部历史）</a>
    <button class="btn" id="btnCsv30" type="button">导出近 30 天 CSV</button>
    <button class="btn" id="btnPng" type="button">导出趋势图 PNG</button>
    <div class="range">
      <label for="dateFrom">按日期区间</label>
      <input type="date" id="dateFrom" value="{range_from}" min="{first['date']}" max="{last['date']}">
      <span class="sep">至</span>
      <input type="date" id="dateTo" value="{last['date']}" min="{first['date']}" max="{last['date']}">
      <button class="btn" id="btnRange" type="button">导出区间 CSV</button>
    </div>
  </div>
</section>"""

    latest_cutoff = _parse_ymd(last["date"]) - timedelta(days=CHART_MAX_DAYS - 1)
    trs = []
    for r in reversed(all_rows):
        c, t = _change_meta(r["change"])
        cls = ' class="latest"' if r is last else (
            ' class="old"' if _parse_ymd(r["date"]) < latest_cutoff else "")
        trs.append(f'<tr{cls}><td>{r["date"]}</td><td><strong>{r["low"]:.2f}</strong></td><td>{r["high"]:.2f}</td>'
                   f'<td>{r["comp"]:.2f}</td><td class="{c}">{t}</td><td>{r["fetched_at"]}</td></tr>')

    old_count = sum(1 for r in all_rows if _parse_ymd(r["date"]) < latest_cutoff)
    old_note = f"，其中 {old_count} 条超过 30 天（灰字显示，只在表格与导出里）" if old_count else ""
    table_panel = f"""<section class="panel">
  <h2>历史记录</h2>
  <p class="hint">按日期倒序 ｜ 共 {n} 条（全部历史{old_note}）｜ 最新记录在最上方并高亮 ｜ 加深列为每日主口径「最低价格」</p>
  <div class="table-wrap">
    <table>
      <thead><tr><th>日期</th><th>最低价格(元/克)</th><th>最高价格(元/克)</th><th>当日综合价(元/克)</th><th>较前日涨跌(最低价)</th><th>记录时间</th></tr></thead>
      <tbody>
        {''.join(trs)}
      </tbody>
    </table>
  </div>
</section>"""

    footer = """<footer>
  <p>数据来源：金属资讯网（www.i001.com）首页「贵金属」报价表，口径为「铂金 元/克」分组下 99.95% 报价；每日主口径取「最低价格」，「较前日涨跌」为最低价较前一日最低价；当日综合价为页面「今综合价」字段，仅作参考。</p>
  <p>本页由本地脚本 platinum_scraper.py 自动生成，每次抓取后刷新。报价仅供参考，不构成投资建议。</p>
</footer>"""

    auto_refresh = """<script>
(function () {
  // 自动检查更新：页面保持打开时每 5 分钟（以及切回标签页时）绕过缓存取一次最新页面，
  // 若“页面生成于”时间变化则带参数强制刷新，保证看板每天自动更新；离线打开时静默跳过。
  if (location.protocol !== 'http:' && location.protocol !== 'https:') return;
  var pat = /页面生成于\\s*([0-9]{4}-[0-9]{2}-[0-9]{2} [0-9]{2}:[0-9]{2})/;
  var hit = document.body.innerHTML.match(pat);
  var mine = hit ? hit[1] : '';
  if (!mine) return;
  var busy = false;
  function check() {
    if (busy || document.hidden) return;
    busy = true;
    fetch(location.pathname + '?ts=' + Date.now(), { cache: 'no-store' })
      .then(function (r) { return r.ok ? r.text() : ''; })
      .then(function (t) {
        var m = t.match(pat);
        if (m && m[1] !== mine) location.replace(location.pathname + '?v=' + Date.now());
      })
      .catch(function () {})
      .then(function () { busy = false; });
  }
  setInterval(check, 5 * 60 * 1000);
  document.addEventListener('visibilitychange', function () {
    if (!document.hidden) setTimeout(check, 500);
  });
  setTimeout(check, 4000);
})();
</script>"""

    page = ('<!doctype html>\n<html lang="zh-CN">\n<head>\n<meta charset="utf-8">\n'
            '<meta http-equiv="Cache-Control" content="no-cache, no-store, must-revalidate">\n'
            '<meta http-equiv="Pragma" content="no-cache">\n'
            '<meta http-equiv="Expires" content="0">\n'
            '<meta name="viewport" content="width=device-width, initial-scale=1">\n'
            '<title>铂金 99.95% 价格看板</title>\n<style>' + CSS + '</style>\n</head>\n<body>\n<main>\n'
            + header + "\n" + cards + "\n" + chart_panel + "\n" + export_panel + "\n" + table_panel
            + "\n" + footer + '\n</main>\n<div class="toast" id="toast" role="status" aria-live="polite"></div>\n'
            + '<script id="price-data" type="application/json">' + data_json + '</script>\n'
            + '<script>\n' + JS + '\n</script>\n' + auto_refresh + '\n</body>\n</html>\n')
    HTML_PATH.write_text(page, encoding="utf-8")
    if pages_copy:
        INDEX_PATH.write_text(page, encoding="utf-8")


# --------------------------------------------------------------------------- #
# 仓库同步（--push）：成功才推送；失败不推送，当日以仓库数据为准
# --------------------------------------------------------------------------- #
GIT_DATA_FILES = ["铂金价格_日度记录.csv", "铂金价格.xlsx", "铂金价格看板.html",
                  "铂金价格趋势.png", "index.html", "run.log"]
API_CSV_URL = "https://api.github.com/repos/{owner}/{repo}/contents/{path}?ref=main"
API_TIMEOUT = 6          # GitHub API 预检超时（秒），走 api.github.com，比 git 直连快且稳
GIT_ATTEMPTS = 2         # git fetch/push 重试次数
GIT_OP_TIMEOUT = 10      # 单次 git 网络操作超时（秒），连接失败最多等 10 秒即切换


def fetch_remote_csv_via_api() -> tuple[str | None, str]:
    """尝试用 GitHub API 读取仓库 main 分支的 CSV（国内通常比 git 直连稳定）。"""
    try:
        r = _git(["remote", "get-url", "origin"], timeout=5)
        if r.returncode != 0:
            return None, "未配置 origin"
        m = re.search(r"github\.com[/:]([^/]+)/([^/]+?)(?:\.git)?$", r.stdout.strip())
        if not m:
            return None, "origin 不是 GitHub 仓库"
        owner, repo = m.group(1), m.group(2)
        url = API_CSV_URL.format(owner=owner, repo=repo, path=quote(CSV_PATH.name))
        req = Request(url, headers={**HEADERS, "Accept": "application/vnd.github.raw"})
        with urlopen(req, timeout=API_TIMEOUT) as resp:
            return resp.read().decode("utf-8-sig"), ""
    except Exception as e:  # noqa: BLE001
        return None, f"{type(e).__name__}: {e}"


def remote_updated_today(csv_text: str, today: date) -> bool:
    """仓库 CSV 的最新一条记录时间是否已经是今天（说明云端今天已成功更新）。"""
    rows = list(csv.DictReader(csv_text.splitlines()))
    if not rows:
        return False
    last = rows[-1]
    fetched = (last.get("记录时间") or "").strip()
    return fetched.startswith(today.isoformat())


def _git(args: list[str], timeout: int = 90):
    env = dict(os.environ)
    env["GIT_TERMINAL_PROMPT"] = "0"
    return subprocess.run(
        ["git", "-C", str(BASE_DIR), *args],
        capture_output=True, text=True, encoding="utf-8", errors="replace",
        timeout=timeout, env=env,
    )


def _git_err(r) -> str:
    lines = [x.strip() for x in ((r.stderr or "") + "\n" + (r.stdout or "")).splitlines() if x.strip()]
    return lines[-1] if lines else f"exit {r.returncode}"


def sync_repo() -> tuple[bool, str]:
    """抓取前把数据文件对齐到 origin/main，保证本地是在仓库最新数据上追加。
    只刷新生成的数据文件，不动本地脚本等未提交修改。"""
    try:
        r = _git(["rev-parse", "--is-inside-work-tree"])
        if r.returncode != 0:
            return False, "数据目录不是 git 仓库"
        if _git(["remote", "get-url", "origin"]).returncode != 0:
            return False, "未配置 origin 远程"
        r = None
        for attempt in range(GIT_ATTEMPTS):
            try:
                r = _git(["fetch", "origin", "main"], timeout=GIT_OP_TIMEOUT)
            except subprocess.TimeoutExpired:
                r = None
            if r is not None and r.returncode == 0:
                break
            time.sleep(1)
        if r is None or r.returncode != 0:
            err = _git_err(r) if r is not None else "连接超时"
            return False, "git fetch 失败：" + err
        existing = [f for f in GIT_DATA_FILES if _git(["cat-file", "-e", f"origin/main:{f}"]).returncode == 0]
        if existing:
            r = _git(["checkout", "origin/main", "--", *existing])
            if r.returncode != 0:
                return False, "取回仓库数据失败：" + _git_err(r)
        # 分支对齐到 origin/main（--mixed 保留工作区）
        r = _git(["reset", "--mixed", "origin/main"])
        if r.returncode != 0:
            return False, "对齐 origin/main 失败：" + _git_err(r)
        return True, "已同步 origin/main"
    except Exception as e:  # noqa: BLE001
        return False, f"同步异常：{type(e).__name__}: {e}"


def commit_and_push(date_str: str) -> tuple[bool, str]:
    """把本次成功生成的文件提交并推送到 origin/main。"""
    try:
        files = [f for f in GIT_DATA_FILES if (BASE_DIR / f).exists()]
        r = _git(["add", "--", *files])
        if r.returncode != 0:
            return False, "git add 失败：" + _git_err(r)
        if _git(["diff", "--cached", "--quiet"]).returncode == 0:
            return True, "数据无变化，无需提交"
        r = _git(["-c", "user.name=platinum-bot", "-c", "user.email=platinum-bot@local",
                  "commit", "-m", f"数据更新 {date_str}"])
        if r.returncode != 0:
            return False, "git commit 失败：" + _git_err(r)
        r = None
        for attempt in range(GIT_ATTEMPTS):
            try:
                r = _git(["push", "origin", "HEAD:main"], timeout=GIT_OP_TIMEOUT)
            except subprocess.TimeoutExpired:
                r = None
            if r is not None and r.returncode == 0:
                break
            time.sleep(1)
        if r is None or r.returncode != 0:
            return False, "git push 失败：" + (_git_err(r) if r is not None else "连接超时")
        return True, "已推送到 origin/main"
    except Exception as e:  # noqa: BLE001
        return False, f"推送异常：{type(e).__name__}: {e}"


# --------------------------------------------------------------------------- #
# GitHub API 直传（备用通道）：本机 git 直连 github.com 超时时使用
# 走 api.github.com（通常可通），用 Git Data API 一次提交全部文件，不覆盖他人新提交
# --------------------------------------------------------------------------- #
API_ROOT = "https://api.github.com/repos/{owner}/{repo}"


def _repo_slug() -> tuple[str, str] | None:
    r = _git(["remote", "get-url", "origin"], timeout=5)
    if r.returncode != 0:
        return None
    m = re.search(r"github\.com[/:]([^/]+)/([^/]+?)(?:\.git)?$", r.stdout.strip())
    return (m.group(1), m.group(2)) if m else None


def _github_token() -> str:
    for k in ("GH_TOKEN", "GITHUB_TOKEN"):
        v = (os.environ.get(k) or "").strip()
        if v:
            return v
    try:
        env = dict(os.environ)
        env["GIT_TERMINAL_PROMPT"] = "0"
        r = subprocess.run(["git", "credential", "fill"], input="protocol=https\nhost=github.com\n\n",
                           capture_output=True, text=True, timeout=10, env=env)
        for line in r.stdout.splitlines():
            if line.startswith("password="):
                return line.split("=", 1)[1].strip()
    except Exception:  # noqa: BLE001
        pass
    return ""


def _api(method: str, url: str, token: str, payload: dict | None = None, timeout: int = 20) -> dict:
    data = json.dumps(payload).encode("utf-8") if payload is not None else None
    req = Request(url, data=data, method=method, headers={
        "Authorization": "Bearer " + token,
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
        "Content-Type": "application/json",
        "User-Agent": "platinum-scraper",
    })
    with urlopen(req, timeout=timeout) as resp:
        body = resp.read().decode("utf-8")
        return json.loads(body) if body else {}


def publish_via_api(date_str: str) -> tuple[bool, str]:
    """git 不通时的备用上传：用 GitHub API 把生成文件打包成一次提交推到 main。
    非强推（force=false），若远端已被更新则放弃，避免覆盖云端刚提交的数据。"""
    try:
        token = _github_token()
        if not token:
            return False, "无可用 GitHub 凭据（git credential 未登录）"
        slug = _repo_slug()
        if not slug:
            return False, "origin 不是 GitHub 仓库"
        root = API_ROOT.format(owner=slug[0], repo=slug[1])
        # 上传前再确认一次：仓库今天是否已更新（云端可能刚跑完）
        remote_csv, _ = fetch_remote_csv_via_api()
        if remote_csv and remote_updated_today(remote_csv, date.today()):
            return True, "仓库今日已更新，无需重复上传"
        files = [f for f in GIT_DATA_FILES if (BASE_DIR / f).exists()]
        ref = _api("GET", root + "/git/ref/heads/main", token)
        head = ref["object"]["sha"]
        base_tree = _api("GET", root + f"/git/commits/{head}", token)["tree"]["sha"]
        tree = []
        for f in files:
            raw = (BASE_DIR / f).read_bytes()
            blob = _api("POST", root + "/git/blobs", token,
                        {"content": base64.b64encode(raw).decode("ascii"), "encoding": "base64"})
            tree.append({"path": f, "mode": "100644", "type": "blob", "sha": blob["sha"]})
        new_tree = _api("POST", root + "/git/trees", token, {"base_tree": base_tree, "tree": tree})
        commit = _api("POST", root + "/git/commits", token,
                      {"message": f"数据更新 {date_str}", "tree": new_tree["sha"], "parents": [head]})
        try:
            _api("PATCH", root + "/git/refs/heads/main", token,
                 {"sha": commit["sha"], "force": False})
        except HTTPError as e:
            if e.code == 422:
                return False, "远端 main 已变化（可能云端刚推送），本次不覆盖，以仓库数据为准"
            raise
        return True, f"已通过 GitHub API 提交 {commit['sha'][:7]} 到 main"
    except HTTPError as e:
        detail = ""
        try:
            detail = json.loads(e.read().decode("utf-8")).get("message", "")
        except Exception:  # noqa: BLE001
            pass
        return False, f"GitHub API {e.code}：{detail or e.reason}"
    except Exception as e:  # noqa: BLE001
        return False, f"API 上传异常：{type(e).__name__}: {e}"


def push_files_via_api(rel_paths: list[str], message: str) -> tuple[bool, str]:
    """把指定文件（脚本/说明/数据等任意仓库文件）经 GitHub API 一次提交到 main。
    用于本机 git 直连不通时发布代码改动；非强推，远端已变化则放弃。"""
    try:
        token = _github_token()
        if not token:
            return False, "无可用 GitHub 凭据（git credential 未登录）"
        slug = _repo_slug()
        if not slug:
            return False, "origin 不是 GitHub 仓库"
        root = API_ROOT.format(owner=slug[0], repo=slug[1])
        ref = _api("GET", root + "/git/ref/heads/main", token)
        head = ref["object"]["sha"]
        base_tree = _api("GET", root + f"/git/commits/{head}", token)["tree"]["sha"]
        tree = []
        for rel in rel_paths:
            fp = BASE_DIR / rel
            if not fp.exists():
                return False, f"文件不存在：{rel}"
            blob = _api("POST", root + "/git/blobs", token,
                        {"content": base64.b64encode(fp.read_bytes()).decode("ascii"), "encoding": "base64"})
            tree.append({"path": rel, "mode": "100644", "type": "blob", "sha": blob["sha"]})
        new_tree = _api("POST", root + "/git/trees", token, {"base_tree": base_tree, "tree": tree})
        commit = _api("POST", root + "/git/commits", token,
                      {"message": message, "tree": new_tree["sha"], "parents": [head]})
        try:
            _api("PATCH", root + "/git/refs/heads/main", token, {"sha": commit["sha"], "force": False})
        except HTTPError as e:
            if e.code == 422:
                return False, "远端 main 已变化，本次不覆盖"
            raise
        return True, f"已通过 GitHub API 提交 {commit['sha'][:7]} 到 main"
    except HTTPError as e:
        detail = ""
        try:
            detail = json.loads(e.read().decode("utf-8")).get("message", "")
        except Exception:  # noqa: BLE001
            pass
        return False, f"GitHub API {e.code}：{detail or e.reason}"
    except Exception as e:  # noqa: BLE001
        return False, f"API 上传异常：{type(e).__name__}: {e}"


# --------------------------------------------------------------------------- #
# 主流程
# --------------------------------------------------------------------------- #
def main(argv: list[str] | None = None) -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:  # noqa: BLE001
        pass

    parser = argparse.ArgumentParser(description="铂金 99.95%（元/克）日度价格抓取与导出")
    parser.add_argument("--data-dir", default=None,
                        help="数据目录（默认：PT_DATA_DIR 环境变量 > 脚本所在目录若已有记录 > ~/Documents/铂金价格监测）")
    parser.add_argument("--rebuild", action="store_true", help="不抓取，仅用已有 CSV 重新生成全部导出文件")
    parser.add_argument("--pages", action="store_true", help="额外生成 index.html 副本（供 GitHub Pages 等静态托管）")
    parser.add_argument("--push", action="store_true",
                        help="抓取前同步 origin/main，成功后提交并推送到仓库；失败不推送（当日以仓库数据为准）")
    parser.add_argument("--force", action="store_true",
                        help="绕过法定工作日判断（周末/节假日也强制抓取，仅手动调试用）")
    args = parser.parse_args(argv)
    configure(resolve_base_dir(args.data_dir))

    started = datetime.now()
    now = started.strftime("%Y-%m-%d %H:%M")

    # 法定工作日守卫：定时任务（--push 本机 / --pages 云端）在周末与法定节假日直接跳过，不抓取、不推送、保留旧数据
    if (args.push or args.pages) and not args.rebuild and not args.force:
        should_run, why = workday_check(started.date())
        if not should_run:
            day_txt = f"{started.date().isoformat()} {WEEKDAY_CN[started.weekday()]}"
            log(f"SKIP 今日（{day_txt}）{why}，跳过抓取与推送，保留现有数据")
            print(f"[跳过] 今日（{day_txt}）{why}，不抓取、不推送，保留现有数据。")
            return 0

    push_ready = True
    push_note = ""
    skip_push = False
    if args.push and not args.rebuild:
        # 先走 GitHub API 快速预检（约 1 秒）：云端今天已更新则直接用仓库数据，不做慢的 git 同步/推送
        remote_csv, api_err = fetch_remote_csv_via_api()
        if remote_csv and remote_updated_today(remote_csv, started.date()):
            CSV_PATH.write_text(remote_csv, encoding="utf-8-sig")
            args.rebuild = True
            skip_push = True
            log("REMOTE-UP-TO-DATE 仓库已有今日数据，采用仓库数据")
            print("[仓库已更新] 今天的数据已在仓库中，跳过抓取与 git 推送，直接用仓库数据刷新本地文件")
        else:
            if api_err:
                log(f"REMOTE-CHECK-FAILED {api_err}，回退 git 同步")
            push_ready, push_note = sync_repo()
            if push_ready:
                log(f"SYNC {push_note}")
            else:
                log(f"SYNC-FAILED {push_note}")
                print(f"[警告] 仓库同步失败：{push_note}")
                if remote_csv:
                    # git 直连不通时，用 API 取回的仓库 CSV 作基线，避免本地缺失线上已有记录
                    CSV_PATH.write_text(remote_csv, encoding="utf-8-sig")
                    log("SYNC-FALLBACK 已用 GitHub API 取回仓库 CSV 作为基线，生成后改走 API 直传")
                    print("[提示] 已通过 GitHub API 取回仓库最新 CSV 作为基线，抓取生成后将改用 API 直传")
    stage = "读取已有记录" if args.rebuild else "抓取首页"
    try:
        if args.rebuild:
            records = load_records()
            rows = [records[k] for k in sorted(records)]
            if not rows:
                print(f"[失败] 数据目录 {BASE_DIR} 下没有可用的 铂金价格_日度记录.csv")
                return 1
            rec = rows[-1]
            replaced = False
        else:
            html = fetch_html()
            stage = "解析报价"
            data = parse_pt_price(html)
            trade_date = resolve_date(data["month"], data["day"], started.date())
            validate(data)

            stage = "写入记录"
            records = load_records()
            date_str = trade_date.isoformat()
            replaced = date_str in records
            rec = {
                "date": date_str,
                "low": data["low"],
                "high": data["high"],
                "comp": data["comp"],
                "change": data["change"],
                "fetched_at": now,
            }
            records[date_str] = rec
            rows = [records[k] for k in sorted(records)]

        # 主口径 = 最低价：逐行重算「较前日涨跌」，并回写 CSV（同时把表头更新为新版）
        apply_primary_change(rows)
        save_records(rows)
        rec = rows[-1]

        stage = "生成 Excel"
        export_excel(rows, now)
        stage = "生成 PNG 趋势图"
        export_png(rows, now)
        stage = "生成 HTML 看板"
        export_html(rows, now, pages_copy=args.pages or args.push)
    except Exception as e:  # noqa: BLE001
        detail = traceback.format_exc(limit=3)
        log(f"FAILED [{stage}] {type(e).__name__}: {e}")
        log("  " + detail.replace("\n", "\n  "))
        print(f"[失败] 阶段：{stage}；原因：{type(e).__name__}: {e}")
        if isinstance(e, ImportError):
            print("缺少 Python 依赖，请先执行：python -m pip install openpyxl matplotlib")
        if stage in ("抓取首页", "解析报价"):
            print("未写入任何数据，原有记录与导出文件保持不变。")
        elif not args.rebuild:
            print("本次导出未全部完成，请查看 run.log；原始记录见 铂金价格_日度记录.csv。")
        return 1

    updated = [XLSX_PATH.name, PNG_PATH.name, HTML_PATH.name]
    if args.pages or args.push:
        updated.append(INDEX_PATH.name)
    if args.rebuild:
        log(f"OK rebuild 累计{len(rows)}条 最新{rec['date']} 最低{rec['low']:.2f} 涨跌{rec['change']}")
        print(f"[已重建] 数据目录：{BASE_DIR}；累计 {len(rows)} 条（{rows[0]['date']} 至 {rec['date']}）")
    else:
        tail = "（覆盖同日旧记录）" if replaced else ""
        log(f"OK {rec['date']} 最低{rec['low']:.2f} 最高{rec['high']:.2f} 综合{rec['comp']:.2f} "
            f"涨跌{rec['change']} 累计{len(rows)}条{tail}")
        print(f"[成功] {rec['date']} 铂金 99.95%：最低 {rec['low']:.2f} / 最高 {rec['high']:.2f} / "
              f"当日综合价 {rec['comp']:.2f} 元/克（最低价较前日 {rec['change']}）{tail}")
        print(f"累计记录：{len(rows)} 条（{rows[0]['date']} 至 {rows[-1]['date']}）")
    print("主口径：每日最低价")
    print("数据目录：" + str(BASE_DIR))
    print("已更新：" + "、".join(updated))
    if args.push:
        if skip_push:
            log("PUSH SKIP 仓库今日已由云端更新，无需重复推送")
            print("[推送跳过] 今日数据已在仓库（云端已推送），本地仅做同步刷新")
            return 0
        if not push_ready and not args.rebuild:
            # git 同步不通：本地已基于 API 取回的仓库 CSV 生成，改走 GitHub API 直传
            ok, msg = publish_via_api(rec["date"])
            if ok:
                log(f"PUSH OK via API {msg}")
                print(f"[推送成功] {msg}（git 直连不通，已自动改用 API 通道）")
            else:
                log(f"PUSH FAILED via API {msg}")
                print(f"[推送失败] {msg}（本地数据已保留，线上暂以仓库现有数据为准）")
            return 0
        ok, msg = commit_and_push(rec["date"])
        if ok:
            log(f"PUSH OK {msg}")
            print(f"[推送成功] {msg}")
        else:
            log(f"PUSH-FAILED(git) {msg}，尝试 API 通道")
            ok2, msg2 = publish_via_api(rec["date"])
            if ok2:
                log(f"PUSH OK via API {msg2}")
                print(f"[推送成功] {msg2}（git 推送失败，已自动改用 API 通道）")
            else:
                log(f"PUSH FAILED {msg}；API 通道也失败：{msg2}")
                print(f"[推送失败] {msg}；API 通道也失败：{msg2}（本地数据已保留，线上暂以仓库现有数据为准）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
