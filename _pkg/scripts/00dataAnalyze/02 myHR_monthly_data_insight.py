# -*- coding: utf-8 -*-
"""
通用人头分析脚本 v2.1（错误修复 & 优化版）

主要修复 & 功能：
1. 修复 `infer_datetime_format` 已弃用告警（兼容 pandas 2.x）
2. 修复月份区间生成逻辑歧义，确保 trend / contract 图表日期正确
3. 修复空 DataFrame / 空 Series 下的 KeyError / AttributeError
4. 添加从环境变量读取文件路径的能力（配合 gradio_myhr_insight.py）
5. 添加 `if __name__ == "__main__"` 守卫，支持被导入
6. 优化 BandLevel 合并逻辑（更清晰）
7. 优化 Excel 写入阶段的健壮性
8. 添加统一的数据列不存在检查，避免隐蔽 KeyError

使用：
    pip install pandas openpyxl matplotlib numpy
    python myHR_monthly_data_insight.py

输出： C:/data/APAC/Headcount_Analytics.xlsx
"""

import os
import sys
import io
import re
import json
import glob
from datetime import date, timedelta
from urllib.request import urlopen
from urllib.error import URLError
import html.parser

# Windows console UTF-8 support
if sys.stdout.encoding and sys.stdout.encoding.upper() != 'UTF-8':
    try:
        sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
    except Exception:
        pass

import warnings
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")
warnings.filterwarnings("ignore", message="Mean of empty slice")

import numpy as np
import pandas as pd
from openpyxl.styles import Font
from openpyxl.chart import BarChart, Reference
# ===================== 配置区 =====================
# 默认数据目录 — 优先被环境变量 MYHR_DATA_DIR 覆盖
DATA_DIR = os.environ.get("MYHR_DATA_DIR", r"C:/data/APAC")
# 默认输入文件名模式 — 优先被环境变量 MYHR_INPUT_FILE 覆盖
INPUT_PATTERN = os.environ.get("MYHR_INPUT_FILE", "Employee_Headcount_*.csv")

COL = {
    "id": "User/Employee ID",
    "country": "Country/Region",
    "bu": "Business Unit Name",
    "location": "Location Name",
    "gender": "Gender",
    "status": "Employee Status",
    "contract": "Contract Type",
    "fte": "FTE",
    "is_fulltime": "Is Fulltime Employee",
    "dob": "Date of Birth (Visible)",
    "hire_date": "Employment Details Hire Date",
    "service_date": "Employment Details Adjusted Service Date",
    "band": "GJF Title Band",
    "level": "GJF Title Level",
    "role": "GJF Title Role",
    "salary_amt": "AnnualizedSalary-Amount",
    "salary_ccy": "AnnualizedSalary-Currency",
    "email": "Business Email Information Email Address",
}

AGE_BINS = [0, 25, 30, 35, 40, 45, 50, 60, 120]
AGE_LABELS = ["<25", "25-29", "30-34", "35-39", "40-44", "45-49", "50-59", "60+"]
TENURE_BINS = [0, 1, 3, 5, 10, 15, 20, 30, 100]
TENURE_LABELS = ["<1y", "1-3y", "3-5y", "5-10y", "10-15y", "15-20y", "20-30y", "30y+"]


# ===================== 工具函数 =====================


def _normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    """统一列名：合并多余空格、去除首尾空格"""
    df.columns = [re.sub(r"\s+", " ", str(c)).strip() for c in df.columns]
    return df


def _to_date_safe(s: pd.Series) -> pd.Series:
    """安全转换为日期类型（coerce 错误值 → NaT）"""
    return pd.to_datetime(s, errors="coerce")


def _years_between(d: pd.Series, today_ts: pd.Timestamp) -> pd.Series:
    """计算日期 Series 到 today_ts 的年数"""
    return ((today_ts - d).dt.days / 365.25).round(1)


def _count_by(df: pd.DataFrame, key: str, id_col: str) -> pd.DataFrame:
    """按 key 列分组统计 id_col 的非空计数"""
    if key not in df.columns:
        return pd.DataFrame({key: [], "人数": []})
    out = (
        df.groupby(key, observed=True)[id_col]
        .count()
        .sort_values(ascending=False)
        .reset_index()
        .rename(columns={id_col: "人数"})
    )
    return out


def _write_bar(
    ws,
    df_in: pd.DataFrame,
    title: str,
    x_label: str,
    y_label: str,
    anchor: str = "D2",
    width: int = 20,
    height: int = 12,
):
    """在工作表 ws 中写入 openpyxl 柱状图"""
    if df_in.empty or df_in.shape[0] == 0:
        return
    for i in range(1, df_in.shape[1] + 1):
        ws.cell(row=1, column=i).font = Font(bold=True)
    chart = BarChart()
    chart.title = title
    chart.x_axis.title = x_label
    chart.y_axis.title = y_label
    data = Reference(ws, min_col=2, min_row=1, max_row=df_in.shape[0] + 1)
    cats = Reference(ws, min_col=1, min_row=2, max_row=df_in.shape[0] + 1)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.width, chart.height = width, height
    ws.add_chart(chart, anchor)


def _col_exists(col_name: str) -> bool:
    """检查配置中的列名在 df 中是否存在"""
    return col_name in df.columns


def _rates_cache_path() -> str:
    """缓存文件路径"""
    return os.path.join(DATA_DIR, "_usd_rates_cache.json")


def _save_rates_cache(rates: dict) -> None:
    """保存汇率到缓存"""
    try:
        cache = {"timestamp": date.today().isoformat(), "rates": rates}
        with open(_rates_cache_path(), "w", encoding="utf-8") as f:
            json.dump(cache, f, ensure_ascii=False)
    except Exception as e:
        print(f"⚠️ 汇率缓存写入失败: {e}")


def _load_rates_cache() -> dict | None:
    """从缓存加载汇率，过期（>1天）返回 None"""
    try:
        path = _rates_cache_path()
        if not os.path.exists(path):
            return None
        with open(path, "r", encoding="utf-8") as f:
            cache = json.load(f)
        cached_date = cache.get("timestamp", "")
        rates = cache.get("rates", {})
        if not rates:
            return None
        if cached_date == date.today().isoformat():
            print(f"✅ 使用今日缓存汇率（{len(rates)} 种货币）")
        else:
            print(f"🕐 使用历史缓存汇率（{cached_date}，{len(rates)} 种货币）")
        return rates
    except Exception as e:
        print(f"⚠️ 汇率缓存加载失败: {e}")
        return None


def _fetch_usd_rates() -> dict:
    """
    从公开 API 获取 USD 为基准的实时汇率
    流程: 公开API → 缓存 → TE内部页面 → 空dict
    任何来源成功后自动写入缓存
    返回 dict: {"CNY": 7.24, "JPY": 149.5, ...}
    """
    # 首选：open.er-api.com
    url = "https://open.er-api.com/v6/latest/USD"
    try:
        with urlopen(url, timeout=5) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        if data.get("result") == "success":
            rates = data["rates"]
            print(f"✅ 已获取实时汇率（{len(rates)} 种货币）")
            _save_rates_cache(rates)
            return rates
    except (URLError, json.JSONDecodeError, Exception) as e:
        print(f"[WARN] 公开API获取汇率失败: {e}")

    # 降级1：缓存
    cached = _load_rates_cache()
    if cached is not None:
        return cached

    # 降级2：可选的内部汇率页面（地址由环境变量提供，仓库不含内部地址）
    internal_fx_url = os.environ.get("WORKBENCH_FX_INTERNAL_URL", "").strip()
    if internal_fx_url:
        print("🔄 尝试从配置的内部汇率页面获取...")
        try:
            with urlopen(internal_fx_url, timeout=10) as resp:
                html = resp.read().decode("utf-8", errors="replace")
            rates = _parse_internal_rate_page(html)
            if rates:
                print(f"✅ 已从内部页面获取汇率（{len(rates)} 种货币）")
                _save_rates_cache(rates)
                return rates
        except Exception as e2:
            print(f"⚠️ 内部汇率页面获取失败: {e2}")

    print("⚠️ 所有汇率获取方式均失败，将仅按原币种输出")
    return {}


def _parse_internal_rate_page(html: str) -> dict:
    """
    解析 内部汇率页面 (RateInquiry.aspx) 的 HTML
    提取 USD 基准汇率，返回 {"CNY": 7.24, ...} 或空 dict
    支持 HTMLParser 解析和正则表达式两种方式
    """
    rates = {}

    # 方法1：HTMLParser 解析 table 结构
    class _RateParser(html.parser.HTMLParser):
        def __init__(self):
            super().__init__()
            self._in_tr = False
            self._cells = []
            self._capture = False

        def handle_starttag(self, tag, attrs):
            if tag == "tr":
                self._in_tr = True
                self._cells = []
            elif self._in_tr and tag in ("td", "th"):
                self._capture = True

        def handle_endtag(self, tag):
            if tag == "tr":
                if self._in_tr and len(self._cells) >= 2:
                    ccy = self._cells[0].strip().upper()
                    try:
                        val = float(self._cells[1].strip())
                        if len(ccy) == 3 and val > 0:
                            rates[ccy] = val
                    except ValueError:
                        pass
                self._in_tr = False
                self._cells = []
            elif tag in ("td", "th"):
                self._capture = False

        def handle_data(self, data):
            if self._capture:
                self._cells.append(data)

    parser = _RateParser()
    parser.feed(html)

    if rates:
        return rates

    # 方法2：正则表达式兜底 — 匹配常见货币/汇率行
    for match in re.finditer(
        r"<td[^>]*>\\s*([A-Z]{3})\\s*</td>\\s*<td[^>]*>\\s*([0-9]+\\.?[0-9]*)\\s*</td>",
        html, re.IGNORECASE
    ):
        ccy, val_str = match.groups()
        try:
            val = float(val_str)
            if val > 0:
                rates[ccy] = val
        except ValueError:
            continue

    return rates


# ===================== HTML 报告生成 =====================


def _generate_html_report(
    total_headcount, active_headcount,
    country_df, contract_df, bandlevel_df,
    email_pivot, ageband_df, tenure_df,
    trend_hire, pivot_country, pivot_contract,
    country_contract_pivot, country_contract_pct,
    recent3_analysis, recent3_hiring_by_country,
    recent3_hiring_by_country_pct, recent3_hiring_by_type,
    recent3_hiring_by_labor,
    png_files, file_date,
    cross_country_df=None, cross_country_by_mgr_df=None,
    cross_country_total_employees=0, cross_country_total_managers=0,
    probation_past3m_df=None, probation_future8w_df=None, probation_png=None,
    probation_weeks_df=None, probation_weeks_chart=None,
):
    """生成自包含的 HTML 报告"""
    html_parts = []
    
    html_parts.append('''<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Headcount Analytics Report - ''' + file_date + '''</title>
<style>
:root {
    --bg: #fafaf7; --surface: #ffffff; --fg: #1a1916;
    --muted: #6b6964; --border: #e8e5df; --accent: #c96442;
    --accent-soft: color-mix(in oklch, var(--accent) 14%, transparent);
    --fg-soft: color-mix(in oklch, var(--fg) 6%, transparent);
    --font-display: 'Noto Serif SC', 'Source Han Serif SC', 'SimSun', Georgia, 'Times New Roman', serif;
    --font-body: 'Noto Sans SC', 'Source Han Sans SC', 'PingFang SC', 'Microsoft YaHei', -apple-system, BlinkMacSystemFont, 'Segoe UI', system-ui, sans-serif;
    --font-mono: ui-monospace, 'JetBrains Mono', 'SF Mono', Menlo, 'Cascadia Code', Consolas, monospace;
    --fs-h1: clamp(36px, 5vw, 60px); --fs-h2: clamp(28px, 4vw, 40px);
    --fs-h3: 20px; --fs-lead: 18px; --fs-body: 15px; --fs-meta: 13px;
    --gap-xs: 8px; --gap-sm: 12px; --gap-md: 20px;
    --gap-lg: 32px; --gap-xl: 56px; --gap-2xl: 96px;
    --container: 1120px; --gutter: 24px;
    --radius: 10px; --radius-lg: 16px;
}
*, *::before, *::after { box-sizing: border-box; }
html { scroll-behavior: smooth; -webkit-text-size-adjust: 100%; }
body {
    margin: 0; font-family: var(--font-body); background: var(--bg);
    color: var(--fg); line-height: 1.55;
    -webkit-font-smoothing: antialiased; text-rendering: optimizeLegibility;
    padding: 48px 20px 80px;
}
img, svg { display: block; max-width: 100%; }
p { text-wrap: pretty; }
h1, h2, h3, h4 { text-wrap: balance; }
.container { max-width: var(--container); margin-inline: auto; padding-inline: var(--gutter); }
.page { max-width: 980px; margin: 0 auto; }
header { margin-bottom: var(--gap-xl); }
h1 { font-family: var(--font-display); font-size: var(--fs-h1); font-weight: 500; letter-spacing: -0.02em; margin: 0; line-height: 1.1; }
h2 { font-family: var(--font-display); font-size: var(--fs-h2); font-weight: 500; letter-spacing: -0.015em; margin: var(--gap-xl) 0 var(--gap-lg); }
h3 { font-family: var(--font-display); font-size: var(--fs-h3); font-weight: 600; margin: var(--gap-lg) 0 var(--gap-md); }
.eyebrow { font-family: var(--font-mono); font-size: 11px; text-transform: uppercase; letter-spacing: 0.08em; color: var(--muted); margin-bottom: var(--gap-sm); }
.kpi-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: var(--gap-md); margin-bottom: var(--gap-xl); }
.kpi-card { background: var(--surface); border: 1px solid var(--border); border-radius: var(--radius-lg); padding: var(--gap-lg); }
.kpi-label { font-size: var(--fs-meta); color: var(--muted); margin-bottom: var(--gap-xs); }
.kpi-value { font-family: var(--font-mono); font-size: 36px; font-weight: 600; color: var(--fg); }
.kpi-sub { font-size: var(--fs-meta); color: var(--muted); }
.data-table { width: 100%; border-collapse: collapse; background: var(--surface); border-radius: var(--radius-lg); overflow: hidden; }
.data-table th { text-align: left; padding: var(--gap-sm) var(--gap-md); background: var(--fg-soft); font-weight: 500; font-size: var(--fs-meta); text-transform: uppercase; letter-spacing: 0.04em; color: var(--muted); border-bottom: 1px solid var(--border); white-space: nowrap; }
.data-table td { padding: var(--gap-sm) var(--gap-md); border-bottom: 1px solid var(--border); font-size: var(--fs-body); }
.data-table tr:last-child td { border-bottom: none; }
.data-table tr:hover td { background: var(--fg-soft); }
.section { margin-bottom: var(--gap-xl); }
.chart-container { background: var(--surface); border: 1px solid var(--border); border-radius: var(--radius-lg); padding: var(--gap-lg); margin-top: var(--gap-md); }
.chart-container img { max-width: 100%; height: auto; }

/* Entrance animation — v3.0 animation discipline */
@keyframes fade-up {
    from { opacity: 0; transform: translateY(12px); }
    to { opacity: 1; transform: translateY(0); }
}
.kpi-card, .chart-container {
    animation: fade-up 0.4s ease-out both;
}
.kpi-card:nth-child(2) { animation-delay: 0.1s; }
.kpi-card:nth-child(3) { animation-delay: 0.2s; }
.chart-container { animation-delay: 0.15s; }
@media (prefers-reduced-motion: reduce) {
    *, *::before, *::after { animation-duration: 0.01ms !important; transition-duration: 0.01ms !important; }
}
.summary-row { display: flex; gap: var(--gap-lg); flex-wrap: wrap; }
.summary-item { flex: 1; min-width: 150px; }
.sub-section { margin-top: var(--gap-lg); padding-top: var(--gap-lg); border-top: 1px solid var(--border); }
@media (max-width: 768px) {
    .kpi-grid { grid-template-columns: 1fr; }
    .data-table { font-size: var(--fs-meta); }
    .data-table th, .data-table td { padding: var(--gap-xs) var(--gap-sm); }
}
</style>
</head>
<body>
<div class="page">
<header>
<div class="eyebrow">HEADCOUNT ANALYTICS REPORT</div>
<h1>Headcount Analytics Report</h1>
<p style="font-size: var(--fs-lead); color: var(--muted); margin-top: var(--gap-sm);">Data Date: ''' + file_date + '''</p>
</header>''')
    
    html_parts.append('''
<section class="section" data-od-id="kpi-summary">
<h2>Overview</h2>
<div class="kpi-grid">
<div class="kpi-card">
<div class="kpi-label">Total Headcount</div>
<div class="kpi-value">''')
    html_parts.append(str(total_headcount))
    html_parts.append('''
</div>
</div>
<div class="kpi-card">
<div class="kpi-label">Active Headcount</div>
<div class="kpi-value">''')
    html_parts.append(str(active_headcount))
    html_parts.append('''</div>
<div class="kpi-sub">Active Rate: ''')
    html_parts.append(f'{active_headcount / total_headcount * 100:.1f}%')
    html_parts.append('''</div>
</div>
</div>
</section>''')
    
    html_parts.append('''
<section class="section" data-od-id="country-breakdown">
<h2>Country/Region Distribution</h2>
<table class="data-table">
<thead>
<tr><th scope="col">Country/Region</th><th scope="col">Headcount</th><th scope="col">%</th></tr>
</thead>
<tbody>
''')
    html_parts.append(_df_to_html(country_df, ['人数'], total_headcount))
    html_parts.append('''</tbody>
</table>
''')
    html_parts.append(_chart_section('country_contract_stacked.png', 'Contract Type by Country', png_files))
    html_parts.append('''</section>''')
    
    html_parts.append('''
<section class="section" data-od-id="contract-types">
<h2>Contract Type Distribution</h2>
<table class="data-table">
<thead>
<tr><th scope="col">Contract Type</th><th scope="col">Headcount</th><th scope="col">%</th></tr>
</thead>
<tbody>
''')
    html_parts.append(_df_to_html(contract_df, ['人数'], total_headcount))
    html_parts.append('''</tbody>
</table>
</section>''')
    html_parts.append(_chart_section('country_bu_stacked.png', 'Top 10 Business Units by Country (Stacked)', png_files))
    
    html_parts.append('''
<section class="section" data-od-id="bandlevel-dist">
<h2>BandLevel Distribution</h2>
<table class="data-table">
<thead>
<tr><th scope="col">BandLevel</th><th scope="col">Headcount</th><th scope="col">%</th></tr>
</thead>
<tbody>
''')
    html_parts.append(_df_to_html(bandlevel_df, ['人数'], total_headcount))
    html_parts.append('''</tbody>
</table>
</section>''')
    
    html_parts.append('''
<section class="section" data-od-id="country-contract-pivot">
<h2>Country × Contract Analysis</h2>
<h3>Headcount</h3>
<table class="data-table">
<thead>
<tr>
''')
    html_parts.append(_pivot_table_header(country_contract_pivot))
    html_parts.append('''</tr>
</thead>
<tbody>
''')
    html_parts.append(_pivot_table_rows(country_contract_pivot))
    html_parts.append('''</tbody>
</table>
<div class="sub-section">
<h3>% Share</h3>
<table class="data-table">
<thead>
<tr>
''')
    html_parts.append(_pivot_table_header(country_contract_pct))
    html_parts.append('''</tr>
</thead>
<tbody>
''')
    html_parts.append(_pivot_table_rows_pct(country_contract_pct))
    html_parts.append('''</tbody>
</table>
</div>
</section>''')
    
    html_parts.append('''
<section class="section" data-od-id="email-analysis">
<h2>Company Email Analysis</h2>
<table class="data-table">
<thead>
<tr><th scope="col">Country/Region</th><th scope="col">Contract Type</th><th scope="col">Has Email</th><th scope="col">No Email</th><th scope="col">Total</th></tr>
</thead>
<tbody>
''')
    html_parts.append(_email_pivot_to_html(email_pivot))
    html_parts.append('''</tbody>
</table>
''')
    html_parts.append(_chart_section('email_analysis_stacked.png', 'Email Distribution', png_files))
    html_parts.append('''</section>''')
    
    html_parts.append('''
<section class="section" data-od-id="age-structure">
<h2>Age Structure</h2>
<table class="data-table">
<thead>
<tr><th scope="col">Age Band</th><th scope="col">Headcount</th></tr>
</thead>
<tbody>
''')
    html_parts.append(_df_to_html(ageband_df, ['人数'], None))
    html_parts.append('''</tbody>
</table>
''')
    html_parts.append(_chart_section('age_hist_v2.png', 'Age Distribution', png_files))
    html_parts.append('''</section>''')
    
    html_parts.append('''
<section class="section" data-od-id="tenure-structure">
<h2>Tenure Structure</h2>
<table class="data-table">
<thead>
<tr><th scope="col">Tenure Band</th><th scope="col">Headcount</th></tr>
</thead>
<tbody>
''')
    html_parts.append(_df_to_html(tenure_df, ['人数'], None))
    html_parts.append('''</tbody>
</table>
''')
    html_parts.append(_chart_section('tenure_hist_v2.png', 'Tenure Distribution', png_files))
    html_parts.append('''</section>''')
    
    html_parts.append('''
<section class="section" data-od-id="hire-trend">
<h2>12-Month Hiring Trend</h2>
<table class="data-table">
<thead>
<tr><th scope="col">Month</th><th scope="col">Hires</th></tr>
</thead>
<tbody>
''')
    html_parts.append(_trend_to_html(trend_hire))
    html_parts.append('''</tbody>
</table>
''')
    html_parts.append(_chart_section('hire_trend_v2.png', 'Hiring Trend', png_files))
    html_parts.append('''</section>''')
    
    html_parts.append('''
<section class="section" data-od-id="country-hire-trend">
<h2>Hiring Trend by Country (12m)</h2>
<table class="data-table">
<thead>
<tr>
''')
    html_parts.append(_pivot_table_header(pivot_country))
    html_parts.append('''</tr>
</thead>
<tbody>
''')
    html_parts.append(_pivot_table_rows(pivot_country))
    html_parts.append('''</tbody>
</table>
''')
    html_parts.append(_chart_section('country_hire_trend_v2.png', 'Hiring Trend by Country', png_files))
    html_parts.append('''</section>''')
    
    html_parts.append('''
<section class="section" data-od-id="contract-hire-trend">
<h2>Hiring Trend by Contract (12m)</h2>
<table class="data-table">
<thead>
<tr>
''')
    html_parts.append(_pivot_table_header(pivot_contract))
    html_parts.append('''</tr>
</thead>
<tbody>
''')
    html_parts.append(_pivot_table_rows(pivot_contract))
    html_parts.append('''</tbody>
</table>
''')
    html_parts.append(_chart_section('contract_trend_v2.png', 'Hiring Trend by Contract', png_files))
    html_parts.append('''</section>''')
    
    html_parts.append('''
<section class="section" data-od-id="recent3-analysis">
<h2>3-Month Hiring Analysis</h2>
<table class="data-table">
<thead>
<tr><th scope="col">Month</th><th scope="col">Hires</th><th scope="col">%</th></tr>
</thead>
<tbody>
''')
    html_parts.append(_recent3_to_html(recent3_analysis))
    html_parts.append('''</tbody>
</table>
''')
    
    if recent3_hiring_by_country is not None:
        html_parts.append('''
<div class="sub-section">
<h3>By Country/Region (Hires)</h3>
<table class="data-table">
<thead>
<tr>
''')
        html_parts.append(_pivot_table_header(recent3_hiring_by_country))
        html_parts.append('''</tr>
</thead>
<tbody>
''')
        html_parts.append(_pivot_table_rows(recent3_hiring_by_country))
        html_parts.append('''</tbody>
</table>
</div>''')
    
    if recent3_hiring_by_country_pct is not None:
        html_parts.append('''
<div class="sub-section">
<h3>By Country/Region (% Share)</h3>
<table class="data-table">
<thead>
<tr>
''')
        html_parts.append(_pivot_table_header(recent3_hiring_by_country_pct))
        html_parts.append('''</tr>
</thead>
<tbody>
''')
        html_parts.append(_pivot_table_rows_pct(recent3_hiring_by_country_pct))
        html_parts.append('''</tbody>
</table>
</div>''')
    
    if recent3_hiring_by_type is not None:
        html_parts.append('''
<div class="sub-section">
<h3>By Employee Type (Monthly)</h3>
<table class="data-table">
<thead>
<tr><th scope="col">Month</th><th scope="col">Employee Type</th><th scope="col">Hires</th><th scope="col">%</th></tr>
</thead>
<tbody>
''')
        html_parts.append(_recent3_type_to_html(recent3_hiring_by_type))
        html_parts.append('''</tbody>
</table>
</div>''')

    if recent3_hiring_by_labor is not None:
        html_parts.append('''
<div class="sub-section">
<h3>By Labor Indicator (Monthly)</h3>
<table class="data-table">
<thead>
<tr><th scope="col">Month</th><th scope="col">Country/Region</th><th scope="col">Labor Indicator</th><th scope="col">Hires</th><th scope="col">%</th></tr>
</thead>
<tbody>
''')
        html_parts.append(_recent3_labor_to_html(recent3_hiring_by_labor))
        html_parts.append('''</tbody>
</table>
</div>''')
    
    html_parts.append('''
</section>

<section class="section" data-od-id="cross-country-managers">
<h2>Cross-Country Manager Analysis</h2>

<h3>By Employee Country</h3>
<p>Employees whose direct manager is in a different country (unique managers)</p>
<table class="data-table">
<thead>
<tr><th scope="col">Employee Country</th><th scope="col">Employees</th><th scope="col">Unique Managers</th><th scope="col">Manager Country Distribution (Unique)</th></tr>
</thead>
<tbody>
''')
    if cross_country_df is not None and not cross_country_df.empty:
        for _, row in cross_country_df.iterrows():
            emp_ctry = str(row["员工所在国家"])
            emp_cnt = int(row["员工人数"])
            mgr_cnt = int(row["跨国家经理人数"])
            dist_str = str(row.get("经理国家分布", ""))
            html_parts.append(f'<tr><th scope="row">{emp_ctry}</th><td>{emp_cnt}</td><td>{mgr_cnt}</td><td style="font-size:12px;color:var(--muted);white-space:normal;word-break:break-all">{dist_str}</td></tr>')
        # 汇总行
        emp_sum = int(cross_country_df["员工人数"].sum())
        html_parts.append(f'<tr style="font-weight:bold;border-top:2px solid var(--accent)"><th scope="row">Total（去重）</th><td>{cross_country_total_employees}</td><td>{cross_country_total_managers}</td><td style="font-size:12px;color:var(--muted)">{emp_sum} 条记录（含重复经理）</td></tr>')
    else:
        html_parts.append('<tr><td colspan="4">No cross-country management data</td></tr>')
    html_parts.append('''</tbody>
</table>

<h3>By Manager Country</h3>
<p>Managers managing employees in different countries</p>
<table class="data-table">
<thead>
<tr><th scope="col">Manager Country</th><th scope="col">Cross-Country Reports</th><th scope="col">Unique Managers</th><th scope="col">Employee Country Distribution</th></tr>
</thead>
<tbody>
''')
    if cross_country_by_mgr_df is not None and not cross_country_by_mgr_df.empty:
        for _, row in cross_country_by_mgr_df.iterrows():
            mgr_ctry = str(row["经理所在国家"])
            emp_cnt = int(row["管理的跨国家员工数"])
            mgr_cnt = int(row["经理数量"])
            dist_str = str(row.get("员工来源分布", ""))
            html_parts.append(f'<tr><th scope="row">{mgr_ctry}</th><td>{emp_cnt}</td><td>{mgr_cnt}</td><td style="font-size:12px;color:var(--muted);white-space:normal;word-break:break-all">{dist_str}</td></tr>')
        # 汇总行
        mgr_sum = int(cross_country_by_mgr_df["经理数量"].sum())
        html_parts.append(f'<tr style="font-weight:bold;border-top:2px solid var(--accent)"><th scope="row">Total（去重）</th><td>{cross_country_total_employees}</td><td>{cross_country_total_managers}</td><td style="font-size:12px;color:var(--muted)">{mgr_sum} 位经理</td></tr>')
    else:
        html_parts.append('<tr><td colspan="5">No data</td></tr>')
    html_parts.append('''</tbody>
</table>
</section>

<section class="section" data-od-id="probation-analysis">
<h2>Probation End Analysis</h2>

<h3>Past 3 Months Expired (by Month/Country)</h3>
<table class="data-table">
<thead>
<tr>''')
    if probation_past3m_df is not None and not probation_past3m_df.empty:
        html_parts.append(_pivot_table_header(probation_past3m_df))
    else:
        html_parts.append('<th scope="col">No data</th>')
    html_parts.append('''</tr>
</thead>
<tbody>
''')
    if probation_past3m_df is not None and not probation_past3m_df.empty:
        html_parts.append(_pivot_table_rows(probation_past3m_df))
    else:
        html_parts.append('<tr><td>No data</td></tr>')
    html_parts.append('''</tbody>
</table>

<h3>Next 8 Weeks Expiring (by Week/Country)</h3>
<table class="data-table">
<thead>
<tr>''')
    if probation_future8w_df is not None and not probation_future8w_df.empty:
        html_parts.append(_pivot_table_header(probation_future8w_df))
    else:
        html_parts.append('<th scope="col">No data</th>')
    html_parts.append('''</tr>
</thead>
<tbody>
''')
    if probation_future8w_df is not None and not probation_future8w_df.empty:
        html_parts.append(_pivot_table_rows(probation_future8w_df))
    else:
        html_parts.append('<tr><td>No data</td></tr>')
    html_parts.append('''</tbody>
</table>
''')
    if probation_future8w_df is not None and not probation_future8w_df.empty:
        html_parts.append('<div class="chart-container"><h3>Probation Expiry - Next 8 Weeks by Country</h3><p style="color:var(--muted)">数据见上方表格</p></div>')
    html_parts.append('''
</section>

<section class="section" data-od-id="probation-weeks-dist">
<h2>Probation Duration - Last 6 Months Hires</h2>
<table class="data-table">
<thead>
<tr>''')
    if probation_weeks_df is not None and not probation_weeks_df.empty:
        html_parts.append(_pivot_table_header(probation_weeks_df))
    else:
        html_parts.append('<th scope="col">No data</th>')
    html_parts.append('''</tr>
</thead>
<tbody>
''')
    if probation_weeks_df is not None and not probation_weeks_df.empty:
        html_parts.append(_pivot_table_rows(probation_weeks_df))
    else:
        html_parts.append('<tr><td>No data</td></tr>')
    html_parts.append('''</tbody>
</table>
''')
    if probation_weeks_df is not None and not probation_weeks_df.empty:
        html_parts.append('<div class="chart-container"><h3>Probation Duration Distribution</h3><p style="color:var(--muted)">数据见上方表格</p></div>')
    html_parts.append('''
</section>

</div>
</body>
</html>''')
    
    return ''.join(html_parts)


def _df_to_html(df, count_cols, total):
    """将 DataFrame 转换为 HTML 表格行"""
    if df.empty:
        return '<tr><td colspan="3">No data</td></tr>'
    rows = []
    for _, row in df.iterrows():
        key = row.iloc[0]
        counts = []
        for col in count_cols:
            count = int(row.get(col, 0))
            counts.append(count)
        total_count = sum(counts)
        pct = f'{total_count / total * 100:.1f}%' if total else '-'
        cells = [f'<th scope="row">{key}</th>'] + [f'<td>{c}</td>' for c in counts] + [f'<td>{pct}</td>']
        rows.append('<tr>' + ''.join(cells) + '</tr>')
    return '\n'.join(rows)


def _email_pivot_to_html(pivot):
    """将邮箱透视表转换为 HTML"""
    if pivot.empty:
        return '<tr><td colspan="5">No data</td></tr>'
    rows = []
    for idx in pivot.index:
        if isinstance(idx, tuple):
            country, contract_type = idx
        else:
            country = idx
            contract_type = '-'
        has_email = int(pivot.loc[idx].get(True, 0))
        no_email = int(pivot.loc[idx].get(False, 0))
        total = has_email + no_email
        rows.append(f'<tr><th scope="row">{country}</th><td>{contract_type}</td><td>{has_email}</td><td>{no_email}</td><td>{total}</td></tr>')
    return '\n'.join(rows)


def _salary_table_header(df):
    """生成薪酬表格表头"""
    if df.empty:
        return '<th scope="col">Currency</th><th scope="col">Samples</th><th scope="col">Avg Annual Salary</th><th scope="col">Median</th><th scope="col">Min</th><th scope="col">Max</th>'
    cols = df.columns.tolist()
    return ''.join([f'<th scope="col">{c}</th>' for c in cols])


def _salary_table_rows(df):
    """生成薪酬表格行"""
    if df.empty:
        return '<tr><td colspan="6">No data</td></tr>'
    rows = []
    for _, row in df.iterrows():
        cells = []
        for col in df.columns:
            val = row[col]
            if pd.api.types.is_numeric_dtype(type(val)) or (hasattr(val, 'dtype') and pd.api.types.is_numeric_dtype(val.dtype)):
                if pd.isna(val):
                    cells.append('<td>-</td>')
                elif isinstance(val, (int, np.integer)):
                    cells.append(f'<td>{val:,}</td>')
                else:
                    cells.append(f'<td>{val:.2f}</td>')
            else:
                cells.append(f'<td>{val}</td>')
        rows.append('<tr>' + ''.join(cells) + '</tr>')
    return '\n'.join(rows)


def _trend_to_html(df):
    """将趋势数据转换为 HTML"""
    if df.empty:
        return '<tr><td colspan="2">No data</td></tr>'
    rows = []
    for _, row in df.iterrows():
        rows.append(f'<tr><th scope="row">{row["月份"]}</th><td>{row["入职人数"]}</td></tr>')
    return '\n'.join(rows)


def _chart_section(filename, title, png_files):
    """图表已替换为数据表，不再使用图片"""
    return ''


def _pivot_table_header(df):
    """生成透视表表头"""
    if df.empty:
        return '<th scope="col">Country/Region</th>'
    if hasattr(df.index, 'name') and df.index.name:
        cols = [df.index.name] + df.columns.tolist()
    else:
        cols = ['Country/Region'] + df.columns.tolist()
    return ''.join([f'<th scope="col">{c}</th>' for c in cols])


def _pivot_table_rows(df):
    """生成透视表数据行"""
    if df.empty:
        return '<tr><td colspan="100">No data</td></tr>'
    rows = []
    for idx, row in df.iterrows():
        cells = [f'<th scope="row">{idx}</th>']
        for col in df.columns:
            val = row[col]
            if pd.api.types.is_numeric_dtype(type(val)) or (hasattr(val, 'dtype') and pd.api.types.is_numeric_dtype(val.dtype)):
                if pd.isna(val):
                    cells.append('<td>-</td>')
                elif isinstance(val, (int, np.integer)):
                    cells.append(f'<td>{int(val):,}</td>')
                else:
                    cells.append(f'<td>{val:.0f}</td>')
            else:
                cells.append(f'<td>{val}</td>')
        rows.append('<tr>' + ''.join(cells) + '</tr>')
    return '\n'.join(rows)


def _pivot_table_rows_pct(df):
    """生成透视表百分比数据行"""
    if df.empty:
        return '<tr><td colspan="100">No data</td></tr>'
    rows = []
    for idx, row in df.iterrows():
        cells = [f'<th scope="row">{idx}</th>']
        for col in df.columns:
            val = row[col]
            if pd.api.types.is_numeric_dtype(type(val)) or (hasattr(val, 'dtype') and pd.api.types.is_numeric_dtype(val.dtype)):
                if pd.isna(val):
                    cells.append('<td>-</td>')
                else:
                    cells.append(f'<td>{val:.1f}%</td>')
            else:
                cells.append(f'<td>{val}</td>')
        rows.append('<tr>' + ''.join(cells) + '</tr>')
    return '\n'.join(rows)


def _recent3_to_html(df):
    """生成最近3个月分析表格行"""
    if df is None or df.empty:
        return '<tr><td colspan="3">No data</td></tr>'
    rows = []
    for _, row in df.iterrows():
        rows.append(f'<tr><th scope="row">{row["月份"]}</th><td>{row["入职人数"]}</td><td>{row["占比"]}</td></tr>')
    return '\n'.join(rows)


def _recent3_type_to_html(df):
    """生成最近3个月按类型分析表格行"""
    if df is None or df.empty:
        return '<tr><td colspan="4">No data</td></tr>'
    rows = []
    for _, row in df.iterrows():
        rows.append(f'<tr><th scope="row">{row["月份"]}</th><td>{row["员工类型"]}</td><td>{row["入职人数"]}</td><td>{row["占比"]}</td></tr>')
    return '\n'.join(rows)


def _recent3_labor_to_html(df):
    """生成最近3个月按Labor Indicator分析表格行（含国家）"""
    if df is None or df.empty:
        return '<tr><td colspan="5">No data</td></tr>'
    rows = []
    for _, row in df.iterrows():
        rows.append(f'<tr><th scope="row">{row["月份"]}</th><td>{row["Country/Region"]}</td><td>{row["Labor Indicator"]}</td><td>{row["入职人数"]}</td><td>{row["占比"]}</td></tr>')
    return '\n'.join(rows)


# ===================== 读取数据 =====================

# 查找匹配的文件（先环境变量模式，再依次回退扩展名）
# 查找匹配的文件（先环境变量模式，再依次回退扩展名，支持 CSV / xlsx / xls）
patterns_to_try = [
    os.path.join(DATA_DIR, INPUT_PATTERN),                 # 环境变量指定模式
    os.path.join(DATA_DIR, "Employee_Headcount*.xlsx"),    # Excel 格式（含多下划线文件名）
    os.path.join(DATA_DIR, "Employee_Headcount*.xls"),     # 旧版 Excel
    os.path.join(DATA_DIR, "Employee_Headcount*.csv"),     # CSV 格式
]
candidates = []
for pat in patterns_to_try:
    candidates = sorted(glob.glob(pat))
    if candidates:
        break

if not candidates:
    raise FileNotFoundError(
        f"在 {DATA_DIR} 中未找到匹配 '{INPUT_PATTERN}' 的文件"
    )

# 按文件修改时间取最新（比 str 排序更可靠）
candidates.sort(key=os.path.getmtime, reverse=True)
INPUT_XLSX = candidates[0]
print(f"使用文件: {INPUT_XLSX}")

# 根据输入文件的日期生成输出文件名
basename = os.path.splitext(os.path.basename(INPUT_XLSX))[0]
# 尝试从文件名中提取日期（如 Employee_Headcount_20250601 → 20250601）
m = re.search(r"(\d{8})", basename)
if m:
    file_date = m.group(1)
else:
    # 回退：使用文件修改日期
    mtime = os.path.getmtime(INPUT_XLSX)
    file_date = date.fromtimestamp(mtime).strftime("%Y%m%d")
OUTPUT_XLSX = os.path.join(DATA_DIR, f"Headcount_Analytics_{file_date}.xlsx")

try:
    if INPUT_XLSX.endswith(".csv"):
        df = pd.read_csv(INPUT_XLSX, low_memory=False, encoding="utf-8")
    else:
        df = pd.read_excel(INPUT_XLSX)
    df = _normalize_columns(df)
except Exception as e:
    print(f"读取文件失败: {str(e)}")
    raise

# 基础清洗：字符串列去除首尾空格
string_cols = df.select_dtypes(include="object").columns
for c in string_cols:
    df[c] = df[c].astype(str).str.strip()
df.replace({"": np.nan, "nan": np.nan, "NaN": np.nan, "None": np.nan}, inplace=True)

# ----- 公司邮箱判断 -----
email_col = COL["email"]
if email_col in df.columns:
    email_lower = df[email_col].astype(str).str.lower()
    df["有公司邮箱"] = (
        email_lower.str.endswith("@te.com") &
        ~email_lower.eq("noreply@example.com")
    )
else:
    df["有公司邮箱"] = False

# 数值化
for c in [COL["fte"], COL["salary_amt"]]:
    if c in df.columns:
        df[c] = pd.to_numeric(df[c], errors="coerce")

# 日期字段
today_ts = pd.Timestamp(date.today())

dob = _to_date_safe(df.get(COL["dob"], pd.Series([np.nan] * len(df))))
hire = _to_date_safe(df.get(COL["hire_date"], pd.Series([np.nan] * len(df))))
service = _to_date_safe(df.get(COL["service_date"], pd.Series([np.nan] * len(df))))

# 如果 Adjusted Service Date 全为空，则用 Hire Date 填充
if service.isna().all() and not hire.isna().all():
    service = hire
elif not service.isna().all():
    service = service.fillna(hire)

# 年龄 & 工龄
df["年龄(年)"] = _years_between(dob, today_ts)
df["工龄(年)"] = _years_between(service, today_ts)

# 分档
df["年龄段"] = pd.cut(
    df["年龄(年)"], bins=AGE_BINS, labels=AGE_LABELS, right=False
)
df["工龄段"] = pd.cut(
    df["工龄(年)"], bins=TENURE_BINS, labels=TENURE_LABELS, right=False
)

# ----- Band + Level 合并 -----
band_col = COL["band"]
level_col = COL["level"]
has_band = band_col in df.columns
has_level = level_col in df.columns

if has_band and has_level:
    # 将 NaN 转为空字符串再做拼接，避免 "nan-xxx"
    band_s = df[band_col].fillna("").astype(str)
    level_s = df[level_col].fillna("").astype(str)
    df["BandLevel"] = np.where(
        (band_s == "") & (level_s == ""),
        np.nan,
        np.where(
            band_s == "", level_s,
            np.where(level_s == "", band_s, band_s + "-" + level_s)
        ),
    )
elif has_band:
    df["BandLevel"] = df[band_col]
elif has_level:
    df["BandLevel"] = df[level_col]
else:
    df["BandLevel"] = np.nan

# ===================== 指标与分布 =====================
id_col = COL["id"]
status_col = COL["status"]

total_headcount = int(df[id_col].notna().sum())
active_headcount = 0
if status_col in df.columns:
    active_mask = df[status_col].str.lower().eq("active").fillna(False)
    active_headcount = int(df[active_mask][id_col].notna().sum())

# 单维度分布
country_df = _count_by(df, COL["country"], id_col)
bu_df = _count_by(df, COL["bu"], id_col)
gender_df = _count_by(df, COL["gender"], id_col)
contract_df = _count_by(df, COL["contract"], id_col)
bandlevel_df = _count_by(df, "BandLevel", id_col)
ageband_df = _count_by(df, "年龄段", id_col)
tenure_df = _count_by(df, "工龄段", id_col)

# 交叉：国家/地区 × 合同类型
country_contract_pivot = pd.DataFrame()
country_contract_pct = pd.DataFrame()
if COL["country"] in df.columns and COL["contract"] in df.columns:
    country_contract_pivot = (
        df.groupby([COL["country"], COL["contract"]], observed=True)[id_col]
        .count()
        .unstack(fill_value=0)
        .sort_index()
    )
    if not country_contract_pivot.empty:
        country_contract_pct = country_contract_pivot.div(
            country_contract_pivot.sum(axis=1), axis=0
        ) * 100
        country_contract_pct = country_contract_pct.round(1)

# Top10 地点
if COL["location"] in df.columns:
    location_df = (
        df.groupby(COL["location"], observed=True)[id_col]
        .count()
        .sort_values(ascending=False)
        .head(10)
        .reset_index()
        .rename(columns={id_col: "人数"})
    )
else:
    location_df = pd.DataFrame({"地点": [], "人数": []})

# 交叉：性别 × BandLevel（堆叠）
cross_gender_bl = pd.DataFrame()
if COL["gender"] in df.columns and "BandLevel" in df.columns:
    cross_gender_bl = (
        df.groupby([COL["gender"], "BandLevel"], observed=True)[id_col]
        .count()
        .unstack(fill_value=0)
    )

# ---------- 国家×员工类型×公司邮箱分析 ----------
email_pivot = pd.DataFrame()
email_pivot_pct = pd.DataFrame()
if COL["country"] in df.columns and COL["contract"] in df.columns and "有公司邮箱" in df.columns:
    email_pivot = (
        df.groupby([COL["country"], COL["contract"], "有公司邮箱"], observed=True)[id_col]
        .count()
        .unstack("有公司邮箱", fill_value=0)
        .sort_index()
    )
    if not email_pivot.empty:
        email_pivot_pct = email_pivot.div(email_pivot.sum(axis=1), axis=0) * 100
        email_pivot_pct = email_pivot_pct.round(1)

# 薪酬（按币种 → 统一折合 USD）
# 先去获取实时汇率
USD_RATES = _fetch_usd_rates()

sal_df = pd.DataFrame()
sal_usd_df = pd.DataFrame()
has_salary_data = (COL["salary_ccy"] in df.columns) and (COL["salary_amt"] in df.columns)

if has_salary_data:
    sal_df = (
        df[[COL["salary_ccy"], COL["salary_amt"]]]
        .dropna()
        .groupby(COL["salary_ccy"], observed=True)[COL["salary_amt"]]
        .agg(["count", "mean", "median", "min", "max"])
        .sort_values("mean", ascending=False)
        .reset_index()
        .rename(
            columns={
                "count": "样本数",
                "mean": "平均年薪",
                "median": "中位年薪",
                "min": "最小值",
                "max": "最大值",
            }
        )
    )

    # 添加 USD 汇率与折合 USD 金额
    if USD_RATES:
        sal_df["汇率(兑USD)"] = sal_df[COL["salary_ccy"]].map(
            lambda ccy: round(USD_RATES.get(ccy, 0), 6) if ccy in USD_RATES else 0
        )
        has_rate = sal_df["汇率(兑USD)"] > 0
        if has_rate.any():
            sal_df["折合USD平均年薪"] = sal_df["平均年薪"] / sal_df["汇率(兑USD)"]
            sal_df["折合USD中位年薪"] = sal_df["中位年薪"] / sal_df["汇率(兑USD)"]
            # 转换结果取整
            sal_df["折合USD平均年薪"] = sal_df["折合USD平均年薪"].round(0).astype("Int64")
            sal_df["折合USD中位年薪"] = sal_df["折合USD中位年薪"].round(0).astype("Int64")
            # 汇率列也显示简洁格式
            sal_df["汇率(兑USD)"] = sal_df["汇率(兑USD)"].round(4)

            # 同时生成仅 USD 的汇总行（全部折合 USD 后的整体统计）
            rate_map = sal_df.set_index(COL["salary_ccy"])["汇率(兑USD)"]
            df_tmp = df[[COL["salary_ccy"], COL["salary_amt"]]].dropna().copy()
            df_tmp["usd_rate"] = df_tmp[COL["salary_ccy"]].map(rate_map)
            df_tmp = df_tmp[df_tmp["usd_rate"] > 0]
            if not df_tmp.empty:
                df_tmp["salary_usd"] = df_tmp[COL["salary_amt"]] / df_tmp["usd_rate"]
                usd_summary = pd.DataFrame({
                    "指标": ["全部折合USD样本数", "平均年薪(USD)", "中位年薪(USD)", "最低年薪(USD)", "最高年薪(USD)"],
                    "数值": [
                        int(len(df_tmp)),
                        int(df_tmp["salary_usd"].mean()),
                        int(df_tmp["salary_usd"].median()),
                        int(df_tmp["salary_usd"].min()),
                        int(df_tmp["salary_usd"].max()),
                    ]
                })
                print(f"💰 全部折合 USD — 平均: ${usd_summary.loc[1, '数值']:,}  |  中位: ${usd_summary.loc[2, '数值']:,}")
            else:
                usd_summary = None
        else:
            usd_summary = None
            print("⚠️ 未找到对应币种的汇率，跳过 USD 转换")
    else:
        usd_summary = None
else:
    usd_summary = None

if sal_df.empty:
    sal_df = pd.DataFrame(
        columns=[COL["salary_ccy"], "样本数", "平均年薪", "中位年薪", "最小值", "最大值"]
    )

# ---------- 薪酬按国家×BandLevel ----------
sal_by_country_band = pd.DataFrame()
if has_salary_data and COL["country"] in df.columns and "BandLevel" in df.columns:
    _group_cols = [COL["country"], "BandLevel", COL["salary_ccy"]]
    _sal_cb = df[_group_cols + [COL["salary_amt"]]].dropna().copy()
    if not _sal_cb.empty:
        sal_by_country_band = (
            _sal_cb.groupby(_group_cols, observed=True)[COL["salary_amt"]]
            .agg(["count", "mean", "median"])
            .reset_index()
            .rename(columns={
                "count": "样本数",
                "mean": "平均年薪",
                "median": "中位年薪",
            })
        )
        # 折合 USD
        if USD_RATES:
            sal_by_country_band["汇率(兑USD)"] = sal_by_country_band[COL["salary_ccy"]].map(
                lambda ccy: round(USD_RATES.get(ccy, 0), 6) if ccy in USD_RATES else 0
            )
            _has_rate = sal_by_country_band["汇率(兑USD)"] > 0
            if _has_rate.any():
                sal_by_country_band.loc[_has_rate, "折合USD平均年薪"] = (
                    sal_by_country_band.loc[_has_rate, "平均年薪"] / sal_by_country_band.loc[_has_rate, "汇率(兑USD)"]
                ).round(0).astype("Int64")
                sal_by_country_band.loc[_has_rate, "折合USD中位年薪"] = (
                    sal_by_country_band.loc[_has_rate, "中位年薪"] / sal_by_country_band.loc[_has_rate, "汇率(兑USD)"]
                ).round(0).astype("Int64")
                sal_by_country_band["汇率(兑USD)"] = sal_by_country_band["汇率(兑USD)"].round(4)
        sal_by_country_band = sal_by_country_band.sort_values(
            [COL["country"], "BandLevel"], ascending=True
        ).reset_index(drop=True)

# 年龄 / 工龄统计摘要
age_stats = pd.DataFrame(
    {
        "统计": ["平均", "中位", "最小", "最大"],
        "年龄(年)": [
            df["年龄(年)"].mean(),
            df["年龄(年)"].median(),
            df["年龄(年)"].min(),
            df["年龄(年)"].max(),
        ],
    }
)
tenure_stats = pd.DataFrame(
    {
        "统计": ["平均", "中位", "最小", "最大"],
        "工龄(年)": [
            df["工龄(年)"].mean(),
            df["工龄(年)"].median(),
            df["工龄(年)"].min(),
            df["工龄(年)"].max(),
        ],
    }
)

# ==================== 最近12个月入职趋势 ====================
today = pd.Timestamp(date.today())
# 最近12个月的 PeriodIndex (例如 2024-04, 2024-05, …, 2025-03)
months_12 = pd.period_range(
    start=(today - pd.DateOffset(months=11)).to_period("M"),
    end=today.to_period("M"),
    freq="M",
)

if COL["hire_date"] in df.columns:
    hires = _to_date_safe(df[COL["hire_date"]])
    month_series = hires.dt.to_period("M")
    hires_counts = month_series.value_counts().sort_index()
    trend_hire = pd.DataFrame({
        "月份": [str(m) for m in months_12],
        "入职人数": [int(hires_counts.get(m, 0)) for m in months_12],
    })
else:
    trend_hire = pd.DataFrame({"月份": [str(m) for m in months_12], "入职人数": [0] * 12})

# ---------- 最近12个月按国家/地区的入职趋势（堆叠） ----------
if (COL["hire_date"] in df.columns) and (COL["country"] in df.columns):
    tmp_c = (
        df[[COL["hire_date"], COL["country"], id_col]]
        .dropna(subset=[COL["hire_date"], COL["country"]])
        .copy()
    )
    if not tmp_c.empty:
        tmp_c["月份"] = _to_date_safe(tmp_c[COL["hire_date"]]).dt.to_period("M")
        pivot_country = (
            tmp_c.pivot_table(
                index="月份",
                columns=COL["country"],
                values=id_col,
                aggfunc="count",
                fill_value=0,
            )
            .sort_index()
        )
        # 补齐缺失月份
        pivot_country = pivot_country.reindex(months_12, fill_value=0)
    else:
        pivot_country = pd.DataFrame(index=months_12)
else:
    pivot_country = pd.DataFrame(index=months_12)

# ---------- 最近12个月按合同类型的入职趋势（堆叠） ----------
if (COL["hire_date"] in df.columns) and (COL["contract"] in df.columns):
    tmp = (
        df[[COL["hire_date"], COL["contract"], id_col]]
        .dropna(subset=[COL["hire_date"], COL["contract"]])
        .copy()
    )
    if not tmp.empty:
        tmp["月份"] = _to_date_safe(tmp[COL["hire_date"]]).dt.to_period("M")
        pivot_contract = (
            tmp.pivot_table(
                index="月份",
                columns=COL["contract"],
                values=id_col,
                aggfunc="count",
                fill_value=0,
            )
            .sort_index()
        )
        # 补齐缺失月份
        pivot_contract = pivot_contract.reindex(months_12, fill_value=0)
    else:
        pivot_contract = pd.DataFrame(index=months_12)
else:
    pivot_contract = pd.DataFrame(index=months_12)

# ==================== 最近3个月入职分析（按月分别统计） ====================
recent3_analysis = None
recent3_hiring_by_country = None
recent3_hiring_by_country_pct = None
recent3_hiring_by_type = None
recent3_hiring_by_labor = None

if COL["hire_date"] in df.columns:
    hires = _to_date_safe(df[COL["hire_date"]])
    valid_hires_mask = hires.notna()
    valid_hires = hires[valid_hires_mask]
    valid_df = df[valid_hires_mask]

    if not valid_hires.empty:
        today_ts = pd.Timestamp(date.today())
        # 最近3个月 PeriodIndex（逐月）
        months_3 = pd.period_range(
            start=(today_ts - pd.DateOffset(months=2)).to_period("M"),
            end=today_ts.to_period("M"),
            freq="M",
        )

        # 分母：使用在岗人头（有在职状态的场景）或总人头
        base_count = active_headcount if status_col in df.columns and active_headcount > 0 else total_headcount

        monthly_records = []
        country_records = []
        type_records = []
        labor_records = []

        for m in months_3:
            month_start = m.to_timestamp()
            month_end = month_start + pd.DateOffset(months=1)
            month_mask = (valid_hires >= month_start) & (valid_hires < month_end)
            month_hires = valid_df[month_mask]
            count = len(month_hires)
            pct = (count / base_count * 100) if base_count > 0 else 0

            monthly_records.append({
                "月份": str(m),
                "入职人数": count,
                "占比": f"{pct:.1f}%",
            })

            if count > 0:
                # 按国家/地区 — 收集原始数据，后续构建二维透视表
                if COL["country"] in df.columns:
                    ctry_counts = month_hires[COL["country"]].value_counts()
                    for ctry, cnt in ctry_counts.items():
                        country_records.append({
                            "月份": str(m),
                            "Country/Region": ctry,
                            "入职人数": cnt,
                        })

                # 按员工类型
                if COL["contract"] in df.columns:
                    tp_counts = month_hires[COL["contract"]].value_counts()
                    for tp, cnt in tp_counts.items():
                        tp_pct = cnt / count * 100
                        type_records.append({
                            "月份": str(m),
                            "员工类型": tp,
                            "入职人数": cnt,
                            "占比": f"{tp_pct:.1f}%",
                        })

                # 按 Labor Indicator（保留国家维度）
                labor_indicator_col = "Labor Indicator"
                if labor_indicator_col in df.columns and COL["country"] in df.columns:
                    for ctry in month_hires[COL["country"]].unique():
                        ctry_hires = month_hires[month_hires[COL["country"]] == ctry]
                        li_counts = ctry_hires[labor_indicator_col].value_counts()
                        for li, cnt in li_counts.items():
                            li_pct = cnt / count * 100
                            labor_records.append({
                                "月份": str(m),
                                "Country/Region": ctry,
                                "Labor Indicator": li,
                                "入职人数": cnt,
                                "占比": f"{li_pct:.1f}%",
                            })

        recent3_analysis = pd.DataFrame(monthly_records)
        recent3_hiring_by_type = pd.DataFrame(type_records) if type_records else None
        recent3_hiring_by_labor = pd.DataFrame(labor_records) if labor_records else None

        # 构建国家 × 月份二维透视表
        month_cols = [str(m) for m in months_3]
        if country_records:
            cm_df = pd.DataFrame(country_records)
            pivot_count = cm_df.pivot_table(
                index="Country/Region", columns="月份", values="入职人数",
                aggfunc="sum", fill_value=0
            )
            # 按Total降序排列
            pivot_count["_Total"] = pivot_count.sum(axis=1)
            pivot_count = pivot_count.sort_values("_Total", ascending=False).drop(columns=["_Total"])
            pivot_count = pivot_count.reset_index()
            pivot_count.columns.name = None
            # 补齐缺失月份列并按顺序排列
            for c in month_cols:
                if c not in pivot_count.columns:
                    pivot_count[c] = 0
            pivot_count = pivot_count[["Country/Region"] + month_cols]

            # 占比版本（每月内各国家占比）
            pivot_pct = pivot_count.copy()
            for c in month_cols:
                col_sum = pivot_pct[c].sum()
                if col_sum > 0:
                    pivot_pct[c] = pivot_pct[c].apply(lambda x: f"{(x / col_sum * 100):.1f}%")
                else:
                    pivot_pct[c] = "0.0%"

            recent3_hiring_by_country = pivot_count
            recent3_hiring_by_country_pct = pivot_pct


# ==================== 跨国家经理分析 ====================
cross_country_df = pd.DataFrame()
cross_country_detail = pd.DataFrame()

manager_username_cols = [c for c in df.columns if 'Manager' in c and 'Username' in c]
username_col = 'Username'

if (COL["country"] in df.columns and username_col in df.columns and manager_username_cols):
    mgr_col = manager_username_cols[0]
    # 建立用户名 → 国家映射
    user_country_map = df.set_index(username_col)[COL["country"]].to_dict()

    records = []
    for _, emp in df.iterrows():
        mgr_user = emp.get(mgr_col)
        emp_country = emp[COL["country"]]
        if pd.notna(mgr_user) and str(mgr_user).strip() and mgr_user in user_country_map:
            mgr_country = user_country_map[mgr_user]
            if pd.notna(emp_country) and pd.notna(mgr_country) and str(emp_country).strip() != str(mgr_country).strip():
                records.append({
                    "员工ID": emp.get(COL["id"], ""),
                    "员工所在国家": str(emp_country).strip(),
                    "经理所在国家": str(mgr_country).strip(),
                    "经理用户名": str(mgr_user),
                })

    # 汇总数值初始化
    total_emps = 0
    total_mgrs = 0

    if records:
        cross_country_detail = pd.DataFrame(records)
        # 表1：按员工所在国家统计
        emp_stats = (
            cross_country_detail.groupby("员工所在国家")
            .agg(
                员工人数=("员工ID", "nunique"),
                跨国家经理人数=("经理用户名", "nunique"),
            )
            .reset_index()
            .sort_values("员工人数", ascending=False)
        )
        # 附加经理所在国家分布（去重后）
        mgr_dist_by_emp_ctry = (
            cross_country_detail.groupby(["员工所在国家", "经理所在国家"])
            .agg(distinct_mgrs=("经理用户名", "nunique"))
            .reset_index()
        )
        emp_stats["经理国家分布"] = emp_stats["员工所在国家"].apply(
            lambda c: " | ".join(
                f"{r['经理所在国家']}({int(r['distinct_mgrs'])})"
                for _, r in mgr_dist_by_emp_ctry[mgr_dist_by_emp_ctry["员工所在国家"] == c]
                .sort_values("distinct_mgrs", ascending=False)
                .iterrows()
            )
        )
        cross_country_df = emp_stats

        # 表2：按经理所在国家统计
        mgr_stats = (
            cross_country_detail.groupby("经理所在国家")
            .agg(
                管理的跨国家员工数=("员工ID", "nunique"),
                经理数量=("经理用户名", "nunique"),
            )
            .reset_index()
            .sort_values("管理的跨国家员工数", ascending=False)
        )
        # 附加员工来源国家分布
        emp_dist_by_mgr_ctry = (
            cross_country_detail.groupby(["经理所在国家", "员工所在国家"])
            .agg(distinct_emps=("员工ID", "nunique"))
            .reset_index()
        )
        mgr_stats["员工来源分布"] = mgr_stats["经理所在国家"].apply(
            lambda c: " | ".join(
                f"{r['员工所在国家']}({int(r['distinct_emps'])})"
                for _, r in emp_dist_by_mgr_ctry[emp_dist_by_mgr_ctry["经理所在国家"] == c]
                .sort_values("distinct_emps", ascending=False)
                .iterrows()
            )
        )
        cross_country_by_mgr_df = mgr_stats

        total_emps = int(cross_country_detail["员工ID"].nunique())
        total_mgrs = int(cross_country_detail["经理用户名"].nunique())
        print(f"✅ 跨国家经理分析: {total_emps} 名员工（{total_mgrs} 位经理跨国家管理）")
        print(f"   └─ 员工所在国家: {len(emp_stats)} 个国家涉及")
        print(f"   └─ 经理所在国家: {len(mgr_stats)} 个国家的经理涉及")
    else:
        cross_country_df = pd.DataFrame(columns=["员工所在国家", "员工人数", "跨国家经理人数", "经理国家分布"])
        cross_country_by_mgr_df = pd.DataFrame(columns=["经理所在国家", "管理的跨国家员工数", "经理数量", "员工来源分布"])
        print("⚠️ 跨国家经理分析: 未找到跨国家管理关系")
else:
    print("⚠️ 跨国家经理分析: 缺少必要字段（Username / Manager / Country）")


# ==================== 试用期到期分析 ====================
probation_col = "Probationary Period End Date"
probation_past3m_df = pd.DataFrame()
probation_future8w_df = pd.DataFrame()
probation_png = None

if probation_col in df.columns:
    prob_dates = _to_date_safe(df[probation_col])
    today_ts = pd.Timestamp(date.today())

    # 过去3个月（按月）
    past_3m_start = today_ts - pd.DateOffset(months=3)
    past_3m_mask = prob_dates.notna() & (prob_dates >= past_3m_start) & (prob_dates <= today_ts)
    past_3m_data = df[past_3m_mask].copy()
    if not past_3m_data.empty and COL["country"] in df.columns:
        past_3m_data["到期月份"] = prob_dates[past_3m_mask].dt.to_period("M")
        probation_past3m_df = (
            past_3m_data.groupby([COL["country"], "到期月份"], observed=True)
            .size()
            .reset_index(name="到期人数")
            .pivot_table(index=COL["country"], columns="到期月份", values="到期人数", aggfunc="sum", fill_value=0)
        )
        probation_past3m_df = probation_past3m_df.sort_index(axis=1)  # sort month columns
        probation_past3m_df["Total"] = probation_past3m_df.sum(axis=1)
        probation_past3m_df.index.name = "Country/Region"
        probation_past3m_df = probation_past3m_df.sort_values("Total", ascending=False)

    # 未来8周（按周）
    future_records = []
    for w in range(8):
        week_start = today_ts + pd.DateOffset(weeks=w)
        week_end = week_start + pd.DateOffset(weeks=1, days=-1)  # inclusive
        week_mask = prob_dates.notna() & (prob_dates >= week_start) & (prob_dates <= week_end)
        week_data = df[week_mask]
        if not week_data.empty and COL["country"] in df.columns:
            ctry_counts = week_data[COL["country"]].value_counts()
            week_label = f"Week {w+1} (%s-%s)" % (
                week_start.strftime("%m/%d"), week_end.strftime("%m/%d")
            )
            for ctry, cnt in ctry_counts.items():
                future_records.append({
                    "周": week_label,
                    "国家": ctry,
                    "到期人数": cnt,
                })

    if future_records:
        probation_future8w_df_raw = pd.DataFrame(future_records)
        probation_future8w_df = (
            probation_future8w_df_raw.pivot_table(
                index="国家", columns="周", values="到期人数",
                aggfunc="sum", fill_value=0
            )
        )
        probation_future8w_df["Total"] = probation_future8w_df.sum(axis=1)
        probation_future8w_df.index.name = "Country"
        probation_future8w_df = probation_future8w_df.sort_values("Total", ascending=False)
        # 重新排列列顺序（周顺序）
        week_cols = [c for c in probation_future8w_df.columns if c.startswith("Week")]
        other_cols = [c for c in probation_future8w_df.columns if c not in week_cols]
        probation_future8w_df = probation_future8w_df[week_cols + other_cols]

        probation_png = None

    total_past3m = int(past_3m_mask.sum())
    total_future8w = sum(r["到期人数"] for r in future_records) if future_records else 0
    print(f"✅ 试用期分析: 过去3个月到期 {total_past3m} 人，未来8周 {total_future8w} 人")
else:
    print("⚠️ 试用期分析: 缺少 Probationary Period End Date 字段")


# ==================== 近6个月入职员工的试用期周数分布 ====================
probation_weeks_df = pd.DataFrame()
probation_weeks_chart = None

hire_col = COL["hire_date"]
probation_col = "Probationary Period End Date"

if (probation_col in df.columns and hire_col in df.columns
        and COL["country"] in df.columns):
    hire_dates = _to_date_safe(df[hire_col])
    prob_dates = _to_date_safe(df[probation_col])
    today_ts = pd.Timestamp(date.today())
    cutoff_6m = today_ts - pd.DateOffset(months=6)

    # 近6个月入职且有试用期到期日
    mask = (hire_dates.notna() & prob_dates.notna()
            & (hire_dates >= cutoff_6m) & (hire_dates <= today_ts))
    valid = df[mask].copy()
    if not valid.empty:
        hd = hire_dates[mask]
        pd_ = prob_dates[mask]
        valid["试用期周数"] = ((pd_ - hd).dt.days + 6) // 7  # ceil：1-7天=1周，8-14天=2周...
        # 聚合成周数区间（每4周一档）
        valid["周数区间"] = valid["试用期周数"].apply(
            lambda w: f"{((w-1)//4)*4+1}-{(((w-1)//4)+1)*4} wks" if w > 0 else "<1 wk"
        )
        # 透视表：国家 × 周数区间
        probation_weeks_df = (
            valid.groupby([COL["country"], "周数区间"], observed=True)
            .size()
            .reset_index(name="人数")
            .pivot_table(index=COL["country"], columns="周数区间",
                         values="人数", aggfunc="sum", fill_value=0)
        )
        probation_weeks_df["Total"] = probation_weeks_df.sum(axis=1)
        probation_weeks_df.index.name = "Country/Region"
        probation_weeks_df = probation_weeks_df.sort_values("Total", ascending=False)
        total_count = probation_weeks_df["Total"].sum()
        probation_weeks_df = probation_weeks_df.sort_values("Total", ascending=False)
        # 列排序：按周数数值排序
        def _week_bucket_sort_key(col):
            if col == "Total":
                return 9999
            try:
                return int(col.split("-")[0])
            except (ValueError, IndexError):
                return 0
        sorted_cols = sorted(probation_weeks_df.columns, key=_week_bucket_sort_key)
        probation_weeks_df = probation_weeks_df[sorted_cols]

        probation_weeks_chart = None
        week_buckets = [c for c in sorted_cols if c != "Total"]
        print(f"✅ 近6个月入职试用期分析: {total_count} 人，{len(week_buckets)} 个周数区间")

else:
    print("⚠️ 近6个月入职试用期分析: 缺少必要字段")


with pd.ExcelWriter(OUTPUT_XLSX, engine="openpyxl") as writer:

    # ---------- 汇总 ----------
    summary = pd.DataFrame(
        {"指标": ["总人头", "在岗人头"], "数值": [total_headcount, active_headcount]}
    )
    summary.to_excel(writer, sheet_name="汇总", index=False)
    ws_sum = writer.book["汇总"]
    for i in range(1, summary.shape[1] + 1):
        ws_sum.cell(row=1, column=i).font = Font(bold=True)

    # ---------- 通用：写表 + 柱状图 ----------
    def write_bar_sheet(name, df_in, x_label, y_label, title):
        if df_in.empty:
            pd.DataFrame({"提示": [f"No data: {name}"]}).to_excel(
                writer, sheet_name=name, index=False
            )
            return
        df_in.to_excel(writer, sheet_name=name, index=False)
        ws_local = writer.book[name]
        _write_bar(ws_local, df_in, title, x_label, y_label)

    write_bar_sheet("国家地区", country_df, "国家/地区", "人数", "各国家/地区人头")
    write_bar_sheet("事业部", bu_df, "事业部", "人数", "各事业部人头")
    write_bar_sheet("性别", gender_df, "性别", "人数", "性别分布")
    write_bar_sheet("合同类型", contract_df, "合同类型", "人数", "合同类型分布")
    write_bar_sheet("TOP10地点", location_df, "地点", "人数", "Top10 地点人头")
    write_bar_sheet("BandLevel", bandlevel_df, "Band-Level", "人数", "Band-Level 分布")

    # ---------- 国家×类型分析 ----------
    sheet_cct = "国家×类型分析"
    if not country_contract_pivot.empty:
        pivot_out = country_contract_pivot.copy()
        pivot_out.index = pivot_out.index.astype(str)
        pivot_out.reset_index(inplace=True)
        pivot_out.rename(columns={COL["country"]: "国家/地区"}, inplace=True)
        pivot_out.to_excel(writer, sheet_name=sheet_cct, index=False)
        ws_cct = writer.book[sheet_cct]
        for i in range(1, pivot_out.shape[1] + 1):
            ws_cct.cell(row=1, column=i).font = Font(bold=True)

        row_offset = pivot_out.shape[0] + 3
        ws_cct.cell(row=row_offset, column=1).value = "按国家/地区各类型占比(%)"
        ws_cct.cell(row=row_offset, column=1).font = Font(bold=True)

        pct_out = country_contract_pct.copy()
        pct_out.index = pct_out.index.astype(str)
        pct_out.reset_index(inplace=True)
        pct_out.rename(columns={COL["country"]: "国家/地区"}, inplace=True)

        for ci, cn in enumerate(pct_out.columns, 1):
            ws_cct.cell(row=row_offset + 1, column=ci).value = cn
            ws_cct.cell(row=row_offset + 1, column=ci).font = Font(bold=True)
        for ri, (_, row) in enumerate(pct_out.iterrows(), start=row_offset + 2):
            for ci, cn in enumerate(pct_out.columns, 1):
                val = row[cn]
                ws_cct.cell(row=ri, column=ci).value = f"{val}%" if pd.notna(val) and cn != "国家/地区" else val

        chart_cct = BarChart()
        chart_cct.type = "col"
        chart_cct.grouping = "stacked"
        chart_cct.title = "各国/地区合同类型分布（堆叠）"
        chart_cct.y_axis.title = "人数"
        ncols = pivot_out.shape[1]
        nrows = pivot_out.shape[0]
        data_ref = Reference(ws_cct, min_col=2, min_row=1, max_col=ncols, max_row=nrows)
        cats_ref = Reference(ws_cct, min_col=1, min_row=2, max_row=nrows)
        chart_cct.add_data(data_ref, titles_from_data=True)
        chart_cct.set_categories(cats_ref)
        chart_cct.width, chart_cct.height = 18, 12
        ws_cct.add_chart(chart_cct, "H2")
    else:
        pd.DataFrame({"提示": ["缺少国家/地区或合同类型数据，无法生成国家×类型分析"]}).to_excel(
            writer, sheet_name=sheet_cct, index=False
        )

    # ---------- 国家×类型×公司邮箱分析 ----------
    sheet_email = "公司邮箱分析"
    if not email_pivot.empty:
        pivot_out = email_pivot.copy()
        pivot_out.index = pd.MultiIndex.from_tuples(
            [(str(i[0]), str(i[1])) for i in pivot_out.index],
            names=[COL["country"], COL["contract"]]
        )
        pivot_out = pivot_out.reset_index()
        pivot_out.rename(columns={True: "有公司邮箱", False: "无公司邮箱"}, inplace=True)
        pivot_out.to_excel(writer, sheet_name=sheet_email, index=False)
        ws_email = writer.book[sheet_email]
        for i in range(1, pivot_out.shape[1] + 1):
            ws_email.cell(row=1, column=i).font = Font(bold=True)

        row_offset = pivot_out.shape[0] + 3
        ws_email.cell(row=row_offset, column=1).value = "占比(%)"
        ws_email.cell(row=row_offset, column=1).font = Font(bold=True)

        pct_out = email_pivot_pct.copy()
        pct_out.index = pd.MultiIndex.from_tuples(
            [(str(i[0]), str(i[1])) for i in pct_out.index],
            names=[COL["country"], COL["contract"]]
        )
        pct_out = pct_out.reset_index()
        pct_out.rename(columns={True: "有公司邮箱", False: "无公司邮箱"}, inplace=True)

        for ci, cn in enumerate(pct_out.columns, 1):
            ws_email.cell(row=row_offset + 1, column=ci).value = cn
            ws_email.cell(row=row_offset + 1, column=ci).font = Font(bold=True)
        for ri, (_, row) in enumerate(pct_out.iterrows(), start=row_offset + 2):
            for ci, cn in enumerate(pct_out.columns, 1):
                val = row[cn]
                ws_email.cell(row=ri, column=ci).value = f"{val}%" if pd.notna(val) and cn not in [COL["country"], COL["contract"]] else val

        email_chart_cols = [c for c in pivot_out.columns if c in ["有公司邮箱", "无公司邮箱"]]
        if email_chart_cols:
            chart_email = BarChart()
            chart_email.type = "col"
            chart_email.grouping = "stacked"
            chart_email.title = "各国/地区不同类型员工公司邮箱分布（堆叠）"
            chart_email.y_axis.title = "人数"
            nrows = pivot_out.shape[0]
            data_ref = Reference(ws_email, min_col=pivot_out.columns.get_loc(email_chart_cols[0]) + 1, min_row=1, max_col=pivot_out.columns.get_loc(email_chart_cols[-1]) + 1, max_row=nrows)
            cats_ref = Reference(ws_email, min_col=1, min_row=2, max_row=nrows)
            chart_email.add_data(data_ref, titles_from_data=True)
            chart_email.set_categories(cats_ref)
            chart_email.width, chart_email.height = 18, 12
            ws_email.add_chart(chart_email, "H2")
    else:
        pd.DataFrame({"提示": ["缺少国家/地区、合同类型或邮箱数据，无法生成公司邮箱分析"]}).to_excel(
            writer, sheet_name=sheet_email, index=False
        )

    # ---------- 年龄结构 ----------
    sheet_age = "年龄结构"
    ageband_df.to_excel(writer, sheet_name=sheet_age, index=False)
    ws_age = writer.book[sheet_age]
    _write_bar(ws_age, ageband_df, "年龄段", "人数", "年龄结构（分档）")
    # 统计摘要
    if not age_stats.empty:
        sc = 8
        ws_age.cell(row=1, column=sc).value = "统计"
        ws_age.cell(row=1, column=sc + 1).value = "年龄(年)"
        for c in [sc, sc + 1]:
            ws_age.cell(row=1, column=c).font = Font(bold=True)
        for idx, row in age_stats.iterrows():
            ws_age.cell(row=2 + idx, column=sc).value = row["统计"]
            v = row["年龄(年)"]
            ws_age.cell(row=2 + idx, column=sc + 1).value = float(v) if pd.notna(v) else None
    # 直方图
    if not ageband_df.empty and '年龄段' in ageband_df.columns:
        chart_age = BarChart()
        chart_age.type = "col"
        chart_age.title = "年龄分布"
        chart_age.y_axis.title = "人数"
        nrows = ageband_df.shape[0]
        data_ref = Reference(ws_age, min_col=2, min_row=1, max_col=2, max_row=nrows)
        cats_ref = Reference(ws_age, min_col=1, min_row=2, max_row=nrows)
        chart_age.add_data(data_ref, titles_from_data=True)
        chart_age.set_categories(cats_ref)
        chart_age.width, chart_age.height = 16, 10
        ws_age.add_chart(chart_age, "H10")

    # ---------- 工龄结构 ----------
    sheet_ten = "工龄结构"
    tenure_df.to_excel(writer, sheet_name=sheet_ten, index=False)
    ws_ten = writer.book[sheet_ten]
    _write_bar(ws_ten, tenure_df, "工龄段", "人数", "工龄结构（分档）")
    if not tenure_stats.empty:
        sc = 8
        ws_ten.cell(row=1, column=sc).value = "统计"
        ws_ten.cell(row=1, column=sc + 1).value = "工龄(年)"
        for c in [sc, sc + 1]:
            ws_ten.cell(row=1, column=c).font = Font(bold=True)
        for idx, row in tenure_stats.iterrows():
            ws_ten.cell(row=2 + idx, column=sc).value = row["统计"]
            v = row["工龄(年)"]
            ws_ten.cell(row=2 + idx, column=sc + 1).value = float(v) if pd.notna(v) else None
    # 直方图
    if not tenure_df.empty and '工龄段' in tenure_df.columns:
        chart_ten = BarChart()
        chart_ten.type = "col"
        chart_ten.title = "工龄分布"
        chart_ten.y_axis.title = "人数"
        nrows = tenure_df.shape[0]
        data_ref = Reference(ws_ten, min_col=2, min_row=1, max_col=2, max_row=nrows)
        cats_ref = Reference(ws_ten, min_col=1, min_row=2, max_row=nrows)
        chart_ten.add_data(data_ref, titles_from_data=True)
        chart_ten.set_categories(cats_ref)
        chart_ten.width, chart_ten.height = 16, 10
        ws_ten.add_chart(chart_ten, "H10")

    # ---------- 最近12个月入职趋势 ----------
    sheet_hire = "最近12个月入职趋势"
    trend_hire.to_excel(writer, sheet_name=sheet_hire, index=False)
    ws_hire = writer.book[sheet_hire]
    for i in range(1, trend_hire.shape[1] + 1):
        ws_hire.cell(row=1, column=i).font = Font(bold=True)
    from openpyxl.chart import LineChart
    chart_hire = LineChart()
    chart_hire.title = "最近12个月入职趋势"
    chart_hire.y_axis.title = "人数"
    nrows = trend_hire.shape[0]
    data_ref = Reference(ws_hire, min_col=2, min_row=1, max_col=2, max_row=nrows)
    cats_ref = Reference(ws_hire, min_col=1, min_row=2, max_row=nrows)
    chart_hire.add_data(data_ref, titles_from_data=True)
    chart_hire.set_categories(cats_ref)
    chart_hire.series[0].graphicalProperties.line.solidFill = "59A14F"
    chart_hire.series[0].marker.symbol = "circle"
    chart_hire.series[0].marker.size = 5
    chart_hire.width, chart_hire.height = 16, 10
    ws_hire.add_chart(chart_hire, "D2")

    # ---------- 国家入职趋势(12m) ----------
    sheet_ctry = "国家入职趋势(12m)"
    if not pivot_country.empty:
        pivot_ctry_out = pivot_country.copy()
        pivot_ctry_out.index = pivot_ctry_out.index.astype(str)
        pivot_ctry_out.reset_index(inplace=True)
        pivot_ctry_out.rename(columns={"index": "月份"}, inplace=True)
        pivot_ctry_out.to_excel(writer, sheet_name=sheet_ctry, index=False)
        ws_ctry = writer.book[sheet_ctry]
        for i in range(1, pivot_ctry_out.shape[1] + 1):
            ws_ctry.cell(row=1, column=i).font = Font(bold=True)
        chart_ctry = BarChart()
        chart_ctry.type = "col"
        chart_ctry.grouping = "stacked"
        chart_ctry.title = "国家/地区按月入职（最近12个月）"
        chart_ctry.y_axis.title = "人数"
        ncols_ctry = pivot_ctry_out.shape[1]
        nrows_ctry = pivot_ctry_out.shape[0]
        data_ref = Reference(ws_ctry, min_col=2, min_row=1, max_col=ncols_ctry, max_row=nrows_ctry)
        cats_ref = Reference(ws_ctry, min_col=1, min_row=2, max_row=nrows_ctry)
        chart_ctry.add_data(data_ref, titles_from_data=True)
        chart_ctry.set_categories(cats_ref)
        chart_ctry.width, chart_ctry.height = 18, 12
        ws_ctry.add_chart(chart_ctry, "D2")
    else:
        pd.DataFrame({"提示": ["缺少国家/地区或入职日期数据，无法生成趋势"]}).to_excel(
            writer, sheet_name=sheet_ctry, index=False
        )

    # ---------- 合同类型入职趋势(12m) ----------
    sheet_ct = "合同类型入职趋势(12m)"
    if not pivot_contract.empty:
        # 导出数据表
        pivot_out = pivot_contract.copy()
        pivot_out.index = pivot_out.index.astype(str)
        pivot_out.reset_index(inplace=True)
        pivot_out.rename(columns={"index": "月份"}, inplace=True)
        pivot_out.to_excel(writer, sheet_name=sheet_ct, index=False)
        ws_ct = writer.book[sheet_ct]
        for i in range(1, pivot_out.shape[1] + 1):
            ws_ct.cell(row=1, column=i).font = Font(bold=True)
        chart_ct = BarChart()
        chart_ct.type = "col"
        chart_ct.grouping = "stacked"
        chart_ct.title = "合同类型按月入职（最近12个月）"
        chart_ct.y_axis.title = "人数"
        ncols_ct = pivot_out.shape[1]
        nrows_ct = pivot_out.shape[0]
        data_ref = Reference(ws_ct, min_col=2, min_row=1, max_col=ncols_ct, max_row=nrows_ct)
        cats_ref = Reference(ws_ct, min_col=1, min_row=2, max_row=nrows_ct)
        chart_ct.add_data(data_ref, titles_from_data=True)
        chart_ct.set_categories(cats_ref)
        chart_ct.width, chart_ct.height = 18, 12
        ws_ct.add_chart(chart_ct, "D2")
    else:
        pd.DataFrame({"提示": ["缺少合同类型或入职日期数据，无法生成趋势"]}).to_excel(
            writer, sheet_name=sheet_ct, index=False
        )

    # ---------- 按币种薪酬（含折合 USD） ----------
    sal_sheet = "按币种薪酬"
    sal_df.to_excel(writer, sheet_name=sal_sheet, index=False)
    ws_sal = writer.book[sal_sheet]
    for i in range(1, sal_df.shape[1] + 1):
        ws_sal.cell(row=1, column=i).font = Font(bold=True)

    # 柱状图：有 USD 列时用 USD 平均年薪，否则用原币
    if not sal_df.empty:
        has_usd = "折合USD平均年薪" in sal_df.columns
        if has_usd:
            # 用 USD 平均年薪画柱状图
            chart = BarChart()
            chart.title = "按币种折合USD平均年薪"
            chart.y_axis.title = "USD"
            chart.x_axis.title = "币种"
            usd_col_idx = list(sal_df.columns).index("折合USD平均年薪") + 1
            data = Reference(ws_sal, min_col=usd_col_idx, min_row=1, max_row=sal_df.shape[0] + 1)
            cats = Reference(ws_sal, min_col=1, min_row=2, max_row=sal_df.shape[0] + 1)
            chart.add_data(data, titles_from_data=True)
            chart.set_categories(cats)
            chart.width, chart.height = 22, 12
            ws_sal.add_chart(chart, "H2")
        elif sal_df["平均年薪"].notna().any():
            # 无汇率时用原币柱状图
            chart = BarChart()
            chart.title = "按币种平均年薪（原币）"
            chart.y_axis.title = "金额"
            chart.x_axis.title = "币种"
            data = Reference(ws_sal, min_col=3, min_row=1, max_row=sal_df.shape[0] + 1)
            cats = Reference(ws_sal, min_col=1, min_row=2, max_row=sal_df.shape[0] + 1)
            chart.add_data(data, titles_from_data=True)
            chart.set_categories(cats)
            chart.width, chart.height = 22, 12
            ws_sal.add_chart(chart, "H2")

    # 如果生成了 USD 整体汇总，追加在下方
    if usd_summary is not None:
        usd_start_row = sal_df.shape[0] + 4
        for ri, (_, row) in enumerate(usd_summary.iterrows()):
            ws_sal.cell(row=usd_start_row + ri, column=1).value = row["指标"]
            ws_sal.cell(row=usd_start_row + ri, column=2).value = row["数值"]
            if ri == 0:
                ws_sal.cell(row=usd_start_row + ri, column=1).font = Font(bold=True)
                ws_sal.cell(row=usd_start_row + ri, column=2).font = Font(bold=True)

    # ---------- 薪酬按国家×BandLevel ----------
    sheet_cb = "薪酬(国家×Band)"
    if not sal_by_country_band.empty:
        sal_by_country_band.to_excel(writer, sheet_name=sheet_cb, index=False)
        ws_cb = writer.book[sheet_cb]
        for i in range(1, sal_by_country_band.shape[1] + 1):
            ws_cb.cell(row=1, column=i).font = Font(bold=True)

        # 柱状图：按国家分组比较折合USD平均年薪
        _has_usd_cb = "折合USD平均年薪" in sal_by_country_band.columns
        if _has_usd_cb:
            _chart_data = sal_by_country_band[[COL["country"], "BandLevel", "折合USD平均年薪"]].copy()
            _chart_data = _chart_data.dropna(subset=["折合USD平均年薪"])
            if not _chart_data.empty:
                _pivot_chart = _chart_data.pivot_table(
                    index="BandLevel", columns=COL["country"],
                    values="折合USD平均年薪", aggfunc="mean", fill_value=0,
                ).sort_index()
                if not _pivot_chart.empty:
                    _pivot_chart_out = _pivot_chart.reset_index()
                    _pivot_chart_out.to_excel(writer, sheet_name="薪酬(国家×Band)图表", index=False)
                    ws_chart_cb = writer.book["薪酬(国家×Band)图表"]
                    for i in range(1, _pivot_chart_out.shape[1] + 1):
                        ws_chart_cb.cell(row=1, column=i).font = Font(bold=True)
                    chart_cb = BarChart()
                    chart_cb.type = "col"
                    chart_cb.grouping = "clustered"
                    chart_cb.title = "各国折合USD平均年薪（按BandLevel）"
                    chart_cb.y_axis.title = "USD"
                    chart_cb.x_axis.title = "BandLevel"
                    n_cols = _pivot_chart_out.shape[1]
                    data = Reference(ws_chart_cb, min_col=2, min_row=1, max_col=n_cols, max_row=_pivot_chart_out.shape[0] + 1)
                    cats = Reference(ws_chart_cb, min_col=1, min_row=2, max_row=_pivot_chart_out.shape[0] + 1)
                    chart_cb.add_data(data, titles_from_data=True)
                    chart_cb.set_categories(cats)
                    chart_cb.width, chart_cb.height = 22, 12
                    ws_chart_cb.add_chart(chart_cb, "A" + str(_pivot_chart_out.shape[0] + 4))
        elif sal_by_country_band["平均年薪"].notna().any():
            # 无汇率时用原币，按国家分组柱状图
            _chart_data = sal_by_country_band[[COL["country"], "BandLevel", "平均年薪"]].copy()
            _chart_data = _chart_data.dropna(subset=["平均年薪"])
            if not _chart_data.empty:
                _pivot_chart = _chart_data.pivot_table(
                    index="BandLevel", columns=COL["country"],
                    values="平均年薪", aggfunc="mean", fill_value=0,
                ).sort_index()
                if not _pivot_chart.empty:
                    _pivot_chart_out = _pivot_chart.reset_index()
                    _pivot_chart_out.to_excel(writer, sheet_name="薪酬(国家×Band)图表", index=False)
                    ws_chart_cb = writer.book["薪酬(国家×Band)图表"]
                    for i in range(1, _pivot_chart_out.shape[1] + 1):
                        ws_chart_cb.cell(row=1, column=i).font = Font(bold=True)
                    chart_cb = BarChart()
                    chart_cb.type = "col"
                    chart_cb.grouping = "clustered"
                    chart_cb.title = "各国平均年薪-原币（按BandLevel）"
                    chart_cb.y_axis.title = "金额"
                    chart_cb.x_axis.title = "BandLevel"
                    n_cols = _pivot_chart_out.shape[1]
                    data = Reference(ws_chart_cb, min_col=2, min_row=1, max_col=n_cols, max_row=_pivot_chart_out.shape[0] + 1)
                    cats = Reference(ws_chart_cb, min_col=1, min_row=2, max_row=_pivot_chart_out.shape[0] + 1)
                    chart_cb.add_data(data, titles_from_data=True)
                    chart_cb.set_categories(cats)
                    chart_cb.width, chart_cb.height = 22, 12
                    ws_chart_cb.add_chart(chart_cb, "A" + str(_pivot_chart_out.shape[0] + 4))
    else:
        pd.DataFrame({"提示": ["缺少薪酬、国家或BandLevel数据"]}).to_excel(
            writer, sheet_name=sheet_cb, index=False
        )

    # ---------- 最近3个月入职分析 ----------
    sheet_recent3 = "最近3个月入职分析"
    if recent3_analysis is not None:
        recent3_analysis.to_excel(writer, sheet_name=sheet_recent3, index=False)
        ws_recent3 = writer.book[sheet_recent3]
        for i in range(1, 3):
            ws_recent3.cell(row=1, column=i).font = Font(bold=True)

        def _write_subtable(ws, start_row, title, data_df, col_names):
            """辅助：在 ws 的 start_row 写入子表"""
            ws.cell(row=start_row, column=1).value = title
            ws.cell(row=start_row, column=1).font = Font(bold=True)
            # 列头
            for ci, cn in enumerate(col_names, 1):
                ws.cell(row=start_row + 1, column=ci).value = cn
                ws.cell(row=start_row + 1, column=ci).font = Font(bold=True)
            # 数据行
            for ri, (_, row) in enumerate(data_df.iterrows(), start=start_row + 2):
                for ci, cn in enumerate(col_names, 1):
                    ws.cell(row=ri, column=ci).value = row.get(cn, "")

        row_offset = len(recent3_analysis) + 2

        if recent3_hiring_by_country is not None:
            # 写入人数透视表
            ws_recent3.cell(row=row_offset, column=1).value = "按国家/地区分析（入职人数）"
            ws_recent3.cell(row=row_offset, column=1).font = Font(bold=True)
            cols = list(recent3_hiring_by_country.columns)
            for ci, cn in enumerate(cols, 1):
                ws_recent3.cell(row=row_offset + 1, column=ci).value = cn
                ws_recent3.cell(row=row_offset + 1, column=ci).font = Font(bold=True)
            for ri, (_, row) in enumerate(recent3_hiring_by_country.iterrows(), start=row_offset + 2):
                for ci, cn in enumerate(cols, 1):
                    ws_recent3.cell(row=ri, column=ci).value = row[cn]
            row_offset += len(recent3_hiring_by_country) + 3

            # 写入占比透视表
            ws_recent3.cell(row=row_offset, column=1).value = "按国家/地区分析（占比%）"
            ws_recent3.cell(row=row_offset, column=1).font = Font(bold=True)
            cols_pct = list(recent3_hiring_by_country_pct.columns)
            for ci, cn in enumerate(cols_pct, 1):
                ws_recent3.cell(row=row_offset + 1, column=ci).value = cn
                ws_recent3.cell(row=row_offset + 1, column=ci).font = Font(bold=True)
            for ri, (_, row) in enumerate(recent3_hiring_by_country_pct.iterrows(), start=row_offset + 2):
                for ci, cn in enumerate(cols_pct, 1):
                    ws_recent3.cell(row=ri, column=ci).value = row[cn]
            row_offset += len(recent3_hiring_by_country_pct) + 3

        if recent3_hiring_by_type is not None:
            _write_subtable(
                ws_recent3, row_offset, "按员工类型分析（按月）",
                recent3_hiring_by_type, ["月份", "员工类型", "入职人数", "占比"],
            )
    else:
        pd.DataFrame({"提示": ["缺少入职日期数据，无法生成最近3个月入职分析"]}).to_excel(
            writer, sheet_name=sheet_recent3, index=False
        )

# ==================== 国家 × Business Unit 分析 ====================
png_bu = None
bu_col = COL["bu"]  # Business Unit Name
if COL["country"] in df.columns and bu_col in df.columns:
    bu_ct = df.groupby([bu_col, COL["country"]]).size().reset_index(name="人数")
    bu_pivot = bu_ct.pivot_table(
        index=bu_col, columns=COL["country"], values="人数",
        aggfunc="sum", fill_value=0
    )
    # 按合计排序取 Top BU
    bu_pivot["_Total"] = bu_pivot.sum(axis=1)
    bu_pivot = bu_pivot.sort_values("_Total", ascending=False).drop(columns=["_Total"])
    top_bus = bu_pivot.head(10)
    if not top_bus.empty:
        png_bu = None

# ---------- 生成 HTML 报告 ----------
png_files = {}

html_report = _generate_html_report(
    total_headcount=total_headcount,
    active_headcount=active_headcount,
    country_df=country_df,
    contract_df=contract_df,
    bandlevel_df=bandlevel_df,
    email_pivot=email_pivot,
    ageband_df=ageband_df,
    tenure_df=tenure_df,
    trend_hire=trend_hire,
    pivot_country=pivot_country,
    pivot_contract=pivot_contract,
    country_contract_pivot=country_contract_pivot,
    country_contract_pct=country_contract_pct,
    recent3_analysis=recent3_analysis,
    recent3_hiring_by_country=recent3_hiring_by_country,
    recent3_hiring_by_country_pct=recent3_hiring_by_country_pct,
    recent3_hiring_by_type=recent3_hiring_by_type,
    recent3_hiring_by_labor=recent3_hiring_by_labor,
    png_files=png_files,
    file_date=file_date,
    cross_country_df=cross_country_df if not cross_country_df.empty else None,
    cross_country_by_mgr_df=cross_country_by_mgr_df if not cross_country_by_mgr_df.empty else None,
    cross_country_total_employees=total_emps,
    cross_country_total_managers=total_mgrs,
    probation_past3m_df=probation_past3m_df if not probation_past3m_df.empty else None,
    probation_future8w_df=probation_future8w_df if not probation_future8w_df.empty else None,
    probation_png=probation_png,
    probation_weeks_df=probation_weeks_df if not probation_weeks_df.empty else None,
    probation_weeks_chart=probation_weeks_chart,
)

OUTPUT_HTML = os.path.join(DATA_DIR, f"Headcount_Analytics_{file_date}.html")
with open(OUTPUT_HTML, "w", encoding="utf-8") as f:
    f.write(html_report)

print(f"✅ 已生成：{OUTPUT_XLSX}")
print(f"✅ 已生成 HTML 报告：{OUTPUT_HTML}")
