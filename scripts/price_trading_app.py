# -*- coding: utf-8 -*-
"""
电力交易节点电价分析 & 储能充放电策略收益测算 (交互式)
========================================================
运行方式:  streamlit run scripts/price_trading_app.py
依赖:      pip install -r requirements.txt

功能:
  1. 上传节点电价 Excel (宽表, 96 时点/15 分钟颗粒度, 支持日前/实时价格共存), 或一键加载内置示例数据
  2. 交互式配置电站规模 (功率/容量) 与快速预设, 充放电时长自动 = 容量/功率, 策略动态调整
  3. 单日 96 时点价格曲线与 MILP 最优充放窗口 + 区间逐日峰谷均价曲线
  4. 单日与区间环比 (前一日/上月) / 同比 (去年) 对比分析
  5. 多日连续 SOC 回测 (每启用日严格 Nh 充 + Nh 放, 价差与盈利双门槛) 与明细 CSV 导出
"""
from __future__ import annotations

import datetime
import hashlib
import io
from pathlib import Path

import pandas as pd
import streamlit as st

try:
    import plotly.graph_objects as go
except ImportError:
    st.error("缺少 plotly, 请先运行: pip install plotly")
    st.stop()

import station_analysis as sa
from battery_arbitrage import (
    BatteryConfig,
    RiskConfig,
    load_price_data_xlsx_wide,
    load_price_wide_sheet,
)

st.set_page_config(
    page_title="节点电价分析与储能策略测算",
    layout="wide",
    page_icon=":material/bolt:",
    initial_sidebar_state="expanded",
)

SAMPLE_DATA_PATH = Path(__file__).resolve().parent.parent / "data" / "sample_prices.xlsx"

# ---------------- 语义色板 (Precision Energy Desk) ----------------
COLOR_COBALT = "#0B63CE"
COLOR_COBALT_SOFT = "rgba(11, 99, 206, 0.12)"
COLOR_EMERALD = "#0E8A5F"
COLOR_EMERALD_FILL = "rgba(14, 138, 95, 0.16)"
COLOR_CRIMSON = "#C93B3B"
COLOR_CRIMSON_FILL = "rgba(201, 59, 59, 0.15)"
COLOR_AMBER = "#D97706"
COLOR_SLATE = "#3B5B8A"
COLOR_MUTED = "#CBD5E1"
COLOR_INK = "#0F2744"
COLOR_INK_SUB = "#4B627A"

_COLORWAY = [
    COLOR_COBALT,
    COLOR_EMERALD,
    COLOR_CRIMSON,
    COLOR_AMBER,
    COLOR_SLATE,
    "#0D9488",
]

# ---------------- 全局样式 (UI/UX Pro Max · Swiss Financial Precision) ----------------
st.markdown(
    """
<style>
:root {
    --ink: #0F2744;
    --ink-sub: #4B627A;
    --surface: #FFFFFF;
    --canvas: #F6F8FA;
    --border: #DFE5ED;
    --cobalt: #0B63CE;
    --cobalt-hover: #0952AB;
    --emerald: #0E8A5F;
    --crimson: #C93B3B;
}

html, body, [class*="css"] {
    font-family: Inter, -apple-system, BlinkMacSystemFont, "PingFang SC",
                 "Noto Sans SC", "Microsoft YaHei", sans-serif;
}

.block-container {
    padding-top: 1.25rem;
    padding-bottom: 2.5rem;
    max-width: 1420px;
}

/* 侧边栏精细边框与留白 */
section[data-testid="stSidebar"] {
    background-color: var(--surface);
    border-right: 1px solid var(--border);
}
section[data-testid="stSidebar"] .block-container {
    padding-top: 1rem;
}

/* 顶部工作台标题栏 */
.desk-header {
    display: flex;
    flex-wrap: wrap;
    justify-content: space-between;
    align-items: flex-end;
    gap: 12px;
    padding: 0 0 14px 0;
    margin-bottom: 16px;
    border-bottom: 1px solid var(--border);
}
.desk-title {
    margin: 0;
    font-size: 1.55rem;
    font-weight: 700;
    letter-spacing: -0.02em;
    color: var(--ink);
    line-height: 1.25;
}
.desk-subtitle {
    margin: 4px 0 0 0;
    font-size: 0.88rem;
    color: var(--ink-sub);
}
.desk-pills {
    display: flex;
    flex-wrap: wrap;
    gap: 8px;
}
.desk-pill {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    padding: 4px 10px;
    border-radius: 6px;
    background: var(--surface);
    border: 1px solid var(--border);
    font-size: 0.78rem;
    font-weight: 500;
    color: var(--ink-sub);
    font-variant-numeric: tabular-nums;
}
.desk-pill strong {
    color: var(--ink);
    font-weight: 600;
}

/* 分节标题 */
.section-kicker {
    font-size: 0.74rem;
    font-weight: 600;
    letter-spacing: 0.06em;
    text-transform: uppercase;
    color: var(--cobalt);
    margin: 0.75rem 0 0.25rem 0;
}
.sidebar-section-title {
    font-size: 0.78rem;
    font-weight: 700;
    letter-spacing: 0.04em;
    color: var(--ink);
    padding: 6px 0 4px 0;
    margin: 8px 0 6px 0;
    border-bottom: 1px solid var(--border);
}

/* 指标卡 (tabular-nums + 精细边线) */
div[data-testid="stMetric"] {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 10px;
    padding: 12px 14px;
    box-shadow: 0 1px 2px rgba(15, 39, 68, 0.03);
}
div[data-testid="stMetricLabel"] p {
    font-size: 0.78rem !important;
    font-weight: 500;
    color: var(--ink-sub);
}
div[data-testid="stMetricValue"] {
    font-variant-numeric: tabular-nums;
    font-size: 1.48rem !important;
    line-height: 1.25;
    font-weight: 700;
    color: var(--ink);
    letter-spacing: -0.015em;
}
div[data-testid="stMetricValue"] > div {
    font-size: 1.48rem !important;
}
div[data-testid="stMetricDelta"] {
    font-variant-numeric: tabular-nums;
    font-size: 0.78rem;
}

/* 表格数字等宽对齐 */
div[data-testid="stDataFrame"] {
    font-variant-numeric: tabular-nums;
    border: 1px solid var(--border);
    border-radius: 10px;
    overflow: hidden;
}

/* 主按钮 (克制金融钴蓝, 无渐变眩光) */
.stButton > button[kind="primary"] {
    background-color: var(--cobalt);
    border: 1px solid var(--cobalt);
    border-radius: 8px;
    font-weight: 600;
    color: #FFFFFF;
    transition: background-color 0.15s ease, transform 0.12s ease, box-shadow 0.15s ease;
    box-shadow: 0 1px 2px rgba(11, 99, 206, 0.18);
}
.stButton > button[kind="primary"]:hover {
    background-color: var(--cobalt-hover);
    border-color: var(--cobalt-hover);
    box-shadow: 0 3px 8px rgba(11, 99, 206, 0.22);
}
.stButton > button[kind="secondary"],
.stDownloadButton > button {
    background-color: var(--surface);
    border: 1px solid var(--border);
    border-radius: 8px;
    color: var(--ink);
    font-weight: 500;
}
.stButton > button[kind="secondary"]:hover,
.stDownloadButton > button:hover {
    border-color: var(--cobalt);
    color: var(--cobalt);
}

/* Tabs 视觉层级 */
button[data-baseweb="tab"] {
    font-weight: 600;
    font-size: 0.92rem;
    padding-top: 8px;
    padding-bottom: 10px;
}

/* 空状态引导卡片 */
.welcome-card {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 28px 32px;
    box-shadow: 0 1px 3px rgba(15, 39, 68, 0.04);
    margin-bottom: 18px;
}
.welcome-grid {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
    gap: 14px;
    margin-top: 18px;
}
.welcome-item {
    background: var(--canvas);
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 14px 16px;
}
.welcome-item h4 {
    margin: 0 0 6px 0;
    font-size: 0.92rem;
    color: var(--ink);
}
.welcome-item p {
    margin: 0;
    font-size: 0.82rem;
    color: var(--ink-sub);
    line-height: 1.5;
}

/* 电站摘要条 */
.station-summary {
    background: var(--canvas);
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 10px 12px;
    margin: 6px 0 10px 0;
    font-size: 0.82rem;
    color: var(--ink-sub);
    font-variant-numeric: tabular-nums;
    line-height: 1.55;
}
.station-summary strong {
    color: var(--ink);
}
</style>
""",
    unsafe_allow_html=True,
)


def style_fig(fig: go.Figure, hovermode: str = "x unified") -> go.Figure:
    """统一 Plotly 金融级图表样式，消除重叠图例并强化可读性。"""
    fig.update_layout(
        font=dict(
            family='Inter, "PingFang SC", "Noto Sans SC", "Microsoft YaHei", sans-serif',
            size=12,
            color=COLOR_INK,
        ),
        plot_bgcolor="#FFFFFF",
        paper_bgcolor="rgba(0,0,0,0)",
        colorway=_COLORWAY,
        hovermode=hovermode,
        hoverlabel=dict(
            font_size=12,
            bgcolor=COLOR_INK,
            font_color="#FFFFFF",
            bordercolor=COLOR_COBALT,
        ),
        margin=dict(t=fig.layout.margin.t or 42, r=18, l=12, b=36),
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=1.02,
            xanchor="left",
            x=0,
            bgcolor="rgba(255,255,255,0.85)",
            font=dict(size=12, color=COLOR_INK_SUB),
        ),
    )
    fig.update_xaxes(
        showgrid=False,
        linecolor="#CBD5E1",
        tickfont=dict(color=COLOR_INK_SUB, size=11),
        title_font=dict(color=COLOR_INK_SUB, size=12),
    )
    fig.update_yaxes(
        gridcolor="#EEF2F6",
        zerolinecolor="#CBD5E1",
        tickfont=dict(color=COLOR_INK_SUB, size=11),
        title_font=dict(color=COLOR_INK_SUB, size=12),
        hoverformat=",.1f",
    )
    return fig


def fmt_money(v: float) -> str:
    """大金额用万元显示, 避免指标卡数字被截断。"""
    return f"{v / 1e4:,.1f} 万元" if abs(v) >= 1e6 else f"{v:,.0f} 元"


# ---------------------------------------------------------------- utilities


@st.cache_data(show_spinner=False)
def _detect_types(file_bytes: bytes, sheet_name):
    """读取表中包含哪些价格类型(日前/实时...), 以及日期范围。

    复用 load_price_wide_sheet 的同一套 sheet 自动探测逻辑, 保证"类型/日期"
    列表与正式加载数据读的是同一张表 (否则当电价宽表不在第一个 sheet 时,
    这里的类型/日期会读错)。
    """
    _bio = io.BytesIO(file_bytes)
    raw = load_price_wide_sheet(_bio, sheet_name)
    type_col = next((c for c in raw.columns if "类型" in str(c)), None)
    types = list(raw[type_col].dropna().unique()) if type_col is not None else []
    date_col = next((c for c in raw.columns if "日期" in str(c)), None)
    dates = sorted(raw[date_col].astype(str).str[:10].unique()) if date_col else []
    return types, dates


@st.cache_data(show_spinner=False)
def _load_long(file_bytes: bytes, sheet_name, price_type):
    _bio = io.BytesIO(file_bytes)
    df_long, dt_hours = load_price_data_xlsx_wide(
        _bio, price_type=price_type, sheet_name=sheet_name
    )
    return df_long, dt_hours


@st.cache_data(show_spinner="正在逐日求解 MILP 最优调度, 天数较多时请稍候…")
def _run_pipeline(
    file_bytes: bytes,
    sheet_name,
    price_type,
    capacity_mwh,
    power_mw,
    annual_cycles,
    min_spread,
    soc_init,
    cycles_per_day,
    second_min_spread=200.0,
    second_fallback="skip",
    date_start=None,
    date_end=None,
    degradation_cost=60.0,
    round_trip_eff=0.87,
    cycle_cap=None,
):
    _bio = io.BytesIO(file_bytes)
    result = sa.run_pipeline(
        _bio,
        sheet_name=sheet_name,
        price_type=price_type,
        capacity_mwh=capacity_mwh,
        power_mw=power_mw,
        annual_cycles=annual_cycles,
        soc_init=soc_init,
        cycles_per_day=cycles_per_day,
        degradation_cost_per_mwh=degradation_cost,
        round_trip_eff=round_trip_eff,
        annual_cycle_cap=cycle_cap,
        min_spread_4h=float(min_spread),
        second_cycle_min_spread=float(second_min_spread),
        second_cycle_fallback=second_fallback,
        date_start=date_start,
        date_end=date_end,
    )
    return {
        k: result[k]
        for k in [
            "daily",
            "monthly",
            "windows_df",
            "all_schedule_df",
            "skipped_dates",
            "dt_hours",
            "duration_h",
            "target_min_days",
            "breakeven_spread",
            "avg_buy_price",
            "df_long",
            "cycle_cap_days",
        ]
    }


@st.cache_data(show_spinner="正在为该日求解最优充放方案…")
def _solve_day(
    file_bytes: bytes,
    sheet_name,
    price_type,
    day: str,
    capacity_mwh,
    power_mw,
    cycles_per_day,
    soc_init,
    second_min_spread=200.0,
    second_fallback="skip",
    degradation_cost=60.0,
    round_trip_eff=0.87,
):
    df_long, dt_hours = _load_long(file_bytes, sheet_name, price_type)
    day_df = df_long[df_long["date"] == day].sort_values("time").reset_index(drop=True)
    if len(day_df) == 0 or day_df["price"].isna().any():
        return None, None, dt_hours
    half_eff = round_trip_eff**0.5
    bat = BatteryConfig(
        capacity_mwh=capacity_mwh,
        max_power_mw=power_mw,
        soc_init=soc_init,
        degradation_cost_per_mwh=degradation_cost,
        charge_eff=half_eff,
        discharge_eff=half_eff,
    )
    risk = RiskConfig()
    duration_h = capacity_mwh / power_mw
    min_block_slots = max(1, round(1.0 / dt_hours))
    try:
        df_out, summary = sa.solve_day_with_cycle_rule(
            day_df,
            bat,
            risk,
            dt_hours=dt_hours,
            duration_h=duration_h,
            min_block_slots=min_block_slots,
            cycles_per_day=cycles_per_day,
            date_str=day,
            second_cycle_min_spread=float(second_min_spread),
            second_cycle_fallback=second_fallback,
        )
    except Exception:
        return None, None, dt_hours
    if summary["status"] != "Optimal":
        return None, None, dt_hours
    windows = sa.extract_action_windows(df_out, day, dt_hours)
    return windows, summary, dt_hours


def day_slice(df_long: pd.DataFrame, d: str) -> pd.DataFrame:
    return df_long[df_long["date"] == d].sort_values("time").reset_index(drop=True)


def spread_metrics_for_day(df_long, d, dt_hours, duration_h):
    ddf = day_slice(df_long, d)
    if len(ddf) == 0 or ddf["price"].isna().any():
        return None
    stats = sa.analyze_peak_valley(ddf, dt_hours, window_h=duration_h)
    stats.update(sa.best_4h_windows(ddf, dt_hours, window_h=duration_h))
    return stats


def prev_day(dates_sorted, d):
    target = (pd.to_datetime(d) - pd.Timedelta(days=1)).strftime("%Y-%m-%d")
    if target in dates_sorted:
        return target
    earlier = [x for x in dates_sorted if x < d]
    return earlier[-1] if earlier else None


def month_ago_day(dates_sorted, d):
    t = pd.to_datetime(d)
    try:
        target = (t - pd.DateOffset(months=1)).strftime("%Y-%m-%d")
    except Exception:
        return None
    return target if target in dates_sorted else None


def price_curve_trace(ddf, name, color=None, dash=None, width=2.2):
    return go.Scatter(
        x=ddf["time"],
        y=ddf["price"],
        mode="lines",
        name=name,
        line=dict(color=color, dash=dash, width=width),
        hovertemplate="%{y:,.1f} 元/MWh",
    )


def build_range_df(df_long, date_list, dt_hours, duration_h):
    rows = []
    date_set = set(df_long["date"])
    for d in date_list:
        m = None
        if d is not None and d in date_set:
            m = spread_metrics_for_day(df_long, d, dt_hours, duration_h)
        if m is None:
            rows.append(
                {
                    "date": d,
                    "peak_avg": None,
                    "valley_avg": None,
                    "spread": None,
                    "peak_avg_pct": None,
                    "valley_avg_pct": None,
                    "spread_pct": None,
                }
            )
        else:
            rows.append(
                {
                    "date": d,
                    "peak_avg": m["peak4h_avg"],
                    "valley_avg": m["valley4h_avg"],
                    "spread": m["spread_4h"],
                    "peak_avg_pct": m["peak_window_avg_price"],
                    "valley_avg_pct": m["valley_window_avg_price"],
                    "spread_pct": m["spread_window_avg"],
                }
            )
    return pd.DataFrame(rows)


def shift_dates(date_list, months=0, days=0, years=0):
    out = []
    for d in date_list:
        t = pd.to_datetime(d)
        if years:
            t = t - pd.DateOffset(years=years)
        if months:
            t = t - pd.DateOffset(months=months)
        if days:
            t = t - pd.Timedelta(days=days)
        out.append(t.strftime("%Y-%m-%d"))
    return out


def _load_sample_into_state() -> None:
    if SAMPLE_DATA_PATH.exists():
        st.session_state["sample_bytes"] = SAMPLE_DATA_PATH.read_bytes()
        st.session_state["sample_name"] = SAMPLE_DATA_PATH.name


def _format_windows_table(windows: list[dict] | pd.DataFrame) -> pd.DataFrame:
    wdf = pd.DataFrame(windows)
    wdf = wdf[["action", "start_time", "end_time", "duration_h", "energy_mwh", "avg_price"]].copy()
    wdf["duration_h"] = wdf["duration_h"].round(2)
    wdf["energy_mwh"] = wdf["energy_mwh"].round(1)
    wdf["avg_price"] = wdf["avg_price"].round(1)
    wdf.columns = ["动作", "开始时段", "结束时段", "时长 (h)", "电量 (MWh)", "均价 (元/MWh)"]
    return wdf


# ---------------------------------------------------------------- sidebar

st.sidebar.markdown('<div class="sidebar-section-title">① 数据源配置</div>', unsafe_allow_html=True)
uploaded = st.sidebar.file_uploader(
    "上传节点电价 Excel (宽表, 96 时点)",
    type=["xlsx", "xls"],
    help="每行一天，列为 [类型 / 日期 / 00:00 ... 23:45]，支持日前与实时电价共存",
)

if uploaded is not None:
    file_bytes = uploaded.getvalue()
    source_name = uploaded.name
    st.session_state.pop("sample_bytes", None)
elif st.session_state.get("sample_bytes"):
    file_bytes = st.session_state["sample_bytes"]
    source_name = f"示例: {st.session_state.get('sample_name', 'sample_prices.xlsx')}"
    sc1, sc2 = st.sidebar.columns([2, 1])
    sc1.caption("当前使用内置示例数据")
    if sc2.button("清除", key="clear_sample", use_container_width=True):
        st.session_state.pop("sample_bytes", None)
        st.session_state.pop("pipeline_result", None)
        st.rerun()
else:
    file_bytes = None
    source_name = None
    if SAMPLE_DATA_PATH.exists():
        if st.sidebar.button(
            "加载内置示例数据",
            key="sidebar_load_sample",
            icon=":material/dataset:",
            use_container_width=True,
        ):
            _load_sample_into_state()
            st.rerun()

with st.sidebar.expander("工作表设置", expanded=False):
    sheet_raw = st.text_input("Sheet 名称或索引 (留空自动识别)", value="")
    sheet_name: int | str = int(sheet_raw) if sheet_raw.isdigit() else (sheet_raw or 0)

# ---------------- 空状态引导页 ----------------
if file_bytes is None:
    st.markdown(
        """
        <div class="desk-header">
            <div>
                <h1 class="desk-title">节点电价分析与储能套利策略工作台</h1>
                <p class="desk-subtitle">基于 96 时点现货节点电价的峰谷价差诊断、同比环比对比与 MILP 连续充放电回测引擎</p>
            </div>
            <div class="desk-pills">
                <span class="desk-pill">MILP 严格充放约束</span>
                <span class="desk-pill">跨天 SOC 连续跟踪</span>
            </div>
        </div>
        <div class="welcome-card">
            <h3 style="margin:0 0 6px 0;color:#0F2744;font-size:1.1rem;">开始分析：上传节点电价宽表或加载内置示例</h3>
            <p style="margin:0;color:#4B627A;font-size:0.9rem;line-height:1.6;">
                支持标准 96 时点（15 分钟）或 24 时点 Excel 宽表，每行对应一天，列包含
                <code>类型</code>（可选，如日前/实时）、<code>日期</code> 及 <code>00:00 ~ 23:45</code> 电价序列。
            </p>
            <div class="welcome-grid">
                <div class="welcome-item">
                    <h4>1. 单日与区间价差诊断</h4>
                    <p>自动识别最优 Nh 峰谷窗口与 85/15 分位时段，在 96 时点曲线上直观标注 MILP 充放电区间。</p>
                </div>
                <div class="welcome-item">
                    <h4>2. 环比与同比对比</h4>
                    <p>同屏叠加前一日 / 上月同日及上月 / 去年同区间均价，量化季节性与政策变化带来的价差波动。</p>
                </div>
                <div class="welcome-item">
                    <h4>3. 充放电策略全周期回测</h4>
                    <p>综合价差门槛、往返效率、电池损耗成本与年度循环上限，输出日度/月度净收益与可下载 CSV 报表。</p>
                </div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    if SAMPLE_DATA_PATH.exists():
        bcol1, _ = st.columns([1, 2.5])
        with bcol1:
            if st.button(
                "一键加载内置示例数据 (sample_prices.xlsx)",
                type="primary",
                icon=":material/play_arrow:",
                use_container_width=True,
            ):
                _load_sample_into_state()
                st.rerun()
    else:
        st.info("请在左侧边栏上传节点电价 Excel 文件（.xlsx / .xls）以进入分析工作台。")
    st.stop()

# ---------------- 已加载数据：探测类型并完成侧边栏参数 ----------------
types, all_dates = _detect_types(file_bytes, sheet_name)
if types:
    price_type = st.sidebar.selectbox("价格类型", types, index=0)
else:
    price_type = None
    st.sidebar.caption("表中未发现「类型」列，将直接使用全部行")

# 切换数据源或价格类型时自动清理旧回测结果，避免串台
_data_sig = hashlib.sha1(file_bytes).hexdigest()[:12] + f"|{sheet_name}|{price_type}"
if st.session_state.get("_data_sig") != _data_sig:
    st.session_state["_data_sig"] = _data_sig
    st.session_state.pop("pipeline_result", None)

st.sidebar.markdown('<div class="sidebar-section-title">② 电站规模与策略</div>', unsafe_allow_html=True)

# 快捷规格预设
if "cfg_power_mw" not in st.session_state:
    st.session_state["cfg_power_mw"] = 200.0
if "cfg_capacity_mwh" not in st.session_state:
    st.session_state["cfg_capacity_mwh"] = 800.0

pcol1, pcol2 = st.sidebar.columns(2)
if pcol1.button("4h (200/800)", use_container_width=True, help="200 MW / 800 MWh · 4 小时常规一充一放"):
    st.session_state["cfg_power_mw"] = 200.0
    st.session_state["cfg_capacity_mwh"] = 800.0
    st.rerun()
if pcol2.button("2h (200/400)", use_container_width=True, help="200 MW / 400 MWh · 2 小时两充两放"):
    st.session_state["cfg_power_mw"] = 200.0
    st.session_state["cfg_capacity_mwh"] = 400.0
    st.rerun()

sp1, sp2 = st.sidebar.columns(2)
power_mw = sp1.number_input("额定功率 (MW)", min_value=1.0, step=10.0, key="cfg_power_mw")
capacity_mwh = sp2.number_input("额定容量 (MWh)", min_value=1.0, step=50.0, key="cfg_capacity_mwh")
duration_h = capacity_mwh / power_mw

_cpd_auto = 2 if duration_h <= 2.5 else 1
cycles_per_day = st.sidebar.segmented_control(
    "每日充放次数",
    [1, 2],
    default=_cpd_auto,
    format_func=lambda x: f"{x} 充 {x} 放",
    help="2 小时系统 (容量/功率 ≤ 2h) 通常采用两充两放；4 小时系统通常采用一充一放",
)
if cycles_per_day is None:
    cycles_per_day = _cpd_auto

st.sidebar.markdown(
    f"""
    <div class="station-summary">
        充/放电时长：<strong>{duration_h:.2f} h</strong><br>
        日策略总时长：充 <strong>{duration_h * cycles_per_day:.1f} h</strong> · 放 <strong>{duration_h * cycles_per_day:.1f} h</strong>
    </div>
    """,
    unsafe_allow_html=True,
)

min_spread = st.sidebar.number_input(
    "启用门槛：最优窗口峰谷价差 ≥ (元/MWh)",
    min_value=0.0,
    value=150.0,
    step=10.0,
)
annual_cycles = st.sidebar.number_input(
    "年最低利用率目标 (次/年)",
    min_value=1,
    value=330 * cycles_per_day,
    step=10,
    key=f"ac_{cycles_per_day}",
)

if cycles_per_day >= 2:
    second_min_spread = st.sidebar.number_input(
        "第二循环最低价差 (元/MWh)", min_value=0.0, value=200.0, step=10.0
    )
    second_fallback = st.sidebar.selectbox(
        "第二循环价差不足时",
        ["skip", "charge_only"],
        format_func=lambda x: "跳过第二循环 (仅一充一放)" if x == "skip" else "仅低价充电 (留至次日)",
    )
else:
    second_min_spread, second_fallback = 200.0, "skip"

st.sidebar.markdown('<div class="sidebar-section-title">③ 电池经济性与约束</div>', unsafe_allow_html=True)
with st.sidebar.expander("效率、损耗、SOC 与年度上限", expanded=False):
    soc_init = st.slider("初始 SOC (%)", 10, 90, 50) / 100
    degradation_cost = st.number_input(
        "电池损耗成本 (元/MWh 放电)",
        min_value=0.0,
        value=60.0,
        step=5.0,
        help="经验参考值，建议按 电池采购成本 / (循环寿命 × 放电深度) 结合项目实际校准",
    )
    round_trip_eff = (
        st.slider(
            "往返效率 RTE (%)",
            70,
            98,
            87,
            help="充电效率 × 放电效率，同时影响售电收入与当日盈利门槛判断",
        )
        / 100
    )
    use_cycle_cap = st.toggle(
        "启用年度循环次数硬上限",
        value=False,
        help="默认不限制；启用后，超出年度预算的天将按估算净收益排序，优先保留高收益交易日",
    )
    cycle_cap = None
    if use_cycle_cap:
        cycle_cap = st.number_input(
            "年度循环上限 (次/年)", min_value=1, value=int(annual_cycles), step=10
        )

# ---------------------------------------------------------------- load data

df_long, dt_hours = _load_long(file_bytes, sheet_name, price_type)
dates_sorted = sorted(df_long["date"].unique())
n_slots = int(df_long.groupby("date").size().max())

# ---------------------------------------------------------------- header & KPI strip

st.markdown(
    f"""
    <div class="desk-header">
        <div>
            <h1 class="desk-title">节点电价分析与储能套利策略工作台</h1>
            <p class="desk-subtitle">数据源：{source_name} · 价格类型：{price_type or "全部"}</p>
        </div>
        <div class="desk-pills">
            <span class="desk-pill">电站 <strong>{power_mw:.0f} MW / {capacity_mwh:.0f} MWh ({duration_h:.1f}h)</strong></span>
            <span class="desk-pill">策略 <strong>{cycles_per_day}充{cycles_per_day}放 · 门槛 ≥ {min_spread:.0f}</strong></span>
            <span class="desk-pill">RTE <strong>{round_trip_eff*100:.0f}%</strong> · 损耗 <strong>{degradation_cost:.0f}</strong></span>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

_d0, _d1 = dates_sorted[0], dates_sorted[-1]
_span_str = f"{_d0} ~ {_d1[5:]}" if _d0[:4] == _d1[:4] else f"{_d0} ~ {_d1}"
c1, c2, c3, c4 = st.columns(4)
c1.metric("有效数据天数", f"{len(dates_sorted)} 天", border=True)
c2.metric("时点颗粒度", f"{dt_hours * 60:.0f}分 · {n_slots}点/天", border=True)
c3.metric("日期跨度", _span_str, border=True)
c4.metric("分析价格类型", price_type or "全部", border=True)

tab1, tab2, tab3 = st.tabs(
    [
        ":material/show_chart: 单日与区间价差",
        ":material/compare_arrows: 环比 / 同比对比",
        ":material/analytics: 充放电策略 · 收益测算",
    ]
)

# ---------------------------------------------------------------- tab 1
with tab1:
    st.markdown('<div class="section-kicker">INTRADAY SCHEDULE</div>', unsafe_allow_html=True)
    st.subheader("单日 96 时点电价与 MILP 最优充放窗口")
    _dmin = datetime.date.fromisoformat(dates_sorted[0])
    _dmax = datetime.date.fromisoformat(dates_sorted[-1])
    cal_col, chart_col = st.columns([1, 3], gap="large")

    with cal_col:
        picked = st.date_input("选择分析日期", value=_dmax, min_value=_dmin, max_value=_dmax)
        sel_day = picked.isoformat()
        if sel_day not in dates_sorted:
            st.warning(f"{sel_day} 无电价数据，请选择其他日期")
            sel_day = None

    day_windows, day_summary, m1 = None, None, None
    if sel_day:
        m1 = spread_metrics_for_day(df_long, sel_day, dt_hours, duration_h)
        day_windows, day_summary, _ = _solve_day(
            file_bytes,
            sheet_name,
            price_type,
            sel_day,
            capacity_mwh,
            power_mw,
            cycles_per_day,
            soc_init,
            second_min_spread,
            second_fallback,
            degradation_cost,
            round_trip_eff,
        )

    with cal_col:
        if sel_day and m1 is not None:
            gate_pass = m1["spread_4h"] >= min_spread
            st.metric(
                f"最优 {duration_h:.1f}h 价差 (门槛口径)",
                f"{m1['spread_4h']:.1f} 元/MWh",
                delta=f"{m1['spread_4h'] - min_spread:+.1f} vs 门槛",
                delta_color="normal",
                border=True,
            )
            if gate_pass:
                st.badge("已过价差门槛 · 启用", icon=":material/check:", color="green")
            else:
                st.badge("未过价差门槛 · 待机", icon=":material/pause:", color="red")
                st.caption(
                    f"当日最优价差 {m1['spread_4h']:.1f} < 门槛 {min_spread:.0f} 元/MWh，按策略待机，右侧窗口仅供试算参考。"
                )

            if day_summary:
                cw = [w for w in day_windows if w["action"] == "充电"]
                dw = [w for w in day_windows if w["action"] == "放电"]
                ce = sum(w["energy_mwh"] for w in cw)
                de = sum(w["energy_mwh"] for w in dw)
                c_avg = sum(w["energy_mwh"] * w["avg_price"] for w in cw) / ce if ce else 0.0
                d_avg = sum(w["energy_mwh"] * w["avg_price"] for w in dw) / de if de else 0.0
                st.metric(
                    "执行套利价差 (电量加权)",
                    f"{d_avg - c_avg:.1f} 元/MWh",
                    delta=f"预估净收益 {fmt_money(day_summary['net_profit'])}",
                    delta_color="off",
                    border=True,
                )
                rule = day_summary.get("cycle_rule", "")
                st.caption(
                    f"计划 {day_summary.get('n_cycles_final', cycles_per_day)} 充放 · 等效循环 {day_summary['cycles_used']:.2f} 次"
                    + (f"  \n:material/info: {rule}" if rule else "")
                )

    with chart_col:
        if sel_day and m1 is not None:
            ddf1 = day_slice(df_long, sel_day)
            figd = go.Figure()
            figd.add_trace(price_curve_trace(ddf1, f"{sel_day} 节点电价", color=COLOR_COBALT, width=2.4))
            times = ddf1["time"].tolist()
            if day_windows:
                ci = di = 0
                for w in day_windows:
                    _x1 = times[min(int(w["end_idx"]) - 1, len(times) - 1)]
                    if w["action"] == "充电":
                        ci += 1
                        figd.add_vrect(
                            x0=w["start_time"],
                            x1=_x1,
                            fillcolor=COLOR_EMERALD_FILL,
                            line_width=1,
                            line_color="rgba(14, 138, 95, 0.35)",
                            layer="below",
                            annotation_text=f"充 {ci}",
                            annotation_position="top left",
                            annotation_font=dict(size=11, color=COLOR_EMERALD),
                        )
                    elif w["action"] == "放电":
                        di += 1
                        figd.add_vrect(
                            x0=w["start_time"],
                            x1=_x1,
                            fillcolor=COLOR_CRIMSON_FILL,
                            line_width=1,
                            line_color="rgba(201, 59, 59, 0.35)",
                            layer="below",
                            annotation_text=f"放 {di}",
                            annotation_position="top left",
                            annotation_font=dict(size=11, color=COLOR_CRIMSON),
                        )
            figd.update_layout(
                height=410,
                yaxis_title="节点电价 (元/MWh)",
                xaxis_title="时点",
                xaxis=dict(type="category", nticks=13),
            )
            st.plotly_chart(style_fig(figd), use_container_width=True)
            if day_windows:
                st.dataframe(_format_windows_table(day_windows), hide_index=True, use_container_width=True)

    st.divider()
    st.markdown('<div class="section-kicker">RANGE SPREAD DIAGNOSTICS</div>', unsafe_allow_html=True)
    st.subheader("区间逐日最高 / 最低均价走势")
    dcol1, dcol2, dcol3 = st.columns([1, 1, 1.4])
    d_start = dcol1.selectbox("起始日期", dates_sorted, index=0)
    d_end = dcol2.selectbox("结束日期", dates_sorted, index=len(dates_sorted) - 1)
    caliber_opts = [f"最优 {duration_h:.1f}h 窗口均价", "85/15 分位峰谷段均价"]
    caliber = dcol3.segmented_control("均价统计口径", caliber_opts, default=caliber_opts[0])
    if caliber is None:
        caliber = caliber_opts[0]

    if d_end <= d_start:
        st.warning("区间分析要求结束日期晚于起始日期")
    else:
        range_dates = [d for d in dates_sorted if d_start <= d <= d_end]
        rows = []
        for d in range_dates:
            m = spread_metrics_for_day(df_long, d, dt_hours, duration_h)
            if m is None:
                continue
            rows.append(
                {
                    "date": d,
                    "最优窗口峰均价": m["peak4h_avg"],
                    "最优窗口谷均价": m["valley4h_avg"],
                    "最优时长窗口价差": m["spread_4h"],
                    "峰段均价": m["peak_window_avg_price"],
                    "谷段均价": m["valley_window_avg_price"],
                    "峰谷窗口均价差": m["spread_window_avg"],
                    "全天最高-最低": m["spread_max_min"],
                    "峰段持续": m["peak_duration_h"],
                    "谷段持续": m["valley_duration_h"],
                }
            )
        spread_df = pd.DataFrame(rows)
        if len(spread_df):
            if caliber.startswith("最优"):
                hi_col, lo_col, sp_col = "最优窗口峰均价", "最优窗口谷均价", "最优时长窗口价差"
                hi_name = f"每日峰均价 (最优 {duration_h:.1f}h)"
                lo_name = f"每日谷均价 (最优 {duration_h:.1f}h)"
            else:
                hi_col, lo_col, sp_col = "峰段均价", "谷段均价", "峰谷窗口均价差"
                hi_name, lo_name = "每日峰段均价 (>85分位)", "每日谷段均价 (<15分位)"

            n_days_rng = int(spread_df[hi_col].notna().sum())
            t1c, t2c, t3c = st.columns(3)
            t1c.metric(
                f"区间平均峰价 ({n_days_rng} 天)",
                f"{spread_df[hi_col].mean():.1f} 元/MWh",
                delta=f"单日峰值 {spread_df[hi_col].max():.0f}",
                delta_color="off",
                border=True,
            )
            t2c.metric(
                f"区间平均谷价 ({n_days_rng} 天)",
                f"{spread_df[lo_col].mean():.1f} 元/MWh",
                delta=f"单日谷值 {spread_df[lo_col].min():.0f}",
                delta_color="off",
                border=True,
            )
            avg_sp = spread_df[sp_col].mean()
            t3c.metric(
                "区间平均峰谷价差",
                f"{avg_sp:.1f} 元/MWh",
                delta=f"{avg_sp - min_spread:+.0f} vs 启用门槛",
                border=True,
            )

            fig = go.Figure()
            fig.add_trace(
                go.Scatter(
                    x=spread_df["date"],
                    y=spread_df[hi_col],
                    mode="lines+markers",
                    name=hi_name,
                    marker=dict(size=4),
                    line=dict(color=COLOR_CRIMSON, width=2.2),
                )
            )
            fig.add_trace(
                go.Scatter(
                    x=spread_df["date"],
                    y=spread_df[lo_col],
                    mode="lines+markers",
                    name=lo_name,
                    marker=dict(size=4),
                    line=dict(color=COLOR_EMERALD, width=2.2),
                )
            )
            _xcfg = dict(type="category")
            if len(spread_df) > 31:
                _xcfg["rangeslider"] = dict(visible=True, thickness=0.08)
            fig.update_layout(
                height=440 if len(spread_df) > 31 else 390,
                yaxis_title="电价 (元/MWh)",
                xaxis_title="日期",
                xaxis=_xcfg,
            )
            st.plotly_chart(style_fig(fig), use_container_width=True)
            if len(spread_df) > 31:
                st.caption(":material/tune: 拖动图下方时间滑块可自由缩放任意子区间")

            with st.expander("展开：每日价差分布、峰谷持续时长与明细导出", expanded=False):
                fig_sp = go.Figure()
                bar_colors = [
                    COLOR_COBALT if v >= min_spread else COLOR_MUTED
                    for v in spread_df[sp_col]
                ]
                fig_sp.add_trace(
                    go.Bar(x=spread_df["date"], y=spread_df[sp_col], name="峰谷价差", marker_color=bar_colors)
                )
                fig_sp.add_hline(
                    y=min_spread,
                    line_dash="dash",
                    line_color=COLOR_CRIMSON,
                    annotation_text=f"启用门槛 {min_spread:.0f}",
                )
                fig_sp.update_layout(height=300, yaxis_title="价差 (元/MWh)", xaxis=dict(type="category"))
                st.plotly_chart(style_fig(fig_sp, hovermode="x"), use_container_width=True)

                fig2 = go.Figure()
                fig2.add_trace(
                    go.Bar(x=spread_df["date"], y=spread_df["峰段持续"], name="峰段持续 (h)", marker_color=COLOR_CRIMSON)
                )
                fig2.add_trace(
                    go.Bar(x=spread_df["date"], y=spread_df["谷段持续"], name="谷段持续 (h)", marker_color=COLOR_EMERALD)
                )
                fig2.update_layout(
                    height=280,
                    barmode="group",
                    yaxis_title="持续时长 (h)",
                    xaxis=dict(type="category"),
                )
                st.plotly_chart(style_fig(fig2, hovermode="x"), use_container_width=True)

                st.dataframe(spread_df.round(1), hide_index=True, use_container_width=True)
                st.download_button(
                    "下载区间峰谷明细 CSV",
                    spread_df.to_csv(index=False).encode("utf-8-sig"),
                    file_name=f"峰谷均价_{d_start}_{d_end}.csv",
                    icon=":material/download:",
                )

# ---------------------------------------------------------------- tab 2
with tab2:
    st.markdown('<div class="section-kicker">SINGLE-DAY BENCHMARK</div>', unsafe_allow_html=True)
    st.subheader("单日 96 时点曲线对比 (当日 vs 环比日 / 同比日)")
    _dmin2 = datetime.date.fromisoformat(dates_sorted[0])
    _dmax2 = datetime.date.fromisoformat(dates_sorted[-1])
    cal2, chart2 = st.columns([1, 3], gap="large")

    with cal2:
        picked2 = st.date_input("基准日期", value=_dmax2, min_value=_dmin2, max_value=_dmax2, key="cmp_cal")
        sel_d = picked2.isoformat()
        if sel_d not in dates_sorted:
            st.warning(f"{sel_d} 无数据")
            sel_d = None
        else:
            auto_prev = prev_day(dates_sorted, sel_d)
            auto_mom = month_ago_day(dates_sorted, sel_d)
            cmp_prev = st.selectbox(
                "环比对比日 (前一日)",
                ["(不对比)"] + dates_sorted,
                index=(dates_sorted.index(auto_prev) + 1) if auto_prev else 0,
            )
            cmp_mom = st.selectbox(
                "同比对比日 (上月同日)",
                ["(不对比)"] + dates_sorted,
                index=(dates_sorted.index(auto_mom) + 1) if auto_mom else 0,
            )
            if auto_mom is None:
                st.caption("数据中暂无上月同日，可从下拉框手动指定参照日")

    with chart2:
        if sel_d:
            fig = go.Figure()
            fig.add_trace(
                price_curve_trace(day_slice(df_long, sel_d), f"{sel_d} (当日)", color=COLOR_COBALT, width=2.5)
            )
            compare_days = [("当日", sel_d)]
            if cmp_prev != "(不对比)":
                fig.add_trace(
                    price_curve_trace(
                        day_slice(df_long, cmp_prev), f"{cmp_prev} (环比)", color=COLOR_AMBER, dash="dash", width=1.9
                    )
                )
                compare_days.append(("环比", cmp_prev))
            if cmp_mom != "(不对比)":
                fig.add_trace(
                    price_curve_trace(
                        day_slice(df_long, cmp_mom), f"{cmp_mom} (同比)", color=COLOR_EMERALD, dash="dot", width=1.9
                    )
                )
                compare_days.append(("同比", cmp_mom))
            fig.update_layout(
                height=400,
                yaxis_title="电价 (元/MWh)",
                xaxis_title="时点",
                xaxis=dict(type="category", nticks=13),
            )
            st.plotly_chart(style_fig(fig), use_container_width=True)

    if sel_d:
        mcols = st.columns(len(compare_days))
        base_spread = None
        for i, (label, d) in enumerate(compare_days):
            m = spread_metrics_for_day(df_long, d, dt_hours, duration_h)
            if m is None:
                mcols[i].warning(f"{d} 数据缺失")
                continue
            sp = m["spread_4h"]
            delta = None
            if label == "当日":
                base_spread = sp
            elif base_spread is not None:
                delta = f"{base_spread - sp:+.1f} 当日较此"
            mcols[i].metric(
                f"{label} {d} · 最优 {duration_h:.1f}h 价差",
                f"{sp:.1f} 元/MWh",
                delta,
                border=True,
            )
            mcols[i].caption(f"峰均价 {m['peak4h_avg']:.0f} · 谷均价 {m['valley4h_avg']:.0f} 元/MWh")

    st.divider()
    st.markdown('<div class="section-kicker">PERIOD COMPARISON</div>', unsafe_allow_html=True)
    st.subheader("区间充放电均价对比 (本期 vs 环比期 / 同比期)")
    rc1, rc2 = st.columns(2)
    r_start = rc1.selectbox("起始日期", dates_sorted, index=0, key="cmp_rs")
    r_end = rc2.selectbox("结束日期", dates_sorted, index=len(dates_sorted) - 1, key="cmp_re")

    if r_end <= r_start:
        st.warning("起止时间必须大于一天")
    else:
        cur_dates = [d for d in dates_sorted if r_start <= d <= r_end]
        hb_dates = shift_dates(cur_dates, months=1)
        tb_dates = shift_dates(cur_dates, years=1)
        _dset = set(dates_sorted)
        hb_avail = any(d in _dset for d in hb_dates)
        tb_avail = any(d in _dset for d in tb_dates)

        opt_c1, opt_c2 = st.columns(2)
        if hb_avail:
            show_hb = opt_c1.toggle(f"叠加环比期 ({hb_dates[0]} ~ {hb_dates[-1]})", value=True)
        else:
            show_hb = False
            opt_c1.caption("数据范围不含环比期 (上月同期)")
        if tb_avail:
            show_tb = opt_c2.toggle(f"叠加同比期 ({tb_dates[0]} ~ {tb_dates[-1]})", value=True)
        else:
            show_tb = False
            opt_c2.caption("数据范围不含同比期 (去年同期)")

        cur_df = build_range_df(df_long, cur_dates, dt_hours, duration_h)
        hb_df = build_range_df(df_long, hb_dates, dt_hours, duration_h) if show_hb else None
        tb_df = build_range_df(df_long, tb_dates, dt_hours, duration_h) if show_tb else None

        x_cur = cur_df["date"]
        fig = go.Figure()
        fig.add_trace(
            go.Scatter(
                x=x_cur,
                y=cur_df["peak_avg"],
                mode="lines+markers",
                name="本期放电均价",
                marker=dict(size=4),
                line=dict(color=COLOR_CRIMSON, width=2.4),
            )
        )
        fig.add_trace(
            go.Scatter(
                x=x_cur,
                y=cur_df["valley_avg"],
                mode="lines+markers",
                name="本期充电均价",
                marker=dict(size=4),
                line=dict(color=COLOR_EMERALD, width=2.4),
            )
        )
        if show_hb and hb_df is not None and hb_df["peak_avg"].notna().any():
            fig.add_trace(
                go.Scatter(
                    x=x_cur,
                    y=hb_df["peak_avg"],
                    mode="lines",
                    name="环比放电均价 (上月)",
                    line=dict(color=COLOR_CRIMSON, dash="dash", width=1.6),
                    opacity=0.6,
                    text=hb_df["date"],
                    hovertemplate="环比 %{text}: %{y:.1f}<extra></extra>",
                )
            )
            fig.add_trace(
                go.Scatter(
                    x=x_cur,
                    y=hb_df["valley_avg"],
                    mode="lines",
                    name="环比充电均价 (上月)",
                    line=dict(color=COLOR_EMERALD, dash="dash", width=1.6),
                    opacity=0.6,
                    text=hb_df["date"],
                    hovertemplate="环比 %{text}: %{y:.1f}<extra></extra>",
                )
            )
        if show_tb and tb_df is not None and tb_df["peak_avg"].notna().any():
            fig.add_trace(
                go.Scatter(
                    x=x_cur,
                    y=tb_df["peak_avg"],
                    mode="lines",
                    name="同比放电均价 (去年)",
                    line=dict(color=COLOR_CRIMSON, dash="dot", width=1.6),
                    opacity=0.6,
                    text=tb_df["date"],
                    hovertemplate="同比 %{text}: %{y:.1f}<extra></extra>",
                )
            )
            fig.add_trace(
                go.Scatter(
                    x=x_cur,
                    y=tb_df["valley_avg"],
                    mode="lines",
                    name="同比充电均价 (去年)",
                    line=dict(color=COLOR_EMERALD, dash="dot", width=1.6),
                    opacity=0.6,
                    text=tb_df["date"],
                    hovertemplate="同比 %{text}: %{y:.1f}<extra></extra>",
                )
            )
        _xcfg2 = dict(type="category")
        if len(cur_df) > 31:
            _xcfg2["rangeslider"] = dict(visible=True, thickness=0.08)
        fig.update_layout(
            height=470 if len(cur_df) > 31 else 420,
            yaxis_title="电价 (元/MWh)",
            xaxis_title="日期",
            xaxis=_xcfg2,
        )
        st.plotly_chart(style_fig(fig), use_container_width=True)

        def _agg(df):
            if df is None or df["spread"].notna().sum() == 0:
                return None
            return {
                "平均放电均价": df["peak_avg"].mean(),
                "平均充电均价": df["valley_avg"].mean(),
                "平均价差": df["spread"].mean(),
            }

        cur_a, hb_a, tb_a = _agg(cur_df), _agg(hb_df), _agg(tb_df)
        if cur_a is not None:
            m1c, m2c, m3c = st.columns(3)
            m1c.metric("本期平均放电均价", f"{cur_a['平均放电均价']:.1f} 元/MWh", border=True)
            m2c.metric("本期平均充电均价", f"{cur_a['平均充电均价']:.1f} 元/MWh", border=True)
            m3c.metric("本期平均价差", f"{cur_a['平均价差']:.1f} 元/MWh", border=True)
            tbl_rows = []
            for key in ["平均放电均价", "平均充电均价", "平均价差"]:
                row = {"指标": key, "本期 (元/MWh)": f"{cur_a[key]:.1f}"}
                for nm, agg in [("环比期(上月)", hb_a), ("同比期(去年)", tb_a)]:
                    if agg is None:
                        row[nm] = "—"
                        row[nm + "变化"] = "—"
                    else:
                        row[nm] = f"{agg[key]:.1f}"
                        diff = cur_a[key] - agg[key]
                        pct = diff / abs(agg[key]) * 100 if agg[key] else 0.0
                        row[nm + "变化"] = f"{diff:+.1f} ({pct:+.1f}%)"
                tbl_rows.append(row)
            st.dataframe(pd.DataFrame(tbl_rows), hide_index=True, use_container_width=True)

# ---------------------------------------------------------------- tab 3
with tab3:
    st.markdown('<div class="section-kicker">MILP PORTFOLIO BACKTEST</div>', unsafe_allow_html=True)
    st.subheader("充放电策略全周期收益测算")

    bt1, bt2, bt3 = st.columns([1.2, 1.2, 1], vertical_alignment="bottom")
    bt_start = bt1.selectbox("测算起始日期", dates_sorted, index=0, key="bt_rs")
    bt_end = bt2.selectbox("测算结束日期", dates_sorted, index=len(dates_sorted) - 1, key="bt_re")
    run_clicked = bt3.button(
        "运行 MILP 策略测算",
        type="primary",
        icon=":material/play_arrow:",
        disabled=(bt_end < bt_start),
        use_container_width=True,
    )
    if bt_end < bt_start:
        st.warning("结束日期需不早于起始日期")

    if run_clicked:
        res = _run_pipeline(
            file_bytes,
            sheet_name,
            price_type,
            capacity_mwh,
            power_mw,
            annual_cycles,
            min_spread,
            soc_init,
            cycles_per_day,
            second_min_spread,
            second_fallback,
            bt_start,
            bt_end,
            degradation_cost,
            round_trip_eff,
            cycle_cap,
        )
        st.session_state["pipeline_result"] = res
        st.rerun()

    res = st.session_state.get("pipeline_result")
    if res:
        daily = res["daily"]
        monthly = res["monthly"]
        windows_df = res["windows_df"]
        n_active = int(daily["used_full_cycle"].sum())
        total_profit = float(daily["net_profit"].sum())

        k1, k2, k3, k4, k5 = st.columns(5)
        k1.metric(
            "累计净收益",
            fmt_money(total_profit),
            delta=f"共 {len(daily)} 个交易日",
            delta_color="off",
            border=True,
        )
        k2.metric(
            "日均净收益",
            fmt_money(float(daily["net_profit"].mean())),
            delta=f"单日最高 {fmt_money(float(daily['net_profit'].max()))}",
            delta_color="off",
            border=True,
        )
        k3.metric(
            "策略启用天数",
            f"{n_active} / {len(daily)} 天",
            delta=f"启用率 {n_active / max(1, len(daily)) * 100:.1f}%",
            delta_color="off",
            border=True,
        )
        k4.metric(
            "利用率目标 (折算)",
            f"{res['target_min_days']} 天",
            delta=f"{n_active - res['target_min_days']:+d} 天",
            delta_color="normal",
            border=True,
        )
        k5.metric(
            "盈亏平衡价差",
            f"{res['breakeven_spread']:.0f} 元/MWh",
            delta=f"门槛 {min_spread:.0f} 元/MWh",
            delta_color="off",
            border=True,
        )

        gap_days = n_active - res["target_min_days"]
        if gap_days >= 0:
            st.badge(f"利用率达标 (+{gap_days} 天)", icon=":material/check:", color="green")
        else:
            st.badge(f"利用率缺口 {abs(gap_days)} 天", icon=":material/warning:", color="orange")

        if res.get("cycle_cap_days") is not None:
            n_capped = int(
                (daily["idle_reason"] == "超出年度循环预算上限, 让位给收益更高的交易日").sum()
            )
            st.caption(
                f":material/info: 已启用年度循环硬上限：最多 {res['cycle_cap_days']} 天。"
                + (
                    f"其中 {n_capped} 天虽自身盈利，但收益排名靠后已让位为待机。"
                    if n_capped
                    else "本次测算范围内未触发上限。"
                )
            )

        active_rows = daily[daily["used_full_cycle"]]
        if len(active_rows):
            a1, a2, a3 = st.columns(3)
            a1.metric(
                "启用日平均充电价 (电量加权)",
                f"{active_rows['ai_charge_avg_price'].mean():.1f} 元/MWh",
                border=True,
            )
            a2.metric(
                "启用日平均放电价 (电量加权)",
                f"{active_rows['ai_discharge_avg_price'].mean():.1f} 元/MWh",
                border=True,
            )
            a3.metric(
                "启用日平均套利价差",
                f"{active_rows['ai_spread'].mean():.1f} 元/MWh",
                border=True,
            )

        # 收益曲线与单日柱图
        ch1, ch2 = st.columns(2, gap="large")
        with ch1:
            fig_daily = go.Figure()
            bar_colors = [COLOR_COBALT if u else COLOR_MUTED for u in daily["used_full_cycle"]]
            fig_daily.add_trace(
                go.Bar(x=daily["date"], y=daily["net_profit"], marker_color=bar_colors, name="单日净收益")
            )
            fig_daily.update_layout(
                title=dict(text="每日净收益 (钴蓝=启用 · 灰=待机)", font=dict(size=14)),
                height=340,
                yaxis_title="净收益 (元)",
                xaxis=dict(type="category"),
            )
            st.plotly_chart(style_fig(fig_daily, hovermode="x"), use_container_width=True)

        with ch2:
            cum = daily[["date", "net_profit"]].copy()
            cum["累计净收益"] = cum["net_profit"].cumsum()
            fig_cum = go.Figure(
                go.Scatter(
                    x=cum["date"],
                    y=cum["累计净收益"],
                    mode="lines",
                    fill="tozeroy",
                    fillcolor=COLOR_COBALT_SOFT,
                    name="累计净收益",
                    line=dict(color=COLOR_COBALT, width=2.6),
                )
            )
            fig_cum.update_layout(
                title=dict(text="累计净收益曲线", font=dict(size=14)),
                height=340,
                yaxis_title="累计净收益 (元)",
                xaxis=dict(type="category"),
            )
            st.plotly_chart(style_fig(fig_cum), use_container_width=True)

        if len(active_rows):
            fig_sp = go.Figure()
            fig_sp.add_trace(
                go.Bar(
                    x=active_rows["date"],
                    y=active_rows["ai_spread"],
                    name="启用日套利价差",
                    marker_color=COLOR_SLATE,
                )
            )
            mean_sp = float(active_rows["ai_spread"].mean())
            fig_sp.add_hline(
                y=mean_sp,
                line_dash="dash",
                line_color=COLOR_AMBER,
                annotation_text=f"期均 {mean_sp:.0f} 元/MWh",
            )
            fig_sp.update_layout(
                title=dict(text="启用日实际执行套利价差", font=dict(size=14)),
                height=290,
                yaxis_title="套利价差 (元/MWh)",
                xaxis=dict(type="category"),
            )
            st.plotly_chart(style_fig(fig_sp, hovermode="x"), use_container_width=True)

        st.markdown("#### 月度汇总")
        _m = monthly.copy()
        _mcols = {
            "month": "月份",
            "days": "总天数",
            "active_days": "启用天数",
            "total_net_profit": "净收益合计 (元)",
            "avg_net_profit": "日均净收益 (元)",
            "avg_ai_charge_price": "平均充电价 (元/MWh)",
            "avg_ai_discharge_price": "平均放电价 (元/MWh)",
            "avg_ai_spread": "执行套利价差 (元/MWh)",
            "avg_spread_window": "峰谷窗价差 (元/MWh)",
            "avg_peak_duration_h": "峰段时长 (h)",
            "avg_valley_duration_h": "谷段时长 (h)",
            "total_cycles": "累计循环 (次)",
        }
        _m = _m.rename(columns=_mcols)
        for c in _m.columns:
            if c not in ("月份", "总天数", "启用天数"):
                _m[c] = _m[c].round(1)
        st.dataframe(
            _m,
            hide_index=True,
            use_container_width=True,
            column_config={
                "净收益合计 (元)": st.column_config.NumberColumn("净收益合计 (元)", format="accounting"),
                "日均净收益 (元)": st.column_config.NumberColumn("日均净收益 (元)", format="accounting"),
            },
        )

        st.divider()
        st.markdown("#### 单日调度明细钻取")
        active_dates = list(daily[daily["used_full_cycle"]]["date"])
        if active_dates:
            vd = st.selectbox("选择启用日查看充放时段与曲线", active_dates, index=0)
            vddf = day_slice(res["df_long"], vd)
            vwin = windows_df[windows_df["date"] == vd]
            figd = go.Figure()
            figd.add_trace(price_curve_trace(vddf, f"{vd} 节点电价", color=COLOR_COBALT, width=2.4))
            times = vddf["time"].tolist()
            for _, w in vwin.iterrows():
                is_chg = w["action"] == "充电"
                color = COLOR_EMERALD_FILL if is_chg else COLOR_CRIMSON_FILL
                line_c = "rgba(14, 138, 95, 0.35)" if is_chg else "rgba(201, 59, 59, 0.35)"
                font_c = COLOR_EMERALD if is_chg else COLOR_CRIMSON
                _x1 = times[min(int(w["end_idx"]) - 1, len(times) - 1)]
                figd.add_vrect(
                    x0=w["start_time"],
                    x1=_x1,
                    fillcolor=color,
                    line_width=1,
                    line_color=line_c,
                    layer="below",
                    annotation_text=w["action"],
                    annotation_position="top left",
                    annotation_font=dict(size=11, color=font_c),
                )
            figd.update_layout(
                height=390,
                yaxis_title="电价 (元/MWh)",
                xaxis_title="时点",
                xaxis=dict(type="category", nticks=13),
            )
            st.plotly_chart(style_fig(figd), use_container_width=True)
            st.dataframe(_format_windows_table(vwin), hide_index=True, use_container_width=True)
        else:
            st.info("本次测算区间内没有满足门槛的启用交易日。")

        st.divider()
        st.markdown("#### 导出测算报表")
        dl1, dl2, dl3 = st.columns(3)
        dl1.download_button(
            "下载逐日结果 CSV",
            daily.to_csv(index=False).encode("utf-8-sig"),
            file_name="daily_result.csv",
            icon=":material/download:",
            use_container_width=True,
        )
        dl2.download_button(
            "下载月度汇总 CSV",
            monthly.to_csv(index=False).encode("utf-8-sig"),
            file_name="monthly_result.csv",
            icon=":material/download:",
            use_container_width=True,
        )
        dl3.download_button(
            "下载充放电窗口 CSV",
            windows_df.to_csv(index=False).encode("utf-8-sig"),
            file_name="windows_result.csv",
            icon=":material/download:",
            use_container_width=True,
        )
    else:
        st.info("确认左侧电站与策略参数后，点击右上角「运行 MILP 策略测算」即可生成完整回测报表；参数调整后需重新测算。")
