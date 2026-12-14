# -*- coding: utf-8 -*-
"""
储能电价套利核心公共模块 (配置 / 数据加载 / 严格 MILP 单日求解器 / 风控 / 公共 CLI 参数)
========================================================================================
由 station_analysis.py、battery_arbitrage.py 与 price_trading_app.py 共同依赖，
确保单向依赖结构，消除模块间循环导入。
"""

from __future__ import annotations

import argparse
import datetime
import os
import re
from dataclasses import dataclass

import matplotlib
matplotlib.use("Agg")
import matplotlib.font_manager as fm
import matplotlib.pyplot as plt
from matplotlib.patches import Patch
import pandas as pd
import pulp

# 中文字体：跨平台自动探测常见路径 (Windows / macOS / Linux)，未找到则给出提示
_CJK_FONT_CANDIDATES = [
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",  # Linux Noto Sans CJK
    "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",            # Linux WenQuanYi
    "C:/Windows/Fonts/msyh.ttc",                               # Windows 微软雅黑
    "C:/Windows/Fonts/msyh.ttf",
    "C:/Windows/Fonts/simhei.ttf",                             # Windows 黑体
    "C:/Windows/Fonts/simsun.ttc",                             # Windows 宋体
    "/System/Library/Fonts/PingFang.ttc",                      # macOS 苹方
]
_CJK_PROP = None
for _path in _CJK_FONT_CANDIDATES:
    if os.path.exists(_path):
        try:
            fm.fontManager.addfont(_path)
            _CJK_PROP = fm.FontProperties(fname=_path)
            plt.rcParams["font.family"] = _CJK_PROP.get_name()
            plt.rcParams["axes.unicode_minus"] = False
            break
        except Exception:
            continue
if _CJK_PROP is None:
    print(
        "[警告] 未找到中文字体，图表中的中文可能显示为方块。"
        "可将本地中文字体路径加入 _CJK_FONT_CANDIDATES 列表。"
    )


# ------------------------- 默认参数 -------------------------

DEFAULT_DEGRADATION_COST_PER_MWH = 60.0  # 电池损耗成本经验默认值 (元/MWh 放电)
DEFAULT_ROUND_TRIP_EFF = 0.87            # 往返效率默认值；单向效率 = sqrt(往返效率)
DEFAULT_MIN_SPREAD_4H = 150.0            # 单日启用峰谷价差门槛默认值 (元/MWh)
DEFAULT_SECOND_CYCLE_MIN_SPREAD = 200.0  # 第二循环价差门槛默认值 (元/MWh)
DEFAULT_SECOND_CYCLE_FALLBACK = "skip"   # 第二循环回退模式: "skip" 或 "charge_only"


# ------------------------- 配置对象 -------------------------

@dataclass
class BatteryConfig:
    capacity_mwh: float = 100.0       # 电池容量 (MWh)
    max_power_mw: float = 50.0        # 最大充/放功率 (MW)
    soc_init: float = 0.5             # 初始 SOC (0~1)
    soc_min: float = 0.10             # SOC 下限
    soc_max: float = 0.95             # SOC 上限
    charge_eff: float = 0.9327        # 单向充电效率
    discharge_eff: float = 0.9327     # 单向放电效率；charge_eff * discharge_eff ≈ 0.87 (sqrt(0.87) ≈ 0.9327)
    degradation_cost_per_mwh: float = DEFAULT_DEGRADATION_COST_PER_MWH  # 每 MWh 放电的电池损耗成本 (元/MWh)
    max_cycles_per_day: float = 2.0   # 每日最大循环次数


@dataclass
class RiskConfig:
    max_daily_loss_yuan: float = 500_000.0  # 单日最大允许亏损 (元)，超过则告警
    hard_soc_min: float = 0.05              # 绝对不可触碰的 SOC 下限 (安全冗余)
    hard_soc_max: float = 0.98              # 绝对不可触碰的 SOC 上限


# ------------------------- 数据加载 -------------------------

def load_price_data(csv_path: str | None) -> pd.DataFrame:
    """
    读取单日价格数据。CSV 需包含列：time, price（或 time, buy_price, sell_price）。
    - 只有 price 列时，买卖同价（国内电力现货市场按节点电价结算）。
    - 不传 csv_path 时使用内置 24 小时典型日前电价示例数据（元/MWh）。
    """
    if csv_path:
        df = pd.read_csv(csv_path)
        if "price" in df.columns and "buy_price" not in df.columns:
            df["buy_price"] = df["price"]
            df["sell_price"] = df["price"]
        if not {"buy_price", "sell_price"}.issubset(df.columns):
            raise ValueError("CSV 需包含 price 列，或同时包含 buy_price 与 sell_price 列")
    else:
        demo = {
            "time": [
                "00:00", "01:00", "02:00", "03:00", "04:00", "05:00", "06:00",
                "07:00", "08:00", "09:00", "10:00", "11:00", "12:00", "13:00",
                "14:00", "15:00", "16:00", "17:00", "18:00", "19:00", "20:00",
                "21:00", "22:00", "23:00",
            ],
            "price": [
                250, 230, 220, 180, 180, 180, 250, 350, 480, 550, 480, 420,
                250, 220, 250, 380, 500, 900, 1080, 1150, 850, 650, 450, 300,
            ],
        }
        df = pd.DataFrame(demo)
        df["buy_price"] = df["price"]
        df["sell_price"] = df["price"]

    return df.reset_index(drop=True)


def _is_time_col(c) -> bool:
    """判断列名是否为时间列（datetime.time 或 "HH:MM" / "HH:MM:SS" 字符串）。"""
    if isinstance(c, datetime.time):
        return True
    if isinstance(c, str):
        return bool(re.fullmatch(r"\d{1,2}:\d{2}(:\d{2})?", c.strip()))
    return False


def load_price_wide_sheet(xlsx_path, sheet_name=0) -> pd.DataFrame:
    """
    定位并返回包含时间列的工作表原始宽表 DataFrame（不做时间列归一化）。

    若指定的 sheet 不含时间列，则自动遍历所有工作表并取首个匹配的宽表，
    供命令行和网页版复用，保证价格类型与日期探测和正式加载读取同一工作表。
    """
    xl = pd.ExcelFile(xlsx_path)
    if sheet_name is None:
        sheet_candidates = xl.sheet_names
    elif isinstance(sheet_name, int) and 0 <= sheet_name < len(xl.sheet_names):
        first = xl.sheet_names[sheet_name]
        sheet_candidates = [first] + [s for s in xl.sheet_names if s != first]
    else:
        sheet_candidates = [sheet_name] if sheet_name in xl.sheet_names else xl.sheet_names

    raw = None
    for s in sheet_candidates:
        _df = xl.parse(s, header=0)
        if any(_is_time_col(c) for c in _df.columns):
            raw = _df
            break
    if raw is None:
        raise ValueError(
            "未在任一工作表中识别到时间列 (HH:MM 或 HH:MM:SS 格式，如 00:00 / 00:15 / 00:00:00)。\n"
            "请确认 Excel 为宽表：每行一天，列为 [类型] [日期] 00:00 00:15 ... 23:45。"
        )
    return raw


def load_price_data_xlsx_wide(
    xlsx_path, price_type: str | None = None, sheet_name=0
) -> tuple[pd.DataFrame, float]:
    """
    读取宽表格式的电价 Excel：每行一天，列为 [类型/]日期/时间列...
    兼容字符串 "HH:MM"（或 "HH:MM:SS"）与 Excel datetime.time 两种时间列格式，
    自动忽略多余派生分析列。

    price_type: 若表中存在多种价格类型（如"日前价格"/"实时价格"），用于筛选目标类型；
                不传则默认取表中首个类型。
    sheet_name: 数据所在工作表名称或索引（默认 0，不含时间列时自动探测）。
    """
    raw = load_price_wide_sheet(xlsx_path, sheet_name=sheet_name)
    time_cols_raw = [c for c in raw.columns if _is_time_col(c)]

    def _to_hhmm(c):
        if isinstance(c, datetime.time):
            return c.strftime("%H:%M")
        s = str(c).strip()
        try:
            fmt = "%H:%M:%S" if s.count(":") == 2 else "%H:%M"
            return pd.to_datetime(s, format=fmt).strftime("%H:%M")
        except Exception:
            return s[:5]

    rename_map = {c: _to_hhmm(c) for c in time_cols_raw}
    time_cols = [rename_map[c] for c in time_cols_raw]

    label_cols = [c for c in raw.columns if c not in time_cols_raw]
    date_col = next(
        (c for c in label_cols if ("日期" in str(c) or "date" in str(c).lower())),
        None,
    )
    if date_col is None and label_cols:
        date_col = label_cols[0]
    type_col = next((c for c in label_cols if "类型" in str(c)), None)

    raw = raw.rename(columns=rename_map)

    if type_col is not None and price_type:
        mask = raw[type_col].astype(str).str.contains(str(price_type), na=False)
        if mask.any():
            raw = raw[mask]
    elif type_col is not None:
        first_type = raw[type_col].iloc[0]
        raw = raw[raw[type_col] == first_type]

    if len(raw) == 0:
        raise ValueError(
            f"筛选价格类型 '{price_type}' 后没有任何数据行，请检查 price_type 是否与表中 '类型' 列匹配。"
        )

    if date_col is None:
        raw = raw.reset_index()
        date_col = "index"

    long_rows = []
    for _, row in raw.iterrows():
        date_val = row[date_col]
        for t in time_cols:
            long_rows.append({"date": str(date_val)[:10], "time": t, "price": row[t]})
    df_long = pd.DataFrame(long_rows)
    df_long["price"] = pd.to_numeric(df_long["price"], errors="coerce")
    df_long["buy_price"] = df_long["price"]
    df_long["sell_price"] = df_long["price"]

    if len(time_cols) >= 2:
        t0 = pd.to_datetime(time_cols[0])
        t1 = pd.to_datetime(time_cols[1])
        dt_hours = (t1 - t0).total_seconds() / 3600
        if dt_hours <= 0:
            dt_hours = 0.25
    else:
        dt_hours = 0.25

    return df_long, dt_hours


# ------------------------- 严格 MILP 求解器 -------------------------

def solve_schedule_fixed_duration(
    df: pd.DataFrame,
    bat: BatteryConfig,
    risk: RiskConfig,
    dt_hours: float,
    duration_h: float | None = None,
    min_block_slots: int = 4,
    cycles_per_day: int = 1,
    n_charge_blocks: int | None = None,
    n_discharge_blocks: int | None = None,
) -> tuple[pd.DataFrame, dict]:
    """
    严格版单日 MILP 调度：当天充电总时长与放电总时长严格等于目标时长，
    并强制按 充1 -> 放1 [-> 充2 -> 放2] 严格交替连续块执行。

    n_charge_blocks / n_discharge_blocks 可单独指定块数（用于第二循环仅充电等非对称场景）。
    """
    n = len(df)
    cap = bat.capacity_mwh
    if duration_h is None:
        duration_h = cap / bat.max_power_mw
    w = round(duration_h / dt_hours)
    if n_charge_blocks is None:
        n_charge_blocks = cycles_per_day
    if n_discharge_blocks is None:
        n_discharge_blocks = cycles_per_day
    strict_alternation = True

    req_c_slots = n_charge_blocks * w
    req_d_slots = n_discharge_blocks * w
    if req_c_slots < 1 or req_c_slots + req_d_slots > n:
        raise ValueError(f"充放电总时段数({req_c_slots}+{req_d_slots})超出当天可用时段数({n})")

    prob = pulp.LpProblem("battery_arbitrage_fixed", pulp.LpMaximize)

    charge = pulp.LpVariable.dicts("charge", range(n), lowBound=0)
    discharge = pulp.LpVariable.dicts("discharge", range(n), lowBound=0)
    is_c = pulp.LpVariable.dicts("is_c", range(n), cat="Binary")
    is_d = pulp.LpVariable.dicts("is_d", range(n), cat="Binary")
    soc = pulp.LpVariable.dicts("soc", range(n), lowBound=0)

    max_e = bat.max_power_mw * dt_hours

    revenue = pulp.lpSum(discharge[t] * bat.discharge_eff * df.loc[t, "sell_price"] for t in range(n))
    cost = pulp.lpSum(charge[t] * df.loc[t, "buy_price"] for t in range(n))
    degradation = pulp.lpSum(discharge[t] * bat.degradation_cost_per_mwh for t in range(n))
    prob += revenue - cost - degradation

    for t in range(n):
        prob += is_c[t] + is_d[t] <= 1
        prob += charge[t] <= max_e * is_c[t]
        prob += discharge[t] <= max_e * is_d[t]
        prob += charge[t] >= 0.3 * max_e * is_c[t]
        prob += discharge[t] >= 0.3 * max_e * is_d[t]

        prev_soc = bat.soc_init * cap if t == 0 else soc[t - 1]
        prob += soc[t] == prev_soc + charge[t] * bat.charge_eff - discharge[t]
        prob += soc[t] >= max(bat.soc_min, risk.hard_soc_min) * cap
        prob += soc[t] <= min(bat.soc_max, risk.hard_soc_max) * cap

    prob += pulp.lpSum(is_c[t] for t in range(n)) == req_c_slots
    prob += pulp.lpSum(is_d[t] for t in range(n)) == req_d_slots

    if strict_alternation:
        sc = pulp.LpVariable.dicts("sc", range(n), cat="Binary")
        sd = pulp.LpVariable.dicts("sd", range(n), cat="Binary")
        prob += sc[0] == is_c[0]
        prob += sd[0] == is_d[0]
        for t in range(1, n):
            prob += sc[t] >= is_c[t] - is_c[t - 1]
            prob += sc[t] <= is_c[t]
            prob += sc[t] <= 1 - is_c[t - 1]
            prob += sd[t] >= is_d[t] - is_d[t - 1]
            prob += sd[t] <= is_d[t]
            prob += sd[t] <= 1 - is_d[t - 1]
        prob += pulp.lpSum(sc[t] for t in range(n)) == n_charge_blocks
        prob += pulp.lpSum(sd[t] for t in range(n)) == n_discharge_blocks

        cum_c = pulp.LpVariable.dicts("cum_c", range(n), lowBound=0)
        cum_d = pulp.LpVariable.dicts("cum_d", range(n), lowBound=0)
        prob += cum_c[0] == sc[0]
        prob += cum_d[0] == sd[0]
        for t in range(1, n):
            prob += cum_c[t] == cum_c[t - 1] + sc[t]
            prob += cum_d[t] == cum_d[t - 1] + sd[t]
        for t in range(n):
            prob += cum_d[t] <= cum_c[t]
            prob += cum_c[t] <= cum_d[t] + 1
        eff_min_block = w
    else:
        eff_min_block = min_block_slots

    for state_var in (is_c, is_d):
        first_end = min(eff_min_block - 1, n - 1)
        prob += (
            pulp.lpSum(state_var[k] for k in range(0, first_end + 1))
            >= (first_end + 1) * state_var[0]
        )
        for t in range(1, n):
            start_event = state_var[t] - state_var[t - 1]
            window_end = min(t + eff_min_block - 1, n - 1)
            prob += (
                pulp.lpSum(state_var[k] for k in range(t, window_end + 1))
                >= (window_end - t + 1) * start_event
            )

    solver = pulp.PULP_CBC_CMD(msg=0)
    status = prob.solve(solver)

    df_out = df.copy()
    df_out["charge_mwh"] = [charge[t].value() for t in range(n)]
    df_out["discharge_mwh"] = [discharge[t].value() for t in range(n)]
    df_out["soc_mwh"] = [soc[t].value() for t in range(n)]
    df_out["soc_pct"] = df_out["soc_mwh"] / cap * 100

    def _action(row):
        if row["charge_mwh"] > 1e-3:
            return f"充电 {row['charge_mwh']:.1f} MWh"
        if row["discharge_mwh"] > 1e-3:
            return f"放电 {row['discharge_mwh']:.1f} MWh"
        return "待机"

    df_out["action"] = df_out.apply(_action, axis=1)

    summary = {
        "status": pulp.LpStatus[status],
        "total_revenue": sum(df_out["discharge_mwh"] * bat.discharge_eff * df_out["sell_price"]),
        "total_cost": sum(df_out["charge_mwh"] * df_out["buy_price"]),
        "total_degradation": sum(df_out["discharge_mwh"] * bat.degradation_cost_per_mwh),
        "total_charge_mwh": df_out["charge_mwh"].sum(),
        "total_discharge_mwh": df_out["discharge_mwh"].sum(),
        "cycles_used": df_out["discharge_mwh"].sum() / cap,
        "end_soc_pct": float(df_out["soc_pct"].iloc[-1]),
    }
    summary["net_profit"] = summary["total_revenue"] - summary["total_cost"] - summary["total_degradation"]
    return df_out, summary


# ------------------------- 风险控制与单日绘图 -------------------------

def run_risk_checks(summary: dict, risk: RiskConfig) -> list[str]:
    warnings = []
    if summary["status"] != "Optimal":
        warnings.append(f"[严重] 求解器状态异常: {summary['status']}，结果不可信")
    if summary["net_profit"] < -risk.max_daily_loss_yuan:
        warnings.append(
            f"[风控] 预期亏损 {abs(summary['net_profit']):,.0f} 元，"
            f"超过单日最大允许亏损 {risk.max_daily_loss_yuan:,.0f} 元 -> 建议停止自动交易，转人工复核"
        )
    if summary["cycles_used"] > 2.05:
        warnings.append(f"[风控] 循环次数 {summary['cycles_used']:.2f} 超出预期，请检查约束")
    return warnings


def plot_schedule(df_out: pd.DataFrame, out_png: str, title: str = "储能站MILP优化充放电计划"):
    fig, ax1 = plt.subplots(figsize=(12, 5))
    colors = df_out["action"].apply(
        lambda a: "#2ca02c" if "充电" in a else ("#d62728" if "放电" in a else "#d9d9d9")
    )
    ax1.bar(df_out["time"], df_out["buy_price"], color=colors, zorder=2)
    ax1.set_ylabel("电价 (元/MWh)", fontproperties=_CJK_PROP)
    ax1.set_xlabel("时段", fontproperties=_CJK_PROP)
    ax1.set_xticks(range(len(df_out)))
    ax1.set_xticklabels(df_out["time"], rotation=45, fontproperties=_CJK_PROP)

    ax2 = ax1.twinx()
    ax2.plot(df_out["time"], df_out["soc_pct"], color="#1f77b4", marker="o", linewidth=2)
    ax2.set_ylabel("SOC (%)", fontproperties=_CJK_PROP)
    ax2.set_ylim(0, 100)

    legend_elems = [
        Patch(facecolor="#2ca02c", label="充电时段"),
        Patch(facecolor="#d62728", label="放电时段"),
        Patch(facecolor="#d9d9d9", label="待机时段"),
    ]
    ax1.legend(handles=legend_elems, loc="upper left", prop=_CJK_PROP)
    ax2.legend(["SOC (%)"], loc="upper right", prop=_CJK_PROP)
    plt.title(title, fontproperties=_CJK_PROP, fontsize=14)
    plt.tight_layout()
    plt.savefig(out_png, dpi=150)
    plt.close(fig)


# ------------------------- 统一 CLI 参数辅助 -------------------------

def parse_sheet_arg(value: str | int) -> str | int:
    """将命令行 --sheet 参数转为整数索引（若为纯数字）或工作表名称。"""
    if isinstance(value, int):
        return value
    s = str(value).strip()
    return int(s) if s.isdigit() else s


def add_common_cli_args(
    parser: argparse.ArgumentParser,
    *,
    default_capacity: float,
    default_power: float,
    default_annual_cycles: float = 330.0,
    default_degradation_cost: float = DEFAULT_DEGRADATION_COST_PER_MWH,
    default_round_trip_eff: float = DEFAULT_ROUND_TRIP_EFF,
    default_min_spread: float = DEFAULT_MIN_SPREAD_4H,
    default_second_cycle_min_spread: float = DEFAULT_SECOND_CYCLE_MIN_SPREAD,
    default_second_cycle_fallback: str = DEFAULT_SECOND_CYCLE_FALLBACK,
    default_cycle_cap: float | None = None,
) -> argparse.ArgumentParser:
    """为 station_analysis.py 与 battery_arbitrage.py 注册一致的电站与策略 CLI 参数。"""
    parser.add_argument("--sheet", type=str, default="0", help="Excel 工作表名称或索引 (默认 0，不含时间列时自动探测)")
    parser.add_argument("--price_type", type=str, default=None, help="多价格类型表中的筛选关键字，如 '日前价格'")
    parser.add_argument("--capacity", type=float, default=default_capacity, help=f"电池容量 MWh (默认 {default_capacity:g})")
    parser.add_argument("--power", type=float, default=default_power, help=f"最大充放电功率 MW (默认 {default_power:g})")
    parser.add_argument("--soc_init", type=float, default=0.5, help="初始 SOC (0~1，默认 0.5)")
    parser.add_argument("--annual_cycles", type=float, default=default_annual_cycles, help=f"年度最低利用率目标 (次/年，默认 {default_annual_cycles:g})")
    parser.add_argument("--cycles_per_day", type=int, default=None, help="每日充放次数 (默认按时长自动判定：<=2.5h 为 2 次，否则 1 次)")
    parser.add_argument("--min_spread", type=float, default=default_min_spread, help=f"单日启用门槛：最优 N 小时峰谷价差下限 (元/MWh，默认 {default_min_spread:g})")
    parser.add_argument("--second_cycle_min_spread", type=float, default=default_second_cycle_min_spread, help=f"第二循环最低价差门槛 (元/MWh，默认 {default_second_cycle_min_spread:g})")
    parser.add_argument("--second_cycle_fallback", choices=["skip", "charge_only"], default=default_second_cycle_fallback, help=f"第二循环价差不足时的回退模式 (默认 {default_second_cycle_fallback})")
    parser.add_argument("--degradation_cost", type=float, default=default_degradation_cost, help=f"电池损耗成本 (元/MWh 放电，默认 {default_degradation_cost:g})")
    parser.add_argument("--round_trip_eff", type=float, default=default_round_trip_eff, help=f"往返效率 (0~1，默认 {default_round_trip_eff:g})")
    parser.add_argument("--cycle_cap", type=float, default=default_cycle_cap, help="年度循环次数硬上限 (次/年，默认不限制)")
    parser.add_argument("--date_start", type=str, default=None, help="回测起始日期 (YYYY-MM-DD)")
    parser.add_argument("--date_end", type=str, default=None, help="回测结束日期 (YYYY-MM-DD)")
    return parser
