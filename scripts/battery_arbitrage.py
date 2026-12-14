# -*- coding: utf-8 -*-
"""
储能电站自动购售电优化程序 (MILP)
==================================
核心逻辑：给定节点电价序列（日前/实时电价），在满足电池物理约束与风控条件下，
求解使“卖电收入 - 购电成本 - 电池损耗成本”最大化的充放电计划。

用法：
  # 单日示例（不传 --csv 时使用内置 24 小时示例数据）
  python scripts/battery_arbitrage.py --capacity 100 --power 50

  # 单日自定义 CSV
  python scripts/battery_arbitrage.py --csv your_price.csv --dt_hours 0.25 --capacity 800 --power 200

  # 多日宽表 Excel 逐日回测（与 station_analysis.py / 网页版共用同一严格求解器）
  python scripts/battery_arbitrage.py --xlsx data/sample_prices.xlsx --capacity 800 --power 200 \
      --degradation_cost 60 --round_trip_eff 0.87
"""

from __future__ import annotations

import argparse
import os

from arbitrage_core import (
    BatteryConfig,
    RiskConfig,
    _CJK_PROP,
    add_common_cli_args,
    load_price_data,
    load_price_data_xlsx_wide,
    load_price_wide_sheet,
    parse_sheet_arg,
    plot_schedule,
    run_risk_checks,
    solve_schedule_fixed_duration,
)
from station_analysis import run_pipeline

__all__ = [
    "BatteryConfig",
    "RiskConfig",
    "_CJK_PROP",
    "load_price_data",
    "load_price_wide_sheet",
    "load_price_data_xlsx_wide",
    "run_risk_checks",
    "plot_schedule",
    "solve_schedule_fixed_duration",
    "build_parser",
    "main",
]


def build_parser() -> argparse.ArgumentParser:
    script_dir = os.path.dirname(os.path.abspath(__file__))
    out_dir = os.path.join(script_dir, "..", "output")

    parser = argparse.ArgumentParser(
        description="储能电站自动购售电 MILP 优化（支持单日 CSV/内置示例 与 多日宽表 Excel 回测）"
    )
    parser.add_argument(
        "--csv",
        type=str,
        default=None,
        help="单日价格数据 CSV 路径 (time, price 或 time, buy_price, sell_price)",
    )
    parser.add_argument(
        "--xlsx",
        type=str,
        default=None,
        help="多日宽表电价 Excel 路径 (逐日回测模式，与 station_analysis.py 共用严格求解器)",
    )
    parser.add_argument(
        "--dt_hours",
        type=float,
        default=1.0,
        help="[仅单日模式] 每个时段的小时数 (1.0=按小时，0.25=按15分钟，默认 1.0)",
    )
    parser.add_argument(
        "--out",
        type=str,
        default=os.path.join(out_dir, "schedule_result.csv"),
        help="输出结果 CSV 路径",
    )
    parser.add_argument(
        "--chart",
        type=str,
        default=os.path.join(out_dir, "schedule_chart.png"),
        help="[仅单日模式] 输出图表 PNG 路径",
    )
    add_common_cli_args(parser, default_capacity=100.0, default_power=50.0)
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    out_parent = os.path.dirname(os.path.abspath(args.out))
    if out_parent:
        os.makedirs(out_parent, exist_ok=True)

    half_eff = args.round_trip_eff ** 0.5
    bat = BatteryConfig(
        capacity_mwh=args.capacity,
        max_power_mw=args.power,
        soc_init=args.soc_init,
        degradation_cost_per_mwh=args.degradation_cost,
        charge_eff=half_eff,
        discharge_eff=half_eff,
    )
    risk = RiskConfig()

    if args.xlsx:
        if not os.path.exists(args.xlsx):
            print(f"[错误] 未找到电价文件: {args.xlsx}")
            return 1
        result = run_pipeline(
            args.xlsx,
            sheet_name=parse_sheet_arg(args.sheet),
            price_type=args.price_type,
            capacity_mwh=args.capacity,
            power_mw=args.power,
            annual_cycles=args.annual_cycles,
            soc_init=args.soc_init,
            cycles_per_day=args.cycles_per_day,
            date_start=args.date_start,
            date_end=args.date_end,
            degradation_cost_per_mwh=args.degradation_cost,
            round_trip_eff=args.round_trip_eff,
            annual_cycle_cap=args.cycle_cap,
            min_spread_4h=args.min_spread,
            second_cycle_min_spread=args.second_cycle_min_spread,
            second_cycle_fallback=args.second_cycle_fallback,
        )
        daily = result["daily"]
        n_days = len(daily)
        total_profit = daily["net_profit"].sum()
        avg_profit = daily["net_profit"].mean()
        n_loss_days = int((daily["net_profit"] < 0).sum())
        n_active = int(daily["used_full_cycle"].sum())

        print("=" * 60)
        print(f"回测天数  : {n_days} 天  (时段颗粒度 {result['dt_hours'] * 60:.0f} 分钟)")
        print(f"启用天数  : {n_active} 天")
        print(f"累计净收益: {total_profit:,.0f} 元")
        print(f"日均净收益: {avg_profit:,.0f} 元")
        print(f"亏损天数  : {n_loss_days} / {n_days}")
        print("=" * 60)
        out_daily = (
            args.out.replace(".csv", "_daily_summary.csv")
            if args.out.endswith(".csv")
            else args.out + "_daily_summary.csv"
        )
        daily.to_csv(out_daily, index=False, encoding="utf-8-sig")
        print(f"\n每日汇总已保存: {out_daily}")
        return 0

    df = load_price_data(args.csv)
    dt_hours = args.dt_hours
    duration_h = bat.capacity_mwh / bat.max_power_mw
    cycles_per_day = args.cycles_per_day if args.cycles_per_day is not None else (2 if duration_h <= 2.5 else 1)
    df_out, summary = solve_schedule_fixed_duration(
        df,
        bat,
        risk,
        dt_hours=dt_hours,
        duration_h=duration_h,
        cycles_per_day=cycles_per_day,
    )
    warnings = run_risk_checks(summary, risk)

    print("=" * 60)
    print(f"求解状态: {summary['status']}")
    print(f"卖电收入: {summary['total_revenue']:,.0f} 元")
    print(f"购电成本: {summary['total_cost']:,.0f} 元")
    print(f"电池损耗: {summary['total_degradation']:,.0f} 元")
    print(f"净收益  : {summary['net_profit']:,.0f} 元")
    print(f"循环次数: {summary['cycles_used']:.2f}")
    print("=" * 60)
    if warnings:
        print("风控告警:")
        for w in warnings:
            print(" -", w)
    print()
    print(df_out[["time", "buy_price", "action", "soc_pct"]].to_string(index=False))

    df_out.to_csv(args.out, index=False, encoding="utf-8-sig")
    try:
        chart_parent = os.path.dirname(os.path.abspath(args.chart))
        if chart_parent:
            os.makedirs(chart_parent, exist_ok=True)
        plot_schedule(df_out, args.chart)
        print(f"\n图表已保存    : {args.chart}")
    except Exception as e:
        print(f"[提示] 图表生成跳过: {e}")
    print(f"完整结果已保存: {args.out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
