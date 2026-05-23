#!/usr/bin/env python3
"""营业额预估工具

基于历史数据、天气、节假日等因素预估次日/下周营业额。
使用加权移动平均 + 因素调整法。
"""

from dataclasses import dataclass, field
from datetime import datetime, date, timedelta
from typing import Dict, List, Optional, Tuple


@dataclass
class DailyRecord:
    """单日经营记录"""
    date: str                # YYYY-MM-DD
    day_of_week: int         # 0=周一, 6=周日
    revenue: float           # 营业额
    is_holiday: bool = False
    is_rain: bool = False
    has_promotion: bool = False
    notes: str = ""


# 天气影响系数（经验值，可基于实际数据校准）
WEATHER_IMPACT = {
    "晴天": 1.0,
    "多云": 0.95,
    "阴天": 0.90,
    "小雨": 0.80,
    "中雨": 0.70,
    "大雨": 0.55,
    "暴雨": 0.40,
    "雪": 0.60,
}

# 节假日影响系数
HOLIDAY_IMPACT = {
    "工作日": 1.0,
    "周末": 1.15,
    "小长假": 1.25,
    "国庆/春节": 1.35,
    "节前工作日": 0.90,
    "节后工作日": 0.85,
}

# 星期系数（相对于周均值）
WEEKDAY_FACTOR = {
    0: 0.92,   # 周一
    1: 0.95,   # 周二
    2: 0.93,   # 周三（通常是低谷）
    3: 0.98,   # 周四
    4: 1.05,   # 周五
    5: 1.18,   # 周六
    6: 1.10,   # 周日
}


def predict_daily_revenue(
    history: List[DailyRecord],
    target_date: str,
    target_weather: str = "晴天",
    target_holiday_type: str = "工作日",
    target_promotion: bool = False,
    promotion_lift: float = 0.15,
) -> Tuple[float, float, float]:
    """预估单日营业额

    返回：(预估营业额, 下限, 上限)
    """

    # 1. 近7天加权移动平均（越近权重越高）
    sorted_history = sorted(history, key=lambda r: r.date, reverse=True)
    recent = sorted_history[:7]

    if not recent:
        return (0, 0, 0)

    weights = [0.30, 0.20, 0.15, 0.12, 0.10, 0.08, 0.05]
    total_weight = sum(weights[:len(recent)])

    weighted_avg = 0
    for i, record in enumerate(recent):
        w = weights[i] if i < len(weights) else 0.05
        weighted_avg += record.revenue * w / total_weight

    # 2. 同期历史均值（过去4周同一天）
    try:
        target_dt = datetime.strptime(target_date, "%Y-%m-%d")
        target_dow = target_dt.weekday()
    except ValueError:
        target_dt = date.today() + timedelta(days=1)
        target_dow = target_dt.weekday()

    same_dow_records = [
        r for r in sorted_history[-28:]
        if r.day_of_week == target_dow
    ]
    same_dow_avg = (
        sum(r.revenue for r in same_dow_records) / len(same_dow_records)
        if same_dow_records
        else weighted_avg
    )

    # 3. 基础预估值（加权平均 × 0.5 + 同期均值 × 0.5）
    base = weighted_avg * 0.5 + same_dow_avg * 0.5

    # 4. 因素调整
    weather_factor = WEATHER_IMPACT.get(target_weather, 1.0)
    holiday_factor = HOLIDAY_IMPACT.get(target_holiday_type, 1.0)
    weekday_factor = WEEKDAY_FACTOR.get(target_dow, 1.0)

    # 天气和节假日只取对"异常"的部分调整
    adjusted = base * weather_factor * holiday_factor

    # 推广增量
    if target_promotion:
        adjusted *= (1 + promotion_lift)

    # 5. 置信区间
    if len(recent) >= 7:
        revenues = [r.revenue for r in recent]
        mean_r = sum(revenues) / len(revenues)
        variance = sum((r - mean_r) ** 2 for r in revenues) / len(revenues)
        std_dev = variance ** 0.5
        cv = std_dev / mean_r if mean_r > 0 else 0.1  # 变异系数
    else:
        cv = 0.15

    lower = adjusted * (1 - cv * 1.5)
    upper = adjusted * (1 + cv * 1.5)

    return (round(adjusted, 0), round(lower, 0), round(upper, 0))


def predict_week_revenue(
    history: List[DailyRecord],
    start_date: str,
    weather_forecast: Optional[Dict[str, str]] = None,
    holiday_notes: Optional[Dict[str, str]] = None,
) -> List[Dict]:
    """预估一周营业额"""
    start_dt = datetime.strptime(start_date, "%Y-%m-%d")
    results = []

    for i in range(7):
        day_dt = start_dt + timedelta(days=i)
        day_str = day_dt.strftime("%Y-%m-%d")
        day_name = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"][day_dt.weekday()]

        weather = (weather_forecast or {}).get(day_str, "晴天")
        holiday = (holiday_notes or {}).get(day_str, "周末" if day_dt.weekday() >= 5 else "工作日")

        predicted, low, high = predict_daily_revenue(
            history, day_str, weather, holiday
        )

        results.append({
            "date": day_str,
            "day": day_name,
            "weather": weather,
            "predicted": predicted,
            "lower": low,
            "upper": high,
        })

    return results


def format_forecast(
    daily: Tuple[float, float, float],
    label: str = "明日预估",
) -> str:
    """格式化单日预估"""
    predicted, low, high = daily
    return (
        f"  {label}：¥{predicted:,.0f}"
        f"（区间 ¥{low:,.0f} ~ ¥{high:,.0f}）"
    )


def format_week_forecast(week: List[Dict]) -> str:
    """格式化一周预估"""
    lines = ["", "  一周营业额预估", "  " + "-" * 60]
    total = 0
    for day in week:
        total += day["predicted"]
        lines.append(
            f"  {day['date']} {day['day']}  {day['weather']:<6s}"
            f"  ¥{day['predicted']:>8,.0f}"
            f"  (¥{day['lower']:,.0f} ~ ¥{day['upper']:,.0f})"
        )
    lines.append("  " + "-" * 60)
    lines.append(f"  本周预估合计：¥{total:,.0f}")
    return "\n".join(lines)


# ============================================================
# 使用示例
# ============================================================
if __name__ == "__main__":
    # 模拟14天历史数据
    today = date.today()
    history = [
        DailyRecord((today - timedelta(days=i)).strftime("%Y-%m-%d"),
                     (today - timedelta(days=i)).weekday(),
                     revenue)
        for i, revenue in enumerate([
            7200, 6800, 6500, 7300, 7800, 9200, 8500,  # 上周
            7500, 7100, 6800, 7600, 8100, 9500, 8800,  # 本周
        ])
    ]

    next_day = (today + timedelta(days=1)).strftime("%Y-%m-%d")
    daily = predict_daily_revenue(history, next_day, "晴天", "周末")
    print(format_forecast(daily, f"{next_day} 预估"))

    # 一周预估
    week_start = next_day
    weather_fc = {next_day: "晴天"}
    week = predict_week_revenue(history, week_start, weather_fc)
    print(format_week_forecast(week))
