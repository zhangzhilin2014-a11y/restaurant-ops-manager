#!/usr/bin/env python3
"""门店利润计算器

支持堂食+多外卖平台的利润拆解，盈亏平衡计算，成本结构分析。
"""

from dataclasses import dataclass, field
from typing import Dict, List, Optional


@dataclass
class ChannelRevenue:
    """单个渠道的收入数据"""
    name: str                    # 渠道名称：堂食/美团外卖/饿了么/京东外卖/抖音团购
    revenue: float               # 渠道营业额
    orders: int                  # 订单数
    food_cost_ratio: float = 0.30  # 食材成本率（不同渠道可能不同）
    platform_fee_rate: float = 0.0  # 平台扣点率
    promotion_cost: float = 0.0  # 推广费用
    packaging_cost_per_order: float = 2.0  # 单均包材成本


@dataclass
class FixedCost:
    """固定成本"""
    rent_daily: float            # 日租金
    labor_daily: float           # 日人工
    utilities_daily: float       # 日水电
    depreciation_daily: float = 0.0  # 日折旧
    other_daily: float = 0.0     # 其他固定支出


@dataclass
class ProfitResult:
    """利润计算结果"""
    total_revenue: float
    total_orders: int
    avg_order_value: float
    total_food_cost: float
    total_packaging: float
    total_platform_fee: float
    total_promotion: float
    total_fixed_cost: float
    total_waste: float
    gross_profit: float
    gross_margin: float
    net_profit: float
    net_margin: float
    channel_details: List[Dict]
    breakeven_revenue: float
    safety_margin: float


def calculate_profit(
    channels: List[ChannelRevenue],
    fixed_cost: FixedCost,
    waste_cost: float = 0.0,
) -> ProfitResult:
    """计算门店利润"""
    total_revenue = sum(ch.revenue for ch in channels)
    total_orders = sum(ch.orders for ch in channels)
    avg_order_value = total_revenue / total_orders if total_orders > 0 else 0

    channel_details = []
    total_food_cost = 0
    total_packaging = 0
    total_platform_fee = 0
    total_promotion = 0

    for ch in channels:
        food_cost = ch.revenue * ch.food_cost_ratio
        packaging = ch.orders * ch.packaging_cost_per_order
        platform_fee = ch.revenue * ch.platform_fee_rate
        channel_gp = ch.revenue - food_cost - packaging - platform_fee - ch.promotion_cost
        channel_gp_margin = channel_gp / ch.revenue * 100 if ch.revenue > 0 else 0

        total_food_cost += food_cost
        total_packaging += packaging
        total_platform_fee += platform_fee
        total_promotion += ch.promotion_cost

        channel_details.append({
            "name": ch.name,
            "revenue": round(ch.revenue, 2),
            "orders": ch.orders,
            "food_cost": round(food_cost, 2),
            "packaging": round(packaging, 2),
            "platform_fee": round(platform_fee, 2),
            "promotion": round(ch.promotion_cost, 2),
            "gross_profit": round(channel_gp, 2),
            "margin_pct": round(channel_gp_margin, 1),
            "revenue_share_pct": round(ch.revenue / total_revenue * 100, 1) if total_revenue > 0 else 0,
        })

    total_fixed = (
        fixed_cost.rent_daily
        + fixed_cost.labor_daily
        + fixed_cost.utilities_daily
        + fixed_cost.depreciation_daily
        + fixed_cost.other_daily
    )

    total_var_cost = total_food_cost + total_packaging + total_platform_fee + total_promotion + waste_cost
    gross_profit = total_revenue - total_var_cost
    gross_margin = gross_profit / total_revenue * 100 if total_revenue > 0 else 0
    net_profit = gross_profit - total_fixed
    net_margin = net_profit / total_revenue * 100 if total_revenue > 0 else 0
    breakeven = total_fixed / (gross_margin / 100) if gross_margin > 0 else float("inf")
    safety = (total_revenue - breakeven) / total_revenue * 100 if total_revenue > 0 else 0

    return ProfitResult(
        total_revenue=round(total_revenue, 2),
        total_orders=total_orders,
        avg_order_value=round(avg_order_value, 2),
        total_food_cost=round(total_food_cost, 2),
        total_packaging=round(total_packaging, 2),
        total_platform_fee=round(total_platform_fee, 2),
        total_promotion=round(total_promotion, 2),
        total_fixed_cost=round(total_fixed, 2),
        total_waste=round(waste_cost, 2),
        gross_profit=round(gross_profit, 2),
        gross_margin=round(gross_margin, 1),
        net_profit=round(net_profit, 2),
        net_margin=round(net_margin, 1),
        channel_details=channel_details,
        breakeven_revenue=round(breakeven, 2),
        safety_margin=round(safety, 1),
    )


def format_profit_report(result: ProfitResult) -> str:
    """格式化利润分析报告"""
    lines = []
    lines.append("=" * 55)
    lines.append("  门店利润分析")
    lines.append("=" * 55)
    lines.append(f"  总营业额:    ¥{result.total_revenue:>10,.2f}")
    lines.append(f"  总订单数:    {result.total_orders:>10} 单")
    lines.append(f"  平均客单价:  ¥{result.avg_order_value:>10,.2f}")
    lines.append("-" * 55)
    lines.append(f"  食材成本:    ¥{result.total_food_cost:>10,.2f}  ({result.total_food_cost/result.total_revenue*100:.1f}%)")
    lines.append(f"  包材成本:    ¥{result.total_packaging:>10,.2f}")
    lines.append(f"  平台扣点:    ¥{result.total_platform_fee:>10,.2f}  ({result.total_platform_fee/result.total_revenue*100:.1f}%)")
    lines.append(f"  推广费用:    ¥{result.total_promotion:>10,.2f}")
    lines.append(f"  损耗:        ¥{result.total_waste:>10,.2f}")
    lines.append(f"  固定成本:    ¥{result.total_fixed_cost:>10,.2f}")
    lines.append("-" * 55)
    lines.append(f"  毛利:        ¥{result.gross_profit:>10,.2f}  ({result.gross_margin:.1f}%)")
    lines.append(f"  净利:        ¥{result.net_profit:>10,.2f}  ({result.net_margin:.1f}%)")
    lines.append("-" * 55)
    lines.append(f"  盈亏平衡点:  ¥{result.breakeven_revenue:>10,.2f}/天")
    lines.append(f"  安全边际:    {result.safety_margin:>10.1f}%")
    lines.append("=" * 55)
    lines.append("")
    lines.append("  分渠道利润:")
    for ch in result.channel_details:
        lines.append(
            f"  {ch['name']:<10s}  营收¥{ch['revenue']:>8,.0f}"
            f"  毛利¥{ch['gross_profit']:>6,.0f}"
            f"  ({ch['margin_pct']:>5.1f}%)"
            f"  占比{ch['revenue_share_pct']:>5.1f}%"
        )

    return "\n".join(lines)


# ============================================================
# 使用示例
# ============================================================
if __name__ == "__main__":
    # 韩式炸鸡门店典型数据
    channels = [
        ChannelRevenue(
            name="堂食",
            revenue=2850,
            orders=52,
            food_cost_ratio=0.30,
            platform_fee_rate=0.0,
            promotion_cost=0,
            packaging_cost_per_order=1.0,
        ),
        ChannelRevenue(
            name="美团外卖",
            revenue=4620,
            orders=75,
            food_cost_ratio=0.31,
            platform_fee_rate=0.20,
            promotion_cost=180,
        ),
        ChannelRevenue(
            name="饿了么",
            revenue=1560,
            orders=26,
            food_cost_ratio=0.31,
            platform_fee_rate=0.20,
            promotion_cost=140,
        ),
        ChannelRevenue(
            name="抖音团购",
            revenue=350,
            orders=5,
            food_cost_ratio=0.30,
            platform_fee_rate=0.06,
            promotion_cost=0,
        ),
    ]

    fixed = FixedCost(
        rent_daily=500,
        labor_daily=1500,
        utilities_daily=150,
    )

    result = calculate_profit(channels, fixed, waste_cost=130)
    print(format_profit_report(result))
