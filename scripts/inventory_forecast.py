#!/usr/bin/env python3
"""库存订货计算器

根据历史用量、当前库存、保质期、供应商约束，生成订货建议和库存预警。
"""

from dataclasses import dataclass
from datetime import datetime, timedelta
from typing import List, Optional


@dataclass
class SKU:
    """单个库存品"""
    name: str                    # 品名
    unit: str                    # 单位：kg/箱/袋/桶/套
    current_stock: float         # 当前库存
    daily_usage_avg: float       # 日均用量(近7天)
    safety_stock: float          # 安全库存
    shelf_life_days: int         # 保质期(天)
    expiry_date: Optional[str] = None  # 到期日期 YYYY-MM-DD（如果有临期批次）
    min_order: float = 0         # 供应商起订量
    supplier_delivery_days: int = 1  # 供应商配送周期(天)
    unit_price: float = 0        # 单价


@dataclass
class OrderItem:
    """单个订货建议"""
    sku: SKU
    suggested_order: float
    days_of_stock: float         # 订货后可用天数
    alert: str                   # normal / low / excess / expiring
    alert_msg: str


def calculate_order(
    skus: List[SKU],
    demand_multiplier: float = 1.0,
    waste_rate: float = 0.02,
) -> List[OrderItem]:
    """计算每个SKU的建议订货量"""
    results = []

    for sku in skus:
        adjusted_daily = sku.daily_usage_avg * demand_multiplier
        alert = "normal"
        alert_msg = ""

        # 计算可用天数
        days_available = sku.current_stock / adjusted_daily if adjusted_daily > 0 else 99

        # 检查临期
        if sku.expiry_date:
            try:
                expiry = datetime.strptime(sku.expiry_date, "%Y-%m-%d")
                days_to_expiry = (expiry - datetime.now()).days
            except (ValueError, TypeError):
                days_to_expiry = 99
        else:
            days_to_expiry = min(days_available, sku.shelf_life_days)

        # 订货公式
        coverage_days = sku.supplier_delivery_days + 1  # 覆盖到下次配送+1天缓冲
        needed = adjusted_daily * coverage_days + sku.safety_stock - sku.current_stock
        needed = max(0, needed) * (1 + waste_rate)  # 加上预估损耗余量

        # 取整（根据单位）
        if sku.unit in ("袋", "桶", "箱"):
            suggested = max(sku.min_order, round(needed + 0.5))
        else:
            suggested = max(sku.min_order, round(needed, 1))

        # 判断状态
        if days_to_expiry <= 2 and sku.current_stock > 0:
            alert = "expiring"
            alert_msg = f"临期！{sku.expiry_date or '未知'}到期，剩余{sku.current_stock}{sku.unit}，优先使用"
        elif days_available < sku.supplier_delivery_days:
            alert = "low"
            alert_msg = f"库存不足！仅够{days_available:.1f}天，立即订货"
        elif days_available > sku.shelf_life_days:
            if sku.shelf_life_days < 14:
                alert = "excess"
                alert_msg = f"库存过剩！可用{days_available:.0f}天，建议暂停订货"

        new_days = (
            (sku.current_stock + suggested) / adjusted_daily
            if adjusted_daily > 0
            else 99
        )

        results.append(OrderItem(
            sku=sku,
            suggested_order=suggested,
            days_of_stock=round(new_days, 1),
            alert=alert,
            alert_msg=alert_msg,
        ))

    return results


def format_order_sheet(items: List[OrderItem], date_str: str = "") -> str:
    """格式化订货单"""
    lines = []
    lines.append(f"  订货建议 | {date_str or '---'}")
    lines.append("")
    header = f"  {'品名':<14s} {'库存':>8s} {'日均用量':>8s} {'安全库存':>8s} {'建议订货':>8s} {'可用天数':>8s}"
    lines.append(header)
    lines.append("  " + "-" * 60)

    alerts = []

    for item in items:
        s = item.sku
        lines.append(
            f"  {s.name:<14s} {s.current_stock:>6.1f}{s.unit:<4s}"
            f" {s.daily_usage_avg:>6.1f}{s.unit:<4s}"
            f" {s.safety_stock:>6.1f}{s.unit:<4s}"
            f" {item.suggested_order:>6.1f}{s.unit:<4s}"
            f" {item.days_of_stock:>6.1f}天"
        )
        if item.alert != "normal":
            alerts.append(f"  ⚠ {item.alert_msg}")

    if alerts:
        lines.append("")
        lines.append("  预警：")
        lines.extend(alerts)

    return "\n".join(lines)


# ============================================================
# 使用示例
# ============================================================
if __name__ == "__main__":
    today = datetime.now().strftime("%Y-%m-%d")

    skus = [
        SKU("冷冻鸡(半只)", "kg", 28, 22, 33, 180, min_order=20, unit_price=22),
        SKU("冷冻鸡翅中", "kg", 8, 6, 9, 180, min_order=5, unit_price=28),
        SKU("冷冻鸡腿肉", "kg", 12, 10, 15, 180, min_order=5, unit_price=20),
        SKU("炸粉", "kg", 5, 3.5, 5.3, 90, min_order=5, unit_price=8),
        SKU("韩式辣酱", "桶", 2, 1.2, 1.8, 180, min_order=1, unit_price=45),
        SKU("芝士粉", "袋", 3, 1.8, 2.7, 120, min_order=1, unit_price=25),
        SKU("包材(炸鸡盒)", "套", 120, 85, 128, 999, min_order=100, unit_price=0.6),
        SKU("腌制料", "kg", 2.5, 1.5, 2.3, 90, expiry_date="2026-05-25", min_order=2, unit_price=15),
        SKU("年糕", "kg", 4, 3, 4.5, 7, min_order=2, unit_price=8),
    ]

    # 周六需求系数 1.25
    items = calculate_order(skus, demand_multiplier=1.25)

    print(f"  韩大吉炸鸡(望京店) 订货单 | {today}")
    print(format_order_sheet(items, today))
    print(f"\n  订货公式：建议订货 = 日均用量×{1.25}(周末)×2天 + 安全库存 - 当前库存 + 损耗余量")
