#!/usr/bin/env python3
"""
从 data/ 目录读取数据，自动更新 outputs/excel_reports/ 里的 WPS 表格报告。

用法：
  python update_excel_reports.py                    # 更新所有报告
  python update_excel_reports.py --type daily       # 仅更新日报
  python update_excel_reports.py --date 2026-05-23  # 指定日期

数据文件格式（data/ 目录）：
  daily_data.json       → 每日营业日报
  profit_data.json      → 利润分析表
  inventory_data.json   → 库存订货表
  appeal_data.json      → 差评申诉台账
  activity_data.json    → 活动复盘表
"""

import json
import os
import sys
from datetime import datetime
from copy import copy

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ============================================================
# 路径配置
# ============================================================
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
SKILL_DIR = os.path.dirname(SCRIPT_DIR)
TEMPLATE_DIR = os.path.join(SKILL_DIR, "templates", "excel")
DATA_DIR = os.path.join(SKILL_DIR, "data")
OUTPUT_DIR = os.path.join(SKILL_DIR, "outputs", "excel_reports")

# ============================================================
# 样式
# ============================================================
HEADER_FILL = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
WARN_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
GOOD_FILL = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
BOLD_FONT = Font(name="微软雅黑", size=10, bold=True)
RED_FONT = Font(name="微软雅黑", size=10, bold=True, color="FF0000")
NORMAL_FONT = Font(name="微软雅黑", size=10)
THIN_BORDER = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin"),
)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


def safe_get(data, *keys, default=""):
    """安全获取嵌套字典值"""
    for key in keys:
        if isinstance(data, dict):
            data = data.get(key, default)
        else:
            return default
    return data if data is not None else default


def fill_sheet_from_dict(ws, mapping, data):
    """根据映射字典填充工作表

    mapping: {(row, col): "data.key.path"}
    """
    for (row, col), key_path in mapping.items():
        keys = key_path.split(".")
        value = safe_get(data, *keys)
        if value != "":
            ws.cell(row=row, column=col).value = value


# ============================================================
# 1. 更新每日营业日报
# ============================================================

def update_daily_report(data: dict):
    """根据 data/daily_data.json 更新每日营业日报"""
    template_path = os.path.join(TEMPLATE_DIR, "每日营业日报.xlsx")
    output_path = os.path.join(OUTPUT_DIR, f"每日营业日报_{data.get('date', '')}.xlsx")

    wb = load_workbook(template_path)
    ws = wb["原始数据录入"]

    # 基本信息
    info_map = {
        (4, 1): data.get("date", datetime.now().strftime("%Y-%m-%d")),
    }
    info = data.get("basic_info", {})
    if info:
        ws.cell(row=4, column=1).value = info.get("date", datetime.now().strftime("%Y-%m-%d"))
        ws.cell(row=4, column=3).value = info.get("weather", "")
        ws.cell(row=4, column=4).value = info.get("temperature", "")
        ws.cell(row=4, column=5).value = info.get("holiday", "")
        ws.cell(row=4, column=6).value = info.get("staff_count", "")
        ws.cell(row=4, column=7).value = info.get("hours", "")
        ws.cell(row=4, column=8).value = info.get("store_name", "")

    # 营业额 - 分渠道
    channel_data = data.get("channels", {})
    channel_order = ["堂食", "美团外卖", "饿了么", "京东外卖", "抖音团购", "大众点评团购", "其他"]
    for i, ch_name in enumerate(channel_order):
        row = 8 + i
        ch = channel_data.get(ch_name, {})
        ws.cell(row=row, column=1).value = ch_name
        ws.cell(row=row, column=2).value = ch.get("revenue", "")
        ws.cell(row=row, column=3).value = ch.get("orders", "")
        ws.cell(row=row, column=5).value = ch.get("refund_amount", "")
        ws.cell(row=row, column=6).value = ch.get("refund_orders", "")
        ws.cell(row=row, column=7).value = ch.get("platform_fee", "")
        ws.cell(row=row, column=8).value = ch.get("promotion_cost", "")

    # 成本数据
    cost_data = data.get("costs", {})
    cost_keys = ["food_cost", "packaging_cost", "labor_cost", "rent_daily",
                 "utilities", "platform_fee_total", "promotion_total",
                 "marketing_cost", "waste_cost"]
    for i, key in enumerate(cost_keys):
        row = 16 + i
        ws.cell(row=row, column=2).value = cost_data.get(key, "")

    # 评分
    score_data = data.get("scores", {})
    score_keys = ["美团外卖", "饿了么", "京东外卖", "大众点评", "抖音团购"]
    for i, key in enumerate(score_keys):
        row = 28 + i
        sc = score_data.get(key, {})
        ws.cell(row=row, column=2).value = sc.get("today", "")
        ws.cell(row=row, column=3).value = sc.get("yesterday", "")
        ws.cell(row=row, column=5).value = sc.get("bad_reviews_30d", "")

    # 异常事件
    events = data.get("events", [])
    for i, evt in enumerate(events[:5]):
        row = 36 + i
        ws.cell(row=row, column=2).value = evt.get("type", "")
        ws.cell(row=row, column=3).value = evt.get("description", "")
        ws.cell(row=row, column=4).value = evt.get("impact", "")
        ws.cell(row=row, column=5).value = evt.get("status", "")

    # 执行建议
    if "todo" in data:
        ws5 = wb["执行建议"]
        for i, todo in enumerate(data["todo"][:7]):
            ws5.cell(row=5+i, column=2).value = todo.get("task", "")
            ws5.cell(row=5+i, column=3).value = todo.get("person", "")
            ws5.cell(row=5+i, column=4).value = todo.get("deadline", "")

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    wb.save(output_path)
    print(f"  ✓ 每日营业日报已更新: {output_path}")
    return output_path


# ============================================================
# 2. 更新差评申诉台账
# ============================================================

def update_appeal_tracker(data: dict):
    """根据 data/appeal_data.json 更新差评申诉台账"""
    template_path = os.path.join(TEMPLATE_DIR, "差评申诉台账.xlsx")
    output_path = os.path.join(OUTPUT_DIR, f"差评申诉台账_{datetime.now().strftime('%Y%m%d')}.xlsx")

    wb = load_workbook(template_path)
    ws = wb["差评登记"]

    appeals = data.get("appeals", [])
    for i, appeal in enumerate(appeals[:50]):
        row = 5 + i
        ws.cell(row=row, column=1).value = i + 1
        ws.cell(row=row, column=2).value = appeal.get("date", "")
        ws.cell(row=row, column=3).value = appeal.get("platform", "")
        ws.cell(row=row, column=4).value = appeal.get("order_id", "")
        ws.cell(row=row, column=5).value = appeal.get("customer", "")
        ws.cell(row=row, column=6).value = appeal.get("rating", "")
        ws.cell(row=row, column=7).value = appeal.get("content", "")
        ws.cell(row=row, column=8).value = appeal.get("category", "")
        ws.cell(row=row, column=9).value = appeal.get("related_dish", "")
        ws.cell(row=row, column=10).value = appeal.get("replied", "")
        ws.cell(row=row, column=11).value = appeal.get("public_reply", "")
        ws.cell(row=row, column=12).value = appeal.get("appeal_category", "")
        ws.cell(row=row, column=13).value = appeal.get("appeal_reason", "")
        ws.cell(row=row, column=14).value = appeal.get("evidence_order", "")
        ws.cell(row=row, column=15).value = appeal.get("status", "")

    # 申诉跟踪
    ws2 = wb["申诉跟踪"]
    tracks = data.get("appeal_tracks", [])
    for i, track in enumerate(tracks[:30]):
        row = 5 + i
        ws2.cell(row=row, column=1).value = i + 1
        ws2.cell(row=row, column=2).value = track.get("ref_index", "")
        ws2.cell(row=row, column=3).value = track.get("appeal_date", "")
        ws2.cell(row=row, column=4).value = track.get("platform", "")
        ws2.cell(row=row, column=5).value = track.get("appeal_category", "")
        ws2.cell(row=row, column=6).value = track.get("reason_summary", "")
        ws2.cell(row=row, column=7).value = track.get("evidence_count", "")
        ws2.cell(row=row, column=8).value = track.get("review_status", "")
        ws2.cell(row=row, column=9).value = track.get("result", "")
        ws2.cell(row=row, column=10).value = track.get("notes", "")
        ws2.cell(row=row, column=11).value = track.get("second_appeal_date", "")
        ws2.cell(row=row, column=12).value = track.get("final_result", "")
        ws2.cell(row=row, column=13).value = track.get("lesson", "")

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    wb.save(output_path)
    print(f"  ✓ 差评申诉台账已更新: {output_path}")
    return output_path


# ============================================================
# 3. 更新利润分析表
# ============================================================

def update_profit_analysis(data: dict):
    """根据 data/profit_data.json 更新利润分析表"""
    template_path = os.path.join(TEMPLATE_DIR, "利润分析表.xlsx")
    output_path = os.path.join(OUTPUT_DIR, f"利润分析表_{data.get('period', '')}.xlsx")

    wb = load_workbook(template_path)
    ws = wb["原始数据"]

    # 基本信息
    period = data.get("period", {})
    ws.cell(row=4, column=2).value = period.get("start_date", "")
    ws.cell(row=4, column=4).value = period.get("end_date", "")
    ws.cell(row=4, column=6).value = period.get("days", "")

    # 收入
    revenue = data.get("revenue", {})
    rev_keys = ["dine_in", "meituan", "eleme", "jd", "douyin", "dianping", "other"]
    for i, key in enumerate(rev_keys):
        ws.cell(row=7 + i, column=2).value = revenue.get(key, "")

    # 成本
    cost_keys = [
        "food_cost", "packaging_cost", "labor_cost", "rent",
        "utilities", "platform_fee_meituan", "platform_fee_eleme",
        "platform_fee_jd", "platform_fee_douyin", "promo_meituan",
        "promo_eleme", "promo_jd", "marketing_cost", "waste_cost",
        "depreciation", "other_cost",
    ]
    for i, key in enumerate(cost_keys):
        ws.cell(row=25 + i, column=2).value = revenue.get(key, "")

    # 分渠道利润
    ws4 = wb["分渠道利润"]
    channel_profits = data.get("channel_profits", {})
    ch_names = ["堂食", "美团外卖", "饿了么", "京东外卖", "抖音团购", "大众点评团购"]
    for i, ch_name in enumerate(ch_names):
        row = 5 + i
        ch = channel_profits.get(ch_name, {})
        ws4.cell(row=row, column=1).value = ch_name
        ws4.cell(row=row, column=2).value = ch.get("revenue", "")
        ws4.cell(row=row, column=3).value = ch.get("food_cost", "")
        ws4.cell(row=row, column=4).value = ch.get("packaging", "")
        ws4.cell(row=row, column=5).value = ch.get("platform_fee", "")
        ws4.cell(row=row, column=6).value = ch.get("promotion", "")

    # 执行建议
    if "suggestions" in data:
        ws6 = wb["执行建议"]
        for i, sug in enumerate(data["suggestions"][:8]):
            ws6.cell(row=5 + i, column=2).value = sug.get("action", "")
            ws6.cell(row=5 + i, column=3).value = sug.get("effect", "")
            ws6.cell(row=5 + i, column=4).value = sug.get("difficulty", "")
            ws6.cell(row=5 + i, column=5).value = sug.get("person", "")

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    wb.save(output_path)
    print(f"  ✓ 利润分析表已更新: {output_path}")
    return output_path


# ============================================================
# 4. 更新库存订货表
# ============================================================

def update_inventory_order(data: dict):
    """根据 data/inventory_data.json 更新库存订货表"""
    template_path = os.path.join(TEMPLATE_DIR, "库存订货表.xlsx")
    output_path = os.path.join(OUTPUT_DIR, f"库存订货表_{data.get('date', '')}.xlsx")

    wb = load_workbook(template_path)
    ws = wb["原始数据"]

    # 基本信息
    ws.cell(row=4, column=2).value = data.get("date", datetime.now().strftime("%Y-%m-%d"))
    ws.cell(row=4, column=6).value = data.get("store", "")

    # SKU 数据
    skus = data.get("skus", [])
    for i, sku in enumerate(skus[:30]):
        row = 7 + i
        ws.cell(row=row, column=1).value = sku.get("id", f"SKU{i+1:03d}")
        ws.cell(row=row, column=2).value = sku.get("name", "")
        ws.cell(row=row, column=3).value = sku.get("unit", "")
        ws.cell(row=row, column=4).value = sku.get("current_stock", "")
        for j, sale in enumerate(sku.get("sales_7d", [])[:7]):
            ws.cell(row=row, column=6 + j).value = sale
        ws.cell(row=row, column=13).value = sku.get("shelf_life_days", "")

    # 供应商
    suppliers = data.get("suppliers", [])
    for i, sup in enumerate(suppliers[:10]):
        row = 20 + i
        ws.cell(row=row, column=1).value = sup.get("name", "")
        ws.cell(row=row, column=2).value = sup.get("category", "")
        ws.cell(row=row, column=3).value = sup.get("min_order", "")
        ws.cell(row=row, column=4).value = sup.get("delivery_days", "")
        ws.cell(row=row, column=5).value = sup.get("deadline", "")
        ws.cell(row=row, column=6).value = sup.get("unit_price", "")

    # 订货清单 - 填入实际订货量
    ws4 = wb["订货清单"]
    order_list = data.get("order_list", [])
    for i, order in enumerate(order_list[:30]):
        row = 5 + i
        ws4.cell(row=row, column=8).value = order.get("actual_order", "")
        ws4.cell(row=row, column=9).value = order.get("arrival_date", "")

    # 执行建议
    if "todo" in data:
        ws5 = wb["执行建议"]
        for i, todo in enumerate(data["todo"][:10]):
            ws5.cell(row=5 + i, column=2).value = todo.get("task", "")
            ws5.cell(row=5 + i, column=3).value = todo.get("person", "")

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    wb.save(output_path)
    print(f"  ✓ 库存订货表已更新: {output_path}")
    return output_path


# ============================================================
# 5. 更新活动复盘表
# ============================================================

def update_activity_review(data: dict):
    """根据 data/activity_data.json 更新活动复盘表"""
    template_path = os.path.join(TEMPLATE_DIR, "活动复盘表.xlsx")
    output_path = os.path.join(OUTPUT_DIR, f"活动复盘表_{data.get('activity_name', '')}.xlsx")

    wb = load_workbook(template_path)
    ws = wb["基本信息"]

    # 活动概览
    overview = data.get("overview", {})
    overview_map = [
        ("activity_name", 4), ("activity_time", 5), ("activity_days", 6),
        ("activity_type", 7), ("budget", 8), ("actual_cost", 9),
        ("person_in_charge", 10), ("staff_count", 11),
        ("background", 12), ("competitor_activity", 13),
    ]
    for key, row in overview_map:
        ws.cell(row=row, column=2).value = overview.get(key, "")

    # 活动内容
    content_items = data.get("activity_items", [])
    for i, item in enumerate(content_items[:8]):
        row = 17 + i
        ws.cell(row=row, column=1).value = item.get("name", "")
        ws.cell(row=row, column=2).value = item.get("description", "")
        ws.cell(row=row, column=3).value = item.get("original_price", "")
        ws.cell(row=row, column=4).value = item.get("activity_price", "")
        ws.cell(row=row, column=5).value = item.get("cost", "")
        ws.cell(row=row, column=7).value = item.get("limit", "")

    # 推广渠道
    promotions = data.get("promotions", [])
    for i, promo in enumerate(promotions[:6]):
        row = 28 + i
        ws.cell(row=row, column=2).value = promo.get("format", "")
        ws.cell(row=row, column=3).value = promo.get("budget", "")
        ws.cell(row=row, column=4).value = promo.get("actual_cost", "")
        ws.cell(row=row, column=5).value = promo.get("exposure", "")
        ws.cell(row=row, column=6).value = promo.get("clicks", "")
        ws.cell(row=row, column=7).value = promo.get("conversions", "")

    # 目标vs实际
    ws2 = wb["目标vs实际"]
    targets = data.get("targets", {})
    target_metrics = [
        "revenue", "orders", "avg_order_value", "new_customers",
        "repeat_rate", "dine_in_revenue", "delivery_revenue",
        "gross_margin", "net_profit",
    ]
    for i, key in enumerate(target_metrics):
        row = 5 + i
        t = targets.get(key, {})
        ws2.cell(row=row, column=2).value = t.get("baseline", "")
        ws2.cell(row=row, column=3).value = t.get("target", "")
        ws2.cell(row=row, column=4).value = t.get("actual", "")

    # 成本核算
    ws3 = wb["成本核算"]
    cost_details = data.get("cost_details", {})
    cost_keys = ["discount_cost", "promotion_cost", "material_cost",
                 "labor_increment", "other"]
    for i, key in enumerate(cost_keys):
        row = 5 + i
        ws3.cell(row=row, column=2).value = cost_details.get(f"{key}_budget", "")
        ws3.cell(row=row, column=3).value = cost_details.get(f"{key}_actual", "")

    # 改进建议
    if "improvements" in data:
        ws5 = wb["改进建议"]
        for i, imp in enumerate(data["improvements"][:8]):
            ws5.cell(row=21 + i, column=1).value = imp.get("problem", "")
            ws5.cell(row=21 + i, column=2).value = imp.get("reason", "")
            ws5.cell(row=21 + i, column=3).value = imp.get("solution", "")
            ws5.cell(row=21 + i, column=4).value = imp.get("person", "")

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    wb.save(output_path)
    print(f"  ✓ 活动复盘表已更新: {output_path}")
    return output_path


# ============================================================
# 数据加载
# ============================================================

def load_json(filename):
    """从 data/ 目录加载 JSON 数据"""
    filepath = os.path.join(DATA_DIR, filename)
    if not os.path.exists(filepath):
        print(f"  ⚠ 数据文件不存在: {filepath} (跳过)")
        return None
    with open(filepath, "r", encoding="utf-8") as f:
        return json.load(f)


# ============================================================
# 主函数
# ============================================================

UPDATERS = {
    "daily": ("daily_data.json", update_daily_report),
    "appeal": ("appeal_data.json", update_appeal_tracker),
    "profit": ("profit_data.json", update_profit_analysis),
    "inventory": ("inventory_data.json", update_inventory_order),
    "activity": ("activity_data.json", update_activity_review),
}


def main():
    import argparse

    parser = argparse.ArgumentParser(description="更新 WPS 表格报告")
    parser.add_argument("--type", choices=list(UPDATERS.keys()) + ["all"],
                        default="all", help="更新类型 (默认 all)")
    parser.add_argument("--date", default=None, help="日期 YYYY-MM-DD")
    args = parser.parse_args()

    print("=" * 50)
    print("  WPS 表格报告更新工具")
    print(f"  数据目录: {DATA_DIR}")
    print(f"  输出目录: {OUTPUT_DIR}")
    print("=" * 50)
    print()

    # 确保模板已存在
    if not os.path.exists(TEMPLATE_DIR) or not os.listdir(TEMPLATE_DIR):
        print("  ⚠ 模板目录为空，请先运行 create_excel_templates.py 生成模板")
        sys.exit(1)

    updated = []

    if args.type == "all":
        types = list(UPDATERS.keys())
    else:
        types = [args.type]

    for report_type in types:
        filename, updater = UPDATERS[report_type]
        data = load_json(filename)
        if data is None:
            continue
        try:
            path = updater(data)
            updated.append(path)
        except Exception as e:
            print(f"  ✗ 更新 {report_type} 失败: {e}")

    print()
    print(f"  完成！共更新 {len(updated)} 个报告文件")
    if updated:
        print(f"  输出目录: {OUTPUT_DIR}")
        print()
        print("  用 WPS 打开 .xlsx 文件即可查看")


if __name__ == "__main__":
    main()
