#!/usr/bin/env python3
"""
自动创建 WPS 表格模板 (.xlsx)

运行前先安装依赖：pip install openpyxl

生成的 5 类表格模板：
  1. 每日营业日报.xlsx
  2. 差评申诉台账.xlsx
  3. 利润分析表.xlsx
  4. 库存订货表.xlsx
  5. 活动复盘表.xlsx

每个表格包含：原始数据区 | 自动计算区 | 运营分析区 | 问题判断区 | 执行建议区
"""

import os
from datetime import datetime, timedelta

from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule, FormulaRule

# ============================================================
# 样式定义
# ============================================================

# 颜色
HEADER_FILL = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
SUBHEADER_FILL = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")
DATA_FILL = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
WARN_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
GOOD_FILL = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
TITLE_FILL = PatternFill(start_color="2E75B6", end_color="2E75B6", fill_type="solid")
SECTION_FILL = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")

# 字体
TITLE_FONT = Font(name="微软雅黑", size=16, bold=True, color="FFFFFF")
HEADER_FONT = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
SECTION_FONT = Font(name="微软雅黑", size=11, bold=True, color="1F4E79")
BOLD_FONT = Font(name="微软雅黑", size=10, bold=True)
NORMAL_FONT = Font(name="微软雅黑", size=10)
RED_FONT = Font(name="微软雅黑", size=10, bold=True, color="FF0000")
GREEN_FONT = Font(name="微软雅黑", size=10, color="006100")
SMALL_FONT = Font(name="微软雅黑", size=9, color="666666")

# 对齐
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="right", vertical="center")

# 边框
THIN_BORDER = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)
BOTTOM_BORDER = Border(bottom=Side(style="medium"))


def apply_style(ws, row, col, value, font=NORMAL_FONT, fill=DATA_FILL,
                alignment=CENTER, number_format=None, border=THIN_BORDER):
    """写入单元格并应用样式"""
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = font
    cell.fill = fill
    cell.alignment = alignment
    cell.border = border
    if number_format:
        cell.number_format = number_format
    return cell


def write_title(ws, row, col, text, merge_end_col):
    """写入表格标题"""
    ws.merge_cells(start_row=row, start_column=col,
                   end_row=row, end_column=merge_end_col)
    cell = ws.cell(row=row, column=col, value=text)
    cell.font = TITLE_FONT
    cell.fill = TITLE_FILL
    cell.alignment = CENTER
    for c in range(col, merge_end_col + 1):
        ws.cell(row=row, column=c).fill = TITLE_FILL
        ws.cell(row=row, column=c).border = THIN_BORDER


def write_section_header(ws, row, col, text, merge_end_col):
    """写入区域标题"""
    ws.merge_cells(start_row=row, start_column=col,
                   end_row=row, end_column=merge_end_col)
    for c in range(col, merge_end_col + 1):
        apply_style(ws, row, c, None, fill=SUBHEADER_FILL)
    cell = ws.cell(row=row, column=col, value=text)
    cell.font = SECTION_FONT
    cell.fill = SUBHEADER_FILL
    cell.alignment = LEFT


def write_headers(ws, row, headers):
    """写入表头行"""
    for i, h in enumerate(headers, 1):
        apply_style(ws, row, i, h, font=HEADER_FONT, fill=HEADER_FILL)


def write_data_row(ws, row, data, number_formats=None):
    """写入数据行"""
    for i, val in enumerate(data, 1):
        fmt = number_formats[i-1] if number_formats and i <= len(number_formats) else None
        font = BOLD_FONT if i == 1 else NORMAL_FONT
        apply_style(ws, row, i, val, font=font, number_format=fmt)


def auto_width(ws, min_width=10, max_width=40):
    """自动调整列宽"""
    for col_cells in ws.columns:
        col_letter = get_column_letter(col_cells[0].column)
        max_len = 0
        for cell in col_cells:
            if cell.value:
                # 中文字符按2个宽度计算
                val = str(cell.value)
                char_len = sum(2 if ord(c) > 127 else 1 for c in val)
                max_len = max(max_len, char_len)
        width = min(max(max_len + 2, min_width), max_width)
        ws.column_dimensions[col_letter].width = width


def add_legend(ws, row, col, items):
    """添加图例说明"""
    for i, (color_fill, text) in enumerate(items):
        c = col + i * 2
        apply_style(ws, row, c, "■", font=SMALL_FONT, fill=color_fill, border=None)
        ws.cell(row=row, column=c + 1, value=text).font = SMALL_FONT


# ============================================================
# 1. 每日营业日报.xlsx
# ============================================================

def create_daily_report(wb):
    """创建每日营业日报模板"""
    # --- Sheet 1: 原始数据 ---
    ws = wb.active
    ws.title = "原始数据录入"

    write_title(ws, 1, 1, "每日营业日报 - 原始数据录入", 9)

    # 基本信息
    r = 3
    write_section_header(ws, r, 1, "基本信息", 9)
    r += 1
    info_headers = ["日期", "星期", "天气", "气温(℃)", "节假日", "当班人数",
                    "营业时长(h)", "门店名称", "填表人"]
    write_headers(ws, r, info_headers)
    r += 1
    write_data_row(ws, r, [datetime.now().strftime("%Y-%m-%d"), "", "", "", "",
                            "", "", "", ""])
    r += 2

    # 营业额数据
    write_section_header(ws, r, 1, "营业额数据", 9)
    r += 1
    rev_headers = ["渠道", "营业额(元)", "订单数", "客单价(元)", "退款金额(元)", "退款单数",
                   "平台扣点(元)", "推广费(元)", "备注"]
    write_headers(ws, r, rev_headers)
    formats = [None, "#,##0.00", "#,##0", "#,##0.00", "#,##0.00", "#,##0",
               "#,##0.00", "#,##0.00", None]
    channels = ["堂食", "美团外卖", "饿了么", "京东外卖", "抖音团购", "大众点评团购", "其他"]
    r += 1
    for ch in channels:
        write_data_row(ws, r, [ch, "", "", "", "", "", "", "", ""], formats)
        r += 1
    # 合计行
    write_data_row(ws, r, ["合计", 0, 0, 0, 0, 0, 0, 0, ""], formats)
    # 合计公式
    for col_idx in [2, 3, 5, 6, 7, 8]:
        cell = ws.cell(row=r, column=col_idx)
        start = r - len(channels)
        end = r - 1
        cl = get_column_letter(col_idx)
        cell.value = f"=SUM({cl}{start}:{cl}{end})"
        cell.font = BOLD_FONT
        cell.number_format = formats[col_idx-1]
        cell.border = THIN_BORDER
        cell.alignment = CENTER
    # 客单价计算
    cell = ws.cell(row=r, column=4)
    cl_rev = get_column_letter(2)
    cl_ord = get_column_letter(3)
    cell.value = f"=IF({cl_ord}{r}>0,{cl_rev}{r}/{cl_ord}{r},0)"
    cell.font = BOLD_FONT
    cell.border = THIN_BORDER
    cell.alignment = CENTER
    cell.number_format = "#,##0.00"
    r += 2

    # 成本数据
    write_section_header(ws, r, 1, "成本费用数据", 9)
    r += 1
    cost_headers = ["费用项目", "金额(元)", "占营业额%", "行业基准%", "状态", "", "", "", ""]
    write_headers(ws, r, cost_headers)
    cost_items = [
        ("食材成本", 0.30, 0.35), ("包材成本", 0.03, 0.05),
        ("人工成本", 0.20, 0.22), ("房租(日)", 0.10, 0.12),
        ("水电杂费", 0.04, 0.05), ("平台扣点合计", 0.18, 0.22),
        ("推广费用合计", 0.05, 0.08), ("营销成本", 0.03, 0.05),
        ("损耗金额", 0.02, 0.03),
    ]
    r += 1
    rev_cell = f"B{r - len(channels) - 2}"  # 营业额合计单元格
    for i, (name, _, bench) in enumerate(cost_items):
        row = r + i
        apply_style(ws, row, 1, name, font=BOLD_FONT)
        apply_style(ws, row, 2, "", number_format="#,##0.00")
        apply_style(ws, row, 3, f"=IF({rev_cell}>0,B{row}/{rev_cell},0)", number_format="0.00%")
        apply_style(ws, row, 4, bench, number_format="0.00%")
        # 状态判断
        apply_style(ws, row, 5,
                    f'=IF(C{row}>D{row},"⚠ 超标","✓ 正常")',
                    font=BOLD_FONT)
    r += len(cost_items) + 1

    # 平台评分
    write_section_header(ws, r, 1, "平台评分数据", 9)
    r += 1
    score_headers = ["平台", "今日评分", "昨日评分", "变化", "近30天差评数", "差评率", "", "", ""]
    write_headers(ws, r, score_headers)
    platforms = ["美团外卖", "饿了么", "京东外卖", "大众点评", "抖音团购"]
    r += 1
    for p in platforms:
        write_data_row(ws, r, [p, "", "", "", "", ""])
        r += 1
    r += 2

    # 异常事件
    write_section_header(ws, r, 1, "异常事件记录", 9)
    r += 1
    event_headers = ["序号", "事件类型", "描述", "影响程度", "处理状态", "处理人", "", "", ""]
    write_headers(ws, r, event_headers)
    for i in range(1, 6):
        r += 1
        write_data_row(ws, r, [i, "", "", "", "", ""])

    auto_width(ws)

    # --- Sheet 2: 自动计算 ---
    ws2 = wb.create_sheet("自动计算")

    write_title(ws2, 1, 1, "每日营业日报 - 自动计算汇总", 9)

    r = 3
    write_section_header(ws2, r, 1, "核心指标", 9)
    r += 1
    metrics = [
        ("总营业额(元)", "='原始数据录入'!B10", "#,##0.00"),
        ("总订单数", "='原始数据录入'!C10", "#,##0"),
        ("平均客单价(元)", "='原始数据录入'!D10", "#,##0.00"),
        ("堂食营业额(元)", "='原始数据录入'!B4", "#,##0.00"),
        ("外卖总营业额(元)", "='原始数据录入'!B5+'原始数据录入'!B6+'原始数据录入'!B7", "#,##0.00"),
        ("堂食占比", "=B4/B7", "0.00%"),
        ("外卖占比", "=B5/B7", "0.00%"),
        ("食材成本率", "='原始数据录入'!B14", "0.00%"),
        ("人工成本率", "='原始数据录入'!B16", "0.00%"),
        ("预估净利(元)", "=B7-SUM('原始数据录入'!B14:B22)", "#,##0.00"),
        ("预估净利率", "=B13/B7", "0.00%"),
    ]
    for i, (label, formula, fmt) in enumerate(metrics):
        row = r + i
        apply_style(ws2, row, 1, label, font=BOLD_FONT)
        apply_style(ws2, row, 2, formula, font=BOLD_FONT if i < 4 else NORMAL_FONT,
                    number_format=fmt)
        apply_style(ws2, row, 3, "", font=SMALL_FONT)  # 备注列
    r += len(metrics) + 1

    # 环比对比
    write_section_header(ws2, r, 1, "环比 / 同比对比", 9)
    r += 1
    comp_headers = ["指标", "今日", "昨日", "环比%", "上周同期", "同比%"]
    write_headers(ws2, r, comp_headers)
    r += 1
    comp_items = ["营业额", "订单数", "客单价"]
    for item in comp_items:
        write_data_row(ws2, r, [item, "", "", "", "", ""])
        r += 1

    auto_width(ws2)

    # --- Sheet 3: 运营分析 ---
    ws3 = wb.create_sheet("运营分析")

    write_title(ws3, 1, 1, "每日营业日报 - 运营分析", 9)

    r = 3
    write_section_header(ws3, r, 1, "分渠道拆解", 9)
    r += 1
    ch_headers = ["渠道", "营业额", "订单数", "客单价", "占总营收%", "人均产出", "翻台率", "", ""]
    write_headers(ws3, r, ch_headers)
    r += 1
    for ch in ["堂食", "美团外卖", "饿了么", "京东外卖", "抖音团购"]:
        write_data_row(ws3, r, [ch, "", "", "", "", "", ""])
        r += 1
    r += 1

    write_section_header(ws3, r, 1, "成本结构", 9)
    r += 1
    cost_struct_headers = ["成本项", "金额", "占比%", "行业基准%", "差异", "", "", "", ""]
    write_headers(ws3, r, cost_struct_headers)
    for item in ["食材成本", "人工成本", "房租", "平台扣点", "推广费", "水电", "损耗"]:
        r += 1
        write_data_row(ws3, r, [item, "", "", "", ""])

    auto_width(ws3)

    # --- Sheet 4: 问题判断 ---
    ws4 = wb.create_sheet("问题判断")

    write_title(ws4, 1, 1, "每日营业日报 - 问题判断", 9)

    r = 3
    write_section_header(ws4, r, 1, "自动诊断", 9)
    r += 1
    diag_headers = ["诊断项", "判断标准", "当前值", "判断结果", "严重程度"]
    write_headers(ws4, r, diag_headers)
    diag_items = [
        ("营业额是否低于日均目标", "< 日目标", "", "=IF(C4<7000,\"未达标\",\"达标\")", ""),
        ("食材成本率是否超标", "> 35%", "", "=IF(C5>0.35,\"超标\",\"正常\")", ""),
        ("人工成本率是否超标", "> 22%", "", "=IF(C6>0.22,\"超标\",\"正常\")", ""),
        ("是否有新增差评", "有差评", "", "", ""),
        ("损耗率是否超标", "> 3%", "", "=IF(C8>0.03,\"超标\",\"正常\")", ""),
        ("翻台率是否偏低", "< 3.0", "", "", ""),
        ("客单价异常波动", "波动 > 15%", "", "", ""),
    ]
    r += 1
    for item in diag_items:
        write_data_row(ws4, r, list(item))
        r += 1
    r += 1

    # 条件格式 - 红色标注异常
    ws4.conditional_formatting.add(
        f"D4:D{r-1}",
        CellIsRule(operator="equal", formula=['"未达标"'], fill=WARN_FILL, font=RED_FONT)
    )
    ws4.conditional_formatting.add(
        f"D4:D{r-1}",
        CellIsRule(operator="equal", formula=['"超标"'], fill=WARN_FILL, font=RED_FONT)
    )
    ws4.conditional_formatting.add(
        f"D4:D{r-1}",
        CellIsRule(operator="equal", formula=['"达标"'], fill=GOOD_FILL, font=GREEN_FONT)
    )

    auto_width(ws4)

    # --- Sheet 5: 执行建议 ---
    ws5 = wb.create_sheet("执行建议")

    write_title(ws5, 1, 1, "每日营业日报 - 执行建议", 9)

    r = 3
    write_section_header(ws5, r, 1, "明日待办", 9)
    r += 1
    todo_headers = ["优先级", "事项", "负责人", "截止时间", "备注", "", "", "", ""]
    write_headers(ws5, r, todo_headers)
    for i in range(1, 8):
        r += 1
        write_data_row(ws5, r, [i, "", "", "", ""])
    r += 2

    write_section_header(ws5, r, 1, "运营建议", 9)
    r += 1
    write_data_row(ws5, r, ["建议类型", "具体建议", "预期效果", "执行难度", "优先级", "", "", "", ""])
    r += 1
    for t in ["推广优化", "菜品调整", "人员安排", "成本控制", "顾客体验"]:
        write_data_row(ws5, r, [t, "", "", "", ""])
        r += 1

    auto_width(ws5)


# ============================================================
# 2. 差评申诉台账.xlsx
# ============================================================

def create_appeal_tracker(wb):
    """创建差评申诉台账模板"""
    # --- Sheet 1: 差评登记 ---
    ws = wb.active
    ws.title = "差评登记"

    write_title(ws, 1, 1, "差评申诉台账 - 差评登记", 15)

    r = 3
    headers = [
        "序号", "日期", "平台", "订单编号", "顾客昵称", "评分",
        "差评内容", "差评类目", "涉及菜品", "是否已回复",
        "公开回复内容", "申诉类目", "申诉理由", "证据图片顺序",
        "处理状态"
    ]
    write_headers(ws, r, headers)

    # 差评类目下拉选项 (用数据验证)
    categories = ["口味问题", "配送问题", "漏送/错送", "包装损坏", "分量不足",
                  "价格不满", "服务态度", "恶意差评", "其他"]
    appeal_cats = ["配送导致", "与事实不符", "恶意评价", "非商户责任", "广告/无关内容"]
    statuses = ["待回复", "待申诉", "申诉中", "已通过", "已驳回", "已折叠", "无需申诉"]

    for i in range(1, 51):
        r += 1
        write_data_row(ws, r, [i, "", "", "", "", "", "", "", "", "", "", "", "", "", ""])

    # 格式设置
    ws.column_dimensions['G'].width = 35  # 差评内容
    ws.column_dimensions['K'].width = 35  # 公开回复
    ws.column_dimensions['M'].width = 30  # 申诉理由
    ws.column_dimensions['N'].width = 20  # 证据顺序
    auto_width(ws, min_width=8)

    # --- Sheet 2: 申诉跟踪 ---
    ws2 = wb.create_sheet("申诉跟踪")

    write_title(ws2, 1, 1, "差评申诉台账 - 申诉跟踪", 13)

    r = 3
    track_headers = [
        "序号", "关联差评序号", "申诉日期", "申诉平台", "申诉类目",
        "申诉理由摘要", "提交证据数量", "审核状态", "审核结果",
        "审核备注", "二次申诉日期", "最终结果", "经验总结"
    ]
    write_headers(ws2, r, track_headers)
    for i in range(1, 31):
        r += 1
        write_data_row(ws2, r, [i, "", "", "", "", "", "", "", "", "", "", "", ""])

    ws2.column_dimensions['F'].width = 30
    ws2.column_dimensions['J'].width = 25
    ws2.column_dimensions['M'].width = 30
    auto_width(ws2, min_width=8)

    # --- Sheet 3: 统计分析 ---
    ws3 = wb.create_sheet("统计分析")

    write_title(ws3, 1, 1, "差评申诉台账 - 统计分析", 10)

    r = 3
    write_section_header(ws3, r, 1, "差评分布", 10)
    r += 1
    stats_headers = ["统计维度", "分类", "数量", "占比%", "申诉通过率%", "", "", "", "", ""]
    write_headers(ws3, r, stats_headers)

    r += 1
    for cat in categories:
        write_data_row(ws3, r, ["差评类目", cat, 0, "", ""])
        r += 1
    r += 1

    write_section_header(ws3, r, 1, "申诉效果", 10)
    r += 1
    write_headers(ws3, r, ["指标", "数值", "", "", "", "", "", "", "", ""])
    r += 1
    for metric in ["总差评数", "已申诉数", "申诉通过数", "申诉通过率%",
                   "平均申诉周期(天)", "未处理差评数"]:
        write_data_row(ws3, r, [metric, ""])
        r += 1

    auto_width(ws3)


# ============================================================
# 3. 利润分析表.xlsx
# ============================================================

def create_profit_analysis(wb):
    """创建利润分析表模板"""
    # --- Sheet 1: 原始数据 ---
    ws = wb.active
    ws.title = "原始数据"

    write_title(ws, 1, 1, "利润分析表 - 原始数据录入", 8)

    r = 3
    write_section_header(ws, r, 1, "分析周期", 8)
    r += 1
    apply_style(ws, r, 1, "起始日期", font=BOLD_FONT)
    apply_style(ws, r, 2, "", number_format="YYYY-MM-DD")
    apply_style(ws, r, 3, "结束日期", font=BOLD_FONT)
    apply_style(ws, r, 4, "", number_format="YYYY-MM-DD")
    apply_style(ws, r, 5, "统计天数", font=BOLD_FONT)
    apply_style(ws, r, 6, "")
    r += 2

    write_section_header(ws, r, 1, "收入数据", 8)
    r += 1
    rev_items = [
        ("堂食营业额", ""), ("美团外卖营业额", ""), ("饿了么营业额", ""),
        ("京东外卖营业额", ""), ("抖音团购营业额", ""), ("大众点评团购营业额", ""),
        ("其他收入", ""), ("总营业额", "=SUM(B6:B12)"),
    ]
    for name, formula in rev_items:
        write_data_row(ws, r, [name, formula if formula else ""],
                       [None, "#,##0.00"])
        r += 1
    r += 1

    write_section_header(ws, r, 1, "成本费用数据", 8)
    r += 1
    cost_items = [
        ("菜品成本", ""), ("包材成本", ""),
        ("人工成本(含社保)", ""), ("房租", ""),
        ("水电杂费", ""), ("平台扣点(美团)", ""),
        ("平台扣点(饿了么)", ""), ("平台扣点(京东)", ""),
        ("平台扣点(抖音)", ""), ("推广费(美团)", ""),
        ("推广费(饿了么)", ""), ("推广费(京东)", ""),
        ("营销成本", ""), ("损耗金额", ""),
        ("折旧摊销", ""), ("其他支出", ""),
    ]
    for name, _ in cost_items:
        write_data_row(ws, r, [name, ""], [None, "#,##0.00"])
        r += 1

    auto_width(ws)

    # --- Sheet 2: 自动计算 ---
    ws2 = wb.create_sheet("自动计算")

    write_title(ws2, 1, 1, "利润分析表 - 自动计算", 8)

    r = 3
    write_section_header(ws2, r, 1, "利润核心指标", 8)
    r += 1

    # 引用：总营业额 B13, 菜品成本 B16, ...
    calc_items = [
        ("总营业额", "='原始数据'!B13", "#,##0.00"),
        ("菜品成本", "='原始数据'!B16", "#,##0.00"),
        ("毛利", "=B4-B5", "#,##0.00"),
        ("毛利率", "=B6/B4", "0.00%"),
        ("人工成本", "='原始数据'!B18", "#,##0.00"),
        ("房租", "='原始数据'!B19", "#,##0.00"),
        ("水电杂费", "='原始数据'!B20", "#,##0.00"),
        ("平台扣点合计", "='原始数据'!B21+'原始数据'!B22+'原始数据'!B23+'原始数据'!B24", "#,##0.00"),
        ("推广费合计", "='原始数据'!B25+'原始数据'!B26+'原始数据'!B27", "#,##0.00"),
        ("营销成本", "='原始数据'!B28", "#,##0.00"),
        ("损耗金额", "='原始数据'!B29", "#,##0.00"),
        ("折旧摊销", "='原始数据'!B30", "#,##0.00"),
        ("其他支出", "='原始数据'!B31", "#,##0.00"),
        ("总成本", "=B5+B8+B9+B10+B11+B12+B13+B14+B15+B16", "#,##0.00"),
        ("净利", "=B4-B17", "#,##0.00"),
        ("净利率", "=B18/B4", "0.00%"),
    ]
    for name, formula, fmt in calc_items:
        apply_style(ws2, r, 1, name, font=BOLD_FONT)
        apply_style(ws2, r, 2, formula, font=BOLD_FONT if name in ("总营业额","毛利","毛利率","净利","净利率") else NORMAL_FONT, number_format=fmt)
        r += 1
    r += 1

    # 盈亏平衡
    write_section_header(ws2, r, 1, "盈亏平衡分析", 8)
    r += 1
    be_items = [
        ("日固定成本(房租+人工+折旧)", "=B9+B10+B15", "#,##0.00"),
        ("综合毛利率", "=B7", "0.00%"),
        ("日盈亏平衡营业额", "=B22/B23", "#,##0.00"),
        ("安全边际率", "=(B4-B24)/B4", "0.00%"),
    ]
    for name, formula, fmt in be_items:
        apply_style(ws2, r, 1, name, font=BOLD_FONT)
        apply_style(ws2, r, 2, formula, number_format=fmt)
        r += 1

    # 条件格式
    ws2.conditional_formatting.add(
        f"B18:B18",
        CellIsRule(operator="lessThan", formula=["0"], fill=WARN_FILL, font=RED_FONT)
    )

    auto_width(ws2)

    # --- Sheet 3: 成本结构 ---
    ws3 = wb.create_sheet("成本结构")

    write_title(ws3, 1, 1, "利润分析表 - 成本结构", 8)

    r = 3
    write_section_header(ws3, r, 1, "成本构成", 8)
    r += 1
    struct_headers = ["成本项", "金额(元)", "占总成本%", "占营业额%", "行业基准%", "差异", "状态"]
    write_headers(ws3, r, struct_headers)
    r += 1
    cost_struct = [
        ("菜品成本", "='自动计算'!B5", 0.30), ("人工成本", "='自动计算'!B8", 0.20),
        ("房租", "='自动计算'!B9", 0.10), ("平台扣点", "='自动计算'!B11", 0.18),
        ("推广费", "='自动计算'!B12", 0.05), ("水电杂费", "='自动计算'!B10", 0.04),
        ("营销成本", "='自动计算'!B13", 0.03), ("损耗", "='自动计算'!B14", 0.02),
        ("折旧", "='自动计算'!B15", 0.02), ("其他", "='自动计算'!B16", 0.02),
    ]
    total_cost_cell = "'自动计算'!B17"
    total_rev_cell = "'自动计算'!B4"

    for name, amount_formula, bench in cost_struct:
        apply_style(ws3, r, 1, name, font=BOLD_FONT)
        apply_style(ws3, r, 2, amount_formula, number_format="#,##0.00")
        apply_style(ws3, r, 3, f"=IF({total_cost_cell}>0,B{r}/{total_cost_cell},0)", number_format="0.00%")
        apply_style(ws3, r, 4, f"=IF({total_rev_cell}>0,B{r}/{total_rev_cell},0)", number_format="0.00%")
        apply_style(ws3, r, 5, bench, number_format="0.00%")
        apply_style(ws3, r, 6, f"=E{r}-D{r}", number_format="0.00%")
        apply_style(ws3, r, 7, f'=IF(F{r}>0.03,"⚠ 超标","✓ 正常")', font=BOLD_FONT)
        r += 1

    ws3.conditional_formatting.add(f"G4:G{r-1}",
        CellIsRule(operator="equal", formula=['"⚠ 超标"'], fill=WARN_FILL, font=RED_FONT))

    auto_width(ws3)

    # --- Sheet 4: 分渠道利润 ---
    ws4 = wb.create_sheet("分渠道利润")

    write_title(ws4, 1, 1, "利润分析表 - 分渠道利润", 10)

    r = 3
    write_section_header(ws4, r, 1, "各渠道利润拆解", 10)
    r += 1
    ch_headers = ["渠道", "营业额", "食材成本", "包材", "平台扣点", "推广费",
                  "渠道毛利", "渠道毛利率%", "渠道净利", "评价"]
    write_headers(ws4, r, ch_headers)
    r += 1
    ch_names = ["堂食", "美团外卖", "饿了么", "京东外卖", "抖音团购", "大众点评团购"]
    for ch in ch_names:
        write_data_row(ws4, r, [ch, "", "", "", "", "", "", "", "", ""])
        r += 1

    auto_width(ws4)

    # --- Sheet 5: 问题判断 ---
    ws5 = wb.create_sheet("问题判断")

    write_title(ws5, 1, 1, "利润分析表 - 问题判断", 8)

    r = 3
    write_section_header(ws5, r, 1, "利润诊断", 8)
    r += 1
    diag_headers = ["诊断项", "判断标准", "当前值", "结果", "风险等级"]
    write_headers(ws5, r, diag_headers)
    r += 1
    diags = [
        ("净利率是否达标", "< 15%", "='自动计算'!B19", "=IF(C4<0.15,\"不达标\",\"达标\")", ""),
        ("食材成本率是否超标", "> 35%", "='自动计算'!B5/'自动计算'!B4", "=IF(C5>0.35,\"超标\",\"正常\")", ""),
        ("人工成本率是否超标", "> 22%", "='自动计算'!B8/'自动计算'!B4", "=IF(C6>0.22,\"超标\",\"正常\")", ""),
        ("是否盈利", "净利 < 0", "='自动计算'!B18", "=IF(C7<0,\"亏损！\",\"盈利\")", ""),
        ("房租占比是否过高", "> 15%", "='自动计算'!B9/'自动计算'!B4", "=IF(C8>0.15,\"偏高\",\"正常\")", ""),
        ("安全边际是否充足", "< 20%", "='自动计算'!B25", "=IF(C9<0.2,\"危险\",\"安全\")", ""),
    ]
    for item in diags:
        write_data_row(ws5, r, list(item))
        r += 1

    ws5.conditional_formatting.add(f"D4:D{r-1}",
        CellIsRule(operator="equal", formula=['"不达标"'], fill=WARN_FILL, font=RED_FONT))
    ws5.conditional_formatting.add(f"D4:D{r-1}",
        CellIsRule(operator="equal", formula=['"超标"'], fill=WARN_FILL, font=RED_FONT))
    ws5.conditional_formatting.add(f"D4:D{r-1}",
        CellIsRule(operator="equal", formula=['"亏损！"'], fill=WARN_FILL, font=RED_FONT))
    ws5.conditional_formatting.add(f"D4:D{r-1}",
        CellIsRule(operator="equal", formula=['"危险"'], fill=WARN_FILL, font=RED_FONT))
    ws5.conditional_formatting.add(f"D4:D{r-1}",
        CellIsRule(operator="equal", formula=['"达标"'], fill=GOOD_FILL, font=GREEN_FONT))

    auto_width(ws5)

    # --- Sheet 6: 执行建议 ---
    ws6 = wb.create_sheet("执行建议")

    write_title(ws6, 1, 1, "利润分析表 - 执行建议", 8)

    r = 3
    write_section_header(ws6, r, 1, "利润提升方案", 8)
    r += 1
    suggest_headers = ["提升方向", "具体措施", "预期效果", "执行难度", "负责人", "截止日期"]
    write_headers(ws6, r, suggest_headers)
    r += 1
    directions = [
        "提高客单价", "降低食材成本", "降低人工成本", "优化平台扣点",
        "减少推广浪费", "降低损耗", "增加高毛利品占比", "提高翻台率",
    ]
    for d in directions:
        write_data_row(ws6, r, [d, "", "", "", "", ""])
        r += 1

    auto_width(ws6)


# ============================================================
# 4. 库存订货表.xlsx
# ============================================================

def create_inventory_order(wb):
    """创建库存订货表模板"""
    # --- Sheet 1: 原始数据 ---
    ws = wb.active
    ws.title = "原始数据"

    write_title(ws, 1, 1, "库存订货表 - 原始数据", 13)

    r = 3
    write_section_header(ws, r, 1, "基本信息", 13)
    r += 1
    apply_style(ws, r, 1, "日期", font=BOLD_FONT)
    apply_style(ws, r, 2, datetime.now().strftime("%Y-%m-%d"))
    apply_style(ws, r, 5, "门店", font=BOLD_FONT)
    apply_style(ws, r, 6, "")
    apply_style(ws, r, 9, "填表人", font=BOLD_FONT)
    apply_style(ws, r, 10, "")
    r += 2

    write_section_header(ws, r, 1, "库存数据", 13)
    r += 1
    inv_headers = [
        "SKU编号", "品名", "规格单位", "当前库存", "近7日销量明细",
        "D-7", "D-6", "D-5", "D-4", "D-3", "D-2", "D-1(昨日)",
        "保质期(天)"
    ]
    write_headers(ws, r, inv_headers)
    # SKU 示例数据
    sample_skus = [
        ("SKU001", "冷冻鸡(半只)", "kg"),
        ("SKU002", "冷冻鸡翅中", "kg"),
        ("SKU003", "冷冻鸡腿肉", "kg"),
        ("SKU004", "炸粉", "kg"),
        ("SKU005", "韩式辣酱", "桶(5kg)"),
        ("SKU006", "芝士粉", "袋(1kg)"),
        ("SKU007", "包材(炸鸡盒)", "套"),
        ("SKU008", "腌制料", "kg"),
        ("SKU009", "年糕", "kg"),
        ("SKU010", "生菜", "kg"),
    ]
    r += 1
    for sku_id, name, unit in sample_skus:
        data = [sku_id, name, unit, ""] + [""] * 9
        write_data_row(ws, r, data)
        r += 1
    r += 1

    # 供应商信息
    write_section_header(ws, r, 1, "供应商信息", 13)
    r += 1
    supp_headers = ["供应商", "供应品类", "起订量", "配送周期(天)", "下单截止时间",
                    "单价", "联系方式", "", "", "", "", "", ""]
    write_headers(ws, r, supp_headers)
    r += 1
    suppliers = [
        ("大昌食品", "冷冻鸡肉类", "20kg", "1", "17:00"),
        ("美华调料", "酱料/炸粉", "100元", "2", "15:00"),
        ("力天包材", "包装材料", "500元", "2", "16:00"),
        ("金顺蔬菜", "蔬菜/年糕", "50元", "1", "18:00"),
    ]
    for s in suppliers:
        write_data_row(ws, r, list(s) + ["", "", "", "", "", "", "", ""])
        r += 1

    auto_width(ws)

    # --- Sheet 2: 自动计算 ---
    ws2 = wb.create_sheet("自动计算")

    write_title(ws2, 1, 1, "库存订货表 - 自动计算", 14)

    r = 3
    write_section_header(ws2, r, 1, "销量与订货计算", 14)
    r += 1
    calc_headers = [
        "品名", "单位", "当前库存", "近7日平均销量",
        "安全库存", "建议订货量", "订货后可用天数",
        "近7日最高销量", "近7日最低销量", "销量趋势",
        "供应商", "起订量", "配送周期", "下单截止"
    ]
    write_headers(ws2, r, calc_headers)

    r += 1
    for i, (sku_id, name, unit) in enumerate(sample_skus):
        src_row = 7 + i  # 原始数据行
        src_sheet = "'原始数据'"

        avg_formula = f"=AVERAGE({src_sheet}!F{src_row}:L{src_row})"
        max_formula = f"=MAX({src_sheet}!F{src_row}:L{src_row})"
        min_formula = f"=MIN({src_sheet}!F{src_row}:L{src_row})"

        data = [
            name, unit,
            f"={src_sheet}!D{src_row}",                # 当前库存
            avg_formula,                                # 近7日平均
            f"=D{r}*1.5",                              # 安全库存 = 平均×1.5
            f"=MAX(E{r}+D{r}*M{r}-C{r},0)",            # 建议订货量
            f"=(C{r}+F{r})/D{r}",                      # 可用天数
            max_formula, min_formula,
            f'=IF(H{r}>D{r}*1.3,"↑上升",IF(I{r}<D{r}*0.7,"↓下降","→平稳"))',
            "",  # 供应商
            "",  # 起订量
            "1", # 配送周期
            "",  # 下单截止
        ]
        write_data_row(ws2, r, data, [None]*14)
        r += 1

    auto_width(ws2)

    # --- Sheet 3: 风险预警 ---
    ws3 = wb.create_sheet("风险预警")

    write_title(ws3, 1, 1, "库存订货表 - 风险预警", 12)

    r = 3
    write_section_header(ws3, r, 1, "库存风险诊断", 12)
    r += 1
    risk_headers = [
        "品名", "当前库存", "可用天数", "缺货风险", "库存过高风险",
        "临期预警", "损耗预估(日)", "损耗金额(日)", "建议措施",
        "紧急程度", "", ""
    ]
    write_headers(ws3, r, risk_headers)

    r += 1
    for i, (sku_id, name, unit) in enumerate(sample_skus):
        calc_row = 5 + i
        src = f"'自动计算'"
        data = [
            name,
            f"={src}!C{calc_row}",
            f"={src}!G{calc_row}",
            f'=IF(D{r}<{src}!M{calc_row},"⚠ 缺货风险","✓ 安全")',
            f'=IF(D{r}>30,"⚠ 库存过高","✓ 正常")',
            "",  # 临期预警
            f"={src}!D{calc_row}*0.02",
            f"=G{r}*0",  # 损耗金额
            "",  # 建议
            "",  # 紧急程度
        ]
        write_data_row(ws3, r, data, [None]*12)
        r += 1

    ws3.conditional_formatting.add(
        f"D5:D{r-1}",
        CellIsRule(operator="equal", formula=['"⚠ 缺货风险"'], fill=WARN_FILL, font=RED_FONT)
    )
    ws3.conditional_formatting.add(
        f"E5:E{r-1}",
        CellIsRule(operator="equal", formula=['"⚠ 库存过高"'], fill=WARN_FILL, font=RED_FONT)
    )

    auto_width(ws3)

    # --- Sheet 4: 订货清单 ---
    ws4 = wb.create_sheet("订货清单")

    write_title(ws4, 1, 1, "库存订货表 - 订货清单", 10)

    r = 3
    write_section_header(ws4, r, 1, "本次需订货清单", 10)
    r += 1
    order_headers = ["序号", "品名", "规格", "供应商", "当前库存",
                     "建议订货量", "起订量", "实际订货量", "预计到货日", "备注"]
    write_headers(ws4, r, order_headers)
    r += 1
    for i, (sku_id, name, unit) in enumerate(sample_skus):
        calc_row = 5 + i
        src = f"'自动计算'"
        data = [
            i + 1, name, unit, "",
            f"={src}!C{calc_row}",
            f"={src}!F{calc_row}",
            f"=G{r}",  # 起订量引用实际订货量
            "",  # 实际订货量(手动填入)
            "",  # 预计到货日
            "",
        ]
        write_data_row(ws4, r, data)
        r += 1

    auto_width(ws4)

    # --- Sheet 5: 执行建议 ---
    ws5 = wb.create_sheet("执行建议")

    write_title(ws5, 1, 1, "库存订货表 - 执行建议", 8)

    r = 3
    write_section_header(ws5, r, 1, "订货行动清单", 8)
    r += 1
    todo_headers = ["序号", "事项", "负责人", "截止时间", "完成状态", "备注"]
    write_headers(ws5, r, todo_headers)
    r += 1
    todos = [
        "确认各供应商下单截止时间",
        "提交订货单给供应商",
        "确认到货时间",
        "更新库存台账",
        "标注临期商品优先使用",
        "更新安全库存参数",
    ]
    for i, todo in enumerate(todos, 1):
        write_data_row(ws5, r, [i, todo, "", "", "", ""])
        r += 1
    r += 1

    write_section_header(ws5, r, 1, "降损建议", 8)
    r += 1
    suggest_headers = ["问题", "原因分析", "改进措施", "预期效果", "负责人"]
    write_headers(ws5, r, suggest_headers)
    for _ in range(5):
        r += 1
        write_data_row(ws5, r, ["", "", "", "", ""])

    auto_width(ws5)


# ============================================================
# 5. 活动复盘表.xlsx
# ============================================================

def create_activity_review(wb):
    """创建活动复盘表模板"""
    # --- Sheet 1: 基本信息 ---
    ws = wb.active
    ws.title = "基本信息"

    write_title(ws, 1, 1, "活动复盘表 - 基本信息", 8)

    r = 3
    write_section_header(ws, r, 1, "活动概览", 8)
    r += 1
    info_items = [
        ("活动名称", ""), ("活动时间", ""), ("活动天数", ""),
        ("活动类型", "拉新/复购/清库存/冲单量/节庆"),
        ("活动预算(元)", ""), ("实际花费(元)", ""),
        ("负责人", ""), ("参与员工数", ""),
        ("商圈/季节背景", ""), ("竞品同期活动", ""),
    ]
    for i, (label, default) in enumerate(info_items):
        apply_style(ws, r + i, 1, label, font=BOLD_FONT)
        apply_style(ws, r + i, 2, default, alignment=LEFT)
        ws.merge_cells(start_row=r + i, start_column=2, end_row=r + i, end_column=8)
    r += len(info_items) + 1

    write_section_header(ws, r, 1, "活动内容", 8)
    r += 1
    content_headers = ["活动项", "内容描述", "原价", "活动价", "成本", "毛利率%", "限购条件", "备注"]
    write_headers(ws, r, content_headers)
    for _ in range(8):
        r += 1
        write_data_row(ws, r, ["", "", "", "", "", "", "", ""])
    r += 1

    write_section_header(ws, r, 1, "推广渠道", 8)
    r += 1
    promo_headers = ["渠道", "推广形式", "预算", "实际花费", "曝光量", "点击量", "转化数", "ROI"]
    write_headers(ws, r, promo_headers)
    for ch in ["美团推广", "饿了么推广", "抖音", "小红书", "微信群/朋友圈", "店内物料"]:
        r += 1
        write_data_row(ws, r, [ch, "", "", "", "", "", "", ""])

    auto_width(ws)

    # --- Sheet 2: 目标vs实际 ---
    ws2 = wb.create_sheet("目标vs实际")

    write_title(ws2, 1, 1, "活动复盘表 - 目标 vs 实际", 9)

    r = 3
    write_section_header(ws2, r, 1, "核心指标对比", 9)
    r += 1
    vs_headers = ["指标", "活动前基准", "活动目标", "活动实际", "目标达成率%",
                  "较基准提升%", "达标?", "亮点/问题", "备注"]
    write_headers(ws2, r, vs_headers)
    r += 1
    metrics = ["营业额(元)", "订单数", "客单价(元)", "新客数", "复购率%",
               "堂食营业额", "外卖营业额", "毛利率%", "净利(元)"]
    for m in metrics:
        write_data_row(ws2, r, [m, "", "", "", "", "", "", "", ""])
        # 达成率公式
        ws2.cell(row=r, column=5).value = f"=IF(C{r}>0,D{r}/C{r},0)"
        ws2.cell(row=r, column=5).number_format = "0.00%"
        # 达标判断
        ws2.cell(row=r, column=7).value = f'=IF(E{r}>=1,"✓ 达标","✗ 未达标")'
        r += 1

    ws2.conditional_formatting.add(f"G4:G{r-1}",
        CellIsRule(operator="equal", formula=['"✓ 达标"'], fill=GOOD_FILL, font=GREEN_FONT))
    ws2.conditional_formatting.add(f"G4:G{r-1}",
        CellIsRule(operator="equal", formula=['"✗ 未达标"'], fill=WARN_FILL, font=RED_FONT))

    auto_width(ws2)

    # --- Sheet 3: 成本核算 ---
    ws3 = wb.create_sheet("成本核算")

    write_title(ws3, 1, 1, "活动复盘表 - 成本核算", 8)

    r = 3
    write_section_header(ws3, r, 1, "活动成本明细", 8)
    r += 1
    cost_headers = ["成本项", "预算", "实际", "偏差", "偏差率%", "说明"]
    write_headers(ws3, r, cost_headers)
    r += 1
    cost_cats = ["让利成本(满减/折扣)", "推广费用", "物料费用", "人工增量", "其他"]
    for cat in cost_cats:
        write_data_row(ws3, r, [cat, "", "", "", "", ""])
        r += 1
    r += 1

    write_section_header(ws3, r, 1, "活动 ROI 计算", 8)
    r += 1
    roi_items = [
        ("活动总成本(元)", "=SUM(C5:C9)", "#,##0.00"),
        ("活动期间总营业额(元)", "", "#,##0.00"),
        ("活动期间毛利(元)", "", "#,##0.00"),
        ("非活动同期毛利基准(元)", "", "#,##0.00"),
        ("增量毛利(元)", "=B13-B14", "#,##0.00"),
        ("活动 ROI", "=B15/B11", "0.0"),
        ("ROI 评价", '=IF(B16>=3,"优秀(≥3)",IF(B16>=1.5,"合格(1.5-3)","差(<1.5，需停)"))', None),
    ]
    for i, (label, formula, fmt) in enumerate(roi_items):
        row = r + i
        apply_style(ws3, row, 1, label, font=BOLD_FONT)
        apply_style(ws3, row, 2, formula, font=BOLD_FONT, number_format=fmt)

    ws3.conditional_formatting.add("B17:B17",
        CellIsRule(operator="containsText", formula=['"优秀"'], fill=GOOD_FILL, font=GREEN_FONT))
    ws3.conditional_formatting.add("B17:B17",
        CellIsRule(operator="containsText", formula=['"差"'], fill=WARN_FILL, font=RED_FONT))

    auto_width(ws3)

    # --- Sheet 4: 问题判断 ---
    ws4 = wb.create_sheet("问题判断")

    write_title(ws4, 1, 1, "活动复盘表 - 问题判断", 8)

    r = 3
    write_section_header(ws4, r, 1, "活动问题诊断", 8)
    r += 1
    diag_headers = ["诊断项", "判断标准", "实际情况", "结果", "影响程度"]
    write_headers(ws4, r, diag_headers)
    r += 1
    diags = [
        ("活动ROI是否达标", "ROI ≥ 1.5", "", "", ""),
        ("目标达成率", "≥ 80%", "", "", ""),
        ("有无差评集中爆发", "活动差评 > 日常2倍", "", "", ""),
        ("出餐是否出现拥堵", "出餐时间 > 15min", "", "", ""),
        ("库存是否充足", "无断货", "", "", ""),
        ("员工是否能承受", "无超负荷投诉", "", "", ""),
        ("竞品是否有跟进", "竞品同期活动", "", "", ""),
    ]
    for item in diags:
        write_data_row(ws4, r, list(item))
        r += 1

    auto_width(ws4)

    # --- Sheet 5: 改进建议 ---
    ws5 = wb.create_sheet("改进建议")

    write_title(ws5, 1, 1, "活动复盘表 - 改进建议与下次计划", 8)

    r = 3
    write_section_header(ws5, r, 1, "做得好的（下次保留）", 8)
    r += 1
    for _ in range(5):
        apply_style(ws5, r, 1, "", alignment=LEFT,
                    font=NORMAL_FONT)
        ws5.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
        ws5.row_dimensions[r].height = 25
        r += 1
    r += 1

    write_section_header(ws5, r, 1, "需要改进的（下次优化）", 8)
    r += 1
    improve_headers = ["问题", "原因", "改进方案", "责任人", "完成时间", "优先级"]
    write_headers(ws5, r, improve_headers)
    for _ in range(8):
        r += 1
        write_data_row(ws5, r, ["", "", "", "", "", ""])
    r += 1

    write_section_header(ws5, r, 1, "下次活动计划", 8)
    r += 1
    plan_headers = ["活动方向", "预期时间", "预算", "预期ROI", "负责人", "备注"]
    write_headers(ws5, r, plan_headers)
    for _ in range(5):
        r += 1
        write_data_row(ws5, r, ["", "", "", "", "", ""])

    auto_width(ws5)


# ============================================================
# 主函数
# ============================================================

TEMPLATES = {
    "每日营业日报.xlsx": create_daily_report,
    "差评申诉台账.xlsx": create_appeal_tracker,
    "利润分析表.xlsx": create_profit_analysis,
    "库存订货表.xlsx": create_inventory_order,
    "活动复盘表.xlsx": create_activity_review,
}


def create_all_templates(output_dir: str = None):
    """生成所有模板"""
    if output_dir is None:
        script_dir = os.path.dirname(os.path.abspath(__file__))
        output_dir = os.path.join(
            os.path.dirname(script_dir), "templates", "excel"
        )

    os.makedirs(output_dir, exist_ok=True)

    created = []
    for filename, creator in TEMPLATES.items():
        filepath = os.path.join(output_dir, filename)
        print(f"  正在创建: {filename} ...", end=" ")

        wb = Workbook()
        creator(wb)
        wb.save(filepath)
        print(f"✓ ({os.path.getsize(filepath):,} bytes)")
        created.append(filepath)

    return created


if __name__ == "__main__":
    print("=" * 50)
    print("  餐饮运营 WPS 表格模板生成器")
    print("=" * 50)
    print()

    files = create_all_templates()

    print()
    print(f"  完成！共生成 {len(files)} 个 .xlsx 模板文件")
    print(f"  输出目录：{os.path.dirname(files[0])}")
    print()
    print("  用 WPS 打开任意 .xlsx 文件即可使用")
    print("  - 填写 原始数据 区域的数据")
    print("  - 自动计算 和 运营分析 区域会自动更新")
    print("  - 问题判断 区域会自动标红异常")
    print("  - 执行建议 区域指导下一步行动")
