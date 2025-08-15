import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule
from openpyxl.chart import LineChart, Reference
from openpyxl.utils.dataframe import dataframe_to_rows
import numpy as np
from datetime import datetime, timedelta

# 读取CSV数据
df = pd.read_csv('fitnexx.csv', encoding='utf-8')

# 添加日期列
start_date = datetime(2024, 9, 15)
date_list = []
for _, row in df.iterrows():
    day_num = row['天数']
    current_date = start_date + timedelta(days=day_num-1)
    date_list.append(current_date.strftime('%m月%d日'))

df.insert(0, '日期', date_list)

# 创建Excel工作簿
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "健身训练计划"

# 将数据写入工作表
for r in dataframe_to_rows(df, index=False, header=True):
    ws.append(r)

# 合并相同天数的单元格
day_ranges = {}
for i, day in enumerate(df['天数'], start=2):  # 从第2行开始（跳过标题行）
    if day not in day_ranges:
        day_ranges[day] = [i, i]
    else:
        day_ranges[day][1] = i

# 执行合并操作
for day, (start_row, end_row) in day_ranges.items():
    if start_row != end_row:  # 只有当有多行时才合并
        # 合并日期列（A列）
        ws.merge_cells(f'A{start_row}:A{end_row}')
        # 合并天数列（B列）
        ws.merge_cells(f'B{start_row}:B{end_row}')
        # 设置合并单元格的对齐方式
        ws[f'A{start_row}'].alignment = Alignment(horizontal='center', vertical='center')
        ws[f'B{start_row}'].alignment = Alignment(horizontal='center', vertical='center')

# 为完成打勾列（G列）添加下拉选项
from openpyxl.worksheet.datavalidation import DataValidation

# 创建下拉选项数据验证
dv = DataValidation(type="list", formula1='"✓,✗"', allow_blank=True)
dv.error ='您的输入不在允许范围内'
dv.errorTitle = '无效输入'
dv.prompt = '请选择完成状态'
dv.promptTitle = '选择提示'

# 将数据验证应用到G列（完成打勾列）
ws.add_data_validation(dv)
dv.add(f'G2:G{len(df)+1}')

# 添加自动完成公式到H列（自动完成列，因为添加了日期列所以向后移一列）
for row in range(2, len(df) + 2):  # 从第2行开始（跳过标题行）
    # 如果G列（完成打勾列）选择了✓，则显示1，否则显示0
    ws[f'H{row}'] = f'=IF(G{row}="✓",1,0)'

# 创建每日完成率统计表
stats_start_row = len(df) + 4
ws[f'A{stats_start_row}'] = "每日完成率统计"
ws[f'A{stats_start_row}'].font = Font(bold=True, size=14)

# 计算每天的完成率
days = df['天数'].unique()
for i, day in enumerate(days):
    row_num = stats_start_row + 2 + i
    ws[f'A{row_num}'] = f"第{day}天"
    
    # 计算该天所有动作的完成率
    day_rows = df[df['天数'] == day].index + 2  # +2因为Excel从1开始且有标题行
    if len(day_rows) > 0:
        start_row = day_rows[0]
        end_row = day_rows[-1]
        ws[f'B{row_num}'] = f'=ROUND(AVERAGE(H{start_row}:H{end_row})*100,1)'
        ws[f'C{row_num}'] = f'=B{row_num}&"%"'

# 添加总完成率
total_row = stats_start_row + 2 + len(days) + 1
ws[f'A{total_row}'] = "总完成率"
ws[f'A{total_row}'].font = Font(bold=True)
ws[f'B{total_row}'] = f'=ROUND(AVERAGE(H2:H{len(df)+1})*100,1)'
ws[f'C{total_row}'] = f'=B{total_row}&"%"'

# 设置列宽
column_widths = [8, 12, 20, 12, 15, 12, 15, 10]
for i, width in enumerate(column_widths, 1):
    ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = width

# 设置标题行样式
for col in range(1, 9):
    cell = ws.cell(row=1, column=col)
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    cell.alignment = Alignment(horizontal="center", vertical="center")

# 添加条件格式化 - 自动完成列
green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

# 为自动完成列添加条件格式
ws.conditional_formatting.add(f'H2:H{len(df)+1}',
                             CellIsRule(operator='equal', formula=['1'], fill=green_fill))
ws.conditional_formatting.add(f'H2:H{len(df)+1}',
                             CellIsRule(operator='equal', formula=['0'], fill=red_fill))

# 为完成率添加数据条
from openpyxl.formatting.rule import DataBarRule
data_bar_rule = DataBarRule(start_type='min', start_value=0, end_type='max', end_value=100,
                           color="5B9BD5", showValue=True, minLength=None, maxLength=None)
ws.conditional_formatting.add(f'B{stats_start_row+2}:B{total_row}', data_bar_rule)

# 创建趋势图工作表
ws_chart = wb.create_sheet("完成率趋势图")

# 准备图表数据
chart_data = []
for day in days:
    day_rows = df[df['天数'] == day].index + 2
    if len(day_rows) > 0:
        start_row = day_rows[0]
        end_row = day_rows[-1]
        chart_data.append([f"第{day}天", f"=ROUND(AVERAGE('健身训练计划'!H{start_row}:H{end_row})*100,1)"])

# 写入图表数据
ws_chart['A1'] = "天数"
ws_chart['B1'] = "完成率(%)"
for i, (day, formula) in enumerate(chart_data, 2):
    ws_chart[f'A{i}'] = day
    ws_chart[f'B{i}'] = formula

# 创建折线图
chart = LineChart()
chart.title = "15天健身完成率趋势"
chart.style = 13
chart.x_axis.title = '训练天数'
chart.y_axis.title = '完成率(%)'

data = Reference(ws_chart, min_col=2, min_row=1, max_row=len(days)+1, max_col=2)
cats = Reference(ws_chart, min_col=1, min_row=2, max_row=len(days)+1)
chart.add_data(data, titles_from_data=True)
chart.set_categories(cats)

ws_chart.add_chart(chart, "D2")

# 创建日历视图工作表
calendar_ws = wb.create_sheet("日历视图")
calendar_ws['A1'] = '健身训练日历 - 完成率可视化'
calendar_ws['A1'].font = Font(bold=True, size=16)

# 创建日历标题
start_date = datetime(2024, 9, 15)
calendar_ws['A3'] = '2024年9月健身日历'
calendar_ws['A3'].font = Font(bold=True, size=14)

# 创建星期标题
weekdays = ['周日', '周一', '周二', '周三', '周四', '周五', '周六']
for i, day in enumerate(weekdays, start=1):
    calendar_ws.cell(row=5, column=i, value=day)
    calendar_ws.cell(row=5, column=i).font = Font(bold=True)
    calendar_ws.cell(row=5, column=i).alignment = Alignment(horizontal='center')

# 计算9月15日是星期几（0=周一，6=周日）
first_day_weekday = start_date.weekday()  # 0=周一
first_day_weekday = (first_day_weekday + 1) % 7  # 转换为0=周日

# 填充日历
current_row = 6
current_col = first_day_weekday + 1

for day in range(1, 16):  # 15天训练计划
    current_date = start_date + timedelta(days=day-1)
    day_of_month = current_date.day
    
    # 创建单元格内容：日期 + 完成率
    cell = calendar_ws.cell(row=current_row, column=current_col)
    
    # 计算该天的完成率
    day_rows = [i+2 for i, d in enumerate(df['天数']) if d == day]
    if day_rows:
        start_row = min(day_rows)
        end_row = max(day_rows)
        # 设置公式显示日期和完成率
        cell.value = f"{day_of_month}日\n第{day}天"
        # 在下一行显示完成率 - 使用数值格式便于条件格式化
        rate_cell = calendar_ws.cell(row=current_row+1, column=current_col)
        rate_cell.value = f'=ROUND(AVERAGE(\'健身训练计划\'!H{start_row}:H{end_row})*100,1)'
        rate_cell.number_format = '0.0"%"'  # 设置数字格式显示百分号
        rate_cell.alignment = Alignment(horizontal='center')
        rate_cell.font = Font(size=10)
    else:
        cell.value = f"{day_of_month}日\n休息"
    
    cell.alignment = Alignment(horizontal='center', vertical='center')
    cell.font = Font(bold=True)
    
    # 设置单元格大小
    calendar_ws.row_dimensions[current_row].height = 30
    calendar_ws.row_dimensions[current_row+1].height = 20
    calendar_ws.column_dimensions[chr(64+current_col)].width = 12
    
    # 移动到下一个位置
    current_col += 1
    if current_col > 7:  # 换行
        current_col = 1
        current_row += 2

# 为日历添加条件格式化
# 高完成率（75%以上）- 绿色
high_completion = PatternFill(start_color="90EE90", end_color="90EE90", fill_type="solid")
# 中等完成率（50-75%）- 黄色
medium_completion = PatternFill(start_color="FFFF99", end_color="FFFF99", fill_type="solid")
# 低完成率（50%以下）- 红色
low_completion = PatternFill(start_color="FFB6C1", end_color="FFB6C1", fill_type="solid")

# 应用条件格式到完成率单元格
for row in range(7, current_row, 2):  # 只对完成率行应用格式
    for col in range(1, 8):
        cell = calendar_ws.cell(row=row, column=col)
        if cell.value and '=' in str(cell.value):
            # 为完成率单元格添加条件格式化
            calendar_ws.conditional_formatting.add(f'{chr(64+col)}{row}',
                CellIsRule(operator='greaterThanOrEqual', formula=['75'], fill=high_completion))
            calendar_ws.conditional_formatting.add(f'{chr(64+col)}{row}',
                CellIsRule(operator='between', formula=['50', '75'], fill=medium_completion))
            calendar_ws.conditional_formatting.add(f'{chr(64+col)}{row}',
                CellIsRule(operator='lessThan', formula=['50'], fill=low_completion))
        
        # 为所有日历单元格添加边框
        if calendar_ws.cell(row=row-1, column=col).value:
            thin_border = Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
            calendar_ws.cell(row=row-1, column=col).border = thin_border
            cell.border = thin_border

# 添加图例
legend_row = current_row + 2
calendar_ws[f'A{legend_row}'] = '图例：'
calendar_ws[f'A{legend_row}'].font = Font(bold=True)
calendar_ws[f'A{legend_row+1}'] = '绿色：完成率≥75%'
calendar_ws[f'A{legend_row+1}'].fill = high_completion
calendar_ws[f'A{legend_row+2}'] = '黄色：完成率50-75%'
calendar_ws[f'A{legend_row+2}'].fill = medium_completion
calendar_ws[f'A{legend_row+3}'] = '红色：完成率<50%'
calendar_ws[f'A{legend_row+3}'].fill = low_completion

# 添加使用说明工作表
ws_guide = wb.create_sheet("使用说明")
guide_text = [
    ["健身训练管理系统使用说明", ""],
    ["", ""],
    ["1. 打卡方式：", ""],
    ["   - 在'实际完成'列记录真实完成情况", ""],
    ["   - 在'完成打勾'列选择✓或✗标记完成状态", ""],
    ["   - '自动完成'列会自动显示1(完成)或0(未完成)", ""],
    ["", ""],
    ["2. 自动统计功能：", ""],
    ["   - 每日完成率自动计算", ""],
    ["   - 总完成率实时更新", ""],
    ["   - 完成率用数据条可视化显示", ""],
    ["", ""],
    ["3. 可视化反馈：", ""],
    ["   - 绿色：已完成动作", ""],
    ["   - 红色：未完成动作", ""],
    ["   - 趋势图显示15天完成率变化", ""],
    ["   - 日历视图按颜色显示每日完成情况", ""],
    ["", ""],
    ["4. 建议：", ""],
    ["   - 每天训练后及时打卡", ""],
    ["   - 定期查看趋势图了解进步情况", ""],
    ["   - 根据完成率调整训练强度", ""],
    ["   - 使用日历视图快速了解整体进度", ""]
]

for i, (text1, text2) in enumerate(guide_text, 1):
    ws_guide[f'A{i}'] = text1
    ws_guide[f'B{i}'] = text2
    if "使用说明" in text1:
        ws_guide[f'A{i}'].font = Font(bold=True, size=16)
    elif text1.startswith(("1.", "2.", "3.", "4.")):
        ws_guide[f'A{i}'].font = Font(bold=True, size=12)

# 设置使用说明工作表列宽
ws_guide.column_dimensions['A'].width = 40
ws_guide.column_dimensions['B'].width = 20

# 保存文件
wb.save('健身训练管理系统.xlsx')
print("Excel健身训练管理系统已生成完成！")
print("\n功能特点：")
print("- 自动完成状态判断")
print("- 每日完成率统计")
print("- 颜色高亮显示")
print("- 完成率数据条")
print("- 15天趋势图")
print("- 详细使用说明")