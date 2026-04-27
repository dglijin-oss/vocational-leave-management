#!/usr/bin/env python3
"""
中职学生请假不到校统计表生成脚本
用法：python generate_leave_form.py --output 输出路径 [--name 学生姓名] [--reason 原因] [--destination 去向] [--type 类型] [--dept 系部] [--class 班级] [--teacher 班主任] [--phone 学生电话] [--parent 家长姓名] [--parent-phone 家长电话] [--address 家庭地址] [--start 开始日期] [--end 回校日期]
"""
import argparse
import datetime
import sys
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Alignment, Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

def generate_form(args):
    today = datetime.date.today()
    date_str = today.strftime("%Y年%-m月%-d日")

    wb = Workbook()
    ws = wb.active
    ws.title = "学生不到校统计表"

    # 颜色
    green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    yellow_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
    header_font = Font(bold=True, size=11)
    merge_font = Font(bold=True, size=14)

    # Row 1: Title
    ws.merge_cells("A1:Q1")
    cell = ws["A1"]
    cell.value = f"                                                 每周日、周三学生不到校统计表     统计时间：{date_str}"
    cell.font = merge_font
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    # Row 2: Instructions
    ws.merge_cells("A2:Q2")
    cell = ws["A2"]
    cell.value = (
        "说明：1.各班每周日晚、周三上午填报学生《人数统计表》，班主任落实《学生不到校统计表》\n"
        "2.各系部每周一上午10:30、周三下午16:00提交政教处\n"
        "3.绿色底色列为固定选项，请从下拉菜单中选择\n"
        "4.黄色底色列为重点填写项，请按实际情况详细填写\n"
        "5.最近一次与学生/家长联系情况记录，务必记录：联系时间、联系途径、联系人、去向确认等"
    )
    cell.font = Font(size=10)
    cell.alignment = Alignment(wrap_text=True, vertical='top')
    ws.row_dimensions[2].height = 80

    # Row 3: Headers
    headers = [
        "序号", "系部", "专业班级", "班主任", "学生姓名",
        "不到校类型", "不到校原因", "去向",
        "不到校开始时间（连续请假的从第一天开始写 格式：XX年X月X日）",
        "回校时间（XX年X月X日）",
        "最近一次与学生/家长联系情况记录（联系时间、途径、联系人、去向确认等）",
        "学生电话", "家长姓名", "家长电话", "家庭地址", "备注"
    ]

    for col_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=3, column=col_idx, value=h)
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    ws.row_dimensions[3].height = 60

    # Row 4: Data
    start_date = args.start if args.start else today.strftime("%Y年%-m月%-d日")
    contact_record = f"{date_str}电话与家长确认去向"
    
    data = [
        1,
        args.dept or "汽车工程",
        args.class_name or "汽修2502",
        args.teacher or "盘桢焱",
        args.name or "",
        args.type or "请假（三天内，含三日）",
        args.reason or "",
        args.destination or "请假居家",
        start_date,
        args.end or "",
        contact_record,
        args.phone or "",
        args.parent or "",
        args.parent_phone or "",
        args.address or "",
        args.remarks or ""
    ]

    for col_idx, val in enumerate(data, 1):
        cell = ws.cell(row=4, column=col_idx, value=val)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        # 绿色列
        if col_idx in [2, 6, 8]:
            cell.fill = green_fill
        # 黄色列
        if col_idx in [3, 5, 7, 9, 10, 11]:
            cell.fill = yellow_fill

    # 空行 5-24
    for row in range(5, 24):
        ws.cell(row=row, column=1, value=row - 3).alignment = Alignment(horizontal='center', vertical='center')
        for col in [2, 6, 8]:
            c = ws.cell(row=row, column=col)
            c.fill = green_fill
            c.alignment = Alignment(horizontal='center', vertical='center')
        for col in [3, 5, 7, 9, 10, 11]:
            c = ws.cell(row=row, column=col)
            c.fill = yellow_fill

    # 数据验证
    dv1 = DataValidation(type="list", formula1='"智能制造,信息商贸,汽车工程,文化旅游,综合高中"', allow_blank=True)
    ws.add_data_validation(dv1)
    dv1.add("B4:B23")

    dv2 = DataValidation(type="list", formula1='"请假（三天内，含三日）,请假（三天以上）,实习,停学,休学,走读生（周日晚不到校）,辍学犹豫期,缺席（无正当理由不到校）"', allow_blank=True)
    ws.add_data_validation(dv2)
    dv2.add("F4:F23")

    dv3 = DataValidation(type="list", formula1='"请假居家,外出务工,在社会游荡,不明去向且无法取得联系"', allow_blank=True)
    ws.add_data_validation(dv3)
    dv3.add("H4:H23")

    # 列宽
    col_widths = {
        1: 6, 2: 12, 3: 12, 4: 10, 5: 10,
        6: 18, 7: 18, 8: 14,
        9: 20, 10: 16, 11: 35,
        12: 14, 13: 10, 14: 14, 15: 28, 16: 10
    }
    for col, w in col_widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w

    # Sheet2: 参考
    ws2 = wb.create_sheet("Sheet2")
    ws2.cell(row=1, column=1, value="系部")
    ws2.cell(row=1, column=2, value="不到校类型")
    ws2.cell(row=1, column=3, value="去向")
    ws2.cell(row=2, column=1, value="智能制造")
    ws2.cell(row=2, column=2, value="请假（三天内，含三日）")
    ws2.cell(row=2, column=3, value="请假居家")
    ws2.cell(row=3, column=2, value="请假（三天以上）")
    ws2.cell(row=3, column=3, value="外出务工")
    ws2.cell(row=4, column=2, value="实习")
    ws2.cell(row=4, column=3, value="在社会游荡")
    ws2.cell(row=5, column=2, value="停学")
    ws2.cell(row=6, column=2, value="休学")
    ws2.cell(row=7, column=2, value="走读生（周日晚不到校）")
    ws2.cell(row=8, column=2, value="辍学犹豫期")
    ws2.cell(row=9, column=2, value="缺席（无正当理由不到校）")

    output = args.output or f"/tmp/17.2学生（{args.class_name or '汽修2502'}）不到校统计表（{date_str}）.xlsx"
    wb.save(output)
    print(f"✅ 已生成: {output}")

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="生成中职学生请假不到校统计表")
    parser.add_argument("--output", "-o", help="输出路径")
    parser.add_argument("--name", "-n", help="学生姓名")
    parser.add_argument("--reason", "-r", help="不到校原因")
    parser.add_argument("--destination", "-d", help="去向")
    parser.add_argument("--type", "-t", help="不到校类型")
    parser.add_argument("--dept", help="系部")
    parser.add_argument("--class-name", "-c", help="专业班级")
    parser.add_argument("--teacher", help="班主任")
    parser.add_argument("--phone", help="学生电话")
    parser.add_argument("--parent", help="家长姓名")
    parser.add_argument("--parent-phone", help="家长电话")
    parser.add_argument("--address", help="家庭地址")
    parser.add_argument("--start", "-s", help="开始日期")
    parser.add_argument("--end", "-e", help="回校日期")
    parser.add_argument("--remarks", help="备注")
    args = parser.parse_args()
    generate_form(args)
