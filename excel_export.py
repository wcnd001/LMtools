# -*- coding: utf-8 -*-
"""LMtools v0.1.8 Excel、XLS 和 CSV 导出模块。"""

import csv
import os
from datetime import timedelta

from schedule import is_workday, parse_date


PRODUCT_COLORS = [
    "FFF2CC",
    "DDEBF7",
    "E2F0D9",
    "FCE4D6",
    "E4DFEC",
    "DDEBF7",
    "F4CCCC",
    "D9EAD3",
]

WEEKDAY_TEXT = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]


def _date_range(start_day, end_day):
    current = start_day
    while current <= end_day:
        yield current
        current += timedelta(days=1)


def _build_cell_map(schedule_result):
    cell_map = {}
    product_index = {}
    for index, product in enumerate(schedule_result.get("products", [])):
        product_index[product["product_id"]] = index
        for assignment in product.get("assignments", []):
            for day_text in assignment.get("dates", []):
                cell_map[(assignment["station"], day_text)] = {
                    "product_id": product["product_id"],
                    "model": product["model"],
                    "quantity": product["quantity"],
                    "operation": assignment.get("operation", ""),
                    "operator": assignment.get("operator", ""),
                    "color_index": index,
                }
    return cell_map, product_index


def _cell_text(cell_data):
    if not cell_data:
        return ""
    lines = [
        str(cell_data.get("model", "")),
        str(cell_data.get("operation", "")),
        "{}件".format(cell_data.get("quantity", "")),
        str(cell_data.get("operator", "")),
    ]
    return "\n".join(lines)


def _header_text(day, workday):
    text = "{}\n{}".format(day.strftime("%m-%d"), WEEKDAY_TEXT[day.weekday()])
    if not workday:
        text += "\n休息"
    return text


def export_plan(file_path, schedule_result, config, source_products):
    extension = os.path.splitext(file_path)[1].lower()
    if extension == ".xlsx":
        _export_xlsx(file_path, schedule_result, config, source_products)
    elif extension == ".xls":
        _export_xls(file_path, schedule_result, config, source_products)
    elif extension == ".csv":
        _export_csv(file_path, schedule_result, config)
    else:
        raise ValueError("仅支持导出 .xlsx、.xls 或 .csv 文件")


def _export_xlsx(file_path, schedule_result, config, source_products):
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils import get_column_letter
    except ImportError:
        raise ImportError("缺少 openpyxl，请先安装 requirements.txt 中的依赖")

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "生产计划表"

    start_day = parse_date(schedule_result["plan_start"])
    end_day = parse_date(schedule_result["display_end"])
    calendar_overrides = dict(config.get("calendar_overrides", {}))
    dates = list(_date_range(start_day, end_day))
    cell_map, _ = _build_cell_map(schedule_result)

    thin_side = Side(style="thin", color="808080")
    border = Border(
        left=thin_side,
        right=thin_side,
        top=thin_side,
        bottom=thin_side,
    )
    center = Alignment(
        horizontal="center",
        vertical="center",
        wrap_text=True,
    )
    rest_fill = PatternFill("solid", fgColor="D9D9D9")
    header_fill = PatternFill("solid", fgColor="B4C6E7")

    worksheet.cell(row=1, column=1, value="工位号")
    worksheet.cell(row=1, column=1).fill = header_fill
    worksheet.cell(row=1, column=1).font = Font(bold=True)
    worksheet.cell(row=1, column=1).alignment = center
    worksheet.cell(row=1, column=1).border = border

    for column_index, day in enumerate(dates, start=2):
        workday = is_workday(day, calendar_overrides)
        cell = worksheet.cell(
            row=1,
            column=column_index,
            value=_header_text(day, workday),
        )
        cell.font = Font(bold=True)
        cell.alignment = center
        cell.border = border
        cell.fill = header_fill if workday else rest_fill
        worksheet.column_dimensions[get_column_letter(column_index)].width = 15

    station_count = int(schedule_result["station_count"])
    for station_number in range(1, station_count + 1):
        row_index = station_number + 1
        station_cell = worksheet.cell(
            row=row_index,
            column=1,
            value="工位{}".format(station_number),
        )
        station_cell.font = Font(bold=True)
        station_cell.alignment = center
        station_cell.border = border
        station_cell.fill = header_fill
        worksheet.row_dimensions[row_index].height = 66

        for column_index, day in enumerate(dates, start=2):
            day_text = day.strftime("%Y-%m-%d")
            workday = is_workday(day, calendar_overrides)
            cell_data = cell_map.get((station_number, day_text))
            cell = worksheet.cell(
                row=row_index,
                column=column_index,
                value=_cell_text(cell_data),
            )
            cell.alignment = center
            cell.border = border
            if not workday:
                cell.fill = rest_fill
            elif cell_data:
                color = PRODUCT_COLORS[
                    cell_data["color_index"] % len(PRODUCT_COLORS)
                ]
                cell.fill = PatternFill("solid", fgColor=color)

    worksheet.column_dimensions["A"].width = 11
    worksheet.freeze_panes = "B2"
    worksheet.sheet_view.showGridLines = False
    worksheet.page_setup.orientation = "landscape"
    worksheet.page_setup.fitToWidth = 1
    worksheet.page_setup.fitToHeight = 0
    worksheet.print_title_rows = "1:1"
    worksheet.print_title_cols = "A:A"

    data_sheet = workbook.create_sheet("产品计划数据")
    data_headers = [
        "顺序",
        "产品型号",
        "计划件数",
        "持续天数",
        "工位数量",
        "最早开始日期",
        "交付日期",
        "实际开始日期",
        "实际完成日期",
        "备注",
    ]
    for column_index, header in enumerate(data_headers, start=1):
        cell = data_sheet.cell(row=1, column=column_index, value=header)
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.alignment = center
        cell.border = border

    result_by_id = {
        item["product_id"]: item
        for item in schedule_result.get("products", [])
    }
    for row_index, product in enumerate(source_products, start=2):
        result = result_by_id.get(product.get("id", ""), {})
        values = [
            row_index - 1,
            product.get("model", ""),
            product.get("quantity", ""),
            product.get("duration", ""),
            product.get("station_count", ""),
            product.get("earliest_start", ""),
            product.get("due_date", ""),
            result.get("start_date", ""),
            result.get("end_date", ""),
            product.get("notes", ""),
        ]
        for column_index, value in enumerate(values, start=1):
            cell = data_sheet.cell(
                row=row_index,
                column=column_index,
                value=value,
            )
            cell.alignment = center
            cell.border = border

    widths = [8, 16, 10, 10, 10, 14, 14, 14, 14, 24]
    for column_index, width in enumerate(widths, start=1):
        data_sheet.column_dimensions[get_column_letter(column_index)].width = width
    data_sheet.freeze_panes = "A2"

    workbook.save(file_path)


def _export_xls(file_path, schedule_result, config, source_products):
    try:
        import xlwt
    except ImportError:
        raise ImportError("缺少 xlwt，请先安装 requirements.txt 中的依赖")

    start_day = parse_date(schedule_result["plan_start"])
    end_day = parse_date(schedule_result["display_end"])
    calendar_overrides = dict(config.get("calendar_overrides", {}))
    dates = list(_date_range(start_day, end_day))
    if len(dates) + 1 > 256:
        raise ValueError(".xls 最多支持 256 列，请缩短计划周期或改用 .xlsx")

    workbook = xlwt.Workbook(encoding="utf-8")
    worksheet = workbook.add_sheet("生产计划表")
    cell_map, _ = _build_cell_map(schedule_result)

    header_style = xlwt.easyxf(
        "font: bold on; align: horiz center, vert center, wrap on; "
        "borders: left thin, right thin, top thin, bottom thin; "
        "pattern: pattern solid, fore_colour ice_blue;"
    )
    rest_style = xlwt.easyxf(
        "align: horiz center, vert center, wrap on; "
        "borders: left thin, right thin, top thin, bottom thin; "
        "pattern: pattern solid, fore_colour gray25;"
    )
    normal_style = xlwt.easyxf(
        "align: horiz center, vert center, wrap on; "
        "borders: left thin, right thin, top thin, bottom thin;"
    )
    product_styles = [
        xlwt.easyxf(
            "align: horiz center, vert center, wrap on; "
            "borders: left thin, right thin, top thin, bottom thin; "
            "pattern: pattern solid, fore_colour {};".format(color)
        )
        for color in [
            "light_yellow",
            "light_blue",
            "light_green",
            "light_orange",
            "lavender",
            "rose",
        ]
    ]

    worksheet.write(0, 0, "工位号", header_style)
    worksheet.col(0).width = 11 * 256

    for column_index, day in enumerate(dates, start=1):
        workday = is_workday(day, calendar_overrides)
        worksheet.write(
            0,
            column_index,
            _header_text(day, workday),
            header_style if workday else rest_style,
        )
        worksheet.col(column_index).width = 15 * 256

    station_count = int(schedule_result["station_count"])
    for station_number in range(1, station_count + 1):
        row_index = station_number
        worksheet.write(
            row_index,
            0,
            "工位{}".format(station_number),
            header_style,
        )
        worksheet.row(row_index).height_mismatch = True
        worksheet.row(row_index).height = 66 * 20

        for column_index, day in enumerate(dates, start=1):
            day_text = day.strftime("%Y-%m-%d")
            workday = is_workday(day, calendar_overrides)
            cell_data = cell_map.get((station_number, day_text))
            style = normal_style
            if not workday:
                style = rest_style
            elif cell_data:
                style = product_styles[
                    cell_data["color_index"] % len(product_styles)
                ]
            worksheet.write(
                row_index,
                column_index,
                _cell_text(cell_data),
                style,
            )

    data_sheet = workbook.add_sheet("产品计划数据")
    data_headers = [
        "顺序",
        "产品型号",
        "计划件数",
        "持续天数",
        "工位数量",
        "最早开始日期",
        "交付日期",
        "实际开始日期",
        "实际完成日期",
        "备注",
    ]
    for column_index, header in enumerate(data_headers):
        data_sheet.write(0, column_index, header, header_style)

    result_by_id = {
        item["product_id"]: item
        for item in schedule_result.get("products", [])
    }
    for row_index, product in enumerate(source_products, start=1):
        result = result_by_id.get(product.get("id", ""), {})
        values = [
            row_index,
            product.get("model", ""),
            product.get("quantity", ""),
            product.get("duration", ""),
            product.get("station_count", ""),
            product.get("earliest_start", ""),
            product.get("due_date", ""),
            result.get("start_date", ""),
            result.get("end_date", ""),
            product.get("notes", ""),
        ]
        for column_index, value in enumerate(values):
            data_sheet.write(row_index, column_index, value, normal_style)

    workbook.save(file_path)


def _export_csv(file_path, schedule_result, config):
    start_day = parse_date(schedule_result["plan_start"])
    end_day = parse_date(schedule_result["display_end"])
    calendar_overrides = dict(config.get("calendar_overrides", {}))
    dates = list(_date_range(start_day, end_day))
    cell_map, _ = _build_cell_map(schedule_result)

    with open(file_path, "w", encoding="utf-8-sig", newline="") as csv_file:
        writer = csv.writer(csv_file)
        headers = ["工位号"]
        headers.extend(
            _header_text(day, is_workday(day, calendar_overrides)).replace("\n", " ")
            for day in dates
        )
        writer.writerow(headers)

        station_count = int(schedule_result["station_count"])
        for station_number in range(1, station_count + 1):
            row = ["工位{}".format(station_number)]
            for day in dates:
                day_text = day.strftime("%Y-%m-%d")
                cell_data = cell_map.get((station_number, day_text))
                row.append(_cell_text(cell_data))
            writer.writerow(row)
