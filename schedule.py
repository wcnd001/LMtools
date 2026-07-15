# -*- coding: utf-8 -*-
"""LMtools v0.1.8 排产计算模块。"""

from datetime import date, datetime, timedelta


DATE_FORMAT = "%Y-%m-%d"
COMPACT_DATE_FORMAT = "%Y%m%d"


def parse_date(value, field_name="日期"):
    """把字符串或 date 转换为 date。空值返回 None。"""
    if value in (None, ""):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    for date_format in (DATE_FORMAT, COMPACT_DATE_FORMAT):
        try:
            return datetime.strptime(text, date_format).date()
        except ValueError:
            continue
    raise ValueError(
        "{}格式必须为 YYYYMMDD，例如20260102：{}".format(
            field_name,
            value,
        )
    )


def date_to_text(value):
    """把 date 转换为 YYYY-MM-DD。"""
    return value.strftime(DATE_FORMAT)


def default_is_workday(day):
    """默认周一至周六生产，周日休息。"""
    return day.weekday() != 6


def is_workday(day, calendar_overrides):
    """根据默认规则和人工覆盖判断是否为有效生产日。"""
    key = date_to_text(day)
    if key in calendar_overrides:
        return bool(calendar_overrides[key])
    return default_is_workday(day)


def next_workday(day, calendar_overrides, include_current=True):
    """返回当前日期或之后的第一个有效生产日。"""
    current = day
    if not include_current:
        current += timedelta(days=1)
    while not is_workday(current, calendar_overrides):
        current += timedelta(days=1)
    return current


def add_workdays(start_day, offset, calendar_overrides):
    """从起始生产日起向后移动 offset 个有效生产日。"""
    current = next_workday(start_day, calendar_overrides, include_current=True)
    for _ in range(max(0, int(offset))):
        current = next_workday(
            current,
            calendar_overrides,
            include_current=False,
        )
    return current


def workday_span(start_day, count, calendar_overrides):
    """生成从 start_day 开始的 count 个有效生产日。"""
    count = int(count)
    if count <= 0:
        raise ValueError("持续天数必须大于 0")

    days = []
    current = next_workday(start_day, calendar_overrides, include_current=True)
    for _ in range(count):
        days.append(current)
        current = next_workday(
            current,
            calendar_overrides,
            include_current=False,
        )
    return days


def _station_detail(product, station_number):
    details = product.get("station_details", [])
    index = station_number - 1
    if 0 <= index < len(details):
        detail = details[index]
        return {
            "operation": str(detail.get("operation", "")).strip(),
            "operator": str(detail.get("operator", "")).strip(),
        }
    return {
        "operation": "",
        "operator": "",
    }


def build_product_assignments(product, product_start, calendar_overrides):
    """按产品自己的工位数量生成全部工位占用日期。"""
    duration = int(product.get("duration", 0))
    station_count = int(product.get("station_count", 0))
    assignments = []

    for station_number in range(1, station_count + 1):
        station_start = add_workdays(
            product_start,
            station_number - 1,
            calendar_overrides,
        )
        occupied_dates = workday_span(
            station_start,
            duration,
            calendar_overrides,
        )
        detail = _station_detail(product, station_number)
        assignments.append(
            {
                "station": station_number,
                "start_date": date_to_text(occupied_dates[0]),
                "end_date": date_to_text(occupied_dates[-1]),
                "dates": [date_to_text(item) for item in occupied_dates],
                "operation": detail["operation"],
                "operator": detail["operator"],
            }
        )

    return assignments


def _has_conflict(assignments, occupied_by_station):
    for assignment in assignments:
        station_number = assignment["station"]
        occupied_dates = occupied_by_station[station_number]
        for day_text in assignment["dates"]:
            if day_text in occupied_dates:
                return True
    return False


def _commit_assignments(assignments, occupied_by_station):
    for assignment in assignments:
        station_number = assignment["station"]
        occupied_by_station[station_number].update(assignment["dates"])


def _validate_product(product, row_number):
    model = str(product.get("model", "")).strip()
    if not model:
        raise ValueError("第 {} 个产品未填写产品型号".format(row_number))

    try:
        quantity = int(product.get("quantity", 0))
    except (TypeError, ValueError):
        raise ValueError("产品 {} 的件数必须为整数".format(model))
    if quantity <= 0:
        raise ValueError("产品 {} 的件数必须大于 0".format(model))

    try:
        duration = int(product.get("duration", 0))
    except (TypeError, ValueError):
        raise ValueError("产品 {} 的持续天数必须为整数".format(model))
    if duration <= 0:
        raise ValueError("产品 {} 的持续天数必须大于 0".format(model))

    try:
        station_count = int(product.get("station_count", 0))
    except (TypeError, ValueError):
        raise ValueError("产品 {} 的工位数量必须为整数".format(model))
    if station_count <= 0:
        raise ValueError("产品 {} 的工位数量必须大于 0".format(model))

    parse_date(product.get("earliest_start"), "产品 {} 的最早开始日期".format(model))
    parse_date(product.get("due_date"), "产品 {} 的交付日期".format(model))


def schedule_products(products, config):
    """按产品表当前顺序寻找每个产品最早的无冲突位置。"""
    plan_start = parse_date(config.get("start_date"), "计划开始日期")
    if plan_start is None:
        raise ValueError("计划开始日期不能为空")
    if not products:
        raise ValueError("请先添加产品")

    for row_number, product in enumerate(products, start=1):
        _validate_product(product, row_number)

    station_count = max(
        int(product.get("station_count", 0))
        for product in products
    )
    calendar_overrides = dict(config.get("calendar_overrides", {}))
    occupied_by_station = {
        station_number: set()
        for station_number in range(1, station_count + 1)
    }
    results = []
    warnings = []
    actual_min_start = None
    actual_max_end = None

    for product in products:
        model = str(product.get("model", "")).strip()
        earliest_start = parse_date(product.get("earliest_start")) or plan_start
        desired_start = max(plan_start, earliest_start)
        candidate_start = next_workday(
            desired_start,
            calendar_overrides,
            include_current=True,
        )

        while True:
            assignments = build_product_assignments(
                product,
                candidate_start,
                calendar_overrides,
            )
            if not _has_conflict(assignments, occupied_by_station):
                break
            candidate_start = next_workday(
                candidate_start,
                calendar_overrides,
                include_current=False,
            )

        _commit_assignments(assignments, occupied_by_station)
        product_end = max(parse_date(item["end_date"]) for item in assignments)
        actual_min_start = (
            candidate_start
            if actual_min_start is None
            else min(actual_min_start, candidate_start)
        )
        actual_max_end = (
            product_end
            if actual_max_end is None
            else max(actual_max_end, product_end)
        )

        due_date = parse_date(product.get("due_date"))
        if due_date is not None and product_end > due_date:
            warnings.append(
                "产品 {} 计划完成日期 {} 晚于交付日期 {}".format(
                    model,
                    date_to_text(product_end),
                    date_to_text(due_date),
                )
            )

        results.append(
            {
                "product_id": product.get("id", ""),
                "model": model,
                "quantity": int(product.get("quantity", 0)),
                "duration": int(product.get("duration", 0)),
                "station_count": int(product.get("station_count", 0)),
                "notes": str(product.get("notes", "")).strip(),
                "start_date": date_to_text(candidate_start),
                "end_date": date_to_text(product_end),
                "assignments": assignments,
            }
        )

    total_calendar_days = (actual_max_end - actual_min_start).days + 1
    summary = {
        "period_start": date_to_text(actual_min_start),
        "period_end": date_to_text(actual_max_end),
        "calendar_days": total_calendar_days,
    }

    return {
        "version": "v0.1.8",
        "plan_start": date_to_text(plan_start),
        "display_end": date_to_text(actual_max_end),
        "station_count": station_count,
        "calendar_overrides": calendar_overrides,
        "products": results,
        "warnings": warnings,
        "summary": summary,
    }
