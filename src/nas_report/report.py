from openpyxl import Workbook

from nas_report.storage import connect, fetch_history


def bytes_to_gb(num_bytes: int) -> float:
    return round(num_bytes / (1024 ** 3), 2)


def build_workbook(periods: list[str], data: dict[str, dict[str, int]]) -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "Usage (GB)"
    ws.append(["User", *periods, "Total"])
    for user in sorted(data):
        row = [user]
        user_total = 0
        for period in periods:
            num_bytes = data[user].get(period, 0)
            user_total += num_bytes
            row.append(bytes_to_gb(num_bytes))
        row.append(bytes_to_gb(user_total))
        ws.append(row)
    totals_row: list = ["Total"]
    for period in periods:
        column_total = sum(data[user].get(period, 0) for user in data)
        totals_row.append(bytes_to_gb(column_total))
    grand_total = sum(num for user in data for num in data[user].values())
    totals_row.append(bytes_to_gb(grand_total))
    ws.append(totals_row)
    return wb


def write_report(db_path: str, report_path: str) -> None:
    conn = connect(db_path)
    try:
        periods, data = fetch_history(conn)
    finally:
        conn.close()
    wb = build_workbook(periods, data)
    wb.save(report_path)
