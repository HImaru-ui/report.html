import csv
import sys
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

INPUT_FILE = "sample_attendance.csv"
OUTPUT_FILE = "output.xlsx"
WORK_HOURS_PER_DAY = 8.0
WEEKDAYS = ["月", "火", "水", "木", "金", "土", "日"]


def parse_time(s):
    s = s.strip()
    if not s:
        return None
    return datetime.strptime(s, "%H:%M").time()


def calc_work_hours(start, end):
    if start is None or end is None:
        return 0.0
    start_dt = datetime.combine(datetime.today(), start)
    end_dt = datetime.combine(datetime.today(), end)
    return (end_dt - start_dt).total_seconds() / 3600


def load_csv(path):
    records = []
    with open(path, encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            date = datetime.strptime(row["日付"].strip(), "%Y-%m-%d").date()
            paid_leave = row["有給フラグ"].strip() == "1"
            start = parse_time(row["出勤時刻"])
            end = parse_time(row["退勤時刻"])

            if paid_leave:
                work_hours, overtime = 0.0, 0.0
            else:
                work_hours = calc_work_hours(start, end)
                overtime = max(0.0, work_hours - WORK_HOURS_PER_DAY)

            records.append({
                "date": date,
                "weekday": WEEKDAYS[date.weekday()],
                "start": row["出勤時刻"].strip(),
                "end": row["退勤時刻"].strip(),
                "work_hours": work_hours,
                "overtime": overtime,
                "paid_leave": paid_leave,
            })
    return records


def load_xlsx(path):
    from datetime import time as time_type, date as date_type

    def _to_date(val):
        if isinstance(val, datetime):
            return val.date()
        if isinstance(val, date_type):
            return val
        for fmt in ("%Y-%m-%d", "%Y/%m/%d"):
            try:
                return datetime.strptime(str(val).strip(), fmt).date()
            except (ValueError, TypeError):
                pass
        return None

    def _to_time_str(val):
        if val is None:
            return ""
        if isinstance(val, time_type):
            return val.strftime("%H:%M")
        if isinstance(val, datetime):
            return val.strftime("%H:%M")
        if isinstance(val, float):
            total = round(val * 24 * 60)
            h, m = divmod(total, 60)
            return f"{h:02d}:{m:02d}"
        return str(val).strip()

    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    headers = [c.value for c in ws[1]]

    records = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        data = dict(zip(headers, row))

        date_obj = _to_date(data.get("日付"))
        if date_obj is None:
            continue

        start_str  = _to_time_str(data.get("出勤時刻"))
        end_str    = _to_time_str(data.get("退勤時刻"))
        flag_val   = data.get("有給フラグ")
        paid_leave = flag_val in (1, 1.0) or str(flag_val).strip() == "1" \
                     if flag_val is not None else False

        # 時刻も有給フラグも未入力の行はスキップ（土日・未入力日）
        if not start_str and not end_str and not paid_leave:
            continue

        start = parse_time(start_str)
        end   = parse_time(end_str)

        if paid_leave:
            work_hours, overtime = 0.0, 0.0
        else:
            work_hours = calc_work_hours(start, end)
            overtime   = max(0.0, work_hours - WORK_HOURS_PER_DAY)

        records.append({
            "date":       date_obj,
            "weekday":    WEEKDAYS[date_obj.weekday()],
            "start":      start_str,
            "end":        end_str,
            "work_hours": work_hours,
            "overtime":   overtime,
            "paid_leave": paid_leave,
        })

    return records


def make_border():
    thin = Side(style="thin")
    return Border(left=thin, right=thin, top=thin, bottom=thin)


def apply_style(cell, fill=None, bold=False, center=True, border=None):
    if fill:
        cell.fill = fill
    if bold:
        cell.font = Font(bold=True)
    if center:
        cell.alignment = Alignment(horizontal="center", vertical="center")
    if border:
        cell.border = border


def write_excel(records, path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "勤怠一覧"

    # ---- カラー定義 ----
    BLUE = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    GREEN = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    YELLOW = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    RED_LIGHT = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    bd = make_border()

    # ---- タイトル ----
    if records:
        month_label = records[0]["date"].strftime("%Y年%m月")
    else:
        month_label = "勤怠"
    ws.merge_cells("A1:G1")
    title_cell = ws["A1"]
    title_cell.value = f"{month_label} 勤怠表"
    title_cell.font = Font(size=14, bold=True)
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    # ---- ヘッダー行 ----
    headers = ["日付", "曜日", "出勤時刻", "退勤時刻", "勤務時間(h)", "残業時間(h)", "備考"]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=2, column=col, value=h)
        cell.fill = BLUE
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = bd

    # ---- データ行 ----
    for i, r in enumerate(records, 3):
        row_fill = YELLOW if r["paid_leave"] else None
        # 残業が多い行は薄い赤
        if not r["paid_leave"] and r["overtime"] >= 3:
            row_fill = RED_LIGHT

        values = [
            r["date"].strftime("%Y-%m-%d"),
            r["weekday"],
            r["start"],
            r["end"],
            round(r["work_hours"], 2) if not r["paid_leave"] else "—",
            round(r["overtime"], 2) if not r["paid_leave"] else "—",
            "有給休暇" if r["paid_leave"] else "",
        ]
        for col, v in enumerate(values, 1):
            cell = ws.cell(row=i, column=col, value=v)
            apply_style(cell, fill=row_fill, center=True, border=bd)

    # ---- 合計行 ----
    total_row = len(records) + 3
    total_work = sum(r["work_hours"] for r in records)
    total_overtime = sum(r["overtime"] for r in records)
    paid_count = sum(1 for r in records if r["paid_leave"])

    totals = ["合計", "", "", "", round(total_work, 2), round(total_overtime, 2), f"有給 {paid_count}日"]
    for col, v in enumerate(totals, 1):
        cell = ws.cell(row=total_row, column=col, value=v)
        apply_style(cell, fill=GREEN, bold=True, center=True, border=bd)

    # ---- 列幅 ----
    col_widths = [14, 6, 10, 10, 14, 14, 12]
    for col, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w

    ws.row_dimensions[2].height = 20

    # ---- 月次サマリーシート ----
    ws2 = wb.create_sheet("月次サマリー")
    work_days = sum(1 for r in records if not r["paid_leave"])
    avg_overtime = total_overtime / work_days if work_days else 0.0

    summary_data = [
        ("集計月", records[0]["date"].strftime("%Y年%m月") if records else ""),
        ("出勤日数", f"{work_days}日"),
        ("有給日数", f"{paid_count}日"),
        ("総勤務時間", f"{total_work:.2f}時間"),
        ("総残業時間", f"{total_overtime:.2f}時間"),
        ("1日平均残業", f"{avg_overtime:.2f}時間"),
    ]

    ws2["A1"].value = "月次サマリー"
    ws2["A1"].font = Font(size=13, bold=True)
    ws2.merge_cells("A1:B1")
    ws2["A1"].alignment = Alignment(horizontal="center")

    for i, (label, value) in enumerate(summary_data, 3):
        lc = ws2.cell(row=i, column=1, value=label)
        vc = ws2.cell(row=i, column=2, value=value)
        lc.fill = BLUE
        lc.font = Font(color="FFFFFF", bold=True)
        lc.alignment = Alignment(horizontal="center", vertical="center")
        lc.border = bd
        vc.fill = GREEN
        vc.font = Font(bold=True)
        vc.alignment = Alignment(horizontal="center", vertical="center")
        vc.border = bd

    ws2.column_dimensions["A"].width = 18
    ws2.column_dimensions["B"].width = 16

    wb.save(path)


def main():
    input_file = sys.argv[1] if len(sys.argv) > 1 else INPUT_FILE
    output_file = sys.argv[2] if len(sys.argv) > 2 else OUTPUT_FILE

    print(f"入力ファイル: {input_file}")
    if input_file.lower().endswith((".xlsx", ".xls")):
        records = load_xlsx(input_file)
    else:
        records = load_csv(input_file)

    if not records:
        print("データが見つかりませんでした。時刻または有給フラグを入力してください。")
        return

    total_work = sum(r["work_hours"] for r in records)
    total_overtime = sum(r["overtime"] for r in records)
    paid_count = sum(1 for r in records if r["paid_leave"])

    print(f"\n{'日付':<12} {'曜':>2} {'出勤':>5} {'退勤':>5} {'勤務時間':>8} {'残業時間':>8} {'備考'}")
    print("-" * 60)
    for r in records:
        if r["paid_leave"]:
            print(f"{r['date']} ({r['weekday']})   {'有給休暇':>30}")
        else:
            print(
                f"{r['date']} ({r['weekday']})  {r['start']:>5}  {r['end']:>5}"
                f"  {r['work_hours']:>6.2f}h  {r['overtime']:>6.2f}h"
            )

    print("-" * 60)
    print(f"{'合計':>35} {total_work:>6.2f}h  {total_overtime:>6.2f}h")
    print(f"\n月次集計:")
    print(f"  総勤務時間 : {total_work:.2f}時間")
    print(f"  総残業時間 : {total_overtime:.2f}時間")
    print(f"  有給日数   : {paid_count}日")

    write_excel(records, output_file)
    print(f"\nExcel出力完了: {output_file}")


if __name__ == "__main__":
    main()
