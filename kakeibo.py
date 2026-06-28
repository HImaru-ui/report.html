import csv
import sys
from datetime import datetime
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

INPUT_FILE = "sample_kakeibo.csv"
OUTPUT_FILE = "kakeibo_output.xlsx"
WASTE_THRESHOLD = 3_000
WASTE_CATEGORIES = {"娯楽", "外食"}
ALL_CATEGORIES = ["食費", "外食", "固定費", "娯楽", "その他"]

CAT_COLOR = {
    "食費":   "C6EFCE",
    "外食":   "FFEB9C",
    "固定費": "BDD7EE",
    "娯楽":   "E2B8E8",
    "その他": "D9D9D9",
}


# ---------- データ処理 ----------

def load_csv(path):
    records = []
    with open(path, encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            date = datetime.strptime(row["日付"].strip(), "%Y-%m-%d").date()
            records.append({
                "date":     date,
                "month":    date.strftime("%Y-%m"),
                "store":    row["店名"].strip(),
                "amount":   int(row["金額"].strip()),
                "category": row["カテゴリ"].strip(),
            })
    records.sort(key=lambda r: r["date"])
    return records


def load_xlsx(path):
    from datetime import date as date_type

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

    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    headers = [c.value for c in ws[1]]

    records = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        data = dict(zip(headers, row))

        date_obj = _to_date(data.get("日付"))
        if date_obj is None:
            continue

        store    = str(data.get("店名") or "").strip()
        amount   = data.get("金額")
        category = str(data.get("カテゴリ") or "").strip()

        if not store or amount is None or not category:
            continue

        try:
            amount = int(float(amount))
        except (ValueError, TypeError):
            continue

        records.append({
            "date":     date_obj,
            "month":    date_obj.strftime("%Y-%m"),
            "store":    store,
            "amount":   amount,
            "category": category,
        })

    records.sort(key=lambda r: r["date"])
    return records


def calc_totals(records):
    totals = defaultdict(int)
    for r in records:
        totals[r["category"]] += r["amount"]
    return dict(totals)


def find_waste(records):
    return sorted(
        [r for r in records if r["category"] in WASTE_CATEGORIES and r["amount"] >= WASTE_THRESHOLD],
        key=lambda r: -r["amount"],
    )


def month_label(ym):
    dt = datetime.strptime(ym, "%Y-%m")
    return f"{dt.year}年{dt.month}月"


# ---------- コンソール出力 ----------

def print_summary(records):
    months = sorted(set(r["month"] for r in records))

    for ym in months:
        month_recs = [r for r in records if r["month"] == ym]
        totals = calc_totals(month_recs)
        grand = sum(totals.values())

        print(f"\n{'='*46}")
        print(f"  {month_label(ym)} カテゴリ別集計")
        print(f"{'='*46}")
        for cat in ALL_CATEGORIES:
            amt = totals.get(cat, 0)
            if amt:
                print(f"  {cat:<6}: ¥{amt:>10,}  ({amt/grand*100:>5.1f}%)")
        print(f"  {'合計':<6}: ¥{grand:>10,}")

        waste = find_waste(month_recs)
        if waste:
            print(f"\n  【無駄遣い候補】娯楽・外食 ¥{WASTE_THRESHOLD:,} 以上")
            for w in waste:
                print(f"    {w['date']}  {w['store']:<20} ¥{w['amount']:>8,}  [{w['category']}]")
            print(f"    小計: ¥{sum(w['amount'] for w in waste):,}")

    if len(months) >= 2:
        pm, cm = months[-2], months[-1]
        pt = calc_totals([r for r in records if r["month"] == pm])
        ct = calc_totals([r for r in records if r["month"] == cm])
        pg = sum(pt.values())
        cg = sum(ct.values())

        print(f"\n{'='*46}")
        print(f"  月次比較  {month_label(pm)} → {month_label(cm)}")
        print(f"{'='*46}")
        print(f"  {'カテゴリ':<7} {'先月':>11} {'今月':>11} {'差額':>10}  {'前月比':>7}")
        print(f"  {'-'*48}")
        for cat in ALL_CATEGORIES:
            p, c = pt.get(cat, 0), ct.get(cat, 0)
            d = c - p
            ratio = c / p * 100 if p else 0
            sign = "↑" if d > 0 else "↓" if d < 0 else "→"
            print(f"  {cat:<7} ¥{p:>9,} ¥{c:>9,}  {sign}¥{abs(d):>7,}  {ratio:>6.1f}%")
        print(f"  {'-'*48}")
        dg = cg - pg
        print(f"  {'合計':<7} ¥{pg:>9,} ¥{cg:>9,}  {'↑' if dg>0 else '↓'}¥{abs(dg):>7,}")


# ---------- Excel出力 ----------

def _bd():
    t = Side(style="thin")
    return Border(left=t, right=t, top=t, bottom=t)


def _cell(ws, row, col, value=None, fill=None, bold=False,
          align="center", font_color=None, num_fmt=None):
    c = ws.cell(row=row, column=col, value=value)
    if fill:
        c.fill = PatternFill(start_color=fill, end_color=fill, fill_type="solid")
    fkw = {"bold": bold}
    if font_color:
        fkw["color"] = font_color
    c.font = Font(**fkw)
    c.alignment = Alignment(horizontal=align, vertical="center")
    c.border = _bd()
    if num_fmt:
        c.number_format = num_fmt
    return c


def _write_detail(ws, records):
    ws.title = "明細一覧"
    headers = ["日付", "店名", "金額", "カテゴリ"]
    for col, h in enumerate(headers, 1):
        _cell(ws, 1, col, h, fill="4472C4", bold=True, font_color="FFFFFF")

    for i, r in enumerate(records, 2):
        color = CAT_COLOR.get(r["category"], "FFFFFF")
        _cell(ws, i, 1, r["date"].strftime("%Y-%m-%d"), fill=color)
        _cell(ws, i, 2, r["store"],   fill=color, align="left")
        _cell(ws, i, 3, r["amount"],  fill=color, num_fmt="#,##0")
        _cell(ws, i, 4, r["category"], fill=color)

    for col, w in zip("ABCD", [13, 24, 12, 10]):
        ws.column_dimensions[col].width = w
    ws.row_dimensions[1].height = 22

    # 凡例
    leg_row = len(records) + 3
    ws.cell(row=leg_row, column=1, value="【凡例】").font = Font(bold=True)
    for i, (cat, color) in enumerate(CAT_COLOR.items(), leg_row + 1):
        _cell(ws, i, 1, cat, fill=color)


def _write_summary(ws, pm, cm, pt, ct):
    ws.title = "カテゴリ集計"
    bd = _bd()

    ws.merge_cells("A1:E1")
    c = ws["A1"]
    c.value = "カテゴリ別集計（先月比較）"
    c.font = Font(size=13, bold=True)
    c.alignment = Alignment(horizontal="center")

    pm_label = month_label(pm) if pm else "先月"
    cm_label = month_label(cm)
    headers = ["カテゴリ", f"先月\n{pm_label}", f"今月\n{cm_label}", "差額", "前月比"]
    for col, h in enumerate(headers, 1):
        c = _cell(ws, 2, col, h, fill="4472C4", bold=True, font_color="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 32

    grand_p = grand_c = 0
    for row, cat in enumerate(ALL_CATEGORIES, 3):
        p = pt.get(cat, 0)
        c_amt = ct.get(cat, 0)
        diff = c_amt - p
        ratio = f"{c_amt/p*100:.1f}%" if p else "—"
        color = CAT_COLOR.get(cat, "FFFFFF")
        grand_p += p
        grand_c += c_amt

        _cell(ws, row, 1, cat,   fill=color)
        _cell(ws, row, 2, p,     fill=color, num_fmt="#,##0")
        _cell(ws, row, 3, c_amt, fill=color, num_fmt="#,##0")
        dc = _cell(ws, row, 4, diff, fill=color, num_fmt="#,##0")
        if isinstance(diff, int):
            dc.font = Font(color="C00000" if diff > 0 else "375623", bold=True)
        _cell(ws, row, 5, ratio, fill=color)

    # 合計行
    tot_row = len(ALL_CATEGORIES) + 3
    grand_diff = grand_c - grand_p
    grand_ratio = f"{grand_c/grand_p*100:.1f}%" if grand_p else "—"
    _cell(ws, tot_row, 1, "合計",      fill="D9E1F2", bold=True)
    _cell(ws, tot_row, 2, grand_p,     fill="D9E1F2", bold=True, num_fmt="#,##0")
    _cell(ws, tot_row, 3, grand_c,     fill="D9E1F2", bold=True, num_fmt="#,##0")
    dc = _cell(ws, tot_row, 4, grand_diff, fill="D9E1F2", bold=True, num_fmt="#,##0")
    dc.font = Font(color="C00000" if grand_diff > 0 else "375623", bold=True)
    _cell(ws, tot_row, 5, grand_ratio, fill="D9E1F2", bold=True)

    for col, w in zip("ABCDE", [12, 16, 16, 13, 10]):
        ws.column_dimensions[col].width = w


def _write_waste(ws, pm, cm, pw, cw):
    ws.title = "無駄遣い分析"

    ws.merge_cells("A1:D1")
    c = ws["A1"]
    c.value = f"無駄遣い分析　娯楽・外食 ¥{WASTE_THRESHOLD:,} 以上"
    c.font = Font(size=13, bold=True)
    c.alignment = Alignment(horizontal="center")
    c.fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

    def write_section(start_row, label, items):
        ws.merge_cells(f"A{start_row}:D{start_row}")
        c = ws[f"A{start_row}"]
        c.value = label
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill(start_color="ED7D31", end_color="ED7D31", fill_type="solid")
        c.alignment = Alignment(horizontal="center")
        start_row += 1

        for col, h in enumerate(["日付", "店名", "金額", "カテゴリ"], 1):
            _cell(ws, start_row, col, h, fill="FCE4D6", bold=True)
        start_row += 1

        total = 0
        for r in items:
            color = CAT_COLOR.get(r["category"], "FFFFFF")
            _cell(ws, start_row, 1, r["date"].strftime("%Y-%m-%d"), fill=color)
            _cell(ws, start_row, 2, r["store"],   fill=color, align="left")
            _cell(ws, start_row, 3, r["amount"],  fill=color, num_fmt="#,##0")
            _cell(ws, start_row, 4, r["category"], fill=color)
            total += r["amount"]
            start_row += 1

        _cell(ws, start_row, 2, "小計", fill="FFD966", bold=True)
        _cell(ws, start_row, 3, total, fill="FFD966", bold=True, num_fmt="#,##0")
        return start_row + 2, total

    row = 3
    pt, ct = 0, 0
    if pw:
        row, pt = write_section(row, f"先月  ({month_label(pm)})", pw)
    if cw:
        row, ct = write_section(row, f"今月  ({month_label(cm)})", cw)

    if pt and ct:
        diff = ct - pt
        _cell(ws, row,   1, "先月合計", bold=True)
        _cell(ws, row,   2, pt, num_fmt="#,##0")
        _cell(ws, row+1, 1, "今月合計", bold=True)
        _cell(ws, row+1, 2, ct, num_fmt="#,##0")
        _cell(ws, row+2, 1, "差額",    bold=True)
        dc = _cell(ws, row+2, 2, diff, num_fmt="#,##0")
        dc.font = Font(color="C00000" if diff > 0 else "375623", bold=True)

    for col, w in zip("ABCD", [13, 26, 12, 10]):
        ws.column_dimensions[col].width = w


def write_excel(records, path):
    months = sorted(set(r["month"] for r in records))
    cm = months[-1]
    pm = months[-2] if len(months) >= 2 else None

    curr_recs = [r for r in records if r["month"] == cm]
    prev_recs = [r for r in records if r["month"] == pm] if pm else []

    wb = openpyxl.Workbook()
    _write_detail(wb.active, records)
    _write_summary(wb.create_sheet(), pm, cm, calc_totals(prev_recs), calc_totals(curr_recs))
    _write_waste(wb.create_sheet(), pm, cm, find_waste(prev_recs), find_waste(curr_recs))
    wb.save(path)


# ---------- エントリポイント ----------

def main():
    input_file  = sys.argv[1] if len(sys.argv) > 1 else INPUT_FILE
    output_file = sys.argv[2] if len(sys.argv) > 2 else OUTPUT_FILE

    print(f"入力ファイル: {input_file}")
    if input_file.lower().endswith((".xlsx", ".xls")):
        records = load_xlsx(input_file)
    else:
        records = load_csv(input_file)
    print(f"{len(records)} 件のデータを読み込みました")

    if not records:
        print("データが見つかりませんでした。日付・店名・金額・カテゴリを入力してください。")
        return

    print_summary(records)
    write_excel(records, output_file)
    print(f"\nExcel出力完了: {output_file}")


if __name__ == "__main__":
    main()
