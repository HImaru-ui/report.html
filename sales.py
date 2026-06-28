import sys
from datetime import datetime
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference

MARGIN_ALERT = 20.0
INPUT_FILE   = "sample_sales.xlsx"
OUTPUT_FILE  = "sales_output.xlsx"


# ── 読み込み ──────────────────────────────────────────────

def load_data(path):
    from datetime import date as date_type

    def _to_date(val):
        if isinstance(val, datetime): return val.date()
        if isinstance(val, date_type): return val
        for fmt in ("%Y-%m-%d", "%Y/%m/%d"):
            try: return datetime.strptime(str(val).strip(), fmt).date()
            except: pass
        return None

    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    headers = [c.value for c in ws[1]]
    records = []

    for row in ws.iter_rows(min_row=2, values_only=True):
        d = dict(zip(headers, row))
        date_obj = _to_date(d.get("日付"))
        if date_obj is None: continue
        product = str(d.get("商品名") or "").strip()
        price, qty, cost = d.get("単価"), d.get("数量"), d.get("原価")
        if not product or None in (price, qty, cost): continue
        try:
            price, qty, cost = int(float(price)), int(float(qty)), int(float(cost))
        except: continue

        revenue    = price * qty
        total_cost = cost  * qty
        profit     = revenue - total_cost
        margin     = profit / revenue * 100 if revenue else 0.0

        records.append({
            "date": date_obj, "month": date_obj.strftime("%Y-%m"),
            "product": product, "unit_price": price, "qty": qty, "unit_cost": cost,
            "revenue": revenue, "total_cost": total_cost, "profit": profit, "margin": margin,
        })

    records.sort(key=lambda r: r["date"])
    return records


# ── 集計 ──────────────────────────────────────────────────

def calc_product_summary(records):
    b = defaultdict(lambda: {"qty": 0, "revenue": 0, "cost": 0, "profit": 0})
    for r in records:
        b[r["product"]]["qty"]     += r["qty"]
        b[r["product"]]["revenue"] += r["revenue"]
        b[r["product"]]["cost"]    += r["total_cost"]
        b[r["product"]]["profit"]  += r["profit"]
    result = []
    for name, d in b.items():
        m = d["profit"] / d["revenue"] * 100 if d["revenue"] else 0.0
        result.append({**d, "product": name, "margin": m, "alert": m <= MARGIN_ALERT})
    return sorted(result, key=lambda x: -x["revenue"])


def calc_monthly_trend(records):
    b = defaultdict(lambda: {"revenue": 0, "cost": 0, "profit": 0})
    for r in records:
        b[r["month"]]["revenue"] += r["revenue"]
        b[r["month"]]["cost"]    += r["total_cost"]
        b[r["month"]]["profit"]  += r["profit"]
    result, prev = [], None
    for ym in sorted(b):
        d = b[ym]
        m   = d["profit"] / d["revenue"] * 100 if d["revenue"] else 0.0
        mom = (d["revenue"] / prev * 100 - 100) if prev else None
        result.append({**d, "month": ym, "margin": m, "mom": mom})
        prev = d["revenue"]
    return result


# ── コンソール出力 ─────────────────────────────────────────

def print_summary(ps, mt):
    print("\n" + "="*62)
    print("  商品別 売上・利益 集計")
    print("="*62)
    print(f"  {'商品名':<14} {'売上合計':>12} {'利益':>10} {'利益率':>7}")
    print(f"  {'-'*47}")
    for p in ps:
        warn = "  ⚠" if p["alert"] else ""
        print(f"  {p['product']:<14} ¥{p['revenue']:>10,} ¥{p['profit']:>8,} {p['margin']:>6.1f}%{warn}")
    gr = sum(p["revenue"] for p in ps)
    gp = sum(p["profit"]  for p in ps)
    print(f"  {'-'*47}")
    print(f"  {'合計':<14} ¥{gr:>10,} ¥{gp:>8,} {gp/gr*100:>6.1f}%")
    alerts = [p["product"] for p in ps if p["alert"]]
    if alerts:
        print(f"\n  ⚠ 利益率アラート（{MARGIN_ALERT:.0f}%以下）: {', '.join(alerts)}")

    print("\n" + "="*62)
    print("  月別 売上推移")
    print("="*62)
    print(f"  {'月':<9} {'売上合計':>12} {'利益':>10} {'利益率':>7}  {'前月比':>8}")
    print(f"  {'-'*52}")
    for m in mt:
        mom = f"{m['mom']:+.1f}%" if m["mom"] is not None else "—"
        print(f"  {m['month']}  ¥{m['revenue']:>10,} ¥{m['profit']:>8,} {m['margin']:>6.1f}%  {mom:>8}")


# ── Excel共通ヘルパー ─────────────────────────────────────

def _fill(c): return PatternFill(start_color=c, end_color=c, fill_type="solid")
def _bd():
    t = Side(style="thin")
    return Border(left=t, right=t, top=t, bottom=t)

def _c(ws, row, col, val=None, fill=None, bold=False, align="center", fc=None, num_fmt=None):
    c = ws.cell(row=row, column=col, value=val)
    if fill: c.fill = _fill(fill)
    kw = {"bold": bold}
    if fc: kw["color"] = fc
    c.font = Font(**kw)
    c.alignment = Alignment(horizontal=align, vertical="center")
    c.border = _bd()
    if num_fmt: c.number_format = num_fmt
    return c

NAVY = "203864"
DARK = "2E4057"
ALERT_FILL = "FCE4D6"


# ── Sheet 1: 売上明細 ──────────────────────────────────────

def _write_detail(ws, records):
    ws.title = "売上明細"
    for col, h in enumerate(["日付","商品名","単価","数量","売上金額","原価/個","原価合計","利益","利益率(%)"], 1):
        _c(ws, 1, col, h, fill=NAVY, bold=True, fc="FFFFFF")
    ws.row_dimensions[1].height = 22

    for i, r in enumerate(records, 2):
        is_alert = r["margin"] <= MARGIN_ALERT
        bg = ALERT_FILL if is_alert else ("F2F2F2" if i % 2 == 0 else "FFFFFF")
        _c(ws, i, 1, r["date"].strftime("%Y/%m/%d"), fill=bg)
        _c(ws, i, 2, r["product"],    fill=bg, align="left")
        _c(ws, i, 3, r["unit_price"], fill=bg, num_fmt="#,##0")
        _c(ws, i, 4, r["qty"],        fill=bg, num_fmt="#,##0")
        _c(ws, i, 5, r["revenue"],    fill=bg, num_fmt="#,##0")
        _c(ws, i, 6, r["unit_cost"],  fill=bg, num_fmt="#,##0")
        _c(ws, i, 7, r["total_cost"], fill=bg, num_fmt="#,##0")
        _c(ws, i, 8, r["profit"],     fill=bg, num_fmt="#,##0")
        mc = _c(ws, i, 9, round(r["margin"], 1), fill=bg, num_fmt="0.0")
        if is_alert: mc.font = Font(color="C00000", bold=True)

    tr = len(records) + 2
    gr  = sum(r["revenue"]    for r in records)
    gc  = sum(r["total_cost"] for r in records)
    gp  = sum(r["profit"]     for r in records)
    gq  = sum(r["qty"]        for r in records)
    gm  = gp / gr * 100 if gr else 0
    for col, (v, fmt) in enumerate([
        ("合計",""), ("",""), ("",""), (gq,"#,##0"), (gr,"#,##0"),
        ("",""), (gc,"#,##0"), (gp,"#,##0"), (round(gm,1),"0.0")], 1):
        c = _c(ws, tr, col, v, fill=DARK, bold=True, fc="FFFFFF")
        if fmt: c.number_format = fmt

    for col, w in enumerate([13,16,10,8,12,10,12,12,10], 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "A2"


# ── Sheet 2: 商品別集計 ────────────────────────────────────

def _write_product(ws, summary):
    ws.title = "商品別集計"
    ws.merge_cells("A1:G1")
    c = ws["A1"]
    c.value = f"商品別 売上・利益 集計（利益率 {MARGIN_ALERT:.0f}% 以下は赤表示）"
    c.font = Font(size=13, bold=True, color=NAVY)
    c.alignment = Alignment(horizontal="center")

    for col, h in enumerate(["商品名","総数量","売上合計","原価合計","利益合計","利益率(%)","判定"], 1):
        _c(ws, 2, col, h, fill=NAVY, bold=True, fc="FFFFFF")
    ws.row_dimensions[2].height = 22

    for i, p in enumerate(summary, 3):
        bg = ALERT_FILL if p["alert"] else ("F2F2F2" if i % 2 == 0 else "FFFFFF")
        _c(ws, i, 1, p["product"], fill=bg, align="left")
        _c(ws, i, 2, p["qty"],     fill=bg, num_fmt="#,##0")
        _c(ws, i, 3, p["revenue"], fill=bg, num_fmt="#,##0")
        _c(ws, i, 4, p["cost"],    fill=bg, num_fmt="#,##0")
        _c(ws, i, 5, p["profit"],  fill=bg, num_fmt="#,##0")
        mc = _c(ws, i, 6, round(p["margin"], 1), fill=bg, num_fmt="0.0")
        if p["alert"]: mc.font = Font(color="C00000", bold=True)
        lc = _c(ws, i, 7, "⚠ 要改善" if p["alert"] else "✓ 正常", fill=bg)
        lc.font = Font(color="C00000" if p["alert"] else "375623", bold=p["alert"])

    tr = len(summary) + 3
    gr = sum(p["revenue"] for p in summary)
    gc = sum(p["cost"]    for p in summary)
    gp = sum(p["profit"]  for p in summary)
    gq = sum(p["qty"]     for p in summary)
    gm = gp / gr * 100 if gr else 0
    for col, (v, fmt) in enumerate([
        ("合計",""), (gq,"#,##0"), (gr,"#,##0"), (gc,"#,##0"),
        (gp,"#,##0"), (round(gm,1),"0.0"), ("","")], 1):
        c = _c(ws, tr, col, v, fill=DARK, bold=True, fc="FFFFFF")
        if fmt: c.number_format = fmt

    for col, w in zip("ABCDEFG", [16,10,14,14,14,12,10]):
        ws.column_dimensions[col].width = w


# ── Sheet 3: 月別推移 + グラフ ────────────────────────────

def _write_monthly(ws, monthly):
    ws.title = "月別推移"
    n = len(monthly)

    ws.merge_cells("A1:F1")
    c = ws["A1"]
    c.value = "月別 売上推移"
    c.font = Font(size=13, bold=True, color=NAVY)
    c.alignment = Alignment(horizontal="center")

    for col, h in enumerate(["月","売上合計","原価合計","利益合計","利益率(%)","前月比(%)"], 1):
        _c(ws, 2, col, h, fill=NAVY, bold=True, fc="FFFFFF")
    ws.row_dimensions[2].height = 22

    for i, m in enumerate(monthly, 3):
        dt  = datetime.strptime(m["month"], "%Y-%m")
        bg  = "EAF0FA" if i % 2 == 0 else "FFFFFF"
        _c(ws, i, 1, f"{dt.year}年{dt.month}月", fill=bg)
        _c(ws, i, 2, m["revenue"], fill=bg, num_fmt="#,##0")
        _c(ws, i, 3, m["cost"],    fill=bg, num_fmt="#,##0")
        _c(ws, i, 4, m["profit"],  fill=bg, num_fmt="#,##0")
        _c(ws, i, 5, round(m["margin"], 1), fill=bg, num_fmt="0.0")
        if m["mom"] is not None:
            mc = _c(ws, i, 6, round(m["mom"], 1), fill=bg, num_fmt="+0.0;-0.0;0.0")
            mc.font = Font(color="375623" if m["mom"] >= 0 else "C00000", bold=True)
        else:
            _c(ws, i, 6, "—", fill=bg)

    tr = n + 3
    gr = sum(m["revenue"] for m in monthly)
    gc = sum(m["cost"]    for m in monthly)
    gp = sum(m["profit"]  for m in monthly)
    gm = gp / gr * 100 if gr else 0
    for col, (v, fmt) in enumerate([
        ("累計",""), (gr,"#,##0"), (gc,"#,##0"), (gp,"#,##0"),
        (round(gm,1),"0.0"), ("","")], 1):
        c = _c(ws, tr, col, v, fill=DARK, bold=True, fc="FFFFFF")
        if fmt: c.number_format = fmt

    for col, w in zip("ABCDEF", [12,14,14,14,12,12]):
        ws.column_dimensions[col].width = w

    try:
        chart = BarChart()
        chart.type = "col"
        chart.grouping = "clustered"
        chart.title = "月別 売上・利益 推移"
        chart.y_axis.title = "金額（円）"
        chart.x_axis.title = "月"
        chart.width, chart.height = 22, 14

        rev_ref = Reference(ws, min_col=2, min_row=2, max_row=2 + n)
        prf_ref = Reference(ws, min_col=4, min_row=2, max_row=2 + n)
        chart.add_data(rev_ref, titles_from_data=True)
        chart.add_data(prf_ref, titles_from_data=True)
        chart.set_categories(Reference(ws, min_col=1, min_row=3, max_row=2 + n))
        ws.add_chart(chart, f"A{tr + 3}")
    except Exception:
        pass


# ── メイン ────────────────────────────────────────────────

def write_excel(records, ps, mt, path):
    wb = openpyxl.Workbook()
    _write_detail(wb.active, records)
    _write_product(wb.create_sheet(), ps)
    _write_monthly(wb.create_sheet(), mt)
    wb.save(path)


def main():
    input_file  = sys.argv[1] if len(sys.argv) > 1 else INPUT_FILE
    output_file = sys.argv[2] if len(sys.argv) > 2 else OUTPUT_FILE

    print(f"入力ファイル: {input_file}")
    records = load_data(input_file)
    print(f"{len(records)} 件のデータを読み込みました")

    if not records:
        print("データが見つかりませんでした。")
        return

    ps = calc_product_summary(records)
    mt = calc_monthly_trend(records)
    print_summary(ps, mt)
    write_excel(records, ps, mt, output_file)
    print(f"\nExcel出力完了: {output_file}")


if __name__ == "__main__":
    main()
