import sys
from datetime import datetime
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

ATTENDANCE_ALERT   = 60.0
CONSECUTIVE_MONTHS = 3
INPUT_FILE  = "sample_students.xlsx"
OUTPUT_FILE = "student_output.xlsx"


# ── ヘルパー ─────────────────────────────────────────────

def _truthy(val):
    if val is None: return False
    if isinstance(val, bool): return val
    if isinstance(val, (int, float)): return int(val) != 0
    return str(val).strip() in ("1", "○", "〇", "◯", "はい", "yes", "出席", "提出")


# ── データ読み込み ─────────────────────────────────────────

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
        student = str(d.get("生徒名") or "").strip()
        if not student: continue
        records.append({
            "date":       date_obj,
            "month":      date_obj.strftime("%Y-%m"),
            "student":    student,
            "attendance": _truthy(d.get("出席")),
            "homework":   _truthy(d.get("宿題提出")),
        })
    records.sort(key=lambda r: (r["date"], r["student"]))
    return records


# ── 集計 ──────────────────────────────────────────────────

def calc_summary(records):
    all_months   = sorted(set(r["month"] for r in records))
    all_students = sorted(set(r["student"] for r in records))
    last_n = all_months[-CONSECUTIVE_MONTHS:] if len(all_months) >= CONSECUTIVE_MONTHS else all_months

    summaries = []
    for student in all_students:
        sr = [r for r in records if r["student"] == student]
        sm = sorted(set(r["month"] for r in sr))
        total    = len(sr)
        present  = sum(1 for r in sr if r["attendance"])
        hw_sub   = sum(1 for r in sr if r["homework"])
        att_rate = present / total * 100 if total else 0.0
        hw_rate  = hw_sub  / total * 100 if total else 0.0
        alert    = att_rate <= ATTENDANCE_ALERT

        consecutive = (len(all_months) >= CONSECUTIVE_MONTHS and
                       all(any(r["month"] == m and r["attendance"] for r in sr) for m in last_n))

        att_diff = hw_diff = 0.0
        growing  = False
        if len(sm) >= 2:
            cm, pm = sm[-1], sm[-2]
            cr = [r for r in sr if r["month"] == cm]
            pr = [r for r in sr if r["month"] == pm]
            ca = sum(1 for r in cr if r["attendance"]) / len(cr) * 100
            pa = sum(1 for r in pr if r["attendance"]) / len(pr) * 100
            ch = sum(1 for r in cr if r["homework"])   / len(cr) * 100
            ph = sum(1 for r in pr if r["homework"])   / len(pr) * 100
            att_diff, hw_diff = ca - pa, ch - ph
            growing = att_diff > 0 or hw_diff > 0

        summaries.append({
            "student": student, "total": total, "present": present,
            "att_rate": att_rate, "hw_sub": hw_sub, "hw_rate": hw_rate,
            "alert": alert, "consecutive": consecutive,
            "att_diff": att_diff, "hw_diff": hw_diff, "growing": growing,
        })

    alerts     = sorted([s for s in summaries if     s["alert"]], key=lambda x:  x["att_rate"])
    non_alerts = sorted([s for s in summaries if not s["alert"]], key=lambda x: -x["att_rate"])
    return alerts + non_alerts, all_months


# ── コンソール出力 ─────────────────────────────────────────

def print_summary(summary, months):
    n_alert  = sum(1 for s in summary if s["alert"])
    n_consec = sum(1 for s in summary if s["consecutive"])
    n_grow   = sum(1 for s in summary if s["growing"])
    print(f"\n{'='*70}")
    print(f"  生徒管理レポート  対象: {' / '.join(months)}")
    print(f"{'='*70}")
    print(f"  総生徒数: {len(summary)}名  要注意: {n_alert}名  3ヶ月継続: {n_consec}名  成長中: {n_grow}名")
    print(f"\n  {'生徒名':<10} {'出席率':>7} {'宿題率':>7} {'↑出席':>8} {'↑宿題':>8}  状態")
    print(f"  {'-'*60}")
    for s in summary:
        def diff_str(v):
            return f"+{v:.1f}%" if v > 0 else (f"{v:.1f}%" if v < 0 else "→ 0%")
        flags = []
        if s["alert"]:       flags.append("⚠ 要注意")
        if s["consecutive"]: flags.append("✓ 継続")
        if s["growing"]:     flags.append("↑ 成長")
        print(f"  {s['student']:<10} {s['att_rate']:>6.1f}% {s['hw_rate']:>6.1f}%"
              f"  {diff_str(s['att_diff']):>8}  {diff_str(s['hw_diff']):>8}  {'  '.join(flags)}")


# ── Excel 共通ヘルパー ─────────────────────────────────────

NAVY  = "203864"
ALERT_BG  = "FCE4D6"
GREEN_BG  = "C6EFCE"
YELLOW_BG = "FFEB9C"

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


# ── Sheet 1: 生徒別集計 ───────────────────────────────────

def _write_summary_sheet(ws, summary, months):
    ws.title = "生徒別集計"
    n_alert  = sum(1 for s in summary if s["alert"])
    n_consec = sum(1 for s in summary if s["consecutive"])
    n_grow   = sum(1 for s in summary if s["growing"])

    # タイトル
    ws.merge_cells("A1:K1")
    c = ws["A1"]
    c.value = "生徒別 出席・宿題 集計レポート"
    c.font = Font(size=14, bold=True, color=NAVY)
    c.alignment = Alignment(horizontal="center")
    c.fill = _fill("EAF0FA")

    # サマリーブロック（2行目）
    stats = [
        ("総生徒数", len(summary), "FFFFFF"),
        ("要注意生徒", n_alert, ALERT_BG),
        ("3ヶ月継続", n_consec, GREEN_BG),
        ("成長中", n_grow, "BDD7EE"),
    ]
    ws.merge_cells("A2:B2"); ws.merge_cells("C2:D2")
    ws.merge_cells("E2:F2"); ws.merge_cells("G2:H2")
    for i, (label, val, color) in enumerate(stats):
        col = i * 2 + 1
        lc = ws.cell(row=2, column=col, value=label)
        lc.fill = _fill(NAVY); lc.font = Font(color="FFFFFF", bold=True)
        lc.alignment = Alignment(horizontal="center")
        vc = ws.cell(row=3, column=col, value=f"{val}名")
        vc.fill = _fill(color); vc.font = Font(bold=True, size=13)
        vc.alignment = Alignment(horizontal="center")
    ws.row_dimensions[3].height = 28

    # ヘッダー行（5行目）
    HEADER_ROW = 5
    headers = ["生徒名", "総回数", "出席数", "出席率(%)", "宿題提出数", "宿題率(%)",
               "先月比\n出席率", "先月比\n宿題率", "3ヶ月\n継続", "成長", "状態"]
    for col, h in enumerate(headers, 1):
        c = _c(ws, HEADER_ROW, col, h, fill=NAVY, bold=True, fc="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[HEADER_ROW].height = 36

    # データ行
    for i, s in enumerate(summary, HEADER_ROW + 1):
        if s["alert"]:
            bg = ALERT_BG
        elif s["consecutive"]:
            bg = GREEN_BG
        else:
            bg = "F2F2F2" if i % 2 == 0 else "FFFFFF"

        _c(ws, i, 1,  s["student"],  fill=bg, align="left")
        _c(ws, i, 2,  s["total"],    fill=bg, num_fmt="#,##0")
        _c(ws, i, 3,  s["present"],  fill=bg, num_fmt="#,##0")

        # 出席率 — 赤文字 if alert
        ac = _c(ws, i, 4, round(s["att_rate"], 1), fill=bg, num_fmt="0.0")
        if s["alert"]: ac.font = Font(color="C00000", bold=True)

        _c(ws, i, 5,  s["hw_sub"],  fill=bg, num_fmt="#,##0")

        # 宿題率
        hc = _c(ws, i, 6, round(s["hw_rate"], 1), fill=bg, num_fmt="0.0")
        if s["hw_rate"] < ATTENDANCE_ALERT: hc.font = Font(color="C00000")

        # 先月比（出席）
        def diff_cell(row, col, val, bg_color):
            arrow = "↑" if val > 0 else ("↓" if val < 0 else "→")
            fc = "375623" if val > 0 else ("C00000" if val < 0 else "595959")
            c = _c(ws, row, col, f"{arrow}{val:+.1f}%", fill=bg_color)
            c.font = Font(color=fc, bold=(val != 0))
            return c

        diff_cell(i, 7, s["att_diff"], bg)
        diff_cell(i, 8, s["hw_diff"],  bg)

        # 継続
        consec_val = "✓ 3ヶ月" if s["consecutive"] else "—"
        cc = _c(ws, i, 9, consec_val, fill=bg)
        if s["consecutive"]: cc.font = Font(color="375623", bold=True)

        # 成長
        grow_val = "↑ 改善中" if s["growing"] else "→ 維持"
        gc = _c(ws, i, 10, grow_val, fill=bg)
        gc.font = Font(color="375623" if s["growing"] else "595959", bold=s["growing"])

        # 状態
        if s["alert"]:
            status, sc = "⚠ 要注意", "C00000"
        elif s["consecutive"] and s["growing"]:
            status, sc = "◎ 優秀", "375623"
        elif s["consecutive"]:
            status, sc = "○ 良好", "375623"
        else:
            status, sc = "△ 様子見", "595959"
        stc = _c(ws, i, 11, status, fill=bg)
        stc.font = Font(color=sc, bold=s["alert"])

    # 凡例
    leg_row = len(summary) + HEADER_ROW + 2
    ws.cell(row=leg_row, column=1, value="【凡例】").font = Font(bold=True)
    for j, (label, color) in enumerate([("要注意（出席率60%以下）", ALERT_BG),
                                          ("3ヶ月継続出席", GREEN_BG),
                                          ("通常", "FFFFFF")]):
        r = leg_row + 1 + j
        c = ws.cell(row=r, column=1, value=label)
        c.fill = _fill(color); c.border = _bd()
        c.alignment = Alignment(horizontal="center")

    for col, w in zip(range(1, 12), [12, 7, 7, 10, 9, 9, 10, 10, 9, 9, 10]):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = f"A{HEADER_ROW + 1}"


# ── Sheet 2: 月別推移ピボット ─────────────────────────────

def _write_monthly_sheet(ws, records, summary, months):
    ws.title = "月別推移"
    n = len(months)
    total_cols = 1 + 2 * n

    ws.merge_cells(f"A1:{get_column_letter(total_cols)}1")
    c = ws["A1"]
    c.value = "生徒別 月次推移（出席率・宿題提出率）"
    c.font = Font(size=13, bold=True, color=NAVY)
    c.alignment = Alignment(horizontal="center")
    c.fill = _fill("EAF0FA")

    # 月ヘッダー（行2）・サブヘッダー（行3）
    ws.merge_cells("A2:A3")
    c = ws["A2"]
    c.value = "生徒名"; c.fill = _fill(NAVY)
    c.font = Font(color="FFFFFF", bold=True)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = _bd()

    for i, m in enumerate(months):
        dt  = datetime.strptime(m, "%Y-%m")
        col = 2 + i * 2
        colL, colR = get_column_letter(col), get_column_letter(col + 1)
        ws.merge_cells(f"{colL}2:{colR}2")
        hc = ws.cell(row=2, column=col, value=f"{dt.year}年{dt.month}月")
        hc.fill = _fill(NAVY); hc.font = Font(color="FFFFFF", bold=True)
        hc.alignment = Alignment(horizontal="center", vertical="center")
        hc.border = _bd()
        _c(ws, 3, col,     "出席率(%)", fill="4472C4", bold=True, fc="FFFFFF")
        _c(ws, 3, col + 1, "宿題率(%)", fill="4472C4", bold=True, fc="FFFFFF")
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 22

    def rate_color(rate):
        return GREEN_BG if rate >= 80 else (YELLOW_BG if rate >= ATTENDANCE_ALERT else ALERT_BG)

    for row, s in enumerate(summary, 4):
        student = s["student"]
        bg = ALERT_BG if s["alert"] else (GREEN_BG if s["consecutive"] else "FFFFFF")
        _c(ws, row, 1, student, fill=bg, align="left")
        sr = [r for r in records if r["student"] == student]
        for i, m in enumerate(months):
            col = 2 + i * 2
            mr = [r for r in sr if r["month"] == m]
            if mr:
                att = sum(1 for r in mr if r["attendance"]) / len(mr) * 100
                hw  = sum(1 for r in mr if r["homework"])   / len(mr) * 100
                ac = _c(ws, row, col,     round(att, 1), fill=rate_color(att), num_fmt="0.0")
                hc = _c(ws, row, col + 1, round(hw,  1), fill=rate_color(hw),  num_fmt="0.0")
                if att < ATTENDANCE_ALERT: ac.font = Font(color="C00000", bold=True)
                if hw  < ATTENDANCE_ALERT: hc.font = Font(color="C00000")
            else:
                _c(ws, row, col,     "—", fill="D9D9D9")
                _c(ws, row, col + 1, "—", fill="D9D9D9")

    ws.column_dimensions["A"].width = 12
    for i in range(n):
        for col in [2 + i * 2, 3 + i * 2]:
            ws.column_dimensions[get_column_letter(col)].width = 10
    ws.freeze_panes = "B4"


# ── Sheet 3: 出席記録 ──────────────────────────────────────

def _write_detail_sheet(ws, records):
    ws.title = "出席記録"
    for col, h in enumerate(["日付", "生徒名", "出席", "宿題提出"], 1):
        _c(ws, 1, col, h, fill=NAVY, bold=True, fc="FFFFFF")
    ws.row_dimensions[1].height = 22

    for i, r in enumerate(records, 2):
        bg = "F2F2F2" if i % 2 == 0 else "FFFFFF"
        _c(ws, i, 1, r["date"].strftime("%Y/%m/%d"), fill=bg)
        _c(ws, i, 2, r["student"], fill=bg, align="left")

        att_v = "○ 出席" if r["attendance"] else "× 欠席"
        att_c = GREEN_BG if r["attendance"] else ALERT_BG
        ac = _c(ws, i, 3, att_v, fill=att_c)
        ac.font = Font(color="375623" if r["attendance"] else "C00000")

        hw_v = "○ 提出" if r["homework"] else "× 未提出"
        hw_c = "BDD7EE" if r["homework"] else YELLOW_BG
        _c(ws, i, 4, hw_v, fill=hw_c)

    ws.column_dimensions["A"].width = 13
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 10
    ws.column_dimensions["D"].width = 11
    ws.freeze_panes = "A2"


# ── Excel 書き出し ─────────────────────────────────────────

def write_excel(records, summary, months, path):
    wb = openpyxl.Workbook()
    _write_summary_sheet(wb.active, summary, months)
    _write_monthly_sheet(wb.create_sheet(), records, summary, months)
    _write_detail_sheet(wb.create_sheet(),  records)
    wb.save(path)


# ── メイン ────────────────────────────────────────────────

def main():
    input_file  = sys.argv[1] if len(sys.argv) > 1 else INPUT_FILE
    output_file = sys.argv[2] if len(sys.argv) > 2 else OUTPUT_FILE

    print(f"入力ファイル: {input_file}")
    records = load_data(input_file)
    print(f"{len(records)} 件のデータを読み込みました")
    if not records:
        print("データが見つかりませんでした。")
        return

    summary, months = calc_summary(records)
    print_summary(summary, months)
    write_excel(records, summary, months, output_file)
    print(f"\nExcel出力完了: {output_file}")


if __name__ == "__main__":
    main()
