import sys
from datetime import datetime, date, timedelta
from collections import defaultdict
import statistics
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

ACHIEVEMENT_LOW = 60.0
INPUT_FILE  = "sample_goals.xlsx"
OUTPUT_FILE = "goal_output.xlsx"

NAVY   = "1A3A5C"
TEAL   = "1A7A5C"
GOLD   = "FFD966"
SILVER = "D9D9D9"
BRONZE = "F4B942"
GREEN_BG  = "C6EFCE"
YELLOW_BG = "FFEB9C"
RED_BG    = "FCE4D6"
BLUE_BG   = "D9E1F2"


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
        dt = _to_date(d.get("日付"))
        if dt is None: continue
        goal = str(d.get("目標名") or "").strip()
        if not goal: continue
        try: mins = int(float(d.get("実施時間") or 0))
        except: mins = 0
        try: ach = min(100, max(0, int(float(d.get("達成度") or 0))))
        except: ach = 0
        records.append({
            "date":        dt,
            "month":       dt.strftime("%Y-%m"),
            "week":        f"{dt.isocalendar()[0]}-W{dt.isocalendar()[1]:02d}",
            "goal":        goal,
            "action":      str(d.get("行動内容") or "").strip(),
            "minutes":     mins,
            "achievement": ach,
        })
    records.sort(key=lambda r: (r["date"], r["goal"]))
    return records


# ── 継続日数計算 ───────────────────────────────────────────

def calc_streak(records, goal, today):
    dates = sorted(set(r["date"] for r in records if r["goal"] == goal))
    if not dates: return 0, 0

    date_set = set(dates)
    last = dates[-1]
    current = 0
    if (today - last).days <= 1:
        check = last
        while check in date_set:
            current += 1
            check -= timedelta(days=1)

    max_s = cur_s = 1
    for i in range(1, len(dates)):
        if (dates[i] - dates[i-1]).days == 1:
            cur_s += 1
            max_s = max(max_s, cur_s)
        else:
            cur_s = 1
    max_s = max(max_s, current)

    return current, max_s


def get_recent_history(records, goal, today, days=21):
    date_set = set(r["date"] for r in records if r["goal"] == goal)
    return "".join(
        "●" if (today - timedelta(days=days - 1 - i)) in date_set else "○"
        for i in range(days)
    )


# ── 改善コメント生成 ────────────────────────────────────────

def _generate_comment(avg_ach, ach_std, freq_per_week, avg_time, current_streak, trend):
    parts = []

    if avg_ach >= 85:
        parts.append(f"達成度{avg_ach:.0f}% — 非常に良い水準です")
    elif avg_ach >= 70:
        parts.append(f"達成度{avg_ach:.0f}% — 良好。さらなる質の向上を")
    elif avg_ach >= 55:
        parts.append(f"達成度{avg_ach:.0f}% — 目標の具体化・細分化が効果的")
    else:
        parts.append(f"達成度{avg_ach:.0f}% — 目標の難易度を一段階下げることを推奨")

    if ach_std > 28:
        parts.append(f"達成度のムラが大（σ≈{ach_std:.0f}）。時間・場所を固定すると安定します")

    if freq_per_week < 2:
        parts.append(f"週{freq_per_week:.1f}回と頻度が不足。週3回以上を目指しましょう")

    if current_streak == 0:
        parts.append("最近の取り組みが途切れています。今日から再スタートを")
    elif current_streak < 3:
        parts.append(f"{current_streak}日連続中。まず7日連続達成を目指しましょう")
    elif current_streak < 14:
        parts.append(f"{current_streak}日連続中。21日連続を次の目標に")
    else:
        parts.append(f"{current_streak}日連続中 — 素晴らしい継続力です！")

    if trend is not None:
        if trend >= 10:
            parts.append(f"先月比+{trend:.0f}pt と大幅改善中")
        elif trend <= -10:
            parts.append(f"先月比{trend:.0f}pt と低下傾向。要因を振り返りましょう")

    if avg_time > 45 and avg_ach < 60:
        parts.append("時間はかけているが達成度が低い。取り組み方の見直しを")

    return " / ".join(parts) + "。"


# ── 目標別サマリー集計 ──────────────────────────────────────

def calc_goal_summary(records, today):
    goals = sorted(set(r["goal"] for r in records))
    all_months = sorted(set(r["month"] for r in records))
    first_date = min(r["date"] for r in records)
    total_weeks = max(1, (today - first_date).days / 7)

    summaries = []
    for goal in goals:
        gr = [r for r in records if r["goal"] == goal]
        n = len(gr)
        total_mins = sum(r["minutes"] for r in gr)
        avg_time   = total_mins / n if n else 0
        avg_ach    = sum(r["achievement"] for r in gr) / n if n else 0
        ach_vals   = [r["achievement"] for r in gr]
        ach_std    = statistics.stdev(ach_vals) if len(ach_vals) > 1 else 0
        freq       = n / total_weeks
        current_s, max_s = calc_streak(records, goal, today)
        last_date  = max(r["date"] for r in gr)

        months_with_data = sorted(set(r["month"] for r in gr))
        trend = None
        if len(months_with_data) >= 2:
            cm, pm = months_with_data[-1], months_with_data[-2]
            cr = [r for r in gr if r["month"] == cm]
            pr = [r for r in gr if r["month"] == pm]
            trend = (sum(r["achievement"] for r in cr) / len(cr) -
                     sum(r["achievement"] for r in pr) / len(pr))

        comment = _generate_comment(avg_ach, ach_std, freq, avg_time, current_s, trend)

        summaries.append({
            "goal": goal, "sessions": n,
            "total_hours": total_mins / 60,
            "avg_time": avg_time, "avg_ach": avg_ach, "ach_std": ach_std,
            "freq": freq, "current_streak": current_s, "max_streak": max_s,
            "last_date": last_date, "trend": trend, "comment": comment,
            "alert": avg_ach < ACHIEVEMENT_LOW,
        })

    return sorted(summaries, key=lambda x: -x["avg_ach"])


# ── 週別・月別集計 ─────────────────────────────────────────

def calc_monthly_trend(records):
    d = defaultdict(lambda: defaultdict(lambda: {"mins": 0, "cnt": 0}))
    for r in records:
        d[r["month"]][r["goal"]]["mins"] += r["minutes"]
        d[r["month"]][r["goal"]]["cnt"]  += 1
    return dict(sorted(d.items()))


def calc_weekly_trend(records):
    d = defaultdict(lambda: defaultdict(lambda: {"mins": 0, "cnt": 0}))
    for r in records:
        d[r["week"]][r["goal"]]["mins"] += r["minutes"]
        d[r["week"]][r["goal"]]["cnt"]  += 1
    return dict(sorted(d.items()))


# ── コンソール出力 ─────────────────────────────────────────

def print_summary(summary, monthly, today):
    print(f"\n{'='*72}")
    print(f"  目標管理レポート  ({today})")
    print(f"{'='*72}")
    n_alert = sum(1 for s in summary if s["alert"])
    print(f"  目標数: {len(summary)}  要改善: {n_alert}  "
          f"平均達成度: {sum(s['avg_ach'] for s in summary)/len(summary):.1f}%\n")

    print(f"  {'目標名':<16} {'達成度':>7} {'総時間':>8} {'週頻度':>7} {'継続':>6}  コメント概要")
    print(f"  {'-'*68}")
    for s in summary:
        alert = "⚠" if s["alert"] else " "
        print(f"  {alert}{s['goal']:<15} {s['avg_ach']:>6.1f}% "
              f"{s['total_hours']:>6.1f}h {s['freq']:>6.1f}回/週 "
              f"{s['current_streak']:>4}日  {s['comment'][:40]}…")

    print(f"\n  月別 行動時間（時間）")
    goals = [s["goal"] for s in summary]
    header = f"  {'月':<8}" + "".join(f"{g[:6]:>8}" for g in goals) + f"{'合計':>8}"
    print(header)
    print(f"  {'-'*(8+8*len(goals)+8)}")
    for month, gdata in monthly.items():
        dt = datetime.strptime(month, "%Y-%m")
        label = f"{dt.year}年{dt.month}月"
        total = sum(v["mins"] for v in gdata.values()) / 60
        row = f"  {label:<8}" + "".join(
            f"{gdata.get(g, {}).get('mins', 0)/60:>8.1f}" for g in goals
        ) + f"{total:>8.1f}"
        print(row)

    print(f"\n  継続日数ランキング")
    streak_sorted = sorted(summary, key=lambda x: -x["current_streak"])
    for rank, s in enumerate(streak_sorted, 1):
        bar = "▮" * min(s["current_streak"], 30) + "▯" * max(0, 30 - s["current_streak"])
        print(f"  {rank}. {s['goal']:<16} {s['current_streak']:>3}日  {bar}")


# ── Excel 共通ヘルパー ─────────────────────────────────────

def _fill(c): return PatternFill(start_color=c, end_color=c, fill_type="solid")
def _bd():
    t = Side(style="thin")
    return Border(left=t, right=t, top=t, bottom=t)

def _c(ws, row, col, val=None, fill=None, bold=False, align="center", fc=None,
       num_fmt=None, wrap=False):
    c = ws.cell(row=row, column=col, value=val)
    if fill: c.fill = _fill(fill)
    kw = {"bold": bold}
    if fc: kw["color"] = fc
    c.font = Font(**kw)
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    c.border = _bd()
    if num_fmt: c.number_format = num_fmt
    return c


# ── Sheet 1: 目標サマリー ──────────────────────────────────

def _write_summary_sheet(ws, summary, today):
    ws.title = "目標サマリー"
    total_cols = 9

    # タイトル
    ws.merge_cells(f"A1:{get_column_letter(total_cols)}1")
    c = ws["A1"]
    c.value = f"目標管理レポート　（{today.strftime('%Y年%m月%d日')}現在）"
    c.font = Font(size=14, bold=True, color=NAVY)
    c.alignment = Alignment(horizontal="center")
    c.fill = _fill("EAF0FA")

    # サマリーブロック
    n_alert   = sum(1 for s in summary if s["alert"])
    n_good    = sum(1 for s in summary if s["avg_ach"] >= 80)
    total_h   = sum(s["total_hours"] for s in summary)
    avg_all   = sum(s["avg_ach"] for s in summary) / len(summary) if summary else 0
    top_streak = max((s["current_streak"] for s in summary), default=0)

    stats = [
        ("目標数",      f"{len(summary)}件",   "FFFFFF"),
        ("要改善",      f"{n_alert}件",        RED_BG),
        ("達成率優良",  f"{n_good}件",         GREEN_BG),
        ("平均達成度",  f"{avg_all:.1f}%",     YELLOW_BG),
        ("累計時間",    f"{total_h:.1f}h",     BLUE_BG),
        ("最長連続",    f"{top_streak}日",     GOLD),
    ]
    for i, (label, val, color) in enumerate(stats):
        col = i + 1
        lc = ws.cell(row=2, column=col, value=label)
        lc.fill = _fill(NAVY); lc.font = Font(color="FFFFFF", bold=True, size=9)
        lc.alignment = Alignment(horizontal="center")
        vc = ws.cell(row=3, column=col, value=val)
        vc.fill = _fill(color); vc.font = Font(bold=True, size=12)
        vc.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[3].height = 30
    ws.merge_cells("G2:I2"); ws.merge_cells("G3:I3")

    # ヘッダー
    HEADER_ROW = 5
    headers = ["目標名", "記録数", "総時間(h)", "平均時間(分)", "達成度(%)",
               "ムラ(σ)", "週頻度", "連続(日)", "コメント"]
    for col, h in enumerate(headers, 1):
        c = _c(ws, HEADER_ROW, col, h, fill=NAVY, bold=True, fc="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[HEADER_ROW].height = 36

    for i, s in enumerate(summary, HEADER_ROW + 1):
        if s["alert"]:
            bg = RED_BG
        elif s["avg_ach"] >= 80:
            bg = GREEN_BG
        else:
            bg = "F2F2F2" if i % 2 == 0 else "FFFFFF"

        _c(ws, i, 1, s["goal"],                  fill=bg, align="left")
        _c(ws, i, 2, s["sessions"],               fill=bg, num_fmt="#,##0")
        _c(ws, i, 3, round(s["total_hours"], 1),  fill=bg, num_fmt="0.0")
        _c(ws, i, 4, round(s["avg_time"], 0),     fill=bg, num_fmt="0")

        ac = _c(ws, i, 5, round(s["avg_ach"], 1), fill=bg, num_fmt="0.0")
        if s["alert"]: ac.font = Font(color="C00000", bold=True)
        elif s["avg_ach"] >= 80: ac.font = Font(color="375623", bold=True)

        std_c = _c(ws, i, 6, round(s["ach_std"], 1), fill=bg, num_fmt="0.0")
        if s["ach_std"] > 28: std_c.font = Font(color="C00000")

        _c(ws, i, 7, round(s["freq"], 1), fill=bg, num_fmt="0.0")

        sc = _c(ws, i, 8, s["current_streak"], fill=bg, num_fmt="#,##0")
        if s["current_streak"] >= 14: sc.font = Font(color="375623", bold=True)

        _c(ws, i, 9, s["comment"], fill=bg, align="left", wrap=True)
        ws.row_dimensions[i].height = 40

    # 列幅
    for col, w in enumerate([18, 7, 9, 11, 10, 8, 8, 9, 52], 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = f"A{HEADER_ROW + 1}"


# ── Sheet 2: 時間推移 ──────────────────────────────────────

def _trend_table(ws, start_row, title, periods, goals, data_func, period_label_func):
    """汎用的な推移テーブルを描画する。"""
    n = len(goals)
    total_cols = 1 + n + 1  # 期間 + 目標ごと + 合計

    ws.merge_cells(f"A{start_row}:{get_column_letter(total_cols)}{start_row}")
    c = ws[f"A{start_row}"]
    c.value = title
    c.font = Font(bold=True, color=NAVY, size=12)
    c.alignment = Alignment(horizontal="left")
    c.fill = _fill("EAF0FA")

    hr = start_row + 1
    _c(ws, hr, 1, "期間", fill=NAVY, bold=True, fc="FFFFFF")
    for gi, g in enumerate(goals, 2):
        _c(ws, hr, gi, g, fill=NAVY, bold=True, fc="FFFFFF")
    _c(ws, hr, n + 2, "合計(h)", fill=NAVY, bold=True, fc="FFFFFF")

    total_col = defaultdict(float)
    for ri, period in enumerate(sorted(periods), 1):
        row = hr + ri
        bg = "F2F2F2" if ri % 2 == 0 else "FFFFFF"
        _c(ws, row, 1, period_label_func(period), fill=bg)
        row_total = 0.0
        for gi, g in enumerate(goals, 2):
            val = data_func(period, g)
            hrs = round(val / 60, 1)
            row_total += hrs
            total_col[g] += hrs
            cell_fill = bg if hrs > 0 else "EEEEEE"
            _c(ws, row, gi, hrs if hrs > 0 else "—", fill=cell_fill,
               num_fmt="0.0" if hrs > 0 else None)
        _c(ws, row, n + 2, round(row_total, 1), fill=bg, bold=True, num_fmt="0.0")

    # 合計行
    tr = hr + len(periods) + 1
    _c(ws, tr, 1, "合計", fill=BLUE_BG, bold=True)
    for gi, g in enumerate(goals, 2):
        _c(ws, tr, gi, round(total_col[g], 1), fill=BLUE_BG, bold=True, num_fmt="0.0")
    grand = sum(total_col.values())
    _c(ws, tr, n + 2, round(grand, 1), fill=BLUE_BG, bold=True, num_fmt="0.0")

    return tr + 2  # next available row


def _write_trend_sheet(ws, records, summary, monthly, weekly):
    ws.title = "時間推移"
    goals = [s["goal"] for s in summary]

    monthly_data = monthly
    weekly_data  = weekly

    def m_func(period, goal):
        return monthly_data.get(period, {}).get(goal, {}).get("mins", 0)

    def w_func(period, goal):
        return weekly_data.get(period, {}).get(goal, {}).get("mins", 0)

    def m_label(period):
        dt = datetime.strptime(period, "%Y-%m")
        return f"{dt.year}年{dt.month}月"

    def w_label(period):
        return period  # e.g., "2026-W17"

    next_row = _trend_table(ws, 1, "月別 行動時間（時間）",
                             list(monthly.keys()), goals, m_func, m_label)
    # Show last 8 weeks
    all_weeks = sorted(weekly.keys())
    recent_weeks = all_weeks[-8:]
    _trend_table(ws, next_row, "週別 行動時間（直近8週、単位：時間）",
                 recent_weeks, goals, w_func, w_label)

    ws.column_dimensions["A"].width = 12
    for gi, g in enumerate(goals, 2):
        ws.column_dimensions[get_column_letter(gi)].width = max(10, len(g) + 2)
    ws.column_dimensions[get_column_letter(len(goals) + 2)].width = 9


# ── Sheet 3: 継続日数ランキング ─────────────────────────────

def _write_streak_sheet(ws, summary, records, today):
    ws.title = "継続日数"
    streak_sorted = sorted(summary, key=lambda x: -x["current_streak"])
    rank_colors = [GOLD, SILVER, BRONZE]

    ws.merge_cells("A1:G1")
    c = ws["A1"]
    c.value = f"継続日数ランキング　（直近21日のアクティビティ: ●=実施  ○=未実施）"
    c.font = Font(size=13, bold=True, color=NAVY)
    c.alignment = Alignment(horizontal="center")
    c.fill = _fill("EAF0FA")

    headers = ["順位", "目標名", "現在の連続", "最長連続", "最終記録日", "直近21日", "改善コメント"]
    for col, h in enumerate(headers, 1):
        _c(ws, 2, col, h, fill=NAVY, bold=True, fc="FFFFFF")
    ws.row_dimensions[2].height = 22

    for i, s in enumerate(streak_sorted, 3):
        rank = i - 2
        bg = rank_colors[rank - 1] if rank <= 3 else ("F2F2F2" if i % 2 == 0 else "FFFFFF")
        history = get_recent_history(records, s["goal"], today, days=21)

        rc = _c(ws, i, 1, f"{rank}位", fill=bg, bold=(rank <= 3))
        if rank == 1:
            rc.font = Font(bold=True, color="8B6914")
        elif rank == 2:
            rc.font = Font(bold=True, color="595959")
        elif rank == 3:
            rc.font = Font(bold=True, color="7B4F00")

        _c(ws, i, 2, s["goal"],                    fill=bg, align="left")

        sc = _c(ws, i, 3, f"{s['current_streak']}日", fill=bg, bold=True)
        if s["current_streak"] >= 14: sc.font = Font(color="375623", bold=True)
        elif s["current_streak"] == 0: sc.font = Font(color="C00000")

        _c(ws, i, 4, f"{s['max_streak']}日",  fill=bg)
        _c(ws, i, 5, s["last_date"].strftime("%Y/%m/%d"), fill=bg)
        _c(ws, i, 6, history,                  fill=bg, align="left")

        comment_short = s["comment"][:60] + "…" if len(s["comment"]) > 60 else s["comment"]
        _c(ws, i, 7, comment_short, fill=bg, align="left", wrap=True)
        ws.row_dimensions[i].height = 36

    for col, w in zip(range(1, 8), [7, 18, 11, 11, 13, 24, 42]):
        ws.column_dimensions[get_column_letter(col)].width = w


# ── Sheet 4: 行動記録 ──────────────────────────────────────

def _write_detail_sheet(ws, records):
    ws.title = "行動記録"
    for col, h in enumerate(["日付", "目標名", "行動内容", "実施時間(分)", "達成度(%)"], 1):
        _c(ws, 1, col, h, fill=NAVY, bold=True, fc="FFFFFF")
    ws.row_dimensions[1].height = 22

    for i, r in enumerate(records, 2):
        ach = r["achievement"]
        bg = GREEN_BG if ach >= 80 else (YELLOW_BG if ach >= 60 else RED_BG)
        row_bg = "F2F2F2" if i % 2 == 0 else "FFFFFF"
        _c(ws, i, 1, r["date"].strftime("%Y/%m/%d"), fill=row_bg)
        _c(ws, i, 2, r["goal"],    fill=row_bg, align="left")
        _c(ws, i, 3, r["action"],  fill=row_bg, align="left")
        _c(ws, i, 4, r["minutes"], fill=row_bg, num_fmt="#,##0")
        ac = _c(ws, i, 5, ach, fill=bg, num_fmt="0")
        if ach < ACHIEVEMENT_LOW: ac.font = Font(color="C00000", bold=True)
        elif ach >= 80: ac.font = Font(color="375623")

    for col, w in zip(range(1, 6), [13, 18, 28, 13, 12]):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "A2"


# ── Excel 書き出し ─────────────────────────────────────────

def write_excel(records, summary, monthly, weekly, path):
    wb = openpyxl.Workbook()
    _write_summary_sheet(wb.active, summary, max(r["date"] for r in records))
    _write_trend_sheet(wb.create_sheet(), records, summary, monthly, weekly)
    _write_streak_sheet(wb.create_sheet(), summary, records,
                        max(r["date"] for r in records))
    _write_detail_sheet(wb.create_sheet(), records)
    wb.save(path)


# ── メイン ────────────────────────────────────────────────

def main():
    input_file  = sys.argv[1] if len(sys.argv) > 1 else INPUT_FILE
    output_file = sys.argv[2] if len(sys.argv) > 2 else OUTPUT_FILE

    print(f"入力ファイル: {input_file}")
    records = load_data(input_file)
    print(f"{len(records)} 件のデータを読み込みました")
    if not records: return

    today   = max(r["date"] for r in records)
    summary = calc_goal_summary(records, today)
    monthly = calc_monthly_trend(records)
    weekly  = calc_weekly_trend(records)

    print_summary(summary, monthly, today)
    write_excel(records, summary, monthly, weekly, output_file)
    print(f"\nExcel出力完了: {output_file}")


if __name__ == "__main__":
    main()
