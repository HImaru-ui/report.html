"""
ai_report.py ― ルールベースで各アプリのデータを自動分析してレポートを生成する
(Claude API 不要 / openpyxl のみ)
Usage: python3 ai_report.py
"""
import re, os
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUTPUT_FILE = "ai_report.xlsx"


# ─────────────────────────────────────────────────────────────────
# ユーティリティ
# ─────────────────────────────────────────────────────────────────

def _num(val):
    """セル値から数値を抽出する。取得できなければ None。"""
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return float(val)
    m = re.search(r"-?[\d]+\.?[\d]*", str(val or ""))
    return float(m.group()) if m else None

def _s(val):
    return str(val).strip() if val is not None else ""

def _rows(ws, n=100):
    return [list(r) for r in ws.iter_rows(min_row=1, max_row=n, values_only=True)]

def _find_header(rows, keyword):
    """指定キーワードを含む行インデックスを返す。"""
    return next((i for i, r in enumerate(rows) if any(keyword in _s(v) for v in r)), None)


class Finding:
    """改善提案の1項目。level: 'good' | 'warn' | 'alert'"""
    LABEL = {"good": "✓ 良好", "warn": "⚠ 注意", "alert": "✖ 要改善"}
    FILL  = {"good": "C6EFCE", "warn": "FFEB9C", "alert": "FCE4D6"}
    FC    = {"good": "375623", "warn": "7D4F00", "alert": "C00000"}

    def __init__(self, level, title, detail=""):
        self.level, self.title, self.detail = level, title, detail


# ─────────────────────────────────────────────────────────────────
# ① 勤怠管理
# ─────────────────────────────────────────────────────────────────

def analyze_kintai(path):
    metrics, findings = {}, []
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb["月次サマリー"] if "月次サマリー" in wb.sheetnames else wb.active

        # キーバリュー形式で読み込み
        kv = {}
        for row in _rows(ws, 20):
            k = _s(row[0])
            if k:
                kv[k] = row[1] if len(row) > 1 else None

        ot_h    = _num(kv.get("総残業時間"))
        avg_ot  = _num(kv.get("1日平均残業"))
        paid    = _num(kv.get("有給日数"))
        work_d  = _num(kv.get("出勤日数"))
        total_h = _num(kv.get("総勤務時間"))

        metrics = {
            "集計月":     _s(kv.get("集計月")),
            "出勤日数":   f"{int(work_d  or 0)} 日",
            "有給日数":   f"{int(paid    or 0)} 日",
            "総勤務時間": f"{total_h or 0:.1f} h",
            "総残業時間": f"{ot_h    or 0:.1f} h",
            "1日平均残業": f"{avg_ot or 0:.2f} h",
        }

        # ── 残業時間チェック ──────────────────────────────────
        if ot_h is not None:
            if ot_h >= 60:
                findings.append(Finding("alert",
                    f"月間残業 {ot_h:.0f} 時間（過労死ライン超）",
                    "緊急に業務量を削減し、上長・産業医への相談を行ってください。"))
            elif ot_h >= 45:
                findings.append(Finding("alert",
                    f"月間残業 {ot_h:.0f} 時間（健康リスクあり）",
                    "残業の主要因を特定し、業務の棚卸しと優先度の見直しを即実施しましょう。"))
            elif ot_h >= 20:
                findings.append(Finding("warn",
                    f"月間残業 {ot_h:.0f} 時間（月20時間超）",
                    "会議の削減・定型作業の自動化・業務の優先度整理を検討しましょう。"))
            else:
                findings.append(Finding("good",
                    f"月間残業 {ot_h:.0f} 時間（適正範囲）",
                    "残業時間は適正範囲内です。現在のワークスタイルを維持してください。"))

        # ── 1日平均残業チェック ──────────────────────────────
        if avg_ot is not None and avg_ot >= 3:
            findings.append(Finding("warn",
                f"1日平均残業 {avg_ot:.1f} 時間",
                "重要タスクを午前中に集中させる「タイムブロッキング」が効果的です。"))

        # ── 有給チェック ─────────────────────────────────────
        if paid is not None:
            if paid == 0:
                findings.append(Finding("warn",
                    "有給休暇 未取得",
                    "年5日取得は法律上の義務です。翌月にあらかじめ日程をカレンダー予約しましょう。"))
            elif paid <= 1:
                findings.append(Finding("warn",
                    f"有給取得 {int(paid)} 日（少ない）",
                    "月1回以上の取得を目標に、月初に日程を確保しましょう。"))
            else:
                findings.append(Finding("good",
                    f"有給取得 {int(paid)} 日（適切）",
                    "計画的に有給を取得できています。この習慣を継続してください。"))

        # ── 1日平均勤務チェック ──────────────────────────────
        if total_h and work_d and work_d > 0 and (total_h / work_d) > 10:
            findings.append(Finding("warn",
                f"1日平均勤務 {total_h/work_d:.1f} 時間（長時間傾向）",
                "業務の分担や効率化について上長と相談することを推奨します。"))

    except Exception as e:
        findings.append(Finding("alert", f"データ読込エラー: {e}"))

    return metrics, findings


# ─────────────────────────────────────────────────────────────────
# ② 家計管理
# ─────────────────────────────────────────────────────────────────

def analyze_kakeibo(path):
    metrics, findings = {}, []
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb["カテゴリ集計"] if "カテゴリ集計" in wb.sheetnames else wb.active
        rows = _rows(ws, 20)
        hdr = _find_header(rows, "カテゴリ")

        cat, prev_total, curr_total = {}, 0, 0
        if hdr is not None:
            for row in rows[hdr + 1:]:
                name = _s(row[0])
                if not name:
                    continue
                if "合計" in name:
                    prev_total = _num(row[1]) or 0
                    curr_total = _num(row[2]) or 0
                    continue
                cat[name] = {"prev": _num(row[1]) or 0, "curr": _num(row[2]) or 0}

        metrics = {
            "先月合計": f"¥{int(prev_total):,}",
            "今月合計": f"¥{int(curr_total):,}",
            "増減":     f"¥{int(curr_total - prev_total):+,}",
        }
        for k, v in cat.items():
            metrics[f"  {k}（今月）"] = f"¥{int(v['curr']):,}"

        if curr_total > 0:
            gaishoku = cat.get("外食",   {}).get("curr", 0)
            goraku   = cat.get("娯楽",   {}).get("curr", 0)
            koteihi  = cat.get("固定費", {}).get("curr", 0)
            shokuhi  = cat.get("食費",   {}).get("curr", 0)

            # 外食・娯楽費の割合
            waste_r = (gaishoku + goraku) / curr_total
            if waste_r > 0.30:
                findings.append(Finding("warn",
                    f"外食・娯楽費が支出の {waste_r*100:.0f}%（¥{int(gaishoku+goraku):,}）",
                    "月の予算を先に確保し、外食・娯楽は残額内に抑える「先取り節約」が効果的です。"))
            elif waste_r > 0.20:
                findings.append(Finding("warn",
                    f"外食・娯楽費が支出の {waste_r*100:.0f}%",
                    "週1回の「自炊デー」を設けるだけで月数千円の節約につながります。"))

            # 外食費
            if gaishoku > 20000:
                findings.append(Finding("warn",
                    f"外食費 ¥{int(gaishoku):,}（高め）",
                    "週末の食材作り置きで外食頻度を下げられます。月1万円以上の節約が期待できます。"))

            # 固定費割合
            if curr_total > 0 and koteihi / curr_total > 0.50:
                findings.append(Finding("warn",
                    f"固定費が支出の {koteihi/curr_total*100:.0f}%（¥{int(koteihi):,}）",
                    "不要なサブスクリプションや保険・通信プランの見直しを検討しましょう。"))

            # 食費
            if shokuhi > 40000:
                findings.append(Finding("warn",
                    f"食費 ¥{int(shokuhi):,}（高め）",
                    "特売日のまとめ買い・食材ロス削減で月5,000〜10,000円の節約が可能です。"))

            # 前月比
            if prev_total > 0:
                ratio = curr_total / prev_total
                if ratio > 1.15:
                    findings.append(Finding("alert",
                        f"今月支出が先月比 +{(ratio-1)*100:.0f}%（+¥{int(curr_total-prev_total):,}）",
                        "支出が大幅増です。増加カテゴリを特定し、来月は予算上限を先に設定しましょう。"))
                elif ratio > 1.05:
                    findings.append(Finding("warn",
                        f"今月支出が先月比 +{(ratio-1)*100:.0f}%（+¥{int(curr_total-prev_total):,}）",
                        "支出が徐々に増えています。日次の家計簿チェックを習慣にしましょう。"))
                else:
                    findings.append(Finding("good",
                        "今月の支出は先月並みに抑えられています",
                        "引き続き支出管理を継続してください。"))

        if not any(f.level in ("warn", "alert") for f in findings):
            findings.append(Finding("good", "支出バランスは概ね良好です",
                                    "現在のペースを維持してください。"))

    except Exception as e:
        findings.append(Finding("alert", f"データ読込エラー: {e}"))

    return metrics, findings


# ─────────────────────────────────────────────────────────────────
# ③ 売上管理
# ─────────────────────────────────────────────────────────────────

def analyze_sales(path):
    metrics, findings = {}, []
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
        products = []

        if "商品別集計" in wb.sheetnames:
            ws = wb["商品別集計"]
            rows = _rows(ws, 30)
            hdr = _find_header(rows, "商品名")
            if hdr is not None:
                hdrs = [_s(v) for v in rows[hdr]]
                for row in rows[hdr + 1:]:
                    name = _s(row[0])
                    if not name or "合計" in name:
                        continue
                    p = {hdrs[j]: row[j] for j in range(min(len(hdrs), len(row)))}
                    p["商品名"] = name
                    products.append(p)

        monthly = []
        if "月別推移" in wb.sheetnames:
            ws2 = wb["月別推移"]
            rows2 = _rows(ws2, 20)
            hdr2 = _find_header(rows2, "月")
            if hdr2 is not None:
                for row in rows2[hdr2 + 1:]:
                    label = _s(row[0])
                    if not label or "累計" in label:
                        continue
                    rev = _num(row[1])
                    if rev:
                        monthly.append({"label": label, "rev": rev,
                                        "profit": _num(row[3])})

        if products:
            total_rev = sum(_num(p.get("売上合計", 0)) or 0 for p in products)
            metrics["商品数"]   = f"{len(products)} 種"
            metrics["売上合計"] = f"¥{int(total_rev):,}"

            best_name, best_m = "", -999.0

            for p in products:
                name   = p["商品名"]
                margin = _num(p.get("利益率(%)"))
                rev    = _num(p.get("売上合計")) or 0
                metrics[f"  {name} 利益率"] = f"{margin:.1f}%" if margin is not None else "—"

                if margin is not None:
                    if margin < 15:
                        findings.append(Finding("alert",
                            f"{name}の利益率 {margin:.1f}%（危険水準）",
                            f"{name}は利益率が非常に低いです。価格改定または仕入れ先の切替を即検討してください。"))
                    elif margin < 20:
                        findings.append(Finding("warn",
                            f"{name}の利益率 {margin:.1f}%（20%基準以下）",
                            f"{name}の仕入れ価格交渉か販売価格の引き上げを検討しましょう。"))
                    if margin > best_m:
                        best_m, best_name = margin, name

                if total_rev > 0 and rev / total_rev > 0.40:
                    findings.append(Finding("warn",
                        f"{name}が売上の {rev/total_rev*100:.0f}% を占めている",
                        f"{name}への依存度が高いです。商品ラインナップの多角化を検討しましょう。"))

            if best_name and best_m > 30:
                findings.append(Finding("good",
                    f"{best_name}の利益率 {best_m:.1f}%（高利益率商品）",
                    f"{best_name}を積極的に拡販すると全体の収益性向上につながります。"))

            if len(monthly) >= 2:
                r0, r1 = monthly[-2]["rev"], monthly[-1]["rev"]
                if r1 < r0:
                    drop = (r0 - r1) / r0 * 100
                    findings.append(Finding("warn",
                        f"直近の売上が前月比 -{drop:.0f}%",
                        "リピート促進（ポイント・メルマガ）や新規集客施策を強化しましょう。"))
                else:
                    growth = (r1 - r0) / r0 * 100
                    findings.append(Finding("good",
                        f"直近の売上が前月比 +{growth:.0f}%（増加中）",
                        "成長要因を分析し、効果的な施策をさらに強化しましょう。"))

        if not findings:
            findings.append(Finding("good", "全商品の利益率は基準値以上です",
                                    "現在の仕入れ・価格戦略を維持してください。"))

    except Exception as e:
        findings.append(Finding("alert", f"データ読込エラー: {e}"))

    return metrics, findings


# ─────────────────────────────────────────────────────────────────
# ④ 生徒管理
# ─────────────────────────────────────────────────────────────────

def analyze_student(path):
    metrics, findings = {}, []
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb["生徒別集計"] if "生徒別集計" in wb.sheetnames else wb.active
        rows = _rows(ws, 30)
        hdr = _find_header(rows, "生徒名")

        students = []
        if hdr is not None:
            hdrs = [_s(v) for v in rows[hdr]]
            for row in rows[hdr + 1:]:
                name = _s(row[0])
                if not name:
                    continue
                s = {hdrs[j]: row[j] for j in range(min(len(hdrs), len(row)))}
                s["生徒名"] = name
                students.append(s)

        if students:
            total   = len(students)
            att_col = next((h for h in ["出席率(%)", "出席率"]
                            if any(h in s for s in students)), None)
            hw_col  = next((h for h in ["宿題率(%)", "宿題提出率(%)", "宿題率"]
                            if any(h in s for s in students)), None)

            att_rates = [_num(s.get(att_col)) for s in students
                         if _num(s.get(att_col)) is not None]
            metrics["総生徒数"]  = f"{total} 名"
            if att_rates:
                metrics["平均出席率"] = f"{sum(att_rates)/len(att_rates):.1f}%"

            alert_n = 0
            for s in students:
                name = s["生徒名"]
                att  = _num(s.get(att_col)) if att_col else None
                hw   = _num(s.get(hw_col))  if hw_col  else None
                metrics[f"  {name} 出席率"] = (f"{att:.0f}%" if att is not None else "—")

                if att is not None:
                    if att < 60:
                        alert_n += 1
                        findings.append(Finding("alert",
                            f"{name}の出席率 {att:.0f}%（要注意）",
                            f"速やかに保護者に連絡し欠席理由を確認してください。個別面談の実施を推奨します。"))
                    elif att < 75:
                        findings.append(Finding("warn",
                            f"{name}の出席率 {att:.0f}%（低め）",
                            f"次回授業で{name}さんに声がけし、授業の楽しさを感じてもらえる工夫をしましょう。"))

                if hw is not None and hw < 50:
                    findings.append(Finding("warn",
                        f"{name}の宿題提出率 {hw:.0f}%",
                        "宿題の量・難易度が合っていない可能性があります。個別に進捗を確認しましょう。"))

            metrics["要注意生徒"] = f"{alert_n} 名"

            if alert_n > 0 and total > 0 and alert_n / total >= 0.30:
                findings.append(Finding("alert",
                    f"要注意生徒が全体の {alert_n/total*100:.0f}%（{alert_n}/{total}名）",
                    "カリキュラムの難易度または指導方法を全体的に見直しましょう。"))

            consec_col = next((h for h in ["3ヶ月 継続", "3ヶ月継続"]
                               if any(h in s for s in students)), None)
            if consec_col:
                n_c = sum(1 for s in students if "✓" in _s(s.get(consec_col)))
                metrics["3ヶ月継続"] = f"{n_c} 名"
                if total > 0 and n_c / total >= 0.70:
                    findings.append(Finding("good",
                        f"3ヶ月継続生徒 {n_c}/{total}名（高い定着率）",
                        "継続率が高く、教室への信頼度が高いことが伺えます。"))

            if att_rates and sum(att_rates) / len(att_rates) >= 85:
                findings.append(Finding("good",
                    f"平均出席率 {sum(att_rates)/len(att_rates):.1f}%（良好）",
                    "全体として良好な出席状況です。引き続き丁寧な指導を続けてください。"))

        if not findings:
            findings.append(Finding("good", "全生徒の出席・提出状況は良好です"))

    except Exception as e:
        findings.append(Finding("alert", f"データ読込エラー: {e}"))

    return metrics, findings


# ─────────────────────────────────────────────────────────────────
# ⑤ 目標管理
# ─────────────────────────────────────────────────────────────────

def analyze_goal(path):
    metrics, findings = {}, []
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb["目標サマリー"] if "目標サマリー" in wb.sheetnames else wb.active
        rows = _rows(ws, 20)
        hdr = _find_header(rows, "目標名")

        goals = []
        if hdr is not None:
            hdrs = [_s(v) for v in rows[hdr]]
            for row in rows[hdr + 1:]:
                name = _s(row[0])
                if not name:
                    continue
                g = {hdrs[j]: row[j] for j in range(min(len(hdrs), len(row)))}
                g["目標名"] = name
                goals.append(g)

        if goals:
            ach_col    = next((h for h in ["達成度(%)", "達成度"]
                               if any(h in g for g in goals)), None)
            streak_col = next((h for h in ["連続(日)", "現在の連続"]
                               if any(h in g for g in goals)), None)

            metrics["目標数"] = f"{len(goals)} 件"
            ach_all = []

            for g in goals:
                name   = g["目標名"]
                ach    = _num(g.get(ach_col))    if ach_col    else None
                streak = _num(g.get(streak_col)) if streak_col else None
                freq   = _num(g.get("週頻度"))

                if ach is not None:
                    ach_all.append(ach)
                metrics[f"  {name} 達成度"] = f"{ach:.1f}%"    if ach    is not None else "—"
                metrics[f"  {name} 連続"]   = f"{int(streak or 0)} 日"

                # 達成度チェック
                if ach is not None:
                    if ach < 40:
                        findings.append(Finding("alert",
                            f"{name}の達成度 {ach:.0f}%（非常に低い）",
                            "目標の難易度を大幅に下げ「毎日5分だけ」という小さな目標から再スタートしましょう。"))
                    elif ach < 60:
                        findings.append(Finding("warn",
                            f"{name}の達成度 {ach:.0f}%（改善が必要）",
                            "目標をより小さなステップに細分化し、達成しやすい粒度に調整しましょう。"))
                    elif ach >= 80:
                        findings.append(Finding("good",
                            f"{name}の達成度 {ach:.0f}%（優秀）",
                            "高い達成度を維持しています。次のレベルの目標設定も検討しましょう。"))

                # 継続日数チェック
                if streak is not None:
                    if streak == 0:
                        findings.append(Finding("warn",
                            f"{name}の継続が途切れています",
                            "今日から再スタートしましょう。最初の3日間が最も重要です。"))
                    elif streak >= 14:
                        findings.append(Finding("good",
                            f"{name}が {int(streak)}日連続継続中",
                            "素晴らしい継続力です！21日のハビットループ形成が見えてきました。"))

                # 頻度チェック
                if freq is not None and freq < 2.0:
                    findings.append(Finding("warn",
                        f"{name}の取り組み頻度 週{freq:.1f}回（少ない）",
                        "カレンダーに週3回の予定を固定して登録しましょう。習慣化が容易になります。"))

            if ach_all:
                avg = sum(ach_all) / len(ach_all)
                metrics["平均達成度"] = f"{avg:.1f}%"
                metrics["要改善件数"] = f"{sum(1 for a in ach_all if a < 60)} 件"

        if not findings:
            findings.append(Finding("good", "全目標の達成度・継続状況は良好です",
                                    "このペースを維持してください。"))

    except Exception as e:
        findings.append(Finding("alert", f"データ読込エラー: {e}"))

    return metrics, findings


# ─────────────────────────────────────────────────────────────────
# Excel 出力ヘルパー
# ─────────────────────────────────────────────────────────────────

NAVY   = "1A3A5C"
ACCENT = "2E75B6"


def _fill(c):
    return PatternFill(start_color=c, end_color=c, fill_type="solid")

def _bd():
    s = Side(style="thin")
    return Border(left=s, right=s, top=s, bottom=s)

def _c(ws, row, col, val=None, fill=None, bold=False, align="center",
       fc=None, wrap=False, size=10):
    c = ws.cell(row=row, column=col, value=val)
    if fill:
        c.fill = _fill(fill)
    kw = {"bold": bold, "size": size}
    if fc:
        kw["color"] = fc
    c.font = Font(**kw)
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    c.border = _bd()
    return c


def _write_cover(ws, sections, gen_at):
    ws.title = "表紙"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 14

    ws.merge_cells("B2:C3")
    c = ws["B2"]
    c.value = "自動分析レポート"
    c.font = Font(size=18, bold=True, color="FFFFFF")
    c.fill = _fill(NAVY)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 34
    ws.row_dimensions[3].height = 34

    ws.merge_cells("B4:C4")
    c = ws["B4"]
    c.value = (f"生成日時: {gen_at.strftime('%Y年%m月%d日 %H:%M')}"
               "  ｜  ルールベース分析（API 不要）")
    c.font = Font(size=9, color="808080")
    c.alignment = Alignment(horizontal="center")
    ws.row_dimensions[5].height = 8

    ws.merge_cells("B6:C6")
    c = ws["B6"]
    c.value = "分析項目一覧"
    c.font = Font(bold=True, color="FFFFFF")
    c.fill = _fill(ACCENT)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[6].height = 22

    STATUS_FILL = {"完了": "C6EFCE", "スキップ": "FFEB9C", "エラー": "FCE4D6"}
    for i, sec in enumerate(sections, 7):
        status = "完了" if sec.get("ok") else ("スキップ" if sec.get("skip") else "エラー")
        c1 = ws.cell(row=i, column=2, value=f"{i - 6}. {sec['label']}")
        c1.font = Font(bold=True)
        c1.border = _bd()
        c1.alignment = Alignment(vertical="center", indent=1)
        ws.row_dimensions[i].height = 22

        c2 = ws.cell(row=i, column=3, value=status)
        c2.fill = _fill(STATUS_FILL.get(status, "FFFFFF"))
        c2.border = _bd()
        c2.alignment = Alignment(horizontal="center", vertical="center")


def _write_section(ws, label, metrics, findings, idx):
    ws.title = f"{idx}_{label[:6]}"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 38
    ws.column_dimensions["D"].width = 52

    ws.merge_cells("B1:D2")
    c = ws["B1"]
    c.value = f"{label}  ―  自動分析レポート"
    c.font = Font(size=13, bold=True, color="FFFFFF")
    c.fill = _fill(NAVY)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 12

    row = 4

    # ── 主要指標ブロック ──────────────────────────────────────
    if metrics:
        ws.merge_cells(f"B{row}:D{row}")
        c = ws.cell(row=row, column=2, value="■ 主要指標")
        c.font = Font(bold=True, color="FFFFFF", size=10)
        c.fill = _fill(ACCENT)
        c.alignment = Alignment(indent=1, vertical="center")
        ws.row_dimensions[row].height = 20
        row += 1

        for k, v in metrics.items():
            is_sub = k.startswith("  ")
            bg = "F0F4FA" if not is_sub else ("F8FBFF" if row % 2 == 0 else "FFFFFF")
            _c(ws, row, 2, "", fill=bg)
            _c(ws, row, 3, k.strip(), fill=bg, align="left",
               bold=not is_sub, fc=NAVY if not is_sub else None)
            _c(ws, row, 4, v, fill=bg, align="left")
            ws.row_dimensions[row].height = 18
            row += 1

        ws.row_dimensions[row].height = 8
        row += 1

    # ── 改善提案ブロック ──────────────────────────────────────
    ws.merge_cells(f"B{row}:D{row}")
    c = ws.cell(row=row, column=2, value="■ 分析・改善提案")
    c.font = Font(bold=True, color="FFFFFF", size=10)
    c.fill = _fill(ACCENT)
    c.alignment = Alignment(indent=1, vertical="center")
    ws.row_dimensions[row].height = 20
    row += 1

    for f in findings:
        fill = Finding.FILL[f.level]
        fc   = Finding.FC[f.level]
        lbl  = Finding.LABEL[f.level]
        _c(ws, row, 2, lbl,      fill=fill, fc=fc, bold=True, size=9)
        _c(ws, row, 3, f.title,  fill="FAFAFA", align="left", bold=True)
        _c(ws, row, 4, f.detail, fill="FAFAFA", align="left", wrap=True)
        est = max(1, len(f.detail) // 50 + 1)
        ws.row_dimensions[row].height = max(20, est * 15)
        row += 1
        ws.row_dimensions[row].height = 4
        row += 1

    # フッター
    row += 1
    c = ws.cell(row=row, column=4,
                value=f"生成日時: {datetime.now().strftime('%Y/%m/%d %H:%M')}  ｜  ルールベース自動分析")
    c.font = Font(size=8, color="AAAAAA")
    c.alignment = Alignment(horizontal="right")


# ─────────────────────────────────────────────────────────────────
# メイン
# ─────────────────────────────────────────────────────────────────

TARGETS = [
    {"label": "勤怠管理", "file": "output.xlsx",        "fn": analyze_kintai},
    {"label": "家計管理", "file": "kakeibo_output.xlsx", "fn": analyze_kakeibo},
    {"label": "売上管理", "file": "sales_output.xlsx",   "fn": analyze_sales},
    {"label": "生徒管理", "file": "student_output.xlsx", "fn": analyze_student},
    {"label": "目標管理", "file": "goal_output.xlsx",    "fn": analyze_goal},
]


def main():
    gen_at = datetime.now()
    sections, all_m, all_f = [], {}, {}

    print(f"\n{'='*58}")
    print("  自動分析レポート生成（ルールベース・API 不要）")
    print(f"  {gen_at.strftime('%Y/%m/%d %H:%M')}")
    print(f"{'='*58}\n")

    for t in TARGETS:
        label, path = t["label"], t["file"]
        print(f"  [{label}] {path} ... ", end="", flush=True)

        if not os.path.exists(path):
            print("スキップ（ファイルなし）")
            sections.append({"label": label, "ok": False, "skip": True})
            all_m[label] = {}
            all_f[label] = [Finding("warn", f"{path} が見つかりません",
                                    "先に各アプリを実行して出力ファイルを作成してください。")]
            continue

        m, f = t["fn"](path)
        a = sum(1 for x in f if x.level == "alert")
        w = sum(1 for x in f if x.level == "warn")
        g = sum(1 for x in f if x.level == "good")
        print(f"完了  ✖{a}件  ⚠{w}件  ✓{g}件")
        all_m[label], all_f[label] = m, f
        sections.append({"label": label, "ok": True})

    print(f"\n  Excel 出力: {OUTPUT_FILE} ... ", end="", flush=True)
    wb = openpyxl.Workbook()
    _write_cover(wb.active, sections, gen_at)
    for idx, t in enumerate(TARGETS, 1):
        lbl = t["label"]
        _write_section(wb.create_sheet(), lbl, all_m[lbl], all_f[lbl], idx)
    wb.save(OUTPUT_FILE)
    print("完了")
    print(f"  出力ファイル: {OUTPUT_FILE}\n")


if __name__ == "__main__":
    main()
