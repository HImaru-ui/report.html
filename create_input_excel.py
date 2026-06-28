"""
入力用Excelテンプレートを生成するスクリプト
Usage: python3 create_input_excel.py
"""
from datetime import date, timedelta
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

WEEKDAYS_JA = ["月", "火", "水", "木", "金", "土", "日"]


def _fill(color):
    return PatternFill(start_color=color, end_color=color, fill_type="solid")


def _border():
    t = Side(style="thin")
    return Border(left=t, right=t, top=t, bottom=t)


def _header_cell(ws, row, col, text, bg="1F497D"):
    c = ws.cell(row=row, column=col, value=text)
    c.fill = _fill(bg)
    c.font = Font(color="FFFFFF", bold=True, size=11)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = _border()
    return c


# ----------------------------------------------------------------
#  kintai_input.xlsx
# ----------------------------------------------------------------
def create_kintai_input(path="kintai_input.xlsx"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "2026年7月"

    bd = _border()

    # ---- ヘッダー ----
    for col, h in enumerate(["日付", "曜日", "出勤時刻", "退勤時刻", "有給フラグ"], 1):
        _header_cell(ws, 1, col, h)
    ws.row_dimensions[1].height = 24

    # ---- 7月1日〜31日 ----
    FILL_SAT  = _fill("DAE8FC")   # 土: 水色
    FILL_SUN  = _fill("F8CECC")   # 日: ピンク
    FILL_WEEK = _fill("FFFFFF")   # 平日: 白

    start = date(2026, 7, 1)
    for i in range(31):
        d   = start + timedelta(days=i)
        row = i + 2
        wd  = d.weekday()

        row_fill = FILL_SAT if wd == 5 else FILL_SUN if wd == 6 else FILL_WEEK

        # 日付
        c = ws.cell(row=row, column=1, value=d)
        c.number_format = "YYYY/MM/DD"
        c.fill = row_fill; c.border = bd
        c.alignment = Alignment(horizontal="center", vertical="center")

        # 曜日（自動表示）
        c = ws.cell(row=row, column=2, value=WEEKDAYS_JA[wd])
        c.fill = row_fill; c.border = bd
        c.alignment = Alignment(horizontal="center", vertical="center")
        if wd == 5:
            c.font = Font(color="0070C0", bold=True)
        elif wd == 6:
            c.font = Font(color="C00000", bold=True)

        # 出勤時刻・退勤時刻（時刻フォーマット）
        for col in (3, 4):
            c = ws.cell(row=row, column=col)
            c.number_format = "HH:MM"
            c.fill = row_fill; c.border = bd
            c.alignment = Alignment(horizontal="center", vertical="center")

        # 有給フラグ
        c = ws.cell(row=row, column=5)
        c.fill = row_fill; c.border = bd
        c.alignment = Alignment(horizontal="center", vertical="center")

    # ---- 有給フラグ ドロップダウン ----
    dv_flag = DataValidation(
        type="list", formula1='"0,1"', allow_blank=True,
        showErrorMessage=True,
        error="0 または 1 を選択してください", errorTitle="入力エラー",
    )
    dv_flag.promptTitle = "有給フラグ"
    dv_flag.prompt = "0: 通常出勤　/　1: 有給休暇"
    ws.add_data_validation(dv_flag)
    dv_flag.sqref = "E2:E32"

    # ---- 時刻入力ヒント ----
    dv_time = DataValidation(type="time", showErrorMessage=False)
    dv_time.promptTitle = "時刻入力"
    dv_time.prompt = "例: 9:00  /  18:30"
    ws.add_data_validation(dv_time)
    dv_time.sqref = "C2:D32"

    # ---- 列幅・ペイン固定 ----
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 6
    ws.column_dimensions["C"].width = 12
    ws.column_dimensions["D"].width = 12
    ws.column_dimensions["E"].width = 12
    ws.freeze_panes = "A2"

    # ---- 使い方メモ（G列） ----
    notes = [
        (1, "【入力方法】",                           Font(bold=True, color="1F497D")),
        (2, "出退勤時刻: 9:00 のように入力",           Font(color="404040")),
        (3, "土日は時刻を空欄のままでOK（自動スキップ）", Font(color="404040")),
        (4, "有給の日: フラグ列のドロップダウンで 1 を選択", Font(color="404040")),
        (5, "曜日列は変更不要（参照用）",              Font(color="808080", italic=True)),
        (6, "",                                        None),
        (7, "実行コマンド:",                           Font(bold=True, color="1F497D")),
        (8, "python3 kintai.py kintai_input.xlsx",    Font(color="0070C0")),
        (9, "  → output.xlsx に出力されます",          Font(color="808080", italic=True)),
        (10, "",                                       None),
        (11, "【色の凡例】",                           Font(bold=True, color="1F497D")),
    ]
    for r, text, font in notes:
        c = ws.cell(row=r, column=7, value=text)
        if font:
            c.font = font
        c.alignment = Alignment(horizontal="left")

    # 色凡例
    legends = [
        (12, "平日", "FFFFFF"),
        (13, "土曜", "DAE8FC"),
        (14, "日曜", "F8CECC"),
    ]
    for r, label, color in legends:
        c = ws.cell(row=r, column=7, value=label)
        c.fill = _fill(color)
        c.border = _border()
        c.alignment = Alignment(horizontal="center")

    ws.column_dimensions["G"].width = 42

    wb.save(path)
    print(f"✓  {path}  （2026年7月: 31行 / 有給フラグ ドロップダウン付き）")


# ----------------------------------------------------------------
#  kakeibo_input.xlsx
# ----------------------------------------------------------------
def create_kakeibo_input(path="kakeibo_input.xlsx"):
    CATEGORIES = ["食費", "外食", "固定費", "娯楽", "その他"]
    CAT_COLOR = {
        "食費":   "C6EFCE",
        "外食":   "FFEB9C",
        "固定費": "BDD7EE",
        "娯楽":   "E2B8E8",
        "その他": "D9D9D9",
    }
    DATA_ROWS = 200

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "家計簿入力"

    bd = _border()

    # ---- ヘッダー ----
    for col, h in enumerate(["日付", "店名", "金額", "カテゴリ"], 1):
        _header_cell(ws, 1, col, h, bg="C55A11")
    ws.row_dimensions[1].height = 24

    # ---- 入力行 ----
    row_fill = _fill("FAFAFA")
    for row in range(2, DATA_ROWS + 2):
        c = ws.cell(row=row, column=1)
        c.number_format = "YYYY/MM/DD"
        c.fill = row_fill; c.border = bd
        c.alignment = Alignment(horizontal="center", vertical="center")

        c = ws.cell(row=row, column=2)
        c.fill = row_fill; c.border = bd
        c.alignment = Alignment(horizontal="left", vertical="center")

        c = ws.cell(row=row, column=3)
        c.number_format = "#,##0"
        c.fill = row_fill; c.border = bd
        c.alignment = Alignment(horizontal="right", vertical="center")

        c = ws.cell(row=row, column=4)
        c.fill = row_fill; c.border = bd
        c.alignment = Alignment(horizontal="center", vertical="center")

    # ---- カテゴリ ドロップダウン ----
    dv = DataValidation(
        type="list",
        formula1='"' + ",".join(CATEGORIES) + '"',
        allow_blank=True,
        showErrorMessage=True,
        errorTitle="無効なカテゴリ",
        error="リストから選択してください",
    )
    dv.promptTitle = "カテゴリ選択"
    dv.prompt = "食費 / 外食 / 固定費 / 娯楽 / その他"
    ws.add_data_validation(dv)
    dv.sqref = f"D2:D{DATA_ROWS + 1}"

    # ---- 列幅・ペイン固定 ----
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 13
    ws.column_dimensions["D"].width = 11
    ws.freeze_panes = "A2"

    # ---- カテゴリ凡例・メモ（F列） ----
    ws.cell(row=1, column=6, value="【カテゴリ凡例】").font = Font(bold=True, color="C55A11")
    for i, (cat, color) in enumerate(CAT_COLOR.items(), 2):
        c = ws.cell(row=i, column=6, value=cat)
        c.fill = _fill(color)
        c.alignment = Alignment(horizontal="center")
        c.border = bd

    info = [
        (8,  "【入力方法】",                          Font(bold=True, color="C55A11")),
        (9,  "日付: クリックして日付を入力",            Font(color="404040")),
        (10, "金額: 数値のみ（¥不要）",               Font(color="404040")),
        (11, "カテゴリ: ドロップダウンから選択",        Font(color="404040")),
        (12, "",                                       None),
        (13, "実行コマンド:",                          Font(bold=True, color="C55A11")),
        (14, "python3 kakeibo.py kakeibo_input.xlsx", Font(color="0070C0")),
        (15, "  → kakeibo_output.xlsx に出力",        Font(color="808080", italic=True)),
    ]
    for r, text, font in info:
        c = ws.cell(row=r, column=6, value=text)
        if font:
            c.font = font
        c.alignment = Alignment(horizontal="left")

    ws.column_dimensions["F"].width = 36

    wb.save(path)
    print(f"✓  {path}  （入力行: {DATA_ROWS}行 / カテゴリ ドロップダウン付き）")



# ----------------------------------------------------------------
#  sales_input.xlsx  ／  sample_sales.xlsx
# ----------------------------------------------------------------
_SAMPLE_SALES = [
    # (日付, 商品名, 単価, 数量, 原価)
    ("2026-05-02", "ノートPC",       98000,  2, 76000),
    ("2026-05-03", "マウス",          3800, 10,  1200),
    ("2026-05-05", "キーボード",       7500,  5,  2800),
    ("2026-05-07", "デスクトップPC", 145000,  1, 118000),
    ("2026-05-08", "モニター",        42000,  2, 35500),
    ("2026-05-09", "USBハブ",         2500, 15,  2100),
    ("2026-05-12", "ヘッドセット",    14800,  3,  8200),
    ("2026-05-13", "マウス",          3800,  8,  1200),
    ("2026-05-14", "ノートPC",        98000,  1, 76000),
    ("2026-05-15", "Webカメラ",       8800,  4,  7500),
    ("2026-05-16", "スピーカー",      12000,  2,  7200),
    ("2026-05-19", "キーボード",       7500,  3,  2800),
    ("2026-05-20", "タブレット",      68000,  2, 52000),
    ("2026-05-21", "デスクトップPC", 145000,  2, 118000),
    ("2026-05-22", "マウス",          3800, 12,  1200),
    ("2026-05-23", "USBハブ",         2500, 20,  2100),
    ("2026-05-26", "ヘッドセット",    14800,  2,  8200),
    ("2026-05-27", "モニター",        42000,  1, 35500),
    ("2026-05-28", "ノートPC",        98000,  3, 76000),
    ("2026-05-29", "キーボード",       7500,  6,  2800),
    ("2026-05-30", "Webカメラ",       8800,  2,  7500),
    ("2026-05-31", "スピーカー",      12000,  3,  7200),
    ("2026-06-01", "マウス",          3800, 15,  1200),
    ("2026-06-02", "ノートPC",        98000,  2, 76000),
    ("2026-06-03", "タブレット",      68000,  1, 52000),
    ("2026-06-04", "キーボード",       7500,  8,  2800),
    ("2026-06-05", "USBハブ",         2500, 25,  2100),
    ("2026-06-08", "デスクトップPC", 145000,  1, 118000),
    ("2026-06-09", "モニター",        42000,  3, 35500),
    ("2026-06-10", "ヘッドセット",    14800,  4,  8200),
    ("2026-06-11", "Webカメラ",       8800,  3,  7500),
    ("2026-06-12", "ノートPC",        98000,  4, 76000),
    ("2026-06-15", "スピーカー",      12000,  5,  7200),
    ("2026-06-16", "マウス",          3800, 20,  1200),
    ("2026-06-17", "キーボード",       7500,  4,  2800),
    ("2026-06-18", "タブレット",      68000,  2, 52000),
    ("2026-06-19", "USBハブ",         2500, 18,  2100),
    ("2026-06-22", "デスクトップPC", 145000,  2, 118000),
    ("2026-06-23", "ヘッドセット",    14800,  3,  8200),
    ("2026-06-24", "モニター",        42000,  2, 35500),
    ("2026-06-25", "Webカメラ",       8800,  5,  7500),
    ("2026-06-26", "ノートPC",        98000,  3, 76000),
    ("2026-06-27", "スピーカー",      12000,  4,  7200),
    ("2026-06-28", "マウス",          3800, 10,  1200),
    ("2026-06-29", "キーボード",       7500,  5,  2800),
    ("2026-06-30", "タブレット",      68000,  3, 52000),
]


def _sales_sheet(ws, with_data=False):
    """共通シート構造を構築する。with_data=TrueでサンプルデータをA2以降に書く。"""
    bd = _border()
    GREEN = "1E5C3A"

    for col, h in enumerate(["日付", "商品名", "単価", "数量", "原価"], 1):
        c = ws.cell(row=1, column=col, value=h)
        c.fill = _fill(GREEN)
        c.font = Font(color="FFFFFF", bold=True, size=11)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = bd
    ws.row_dimensions[1].height = 24

    DATA_ROWS = len(_SAMPLE_SALES) if with_data else 200
    row_fill = _fill("FAFAFA")

    for row in range(2, DATA_ROWS + 2):
        idx = row - 2
        # 日付
        c = ws.cell(row=row, column=1,
                    value=_SAMPLE_SALES[idx][0] if with_data else None)
        if with_data:
            from datetime import datetime as _dt
            c.value = _dt.strptime(_SAMPLE_SALES[idx][0], "%Y-%m-%d").date()
        c.number_format = "YYYY/MM/DD"
        c.fill = row_fill; c.border = bd
        c.alignment = Alignment(horizontal="center", vertical="center")

        # 商品名
        c = ws.cell(row=row, column=2,
                    value=_SAMPLE_SALES[idx][1] if with_data else None)
        c.fill = row_fill; c.border = bd
        c.alignment = Alignment(horizontal="left", vertical="center")

        # 単価・数量・原価
        for col, cidx in zip((3, 4, 5), (2, 3, 4)):
            c = ws.cell(row=row, column=col,
                        value=_SAMPLE_SALES[idx][cidx] if with_data else None)
            c.number_format = "#,##0"
            c.fill = row_fill; c.border = bd
            c.alignment = Alignment(horizontal="right", vertical="center")

    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 12
    ws.column_dimensions["D"].width = 8
    ws.column_dimensions["E"].width = 12
    ws.freeze_panes = "A2"

    # 使い方メモ（G列）
    GREEN = "1E5C3A"
    notes = [
        (1, "【入力方法】",                          Font(bold=True, color=GREEN)),
        (2, "日付: YYYY/MM/DD 形式で入力",           Font(color="404040")),
        (3, "単価・原価: 数値のみ（¥不要）",          Font(color="404040")),
        (4, "数量: 個数を整数で入力",                Font(color="404040")),
        (5, "",                                      None),
        (6, "実行コマンド:",                         Font(bold=True, color=GREEN)),
        (7, "python3 sales.py sample_sales.xlsx",   Font(color="0070C0")),
        (8, "  → sales_output.xlsx に出力",         Font(color="808080", italic=True)),
        (9,  "",                                     None),
        (10, "【アラート基準】",                     Font(bold=True, color=GREEN)),
        (11, "利益率 20% 以下の商品を赤表示",        Font(color="C00000")),
    ]
    for r, text, font in notes:
        c = ws.cell(row=r, column=7, value=text)
        if font: c.font = font
        c.alignment = Alignment(horizontal="left")
    ws.column_dimensions["G"].width = 40


def create_sales_input(path="sales_input.xlsx"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "売上入力"
    _sales_sheet(ws, with_data=False)
    wb.save(path)
    print(f"✓  {path}  （空テンプレート / 入力行: 200行）")


def create_sample_sales(path="sample_sales.xlsx"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "売上データ"
    _sales_sheet(ws, with_data=True)
    wb.save(path)
    print(f"✓  {path}  （サンプルデータ: {len(_SAMPLE_SALES)}件 / 5月・6月）")



# ----------------------------------------------------------------
#  student_input.xlsx  ／  sample_students.xlsx
# ----------------------------------------------------------------
_SESSIONS = {
    "Apr": ["2026-04-03","2026-04-07","2026-04-10","2026-04-14",
            "2026-04-17","2026-04-21","2026-04-24","2026-04-28"],
    "May": ["2026-05-05","2026-05-08","2026-05-12","2026-05-15",
            "2026-05-19","2026-05-22","2026-05-26","2026-05-29"],
    "Jun": ["2026-06-02","2026-06-05","2026-06-09","2026-06-12",
            "2026-06-16","2026-06-19","2026-06-23","2026-06-26"],
}

_STUDENT_PATTERNS = {
    # (att_pattern, hw_pattern) per month — 8 sessions each
    "田中 太郎": {
        "Apr": ([1,1,1,1,1,1,1,1],[1,1,1,1,1,1,1,1]),
        "May": ([1,1,1,1,1,1,1,1],[1,1,1,1,1,1,1,0]),
        "Jun": ([1,1,1,1,1,1,0,1],[1,1,1,1,1,1,1,1]),
    },
    "佐藤 花子": {
        "Apr": ([1,0,1,1,0,1,0,1],[1,0,1,0,0,1,0,1]),
        "May": ([1,1,0,1,1,0,1,1],[1,0,1,1,0,0,1,1]),
        "Jun": ([1,1,1,0,1,1,1,1],[1,1,1,0,1,1,1,1]),
    },
    "山田 次郎": {
        "Apr": ([1,1,1,1,1,1,1,1],[1,1,1,1,1,1,1,1]),
        "May": ([1,1,1,0,1,1,1,1],[1,1,0,0,1,1,1,1]),
        "Jun": ([1,0,1,0,1,1,1,0],[1,0,0,0,1,1,0,1]),
    },
    "鈴木 美香": {
        "Apr": ([1,0,0,1,0,0,1,0],[0,0,0,1,0,0,1,0]),
        "May": ([0,1,0,1,0,1,0,1],[0,0,0,1,0,1,0,1]),
        "Jun": ([1,0,1,0,0,1,1,0],[0,0,1,0,0,1,1,0]),
    },
    "伊藤 健一": {
        "Apr": ([1,1,1,1,1,1,1,1],[1,0,1,1,0,1,1,1]),
        "May": ([1,1,1,1,1,1,1,1],[1,1,1,0,1,1,1,1]),
        "Jun": ([1,1,1,1,1,1,1,1],[1,1,1,1,1,1,1,1]),
    },
    "渡辺 由美": {            # 5月入会（Aprなし）
        "May": ([1,1,0,1,1,0,1,0],[0,1,0,1,1,0,0,1]),
        "Jun": ([1,1,0,1,1,1,1,1],[1,1,0,1,0,1,1,1]),
    },
    "中村 翔太": {
        "Apr": ([0,1,0,0,1,0,1,0],[0,1,1,0,1,1,1,1]),
        "May": ([1,0,0,1,0,0,0,1],[1,1,0,1,0,1,1,1]),
        "Jun": ([0,1,0,1,0,1,1,0],[0,1,1,0,1,1,1,1]),
    },
    "小林 愛子": {
        "Apr": ([1,0,1,0,1,0,1,1],[1,0,0,0,1,0,1,1]),
        "May": ([1,1,0,1,0,1,1,1],[1,1,0,1,0,1,1,1]),
        "Jun": ([1,1,1,0,1,1,1,1],[1,1,1,0,1,1,1,1]),
    },
    "加藤 誠": {
        "Apr": ([0,0,1,0,0,0,1,0],[0,0,0,0,0,0,1,0]),
        "May": ([1,0,0,0,1,0,1,0],[0,0,0,0,1,0,1,0]),
        "Jun": ([0,0,1,0,0,0,0,1],[0,0,0,0,0,0,0,1]),
    },
    "吉田 奈美": {
        "Apr": ([1,1,1,0,1,1,1,1],[1,1,1,0,1,1,1,1]),
        "May": ([1,1,1,0,1,1,1,1],[1,0,1,0,1,1,1,1]),
        "Jun": ([1,1,1,0,1,1,1,1],[1,1,0,1,0,1,1,1]),
    },
}

def _build_student_rows():
    from datetime import datetime as _dt
    rows = []
    for student, months in _STUDENT_PATTERNS.items():
        for mk, dates in _SESSIONS.items():
            if mk not in months: continue
            att_pat, hw_pat = months[mk]
            for i, d in enumerate(dates):
                rows.append((
                    _dt.strptime(d, "%Y-%m-%d").date(),
                    student,
                    att_pat[i],
                    hw_pat[i],
                ))
    rows.sort(key=lambda r: (r[0], r[1]))
    return rows


def create_student_input(path="student_input.xlsx"):
    from openpyxl.worksheet.datavalidation import DataValidation
    TEAL = "1A5276"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "出席記録入力"
    bd = _border()

    for col, h in enumerate(["日付","生徒名","出席","宿題提出"], 1):
        c = ws.cell(row=1, column=col, value=h)
        c.fill = _fill(TEAL); c.font = Font(color="FFFFFF", bold=True, size=11)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = bd
    ws.row_dimensions[1].height = 24

    row_fill = _fill("FAFAFA")
    DATA_ROWS = 300
    for row in range(2, DATA_ROWS + 2):
        c = ws.cell(row=row, column=1)
        c.number_format = "YYYY/MM/DD"; c.fill = row_fill; c.border = bd
        c.alignment = Alignment(horizontal="center", vertical="center")
        for col in (2, 3, 4):
            c = ws.cell(row=row, column=col)
            c.fill = row_fill; c.border = bd
            c.alignment = Alignment(horizontal="center", vertical="center")

    for col, sqref, prompt in [
        (3, f"C2:C{DATA_ROWS+1}", "1: 出席 / 0: 欠席"),
        (4, f"D2:D{DATA_ROWS+1}", "1: 提出 / 0: 未提出"),
    ]:
        dv = DataValidation(type="list", formula1='"0,1"', allow_blank=True,
                            showErrorMessage=True, error="0 または 1 を選択")
        dv.promptTitle = "入力値"; dv.prompt = prompt
        ws.add_data_validation(dv); dv.sqref = sqref

    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 8
    ws.column_dimensions["D"].width = 10
    ws.freeze_panes = "A2"

    notes = [
        (1, "【入力方法】",                        Font(bold=True, color=TEAL)),
        (2, "出席: 1=出席 / 0=欠席",              Font(color="404040")),
        (3, "宿題提出: 1=提出済み / 0=未提出",    Font(color="404040")),
        (4, "生徒名は統一した表記で入力",          Font(color="404040", italic=True)),
        (5, "",                                    None),
        (6, "実行コマンド:",                       Font(bold=True, color=TEAL)),
        (7, "python3 student.py student_input.xlsx", Font(color="0070C0")),
    ]
    for r, text, font in notes:
        c = ws.cell(row=r, column=6, value=text)
        if font: c.font = font
        c.alignment = Alignment(horizontal="left")
    ws.column_dimensions["F"].width = 40

    wb.save(path)
    print(f"✓  {path}  （空テンプレート / 入力行: {DATA_ROWS}行）")


def create_sample_students(path="sample_students.xlsx"):
    TEAL = "1A5276"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "出席記録"
    bd = _border()

    for col, h in enumerate(["日付","生徒名","出席","宿題提出"], 1):
        c = ws.cell(row=1, column=col, value=h)
        c.fill = _fill(TEAL); c.font = Font(color="FFFFFF", bold=True, size=11)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = bd
    ws.row_dimensions[1].height = 24

    rows = _build_student_rows()
    for i, (date, student, att, hw) in enumerate(rows, 2):
        bg = _fill("F2F2F2") if i % 2 == 0 else _fill("FFFFFF")
        c = ws.cell(row=i, column=1, value=date)
        c.number_format = "YYYY/MM/DD"; c.fill = bg; c.border = bd
        c.alignment = Alignment(horizontal="center", vertical="center")
        for col, v in [(2, student), (3, att), (4, hw)]:
            c = ws.cell(row=i, column=col, value=v)
            c.fill = bg; c.border = bd
            c.alignment = Alignment(horizontal="center" if col != 2 else "left",
                                    vertical="center")

    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 8
    ws.column_dimensions["D"].width = 10
    ws.freeze_panes = "A2"

    wb.save(path)
    print(f"✓  {path}  （生徒: {len(_STUDENT_PATTERNS)}名 / {len(rows)}件）")


# ----------------------------------------------------------------
#  goal_input.xlsx  ／  sample_goals.xlsx
# ----------------------------------------------------------------
_GOAL_CONFIGS = [
    # (name, seed, freq, force_streak, ach_lo, ach_hi, avg_mins, actions)
    ("毎日運動", 101, 0.80, 19, 65, 100, 30,
     ["ランニング30分", "筋トレ20分", "ウォーキング45分", "縄跳び20分", "ストレッチ15分"]),
    ("英語学習", 202, 0.55,  7, 40, 90,  45,
     ["単語暗記30分", "リスニング練習", "英語日記を書く", "オンライン会話", "文法学習45分"]),
    ("読書",    303, 0.70, 15, 70, 100, 40,
     ["ビジネス書を読む", "小説を30分読む", "自己啓発本を読む", "専門書を読む", "読書メモを作成"]),
    ("瞑想",    404, 0.50,  3, 20, 75,  15,
     ["呼吸瞑想10分", "マインドフルネス", "ボディスキャン", "瞑想アプリ使用10分"]),
    ("早起き",  505, 0.60,  5, 30, 100,  5,
     ["5時に起床", "6時に起床", "朝のルーティン実行", "朝日を浴びる"]),
]


def _build_goal_rows():
    import random as _rnd
    start    = date(2026, 4, 1)
    end_date = date(2026, 6, 27)
    n_days   = (end_date - start).days + 1
    all_dates = [start + timedelta(days=i) for i in range(n_days)]

    rows = []
    for name, seed, freq, force_streak, ach_lo, ach_hi, avg_mins, actions in _GOAL_CONFIGS:
        rng = _rnd.Random(seed)
        force_dates = {end_date - timedelta(days=i) for i in range(force_streak)}

        for d in all_dates:
            if d in force_dates or rng.random() < freq:
                action = rng.choice(actions)
                mins   = max(5, rng.randint(max(5, avg_mins - 15), avg_mins + 20))
                ach    = rng.randint(ach_lo, ach_hi)
                rows.append((d, name, action, mins, ach))

    rows.sort(key=lambda r: (r[0], r[1]))
    return rows


def create_goal_input(path="goal_input.xlsx"):
    HEADER_COLOR = "1A3A5C"
    GOALS_LIST   = [cfg[0] for cfg in _GOAL_CONFIGS]
    DATA_ROWS    = 300

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "行動記録入力"
    bd = _border()

    for col, h in enumerate(["日付", "目標名", "行動内容", "実施時間", "達成度"], 1):
        c = ws.cell(row=1, column=col, value=h)
        c.fill = _fill(HEADER_COLOR)
        c.font = Font(color="FFFFFF", bold=True, size=11)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = bd
    ws.row_dimensions[1].height = 24

    row_fill = _fill("FAFAFA")
    for row in range(2, DATA_ROWS + 2):
        c = ws.cell(row=row, column=1)
        c.number_format = "YYYY/MM/DD"; c.fill = row_fill; c.border = bd
        c.alignment = Alignment(horizontal="center", vertical="center")
        for col in (2, 3, 4, 5):
            c = ws.cell(row=row, column=col)
            c.fill = row_fill; c.border = bd
            c.alignment = Alignment(
                horizontal="left" if col in (2, 3) else "center",
                vertical="center",
            )

    dv_goal = DataValidation(
        type="list",
        formula1='"' + ",".join(GOALS_LIST) + '"',
        allow_blank=True,
        showErrorMessage=False,
    )
    dv_goal.promptTitle = "目標名"
    dv_goal.prompt = "ドロップダウンから選択または直接入力"
    ws.add_data_validation(dv_goal)
    dv_goal.sqref = f"B2:B{DATA_ROWS + 1}"

    dv_ach = DataValidation(
        type="whole", operator="between",
        formula1="0", formula2="100",
        allow_blank=True,
        showErrorMessage=True,
        errorTitle="入力エラー", error="0〜100の整数を入力",
    )
    dv_ach.promptTitle = "達成度"; dv_ach.prompt = "0〜100の整数で自己評価"
    ws.add_data_validation(dv_ach)
    dv_ach.sqref = f"E2:E{DATA_ROWS + 1}"

    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 28
    ws.column_dimensions["D"].width = 12
    ws.column_dimensions["E"].width = 10
    ws.freeze_panes = "A2"

    notes = [
        (1,  "【入力方法】",                          Font(bold=True, color=HEADER_COLOR)),
        (2,  "目標名: ドロップダウンから選択",         Font(color="404040")),
        (3,  "行動内容: 実施した内容を自由記述",       Font(color="404040")),
        (4,  "実施時間: 分単位で入力（例: 30）",      Font(color="404040")),
        (5,  "達成度: 0〜100 で自己評価",             Font(color="404040")),
        (6,  "",                                       None),
        (7,  "実行コマンド:",                          Font(bold=True, color=HEADER_COLOR)),
        (8,  "python3 goal.py goal_input.xlsx",       Font(color="0070C0")),
        (9,  "  → goal_output.xlsx に出力",           Font(color="808080", italic=True)),
        (10, "",                                       None),
        (11, "【アラート基準】",                       Font(bold=True, color=HEADER_COLOR)),
        (12, "平均達成度 60% 以下は要改善マーク",      Font(color="C00000")),
    ]
    for r, text, font in notes:
        c = ws.cell(row=r, column=7, value=text)
        if font: c.font = font
        c.alignment = Alignment(horizontal="left")
    ws.column_dimensions["G"].width = 40

    wb.save(path)
    print(f"✓  {path}  （空テンプレート / 入力行: {DATA_ROWS}行 / 目標名ドロップダウン付き）")


def create_sample_goals(path="sample_goals.xlsx"):
    HEADER_COLOR = "1A3A5C"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "行動記録"
    bd = _border()

    for col, h in enumerate(["日付", "目標名", "行動内容", "実施時間", "達成度"], 1):
        c = ws.cell(row=1, column=col, value=h)
        c.fill = _fill(HEADER_COLOR)
        c.font = Font(color="FFFFFF", bold=True, size=11)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = bd
    ws.row_dimensions[1].height = 24

    rows = _build_goal_rows()
    for i, (d, name, action, mins, ach) in enumerate(rows, 2):
        bg = _fill("F2F2F2") if i % 2 == 0 else _fill("FFFFFF")
        c = ws.cell(row=i, column=1, value=d)
        c.number_format = "YYYY/MM/DD"; c.fill = bg; c.border = bd
        c.alignment = Alignment(horizontal="center", vertical="center")
        for col, val, halign in [
            (2, name,   "left"),
            (3, action, "left"),
            (4, mins,   "center"),
            (5, ach,    "center"),
        ]:
            c = ws.cell(row=i, column=col, value=val)
            c.fill = bg; c.border = bd
            c.alignment = Alignment(horizontal=halign, vertical="center")

    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 28
    ws.column_dimensions["D"].width = 12
    ws.column_dimensions["E"].width = 10
    ws.freeze_panes = "A2"

    wb.save(path)
    print(f"✓  {path}  （サンプルデータ: {len(rows)}件 / 2026年4〜6月）")


if __name__ == "__main__":
    create_kintai_input()
    create_kakeibo_input()
    create_sales_input()
    create_sample_sales()
    create_student_input()
    create_sample_students()
    create_goal_input()
    create_sample_goals()
