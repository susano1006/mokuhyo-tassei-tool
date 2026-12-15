"""年月を使わず「1つのシートの次の空いている欄」に書く形（縦に並べる / 横に並べる）。

架空の「枠が決まっている目標達成表」を2種類作って確かめる。
  B: 月が縦に並ぶ表（4月〜3月の行が先にある）
  C: 月が横に並ぶ表（4月〜3月の列が先にある）
"""
import copy
import hashlib

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

import core
from conftest import requires_excel

MODES = ["openpyxl", pytest.param("excel", marks=requires_excel)]
MONTHS = ["4月", "5月", "6月", "7月", "8月", "9月", "10月", "11月", "12月", "1月", "2月", "3月"]
KEYS = ["sales", "count", "gross", "pb", "buy_count", "buy_amount", "buy_ratio"]

NOV = {"name": "架空 一郎", "sales": 1263000, "count": 42, "gross": 327700, "pb": 108400,
       "buy_count": 20, "buy_amount": 95420, "buy_ratio": 0.0756}
DEC = {"name": "架空 一郎", "sales": 1855000, "count": 51, "gross": 543400, "pb": 212500,
       "buy_count": 5, "buy_amount": 24835, "buy_ratio": 0.0134}


def sha(p):
    return hashlib.sha256(p.read_bytes()).hexdigest()


def past(i):
    """4月〜10月の架空の実績（i=0 が4月）。"""
    return [1000000 + i, 40 + i, 300000 + i, 100000 + i, 10 + i, 50000 + i, 0.05]


# ------------------------------------------------------------ 枠のある表を作る
@pytest.fixture
def frame_rows(tmp_path):
    """B: 月が縦。A=月, B=売上目標(定数), C=売上, D=達成率(数式), E〜J=ほかの項目。4〜10月は記入済み。"""
    d = tmp_path / "表"
    d.mkdir()
    wb = Workbook()
    ws = wb.active
    ws.title = "実績表"
    head = ["月", "売上目標", "売上", "達成率", "販売件数", "粗利", "PB販売", "買取件数", "買取金額", "買取比率"]
    for c, h in enumerate(head, start=1):
        ws.cell(1, c, h).font = Font(bold=True)
    for i, m in enumerate(MONTHS):
        r = i + 2
        ws.cell(r, 1, m)
        ws.cell(r, 2, 1000000).number_format = "#,##0"
        ws.cell(r, 4, f'=IF(C{r}="","",C{r}/B{r})').number_format = "0.0%"
        ws.cell(r, 3).number_format = "#,##0"
        ws.cell(r, 10).number_format = "0.00%"
        for c in range(1, 11):
            ws.cell(r, c).fill = PatternFill("solid", fgColor="E2EFDA" if i % 2 else "FFFFFF")
        if i < 7:  # 4月〜10月は記入済み
            vals = past(i)
            ws.cell(r, 3, vals[0])
            for c, v in zip(range(5, 11), vals[1:]):
                ws.cell(r, c, v)
    ws.cell(15, 1, "メモ: この表は架空です")
    ws.cell(15, 1).value = None  # 末尾の判定に影響しないよう空に戻す
    p = d / "目標達成表_縦.xlsx"
    wb.save(p)
    return p


@pytest.fixture
def frame_cols(tmp_path):
    """C: 月が横。A=項目名, B=目標(定数), C〜N=4月〜3月。9行目は売上の達成率(数式)。4〜10月は記入済み。"""
    d = tmp_path / "表"
    d.mkdir(exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "実績表"
    ws.cell(1, 1, "項目").font = Font(bold=True)
    ws.cell(1, 2, "目標").font = Font(bold=True)
    labels = ["売上", "販売件数", "粗利", "PB販売", "買取件数", "買取金額", "買取比率"]
    goals = [1000000, 80, 250000, 120000, 10, 40000, 0.04]
    for r, (lab, g) in enumerate(zip(labels, goals), start=2):
        ws.cell(r, 1, lab)
        ws.cell(r, 2, g)
    ws.cell(9, 1, "売上達成率")
    for i, m in enumerate(MONTHS):
        c = i + 3
        col = ws.cell(1, c).column_letter
        ws.cell(1, c, m).font = Font(bold=True)
        ws.cell(9, c, f'=IF({col}2="","",{col}2/$B$2)').number_format = "0.0%"
        ws.cell(2, c).number_format = "#,##0"
        ws.cell(8, c).number_format = "0.00%"
        ws.column_dimensions[col].width = 12
        if i < 7:
            for r, v in zip(range(2, 9), past(i)):
                ws.cell(r, c, v)
    p = d / "目標達成表_横.xlsx"
    wb.save(p)
    return p


@pytest.fixture
def rows_frame_settings(settings):
    settings = copy.deepcopy(settings)
    settings["layout"] = "rows"
    settings["row_sheet_name"] = "実績表"
    settings["row_columns"] = {"name": "", "sales": "C", "count": "E", "gross": "F", "pb": "G",
                               "buy_count": "H", "buy_amount": "I", "buy_ratio": "J"}
    return settings


@pytest.fixture
def cols_frame_settings(settings):
    settings = copy.deepcopy(settings)
    settings["layout"] = "cols"
    settings["row_sheet_name"] = "実績表"
    settings["col_start_column"] = "C"
    settings["col_rows"] = {"name": "", "sales": "2", "count": "3", "gross": "4", "pb": "5",
                            "buy_count": "6", "buy_amount": "7", "buy_ratio": "8"}
    return settings


def row_vals(ws, r):
    return [ws.cell(r, c).value for c in (3, 5, 6, 7, 8, 9, 10)]


def col_vals(ws, c):
    return [ws.cell(r, c).value for r in range(2, 9)]


# ------------------------------------------------------------ B: 月が縦の枠
@pytest.mark.parametrize("mode", MODES)
def test_frame_rows_fills_next_empty_rows(frame_rows, rows_frame_settings, mode):
    before = load_workbook(frame_rows)["実績表"]
    snap = {(r, c): (before.cell(r, c).value, before.cell(r, c).number_format,
                     before.cell(r, c).fill.fgColor.rgb[-6:]) for r in range(1, 14) for c in range(1, 11)}

    r1 = core.write_record(frame_rows, None, None, NOV, rows_frame_settings, mode=mode)
    r2 = core.write_record(frame_rows, None, None, DEC, rows_frame_settings, mode=mode)
    assert (r1.place, r1.in_frame, r2.place, r2.in_frame) == ("9行目", True, "10行目", True)

    ws = load_workbook(frame_rows)["実績表"]
    assert ws["A9"].value == "11月" and ws["A10"].value == "12月"   # 枠の月はそのまま
    assert row_vals(ws, 9) == [NOV[k] for k in KEYS]
    assert row_vals(ws, 10) == [DEC[k] for k in KEYS]
    assert ws.max_row == 13                                           # 行は増えない
    for (r, c), (v, fmt, fill) in snap.items():
        cell = ws.cell(r, c)
        assert (cell.number_format, cell.fill.fgColor.rgb[-6:]) == (fmt, fill), f"{cell.coordinate} の書式"
        if not (r in (9, 10) and c in (3, 5, 6, 7, 8, 9, 10)):
            assert cell.value == v, f"{cell.coordinate} の値・数式が変わった"


@pytest.mark.parametrize("mode", MODES)
def test_frame_rows_full_appends_with_format(frame_rows, rows_frame_settings, mode):
    wb = load_workbook(frame_rows)
    ws = wb["実績表"]
    for r in range(9, 14):  # 11月〜3月も埋めて枠を使い切る
        ws.cell(r, 3, 1)
    wb.save(frame_rows)
    res = core.write_record(frame_rows, None, None, NOV, rows_frame_settings, mode=mode)
    assert (res.place, res.in_frame) == ("14行目", False)
    ws = load_workbook(frame_rows)["実績表"]
    assert row_vals(ws, 14) == [NOV[k] for k in KEYS]
    assert ws["D14"].value == '=IF(C14="","",C14/B14)'   # 数式を引き継ぐ（行番号も合わせる）
    assert ws["C14"].number_format == "#,##0" and ws["J14"].number_format == "0.00%"
    assert ws["A14"].value is None and ws["B14"].value is None  # 手で入れた値は引き継がない
    assert ws["A14"].fill.fgColor.rgb[-6:] == ws["A13"].fill.fgColor.rgb[-6:]


# ------------------------------------------------------------ C: 月が横の枠
@pytest.mark.parametrize("mode", MODES)
def test_frame_cols_fills_next_empty_columns(frame_cols, cols_frame_settings, mode):
    r1 = core.write_record(frame_cols, None, None, NOV, cols_frame_settings, mode=mode)
    r2 = core.write_record(frame_cols, None, None, DEC, cols_frame_settings, mode=mode)
    assert (r1.place, r2.place, r1.in_frame) == ("J列", "K列", True)
    ws = load_workbook(frame_cols)["実績表"]
    assert ws["J1"].value == "11月" and ws["K1"].value == "12月"
    assert col_vals(ws, 10) == [NOV[k] for k in KEYS]
    assert col_vals(ws, 11) == [DEC[k] for k in KEYS]
    assert col_vals(ws, 12) == [None] * 7                         # 1月はまだ空
    assert ws["J9"].value == '=IF(J2="","",J2/$B$2)'             # 数式はそのまま
    assert ws["J2"].number_format == "#,##0"
    assert [ws.cell(r, 2).value for r in range(2, 9)] == [1000000, 80, 250000, 120000, 10, 40000, 0.04]
    assert ws.max_column == 14


@pytest.mark.parametrize("mode", MODES)
def test_frame_cols_full_appends_with_format(frame_cols, cols_frame_settings, mode):
    wb = load_workbook(frame_cols)
    ws = wb["実績表"]
    for c in range(10, 15):
        ws.cell(2, c, 1)
    wb.save(frame_cols)
    res = core.write_record(frame_cols, None, None, NOV, cols_frame_settings, mode=mode)
    assert (res.place, res.in_frame) == ("O列", False)
    ws = load_workbook(frame_cols)["実績表"]
    assert col_vals(ws, 15) == [NOV[k] for k in KEYS]
    assert ws["O9"].value == '=IF(O2="","",O2/$B$2)'
    assert ws["O1"].value is None                                # 見出しの「3月」は引き継がない
    assert ws["O2"].number_format == "#,##0"


# ------------------------------------------------------------ 枠のない新しいシート
@pytest.mark.parametrize("mode", MODES)
def test_new_sheet_rows(target_xlsx, settings, mode):
    settings["layout"] = "rows"  # 初期設定: シート名={name}、名前=A列, 売上=B列 …
    core.write_record(target_xlsx, None, None, NOV, settings, mode=mode)
    res = core.write_record(target_xlsx, None, None, DEC, settings, mode=mode)
    assert res.place == "3行目" and res.sheet_name == "架空 一郎"
    wb = load_workbook(target_xlsx)
    assert wb.sheetnames == ["2026年10月", "2026年11月", "架空 一郎"]
    ws = wb["架空 一郎"]
    assert [c.value for c in ws[1]] == ["名前", "売上", "販売件数", "粗利", "PB販売（中古を含む）", "買取件数", "買取金額", "買取比率"]
    assert [c.value for c in ws[2]] == ["架空 一郎"] + [NOV[k] for k in KEYS]
    assert [c.value for c in ws[3]] == ["架空 一郎"] + [DEC[k] for k in KEYS]
    for r in (2, 3):
        assert ws[f"B{r}"].number_format == "#,##0" and ws[f"H{r}"].number_format == "0.00%"


def test_new_sheet_cols(target_xlsx, settings):
    settings["layout"] = "cols"  # 初期設定: 名前=1行目, 売上=2行目 …、B列から
    core.write_record(target_xlsx, None, None, NOV, settings, mode="openpyxl")
    res = core.write_record(target_xlsx, None, None, DEC, settings, mode="openpyxl")
    assert res.place == "C列"
    ws = load_workbook(target_xlsx)["架空 一郎"]
    assert [ws.cell(r, 1).value for r in range(1, 9)] == [
        "名前", "売上", "販売件数", "粗利", "PB販売（中古を含む）", "買取件数", "買取金額", "買取比率"]
    assert [ws.cell(r, 2).value for r in range(1, 9)] == ["架空 一郎"] + [NOV[k] for k in KEYS]
    assert [ws.cell(r, 3).value for r in range(1, 9)] == ["架空 一郎"] + [DEC[k] for k in KEYS]
    assert ws["C8"].number_format == "0.00%"


# ------------------------------------------------------------ 二重書き込みの確認
@pytest.mark.parametrize("mode", MODES)
def test_same_content_twice_asks(frame_rows, rows_frame_settings, mode):
    core.write_record(frame_rows, None, None, NOV, rows_frame_settings, mode=mode)
    digest = sha(frame_rows)
    q = core.question_before_write(frame_rows, None, None, NOV, rows_frame_settings)
    assert q.startswith("シート「実績表」の9行目に、同じ内容がすでに書かれています。")
    asked = []
    r = core.write_record(frame_rows, None, None, NOV, rows_frame_settings, mode=mode,
                          confirm_overwrite=lambda s: asked.append(s) or False)
    assert r.cancelled and asked == [q] and sha(frame_rows) == digest
    # 違う内容なら確認しない
    assert core.question_before_write(frame_rows, None, None, DEC, rows_frame_settings) is None
    # 「はい」なら次の空いている行に書く
    r = core.write_record(frame_rows, None, None, NOV, rows_frame_settings, mode=mode, confirm_overwrite=lambda s: True)
    assert r.place == "10行目"


def test_other_person_goes_to_own_sheet(target_xlsx, settings):
    settings["layout"] = "rows"
    core.write_record(target_xlsx, None, None, NOV, settings, mode="openpyxl")
    core.write_record(target_xlsx, None, None, {**NOV, "name": "架空 二郎"}, settings, mode="openpyxl")
    assert load_workbook(target_xlsx).sheetnames[-2:] == ["架空 一郎", "架空 二郎"]


def test_backup_each_time(frame_cols, cols_frame_settings):
    a = core.write_record(frame_cols, None, None, NOV, cols_frame_settings, mode="openpyxl")
    b = core.write_record(frame_cols, None, None, DEC, cols_frame_settings, mode="openpyxl")
    assert a.backup_path != b.backup_path
    assert load_workbook(a.backup_path)["実績表"]["J2"].value is None


def test_slot_settings_checks(frame_rows, rows_frame_settings, cols_frame_settings):
    assert not core.needs_initial_setup(rows_frame_settings)
    s = dict(rows_frame_settings, row_columns={k: "" for k in rows_frame_settings["row_columns"]})
    assert core.needs_initial_setup(s)
    with pytest.raises(core.SettingsError, match="1つも設定されていません"):
        core.write_record(frame_rows, None, None, NOV, s, mode="openpyxl")
    s = dict(rows_frame_settings, row_columns={**rows_frame_settings["row_columns"], "count": "C"})
    with pytest.raises(core.SettingsError, match="2つ以上"):
        core.write_record(frame_rows, None, None, NOV, s, mode="openpyxl")
    s = dict(cols_frame_settings, col_start_column="A")
    with pytest.raises(core.SettingsError, match="B 列より右"):
        core.write_record(frame_rows, None, None, NOV, s, mode="openpyxl")
    s = dict(rows_frame_settings, row_sheet_name="{name}")
    with pytest.raises(core.AppError, match="名前が空欄"):
        core.write_record(frame_rows, None, None, {**NOV, "name": None}, s, mode="openpyxl")


# ------------------------------------------------------------ 見出しから自動で設定
def test_auto_detect_vertical_frame(frame_rows):
    r = core.auto_detect_target(frame_rows, "rows")
    assert (r.layout, r.sheet, r.header_row) == ("rows", "実績表", 1)
    # 「売上目標」「達成率」は実績の列ではないので選ばない
    assert r.positions == {"sales": "C", "count": "E", "gross": "F", "pb": "G",
                           "buy_count": "H", "buy_amount": "I", "buy_ratio": "J"}
    assert r.missing == ["名前"]


def test_auto_detect_horizontal_frame(frame_cols):
    r = core.auto_detect_target(frame_cols, "rows")  # 縦を選んでいても、表の形から横と判断する
    assert (r.layout, r.start_column, r.label_column) == ("cols", "C", "A")  # B列の「目標」は飛ばす
    assert r.positions == {"sales": "2", "count": "3", "gross": "4", "pb": "5",
                           "buy_count": "6", "buy_amount": "7", "buy_ratio": "8"}


def test_auto_detect_then_write_goes_to_right_place(frame_cols, settings):
    """自動で読み取った設定のまま書くと、11月の列に入る。"""
    r = core.auto_detect_target(frame_cols, "cols")
    s = copy.deepcopy(settings)
    s.update(layout=r.layout, row_sheet_name=r.sheet, col_start_column=r.start_column,
             col_rows={k: r.positions.get(k, "") for k in s["col_rows"]})
    res = core.write_record(frame_cols, None, None, NOV, s, mode="openpyxl")
    assert res.place == "J列"
    assert col_vals(load_workbook(frame_cols)["実績表"], 10) == [NOV[k] for k in KEYS]


def test_auto_detect_month_sheet_template(target_xlsx):
    r = core.auto_detect_target(target_xlsx, "sheet")
    assert r.layout == "sheet" and r.sheet == "2026年11月"   # 同点なら一番右（最新）のシート
    assert r.positions == {"name": "B2", "sales": "C5", "count": "C6", "gross": "C7", "pb": "C8",
                           "buy_count": "C9", "buy_amount": "C10", "buy_ratio": "C11"}


def test_auto_detect_other_header_words(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "集計"
    ws["A3"] = "担当者名"
    heads = ["月", "売上目標", "売上高", "前年売上", "販売数", "粗利益", "ＰＢ 販売", "買取数", "買取額", "買取率", "合計（売上+粗利）"]
    for c, h in enumerate(heads, start=2):
        ws.cell(5, c, h)
    p = tmp_path / "言い方違い.xlsx"
    wb.save(p)
    r = core.auto_detect_target(p, "rows")
    assert r.header_row == 5
    assert r.positions == {"sales": "D", "count": "F", "gross": "G", "pb": "H",
                           "buy_count": "I", "buy_amount": "J", "buy_ratio": "K"}


def test_auto_detect_prefers_named_sheet(frame_rows):
    wb = load_workbook(frame_rows)
    other = wb.create_sheet("別の表")
    for c, h in enumerate(["名前", "売上", "粗利", "買取件数", "買取金額", "買取比率", "販売件数", "PB販売"], start=1):
        other.cell(1, c, h)
    wb.save(frame_rows)
    assert core.auto_detect_target(frame_rows, "rows").sheet == "別の表"           # 見出しが多い方
    assert core.auto_detect_target(frame_rows, "rows", "実績表").sheet == "実績表"  # 指定があればそちら


def test_auto_detect_nothing_found(tmp_path):
    wb = Workbook()
    wb.active["A1"] = "メモ"
    p = tmp_path / "空.xlsx"
    wb.save(p)
    with pytest.raises(core.AppError, match="見つけられませんでした"):
        core.auto_detect_target(p, "rows")


def test_auto_detect_source_shuffled(tmp_path, settings):
    wb = Workbook()
    ws = wb.active
    ws.title = "data"
    ws["A1"] = "11月 実績一覧（架空）"
    ws.append([])
    ws.append(["粗利", "氏名", "店番-担当者コード", "売上", "販売件数", "PB販売", "買取金額", "買取件数", "買取比率"])
    ws.append([300000, "架空 太郎", "７-８", 1000000, 10, 5000, 2000, 3, 0.01])
    p = tmp_path / "並び違い.xlsx"
    wb.save(p)
    a = core.auto_detect_source(p, settings)
    assert (a.header_row, a.code_column) == (3, "C")
    assert a.columns == {"gross": "A", "name": "B", "sales": "D", "count": "E", "pb": "F",
                         "buy_amount": "G", "buy_count": "H", "buy_ratio": "I"}
    # 読み取った設定のまま検索できる
    s = dict(settings, data_start_row=a.header_row + 1, code_column=a.code_column,
             item_columns={k: a.columns.get(k, "") for k in settings["item_columns"]})
    rec = core.find_record(p, "7", "8", s)
    assert rec.values["sales"] == 1000000 and rec.values["name"] == "架空 太郎"


def test_auto_detect_source_csv(source_csv_sjis, settings):
    a = core.auto_detect_source(source_csv_sjis, settings)
    assert (a.header_row, a.code_column, a.columns["sales"], a.columns["buy_ratio"]) == (1, "A", "C", "I")
