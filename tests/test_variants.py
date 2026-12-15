"""形の違う目標達成表・列の順番が違う元データ（すべて架空のデータ）。"""
import copy
import csv

import pytest
from openpyxl import Workbook, load_workbook

import core

NAMES = ["架空 一郎", "架空 二郎", "架空 三郎"]


@pytest.fixture
def s(settings):
    return copy.deepcopy(settings)


# ------------------------------------------------------------ 元データ
def make_source(path, header, rows, title=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "実績"
    if title:
        ws.append([title])
        ws.append([])
    ws.append(header)
    for r in rows:
        ws.append(r)
    wb.save(path)
    return path


def test_source_shuffled_columns_read_by_header(tmp_path, s):
    """列の順番が違っても、設定（A=コード, C=売上 …）を変えずに正しく読める。"""
    p = make_source(tmp_path / "並び違い.xlsx",
                    ["粗利", "氏名", "買取比率", "店番-担当者コード", "売上", "販売件数", "PB販売", "買取金額", "買取件数"],
                    [[300000, NAMES[0], 0.02, "１０１－１００１", 1200000, 40, 90000, 30000, 6],
                     [111, NAMES[1], 0.5, "101-1002", 222, 3, 4, 5, 6]],
                    title="12月 実績一覧（架空）")
    rec = core.find_record(p, "101", "1001", s)
    assert rec.by_header and rec.row_number == 4
    assert rec.values == {"name": NAMES[0], "sales": 1200000, "count": 40, "gross": 300000, "pb": 90000,
                          "buy_count": 6, "buy_amount": 30000, "buy_ratio": 0.02}
    assert rec.columns["sales"] == "E" and rec.header_missing == []


def test_source_month_to_month_order_changes(tmp_path, s):
    nov = make_source(tmp_path / "11月.xlsx",
                      ["店番-担当者コード", "名前", "売上", "販売件数", "粗利", "PB販売（中古を含む）", "買取件数", "買取金額", "買取比率"],
                      [["101-1001", NAMES[0], 1000, 1, 2, 3, 4, 5, 0.1]])
    dec = make_source(tmp_path / "12月.xlsx",
                      ["名前", "店番-担当者コード", "売上目標", "売上", "粗利", "販売件数", "買取金額", "買取件数", "買取比率", "PB販売（中古を含む）"],
                      [[NAMES[0], "101-1001", 9999, 2000, 22, 11, 55, 44, 0.2, 33]])
    assert core.find_record(nov, "101", "1001", s).values["sales"] == 1000
    v = core.find_record(dec, "101", "1001", s).values
    # 「売上目標」は読まず「売上」を読む
    assert (v["sales"], v["count"], v["gross"], v["pb"], v["buy_count"], v["buy_amount"]) == (2000, 11, 22, 33, 44, 55)


def test_source_store_and_staff_in_separate_columns(tmp_path, s):
    p = make_source(tmp_path / "別々.xlsx",
                    ["店番", "担当者コード", "担当者名", "売上", "粗利", "販売件数", "PB販売", "買取件数", "買取金額", "買取比率"],
                    [[101, 1001, NAMES[0], 500, 100, 5, 50, 1, 10, 0.01],
                     [101, 1002, NAMES[1], 600, 120, 6, 60, 2, 20, 0.02],
                     [102, 1001, NAMES[2], 700, 140, 7, 70, 3, 30, 0.03]])
    rec = core.find_record(p, "１０１", "1002", s)
    assert (rec.values["name"], rec.values["sales"], rec.code) == (NAMES[1], 600, "101-1002")
    assert core.find_record(p, "102", "1001", s).values["name"] == NAMES[2]
    with pytest.raises(core.NotFoundError, match="店番 A列 ＋ 担当者コード B列"):
        core.find_record(p, "103", "1001", s)
    a = core.auto_detect_source(p, s)
    assert "店番 A列 ＋ 担当者コード B列" in a.summary()


def test_source_unknown_header_is_not_misread(tmp_path, s):
    """PB の見出しが「プライベートブランド」で見つからない。設定の F 列は別の項目（粗利）なので読まない。"""
    p = make_source(tmp_path / "見出し違い.xlsx",
                    ["店番-担当者コード", "名前", "売上", "販売件数", "プライベートブランド", "粗利", "買取件数", "買取金額", "買取比率"],
                    [["101-1001", NAMES[0], 1000, 10, 777, 300, 1, 2, 0.3]])
    rec = core.find_record(p, "101", "1001", s)
    assert rec.values["gross"] == 300 and rec.values["pb"] is None
    assert rec.header_missing == ["PB販売（中古を含む）"]


def test_source_unknown_header_falls_back_to_setting(tmp_path, s):
    """見出しで見つからない項目は、その列がほかの項目でなければ設定の列で読む。"""
    p = make_source(tmp_path / "見出し違い2.xlsx",
                    ["店番-担当者コード", "名前", "売上", "販売件数", "粗利", "プライベートブランド", "買取件数", "買取金額", "買取比率"],
                    [["101-1001", NAMES[0], 1000, 10, 300, 777, 1, 2, 0.3]])
    rec = core.find_record(p, "101", "1001", s)  # 設定では PB=F 列
    assert rec.values["pb"] == 777 and rec.columns["pb"] == "F"


def test_source_without_header_uses_settings(tmp_path, s):
    wb = Workbook()
    wb.active.append(["101-1001", NAMES[0], 1, 2, 3, 4, 5, 6, 0.7])  # 見出しのない元データ
    p = tmp_path / "見出しなし.xlsx"
    wb.save(p)
    s["data_start_row"] = 1
    rec = core.find_record(p, "101", "1001", s)
    assert not rec.by_header and rec.values["sales"] == 1 and rec.values["buy_ratio"] == 0.7


def test_source_by_header_off(tmp_path, s):
    p = make_source(tmp_path / "並び違い.xlsx",
                    ["名前", "店番-担当者コード", "売上"], [[NAMES[0], "101-1001", 5]])
    s["source_by_header"] = False
    s["code_column"] = "B"
    s["item_columns"] = {**s["item_columns"], "name": "A", "sales": "C"}
    rec = core.find_record(p, "101", "1001", s)
    assert not rec.by_header and rec.values["sales"] == 5 and rec.values["name"] == NAMES[0]


def test_source_item_turned_off_stays_off(tmp_path, s):
    p = make_source(tmp_path / "x.xlsx", ["店番-担当者コード", "名前", "売上", "粗利"], [["101-1001", NAMES[0], 5, 6]])
    s["item_columns"]["gross"] = ""  # 「書かない」にした項目は見出しがあっても読まない
    assert core.find_record(p, "101", "1001", s).values["gross"] is None


def test_source_csv_shuffled_sjis(tmp_path, s):
    p = tmp_path / "並び違い.csv"
    with open(p, "w", encoding="cp932", newline="") as f:
        w = csv.writer(f)
        w.writerow(["担当者", "売上高", "店番-担当者コード", "粗利益", "販売数", "買取率"])
        w.writerow([NAMES[0], "1,500", "101-1001", "400", "7", "3.5%"])
    v = core.find_record(p, "101", "1001", s).values
    assert (v["name"], v["sales"], v["gross"], v["count"]) == (NAMES[0], 1500, 400, 7)
    assert v["buy_ratio"] == pytest.approx(0.035)


# ------------------------------------------------------------ 形の違う「月ごとシート」の目標達成表
def save(wb, path):
    wb.save(path)
    return path


def table_horizontal(path):
    """項目名が横に並び、下に「目標」「実績」「達成率」の行がある表。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "2026年11月"
    ws["A1"] = "目標達成表（架空）"
    ws.merge_cells("A1:I1")
    ws["A2"], ws["B2"] = "氏名", None
    ws.merge_cells("B2:D2")
    heads = ["", "売上高", "販売数", "粗利益", "PB売上", "買取数", "買取額", "買取率"]
    for c, h in enumerate(heads, start=1):
        ws.cell(4, c, h or None)
    ws["A5"], ws["A6"], ws["A7"] = "目標", "実績", "達成率"
    for c in range(2, 9):
        ws.cell(5, c, 100)
        col = ws.cell(4, c).column_letter
        ws.cell(7, c, f'=IF({col}6="","",{col}6/{col}5)')
    return save(wb, path)


def table_merged_labels(path):
    """項目名のセルが A:B の結合、C=目標、D=実績、E=達成率（数式）。項目の順番もばらばら。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "2026年11月"
    ws["A2"] = "担当者名"
    ws.merge_cells("A2:B2")
    ws.merge_cells("C2:E2")
    ws["C4"], ws["D4"], ws["E4"] = "目標", "実績", "達成率"
    labels = ["粗利", "売上", "買取金額", "販売件数", "買取比率", "PB販売", "買取件数"]
    for r, lab in enumerate(labels, start=5):
        ws.cell(r, 1, lab)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.cell(r, 3, 50)
        ws.cell(r, 5, f'=IF(D{r}="","",D{r}/C{r})')
    return save(wb, path)


def table_prev_year(path):
    """B=前年実績、C=当月実績、D=前年比。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "2026年11月"
    ws["B1"], ws["C1"], ws["D1"] = "前年実績", "当月実績", "前年比"
    for r, lab in enumerate(["売上", "販売件数", "粗利", "PB販売", "買取件数", "買取金額", "買取比率"], start=2):
        ws.cell(r, 1, lab)
        ws.cell(r, 2, 1)
    return save(wb, path)


def test_detect_horizontal_template(tmp_path):
    r = core.auto_detect_target(table_horizontal(tmp_path / "横.xlsx"), "sheet")
    assert r.positions == {"name": "B2", "sales": "B6", "count": "C6", "gross": "D6", "pb": "E6",
                           "buy_count": "F6", "buy_amount": "G6", "buy_ratio": "H6"}
    assert "6 行目に書きます" in r.summary()


def test_detect_merged_labels_and_actual_column(tmp_path):
    r = core.auto_detect_target(table_merged_labels(tmp_path / "結合.xlsx"), "sheet")
    assert r.positions == {"name": "C2", "gross": "D5", "sales": "D6", "buy_amount": "D7", "count": "D8",
                           "buy_ratio": "D9", "pb": "D10", "buy_count": "D11"}


def test_detect_prefers_this_month_over_last_year(tmp_path):
    r = core.auto_detect_target(table_prev_year(tmp_path / "前年.xlsx"), "sheet")
    assert r.positions["sales"] == "C2" and r.positions["buy_ratio"] == "C8"
    assert "name" not in r.positions and r.missing == ["名前"]


@pytest.mark.parametrize("maker", [table_horizontal, table_merged_labels, table_prev_year])
def test_detected_cells_write_correctly(tmp_path, s, maker):
    """自動で読み取ったセルのまま、次の月（12月）のシートを作って書き込める。数式・結合は残る。"""
    p = maker(tmp_path / "表.xlsx")
    before = load_workbook(p)["2026年11月"]
    r = core.auto_detect_target(p, "sheet")
    s["target_cells"] = {k: r.positions.get(k, "") for k in s["target_cells"]}
    values = {"name": NAMES[0], "sales": 1263000, "count": 42, "gross": 327700, "pb": 108400,
              "buy_count": 20, "buy_amount": 95420, "buy_ratio": 0.0756}
    res = core.write_record(p, 2026, 12, values, s, mode="openpyxl")
    assert res.created and res.sheet_name == "2026年12月"
    ws = load_workbook(p)["2026年12月"]
    for key, cell in r.positions.items():
        assert ws[cell].value == values[key], f"{key} → {cell}"
    for row in before.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                assert ws[c.coordinate].value == c.value       # 数式はそのまま
    assert {str(m) for m in ws.merged_cells.ranges} == {str(m) for m in before.merged_cells.ranges}


def test_code_headers_are_not_items():
    assert core.match_item("担当者コード") is None
    assert core.match_item("店番") is None
    assert core.match_item("担当者名") == "name"
    assert core.match_item("前月売上") is None
    assert core.match_item("当月売上") == "sales"
