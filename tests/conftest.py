"""テスト用の架空データ（実在の人物・店舗とは無関係）を作る。"""
import copy
import csv
import sys
from pathlib import Path

import pytest
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Border, Font, PatternFill, Side, Alignment

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import core  # noqa: E402

HEADER = ["店番-担当者コード", "名前", "売上", "販売件数", "粗利", "PB販売（中古を含む）", "買取件数", "買取金額", "買取比率"]

# 架空の担当者
SOURCE_ROWS = [
    ["101-0001", "架空 一郎", 1200000, 85, 300000, 150000, 12, 48000, 0.04],
    ["101-0002", "架空 二郎", 980000, 70, 210000, 90000, 8, 30000, 0.0306],
    ["２０２－０００３", "架空 三子", 1500000, 102, 410000, 220000, 20, 81000, 0.054],
    ["303ー0004", "架空 四郎", 640000, 41, 150000, 50000, 5, 12000, 0.0188],
    [" 505 - 0006 ", "架空 六美", 720000, 55, 170000, 60000, 6, 15000, 0.0208],
    ["909-0009", "架空 九太", 100, 1, 10, 0, 0, 0, 0],
    ["909-0009", "架空 九次", 200, 2, 20, 0, 0, 0, 0],
]

TARGET_CELLS = {
    "name": "B2",
    "sales": "C5",
    "count": "C6",
    "gross": "C7",
    "pb": "C8",
    "buy_count": "C9",
    "buy_amount": "C10",
    "buy_ratio": "C11",
}
LABEL_ROWS = ["売上", "販売件数", "粗利", "PB販売", "買取件数", "買取金額", "買取比率"]
GOALS = [1000000, 80, 250000, 120000, 10, 40000, 0.04]


@pytest.fixture
def settings():
    s = copy.deepcopy(core.DEFAULT_SETTINGS)
    s["target_cells"] = dict(TARGET_CELLS)
    s["make_backup"] = True
    return s


@pytest.fixture
def source_xlsx(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "実績"
    ws.append(HEADER)
    for r in SOURCE_ROWS:
        ws.append(r)
    p = tmp_path / "元データ.xlsx"
    wb.save(p)
    return p


def _write_csv(path, encoding):
    with open(path, "w", encoding=encoding, newline="") as f:
        w = csv.writer(f)
        w.writerow(HEADER)
        for r in SOURCE_ROWS:
            w.writerow(r)
    return path


@pytest.fixture
def source_csv_utf8(tmp_path):
    return _write_csv(tmp_path / "元データ_utf8.csv", "utf-8-sig")


@pytest.fixture
def source_csv_sjis(tmp_path):
    return _write_csv(tmp_path / "元データ_sjis.csv", "cp932")


def _fill_month_sheet(ws, title, prev_actuals, with_chart):
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws["A1"] = f"目標達成表（{title}）"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A1"].fill = PatternFill("solid", fgColor="FFFF00")
    ws["A1"].alignment = Alignment(horizontal="center")
    ws.merge_cells("A1:D1")
    ws["A2"] = "担当者"
    ws["B2"] = prev_actuals[0]
    ws.merge_cells("B2:D2")
    for col, text in zip("ABCD", ["項目", "目標", "実績", "達成率"]):
        c = ws[f"{col}4"]
        c.value = text
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DDEBF7")
        c.border = border
    for i, (label, goal, actual) in enumerate(zip(LABEL_ROWS, GOALS, prev_actuals[1:]), start=5):
        ws[f"A{i}"] = label
        ws[f"B{i}"] = goal
        ws[f"C{i}"] = actual
        ws[f"D{i}"] = f'=IF(B{i}=0,"",C{i}/B{i})'
        fmt = "0.00%" if label == "買取比率" else "#,##0"
        ws[f"B{i}"].number_format = fmt
        ws[f"C{i}"].number_format = fmt
        ws[f"D{i}"].number_format = "0.0%"
        for col in "ABCD":
            ws[f"{col}{i}"].border = border
    ws["A13"] = "合計（売上+粗利）"
    ws["C13"] = "=C5+C7"
    ws.column_dimensions["A"].width = 20
    if with_chart:
        ch = BarChart()
        ch.title = "目標と実績"
        ch.add_data(Reference(ws, min_col=2, max_col=3, min_row=4, max_row=7), titles_from_data=True)
        ch.set_categories(Reference(ws, min_col=1, min_row=5, max_row=7))
        ws.add_chart(ch, "F4")


def make_target(path, with_chart=False):
    wb = Workbook()
    ws10 = wb.active
    ws10.title = "2026年10月"
    _fill_month_sheet(ws10, "2026年10月", ["架空 一郎", 900000, 60, 200000, 100000, 7, 20000, 0.02], with_chart)
    ws11 = wb.create_sheet("2026年11月")
    _fill_month_sheet(ws11, "2026年11月", ["架空 一郎", 1100000, 75, 260000, 130000, 9, 35000, 0.0318], with_chart)
    wb.save(path)
    return path


@pytest.fixture
def target_xlsx(tmp_path):
    d = tmp_path / "表"
    d.mkdir(exist_ok=True)
    return make_target(d / "目標達成表.xlsx")


@pytest.fixture
def target_with_chart(tmp_path):
    d = tmp_path / "表"
    d.mkdir(exist_ok=True)
    return make_target(d / "目標達成表_グラフ.xlsx", with_chart=True)


def excel_ok():
    return core.excel_available()


requires_excel = pytest.mark.skipif(not core.excel_available(), reason="Excel がない環境")
