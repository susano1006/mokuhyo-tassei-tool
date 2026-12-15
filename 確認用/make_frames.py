"""お試し用の「枠が決まっている目標達成表」（架空）を2つ作る。

  お試し用_枠あり_縦.xlsx … 月が縦（4月〜3月の行）。4〜10月は記入済み
  お試し用_枠あり_横.xlsx … 月が横（4月〜3月の列）。4〜10月は記入済み
シート名は「山田 太郎」（設定の書き込むシート名 {name} でそのまま使える）。
"""
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

HERE = Path(__file__).resolve().parent
MONTHS = ["4月", "5月", "6月", "7月", "8月", "9月", "10月", "11月", "12月", "1月", "2月", "3月"]
LABELS = ["売上", "販売件数", "粗利", "PB販売", "買取件数", "買取金額", "買取比率"]
GOALS = [1500000, 45, 400000, 180000, 12, 70000, 0.05]
PAST = [  # 4〜10月の架空の実績
    [1410000, 44, 372000, 160000, 11, 61000, 0.043],
    [1520000, 47, 401000, 171000, 13, 74000, 0.049],
    [1380000, 40, 355000, 152000, 9, 52000, 0.038],
    [1610000, 52, 433000, 190000, 15, 88000, 0.055],
    [1290000, 38, 330000, 140000, 8, 45000, 0.035],
    [1450000, 43, 380000, 165000, 12, 66000, 0.046],
    [1560000, 49, 415000, 176000, 14, 79000, 0.051],
]
FMT = ["#,##0", "#,##0", "#,##0", "#,##0", "#,##0", "#,##0", "0.00%"]
thin = Side(style="thin", color="999999")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
HEAD = PatternFill("solid", fgColor="DDEBF7")


def vertical(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "山田 太郎"
    ws["A1"] = "目標達成表（月が縦・架空）"
    ws["A1"].font = Font(bold=True, size=13)
    ws.merge_cells("A1:J1")
    head = ["月", "売上目標", "売上", "売上達成率", "販売件数", "粗利", "PB販売", "買取件数", "買取金額", "買取比率"]
    for c, h in enumerate(head, start=1):
        cell = ws.cell(2, c, h)
        cell.font, cell.fill, cell.border = Font(bold=True), HEAD, BOX
        cell.alignment = Alignment(horizontal="center")
        ws.column_dimensions[cell.column_letter].width = 12
    for i, m in enumerate(MONTHS):
        r = i + 3
        ws.cell(r, 1, m)
        ws.cell(r, 2, GOALS[0])
        ws.cell(r, 4, f'=IF(C{r}="","",C{r}/B{r})').number_format = "0.0%"
        ws.cell(r, 2).number_format = "#,##0"
        for c, f in zip([3, 5, 6, 7, 8, 9, 10], FMT):
            ws.cell(r, c).number_format = f
        if i < len(PAST):
            for c, v in zip([3, 5, 6, 7, 8, 9, 10], PAST[i]):
                ws.cell(r, c, v)
        for c in range(1, 11):
            ws.cell(r, c).border = BOX
    ch = BarChart()
    ch.title = "売上"
    ch.add_data(Reference(ws, min_col=3, min_row=2, max_row=14), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=3, max_row=14))
    ws.add_chart(ch, "L2")
    wb.save(path)


def horizontal(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "山田 太郎"
    ws["A1"] = "項目"
    ws["B1"] = "目標"
    ws.column_dimensions["A"].width = 14
    for c in (1, 2):
        ws.cell(1, c).font, ws.cell(1, c).fill, ws.cell(1, c).border = Font(bold=True), HEAD, BOX
    for r, (lab, g, f) in enumerate(zip(LABELS, GOALS, FMT), start=2):
        ws.cell(r, 1, lab).border = BOX
        ws.cell(r, 2, g).number_format = f
        ws.cell(r, 2).border = BOX
    ws.cell(9, 1, "売上達成率").border = BOX
    for i, m in enumerate(MONTHS):
        c = i + 3
        cell = ws.cell(1, c, m)
        cell.font, cell.fill, cell.border = Font(bold=True), HEAD, BOX
        cell.alignment = Alignment(horizontal="center")
        L = cell.column_letter
        ws.column_dimensions[L].width = 12
        ws.cell(9, c, f'=IF({L}2="","",{L}2/$B$2)').number_format = "0.0%"
        for r, f in zip(range(2, 9), FMT):
            ws.cell(r, c).number_format = f
            ws.cell(r, c).border = BOX
            if i < len(PAST):
                ws.cell(r, c, PAST[i][r - 2])
        ws.cell(9, c).border = BOX
    wb.save(path)


if __name__ == "__main__":
    import sys

    out = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE
    out.mkdir(parents=True, exist_ok=True)
    vertical(out / "お試し用_枠あり_縦.xlsx")
    horizontal(out / "お試し用_枠あり_横.xlsx")
    print("作成:", out)
