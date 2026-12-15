"""形の違う目標達成表・列の順番が違う元データ（架空）を作る。

  元データ_列の順番違い_2026年12月.xlsx … 仮データ 12月の列を並べ替え、上にタイトル行を足したもの
  元データ_店番と担当者が別々_2026年12月.xlsx … 店番と担当者コードを別の列に分けたもの
  目標達成表_項目が横.xlsx   … 項目名が横に並び、下に「目標」「実績」「達成率」の行
  目標達成表_結合あり.xlsx   … 項目名のセルが結合、「目標」「実績」「達成率」の列、項目の順番がばらばら
"""
import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

HERE = Path(__file__).resolve().parent
thin = Side(style="thin", color="999999")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
HEAD = PatternFill("solid", fgColor="FCE4D6")


def source_rows():
    ws = load_workbook(HERE / "元データ" / "仮データ_2026年12月.xlsx", data_only=True).worksheets[0]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    return rows[0], rows[1:]


def shuffled_source(path):
    head, rows = source_rows()
    order = [4, 1, 8, 0, 2, 6, 3, 7, 5]  # 粗利, 名前, 買取比率, コード, 売上, 買取件数, 販売件数, 買取金額, PB
    wb = Workbook()
    ws = wb.active
    ws.title = "12月実績"
    ws["A1"] = "2026年12月 個人別実績（架空）"
    ws.append([])
    ws.append([head[i] for i in order])
    for r in rows:
        ws.append([r[i] for i in order])
    wb.save(path)


def split_source(path):
    head, rows = source_rows()
    wb = Workbook()
    ws = wb.active
    ws.append(["店番", "担当者コード"] + list(head[1:]))
    for r in rows:
        store, staff = str(r[0]).split("-")
        ws.append([int(store), int(staff)] + list(r[1:]))
    wb.save(path)


def horizontal_table(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "2026年11月"
    ws["A1"] = "目標達成表 2026年11月（架空）"
    ws["A1"].font = Font(bold=True, size=13)
    ws.merge_cells("A1:H1")
    ws["A2"] = "氏名"
    ws.merge_cells("B2:D2")
    heads = ["売上高", "販売数", "粗利益", "PB売上", "買取数", "買取額", "買取率"]
    fmts = ["#,##0"] * 6 + ["0.00%"]
    goals = [1500000, 45, 400000, 180000, 12, 70000, 0.05]
    for c, (h, f, g) in enumerate(zip(heads, fmts, goals), start=2):
        L = ws.cell(4, c).column_letter
        ws.cell(4, c, h).font = Font(bold=True)
        ws.cell(4, c).fill = HEAD
        ws.cell(5, c, g).number_format = f
        ws.cell(6, c).number_format = f
        ws.cell(7, c, f'=IF({L}6="","",{L}6/{L}5)').number_format = "0.0%"
        ws.column_dimensions[L].width = 12
    for r, lab in zip((5, 6, 7), ("目標", "実績", "達成率")):
        ws.cell(r, 1, lab).font = Font(bold=True)
    for r in range(4, 8):
        for c in range(1, 9):
            ws.cell(r, c).border = BOX
    wb.save(path)


def merged_table(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "2026年11月"
    ws["A1"] = "目標達成表（架空）"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = "担当者名"
    ws.merge_cells("A2:B2")
    ws.merge_cells("C2:E2")
    for c, h in zip("CDE", ("目標", "実績", "達成率")):
        ws[f"{c}4"] = h
        ws[f"{c}4"].font, ws[f"{c}4"].fill = Font(bold=True), HEAD
        ws[f"{c}4"].alignment = Alignment(horizontal="center")
    ws.merge_cells("A4:B4")
    items = [("粗利", 400000, "#,##0"), ("売上", 1500000, "#,##0"), ("買取金額", 70000, "#,##0"),
             ("販売件数", 45, "#,##0"), ("買取比率", 0.05, "0.00%"), ("PB販売", 180000, "#,##0"), ("買取件数", 12, "#,##0")]
    for r, (lab, g, f) in enumerate(items, start=5):
        ws.cell(r, 1, lab)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.cell(r, 3, g).number_format = f
        ws.cell(r, 4).number_format = f
        ws.cell(r, 5, f'=IF(D{r}="","",D{r}/C{r})').number_format = "0.0%"
    for r in range(4, 12):
        for c in range(1, 6):
            ws.cell(r, c).border = BOX
    for c, w in zip("ABCDE", (8, 8, 13, 13, 10)):
        ws.column_dimensions[c].width = w
    wb.save(path)


if __name__ == "__main__":
    out = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE / "形違いの確認"
    out.mkdir(parents=True, exist_ok=True)
    shuffled_source(out / "元データ_列の順番違い_2026年12月.xlsx")
    split_source(out / "元データ_店番と担当者が別々_2026年12月.xlsx")
    horizontal_table(out / "目標達成表_項目が横.xlsx")
    merged_table(out / "目標達成表_結合あり.xlsx")
    print("作成:", out)
