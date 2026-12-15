"""いただいた仮データ（元データ 11月・12月）で、検索と書き込みを確かめる。"""
import shutil
import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "tests"))
import core  # noqa: E402
from conftest import TARGET_CELLS, _fill_month_sheet  # noqa: E402

DESKTOP = Path.home() / "Desktop" / "仮データ"
SRC = {11: DESKTOP / "仮データ_2026年11月.xlsx", 12: DESKTOP / "仮データ_2026年12月.xlsx"}

ok_count = 0
ng = []


def check(cond, msg):
    global ok_count
    if cond:
        ok_count += 1
    else:
        ng.append(msg)
        print("  NG:", msg)


def zen(s):
    return s.translate(str.maketrans("0123456789-", "０１２３４５６７８９－"))


# ---- 0. コピーを作る（元ファイルは触らない）
src_dir = HERE / "元データ"
src_dir.mkdir(exist_ok=True)
copies = {m: Path(shutil.copy2(p, src_dir / p.name)) for m, p in SRC.items()}

settings = core.load_settings(HERE / "settings_none.json")  # 既定値
settings["target_cells"] = dict(TARGET_CELLS)

# ---- 1. 全員を検索（半角・全角・長音・空白）
print("[1] 検索")
for month, path in copies.items():
    raw = load_workbook(path, data_only=True)["実績"]
    for row in raw.iter_rows(min_row=2, values_only=True):
        code = row[0]
        store, staff = code.split("-")
        for s_in, t_in in [(store, staff), (zen(store), zen(staff)), (f" {store} ", staff.replace("0", "０"))]:
            rec = core.find_record(path, s_in, t_in, settings)
            got = [rec.values[k] for k, _, _ in core.ITEMS]
            check(got == list(row[1:9]), f"{month}月 {code} 入力={s_in!r},{t_in!r} 値が違う {got}")
    for store, staff, err in [("101", "9999", core.NotFoundError), ("999", "1001", core.NotFoundError)]:
        try:
            core.find_record(path, store, staff, settings)
            check(False, f"{month}月 {store}-{staff} がエラーにならない")
        except err as e:
            check("見つかりませんでした" in str(e), "メッセージ")
print(f"  ok={ok_count}")


# ---- 2. 書き込み（Excel連携 / Excelなし）
def make_target(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "2026年10月"
    _fill_month_sheet(ws, "2026年10月", ["山田 太郎", 1500000, 45, 400000, 150000, 10, 60000, 0.04], True)
    wb.save(path)


def snap(ws):
    out = {}
    for row in ws.iter_rows(min_row=1, max_row=15, max_col=6):
        for c in row:
            if type(c).__name__ == "MergedCell":
                continue
            fill = c.fill.fgColor.rgb[-6:] if c.fill.fill_type == "solid" else None
            out[c.coordinate] = (c.value, c.number_format, bool(c.font.b), fill, c.border.left.style)
    return out, sorted(str(r) for r in ws.merged_cells.ranges)


modes = ["openpyxl"] + (["excel"] if core.excel_available() else [])
for mode in modes:
    print(f"[2] 書き込み mode={mode}")
    d = HERE / f"表_{mode}"
    if d.exists():
        shutil.rmtree(d)
    d.mkdir()
    target = d / "目標達成表.xlsx"
    make_target(target)
    oct_before = snap(load_workbook(target)["2026年10月"])

    expected = {}
    for month in (11, 12):
        rec = core.find_record(copies[month], "１０１", "１００１", settings)
        expected[month] = rec.values
        res = core.write_record(target, 2026, month, rec.values, settings, mode=mode)
        check(res.created and res.sheet_name == f"2026年{month}月", f"{mode} {month}月 シート作成")
    wb = load_workbook(target)
    check(wb.sheetnames == ["2026年10月", "2026年11月", "2026年12月"], f"{mode} シート順 {wb.sheetnames}")
    for month in (11, 12):
        ws = wb[f"2026年{month}月"]
        for key, cell in TARGET_CELLS.items():
            check(ws[cell].value == expected[month][key], f"{mode} {month}月 {cell}={ws[cell].value} 期待={expected[month][key]}")
        check(ws["D5"].value == '=IF(B5=0,"",C5/B5)', f"{mode} {month}月 数式")
        check(ws["B5"].value == 1000000, f"{mode} {month}月 目標値")
        check(sorted(str(r) for r in ws.merged_cells.ranges) == ["A1:D1", "B2:D2"], f"{mode} 結合")
    check(snap(wb["2026年10月"]) == oct_before, f"{mode} 10月が変わった")
    nov_before = snap(wb["2026年11月"])

    # 12月をもう一度：中止 → 上書き
    before = target.read_bytes()
    rec = core.find_record(copies[12], "101", "1002", settings)  # 佐藤 花子 の値で上書きを試す
    r = core.write_record(target, 2026, 12, rec.values, settings, mode=mode, confirm_overwrite=lambda n: False)
    check(r.cancelled and target.read_bytes() == before, f"{mode} 中止で変わった")
    r = core.write_record(target, 2026, 12, rec.values, settings, mode=mode, confirm_overwrite=lambda n: True)
    wb = load_workbook(target)
    check(not r.created and wb["2026年12月"]["B2"].value == "佐藤 花子" and wb["2026年12月"]["C5"].value == 1895000, f"{mode} 上書き")
    check(snap(wb["2026年11月"]) == nov_before, f"{mode} 11月が変わった")
    baks = sorted(d.glob("目標達成表_backup_*.xlsx"))
    check(len(baks) == 3, f"{mode} バックアップ数 {len(baks)}")
    print("  バックアップ:", [b.name for b in baks])

    if mode == "excel":
        import xlwings as xw

        app = xw.App(visible=False, add_book=False)
        try:
            b = app.books.open(str(target))
            charts = {s.name: len(s.charts) for s in b.sheets}
            d5 = b.sheets["2026年11月"].range("D5").value
            b.close()
        finally:
            app.quit()
        print("  グラフ数:", charts, " 11月D5(達成率)=", d5)
        check(charts == {"2026年10月": 1, "2026年11月": 1, "2026年12月": 1}, f"グラフ {charts}")
        check(abs(d5 - 1263000 / 1000000) < 1e-9, "達成率の再計算")
    else:
        check(core.has_drawings(baks[0]), "グラフ判定")

check(all(SRC[m].read_bytes() == copies[m].read_bytes() for m in SRC), "元ファイルが変わった")
print(f"\n結果: OK {ok_count} 件 / NG {len(ng)} 件")
sys.exit(1 if ng else 0)
