import hashlib
import json
import re
from datetime import datetime

import pytest
from openpyxl import load_workbook

import core
from conftest import GOALS, TARGET_CELLS, requires_excel

MODES = ["openpyxl", pytest.param("excel", marks=requires_excel)]

DEC_VALUES = {
    "name": "架空 一郎",
    "sales": 1200000,
    "count": 85,
    "gross": 300000,
    "pb": 150000,
    "buy_count": 12,
    "buy_amount": 48000,
    "buy_ratio": 0.04,
}


def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def backups(target):
    return sorted(target.parent.glob(f"{target.stem}_backup_*{target.suffix}"))


def snapshot(ws, max_row=15, max_col=6):
    """値・数式・表示形式・太字・塗り・罫線・結合セルをまとめて取り出す。"""
    cells = {}
    for row in ws.iter_rows(min_row=1, max_row=max_row, max_col=max_col):
        for c in row:
            if type(c).__name__ == "MergedCell":
                continue
            fill = c.fill.fgColor.rgb[-6:] if c.fill and c.fill.fill_type == "solid" else None
            cells[c.coordinate] = (
                c.value,
                c.number_format,
                bool(c.font.b),
                fill,
                c.border.left.style,
            )
    return cells, sorted(str(r) for r in ws.merged_cells.ranges)


# ------------------------------------------------------------ 1. 検索
@pytest.mark.parametrize(
    "store, staff, expected_name",
    [
        ("101", "0001", "架空 一郎"),
        ("１０１", "０００１", "架空 一郎"),          # 入力が全角
        ("202", "0003", "架空 三子"),                # 元データが全角数字・全角ハイフン
        ("303", "0004", "架空 四郎"),                # 元データが長音記号
        ("505", "0006", "架空 六美"),                # 元データに空白
        (" 101 ", " 0002 ", "架空 二郎"),            # 入力に空白
    ],
)
@pytest.mark.parametrize("fixture", ["source_xlsx", "source_csv_utf8", "source_csv_sjis"])
def test_find_normalized(request, fixture, settings, store, staff, expected_name):
    path = request.getfixturevalue(fixture)
    rec = core.find_record(path, store, staff, settings)
    assert rec.values["name"] == expected_name


@pytest.mark.parametrize("fixture", ["source_xlsx", "source_csv_utf8", "source_csv_sjis"])
def test_find_values_are_numbers(request, fixture, settings):
    rec = core.find_record(request.getfixturevalue(fixture), "101", "0001", settings)
    assert rec.row_number == 2
    assert rec.values == DEC_VALUES


@pytest.mark.parametrize("fixture", ["source_xlsx", "source_csv_utf8", "source_csv_sjis"])
def test_find_not_found(request, fixture, settings):
    with pytest.raises(core.NotFoundError, match="見つかりませんでした"):
        core.find_record(request.getfixturevalue(fixture), "101", "9999", settings)


@pytest.mark.parametrize("fixture", ["source_xlsx", "source_csv_utf8", "source_csv_sjis"])
def test_find_duplicate(request, fixture, settings):
    with pytest.raises(core.DuplicateError, match=r"2件.*7、8行目"):
        core.find_record(request.getfixturevalue(fixture), "909", "0009", settings)


def test_find_requires_input(source_xlsx, settings):
    with pytest.raises(core.AppError, match="店番"):
        core.find_record(source_xlsx, "", "0001", settings)
    with pytest.raises(core.AppError, match="担当者コード"):
        core.find_record(source_xlsx, "101", "  ", settings)


def test_find_custom_sheet_and_columns(tmp_path, settings):
    from openpyxl import Workbook

    wb = Workbook()
    wb.active.title = "表紙"
    ws = wb.create_sheet("data")
    ws.append(["タイトル行"])
    ws.append(["名前", "コード", "売上"])
    ws.append(["架空 太郎", "1-2", "1,234"])
    p = tmp_path / "custom.xlsx"
    wb.save(p)
    settings.update(source_sheet="data", data_start_row=3, code_column="B")
    settings["item_columns"].update(name="A", sales="C")
    rec = core.find_record(p, "1", "2", settings)
    assert rec.values["name"] == "架空 太郎" and rec.values["sales"] == 1234
    settings["source_sheet"] = "ない"
    with pytest.raises(core.SettingsError, match="シート「ない」"):
        core.find_record(p, "1", "2", settings)


def test_normalize_and_numbers():
    assert core.normalize_code("１２３－４５６７") == "123-4567"
    assert core.normalize_code(" 123 ー 4567 ") == "123-4567"
    assert core.normalize_code("123‐4567") == "123-4567"
    assert core.to_number("１，２３４") == 1234
    assert core.to_number("12.5%") == pytest.approx(0.125)
    assert core.to_number("abc") == "abc"
    assert core.to_number("") is None


# ------------------------------------------------------------ 2 / 3. シート複製と書き込み
@pytest.mark.parametrize("mode", MODES)
def test_new_month_sheet_created_and_written(target_xlsx, settings, mode):
    before = load_workbook(target_xlsx)
    nov_before = snapshot(before["2026年11月"])
    oct_before = snapshot(before["2026年10月"])

    res = core.write_record(target_xlsx, 2026, 12, DEC_VALUES, settings, mode=mode)
    assert not res.cancelled and res.created and res.mode == mode
    assert res.sheet_name == "2026年12月"

    wb = load_workbook(target_xlsx)
    assert wb.sheetnames == ["2026年10月", "2026年11月", "2026年12月"]  # 末尾に追加
    dec = wb["2026年12月"]

    # 2. 指定したセルに値が入る
    for key, cell in TARGET_CELLS.items():
        assert dec[cell].value == DEC_VALUES[key], (key, cell)

    # 3. 目標値・数式・書式・結合セルが残る
    dec_cells, dec_merged = snapshot(dec)
    nov_cells, nov_merged = nov_before
    assert dec_merged == nov_merged == ["A1:D1", "B2:D2"]
    written = {re.sub(r"\$", "", c) for c in TARGET_CELLS.values()}
    for coord, (value, fmt, bold, fill, border) in nov_cells.items():
        d = dec_cells[coord]
        assert d[1:] == (fmt, bold, fill, border), f"{coord} の書式が変わった"
        if coord not in written:
            assert d[0] == value, f"{coord} の値・数式が変わった"
    for i, goal in enumerate(GOALS, start=5):
        assert dec[f"B{i}"].value == goal
        assert dec[f"D{i}"].value == f'=IF(B{i}=0,"",C{i}/B{i})'
    assert dec["C13"].value == "=C5+C7"

    # 3. 先月・先々月のシートは変わらない
    assert snapshot(wb["2026年11月"]) == nov_before
    assert snapshot(wb["2026年10月"]) == oct_before


@pytest.mark.parametrize("mode", MODES)
def test_copy_source_setting(target_xlsx, settings, mode):
    settings["copy_source_sheet"] = "2026年10月"
    core.write_record(target_xlsx, 2027, 1, DEC_VALUES, settings, mode=mode)
    wb = load_workbook(target_xlsx)
    assert wb.sheetnames[-1] == "2027年1月"
    assert wb["2027年1月"]["A1"].value == "目標達成表（2026年10月）"


def test_sheet_name_format(settings, target_xlsx):
    settings["sheet_name_format"] = "{year}.{month2}"
    res = core.write_record(target_xlsx, 2026, 3, DEC_VALUES, settings, mode="openpyxl")
    assert res.sheet_name == "2026.03"
    assert core.build_sheet_name("{year}年{month}月", 2026, 12) == "2026年12月"
    with pytest.raises(core.SettingsError):
        core.build_sheet_name("{year}/{month}", 2026, 12)
    with pytest.raises(core.SettingsError):
        core.build_sheet_name("{nen}", 2026, 12)
    with pytest.raises(core.AppError):
        core.build_sheet_name("{year}", 2026, 13)


def test_blank_target_cells_are_skipped(target_xlsx, settings):
    settings["target_cells"]["name"] = ""
    settings["target_cells"]["pb"] = ""
    core.write_record(target_xlsx, 2026, 12, DEC_VALUES, settings, mode="openpyxl")
    dec = load_workbook(target_xlsx)["2026年12月"]
    assert dec["B2"].value == "架空 一郎"  # 先月の値のまま（書かない）
    assert dec["C8"].value == 130000       # 先月の値のまま
    assert dec["C5"].value == 1200000


def test_write_into_merged_cell_goes_to_top_left(target_xlsx, settings):
    settings["target_cells"]["name"] = "C2"  # B2:D2 の途中
    core.write_record(target_xlsx, 2026, 12, {**DEC_VALUES, "name": "架空 花子"}, settings, mode="openpyxl")
    dec = load_workbook(target_xlsx)["2026年12月"]
    assert dec["B2"].value == "架空 花子"
    assert "B2:D2" in [str(r) for r in dec.merged_cells.ranges]


def test_no_target_cells_is_error(target_xlsx, settings):
    settings["target_cells"] = {k: "" for k in settings["target_cells"]}
    with pytest.raises(core.SettingsError, match="書き込み先のセル"):
        core.write_record(target_xlsx, 2026, 12, DEC_VALUES, settings, mode="openpyxl")


# ------------------------------------------------------------ 4. 同じ月にもう一度
@pytest.mark.parametrize("mode", MODES)
def test_existing_month_overwrite_or_cancel(target_xlsx, settings, mode):
    core.write_record(target_xlsx, 2026, 12, DEC_VALUES, settings, mode=mode)
    n_backups = len(backups(target_xlsx))
    digest = sha(target_xlsx)
    new_values = {**DEC_VALUES, "sales": 1300000, "name": "架空 一郎（修正）"}

    asked = []

    # 中止を選ぶ → 何も変わらない（バックアップも作らない）
    res = core.write_record(
        target_xlsx, 2026, 12, new_values, settings, mode=mode,
        confirm_overwrite=lambda n: asked.append(n) or False,
    )
    assert res.cancelled and asked == ["2026年12月"]
    assert sha(target_xlsx) == digest
    assert len(backups(target_xlsx)) == n_backups

    # 確認の関数がないときも中止扱い
    assert core.write_record(target_xlsx, 2026, 12, new_values, settings, mode=mode).cancelled
    assert sha(target_xlsx) == digest

    # 上書きを選ぶ → シートは増えず値が変わる
    res = core.write_record(
        target_xlsx, 2026, 12, new_values, settings, mode=mode, confirm_overwrite=lambda n: True
    )
    assert not res.cancelled and not res.created
    wb = load_workbook(target_xlsx)
    assert wb.sheetnames == ["2026年10月", "2026年11月", "2026年12月"]
    assert wb["2026年12月"]["C5"].value == 1300000
    assert wb["2026年12月"]["B2"].value == "架空 一郎（修正）"
    assert wb["2026年11月"]["C5"].value == 1100000


# ------------------------------------------------------------ 5. バックアップ
def test_backup_same_second_not_overwritten(target_xlsx):
    now = datetime(2026, 12, 14, 9, 30, 15)
    b1 = core.make_backup(target_xlsx, now)
    b2 = core.make_backup(target_xlsx, now)
    b3 = core.make_backup(target_xlsx, now)
    assert b1.name == "目標達成表_backup_20261214_093015.xlsx"
    assert len({b1, b2, b3}) == 3
    assert all(b.parent == target_xlsx.parent and sha(b) == sha(target_xlsx) for b in (b1, b2, b3))


@pytest.mark.parametrize("mode", MODES)
def test_backup_every_run(target_xlsx, settings, mode):
    original = sha(target_xlsx)
    r1 = core.write_record(target_xlsx, 2026, 12, DEC_VALUES, settings, mode=mode)
    after_first = sha(target_xlsx)
    r2 = core.write_record(target_xlsx, 2026, 12, DEC_VALUES, settings, mode=mode, confirm_overwrite=lambda n: True)
    r3 = core.write_record(target_xlsx, 2026, 12, DEC_VALUES, settings, mode=mode, confirm_overwrite=lambda n: True)
    paths = [r1.backup_path, r2.backup_path, r3.backup_path]
    assert len(set(paths)) == 3 and all(p.exists() for p in paths)
    assert backups(target_xlsx) == sorted(paths)
    assert sha(r1.backup_path) == original      # 1回目のバックアップは書き込み前の状態
    assert sha(r2.backup_path) == after_first
    assert load_workbook(r1.backup_path).sheetnames == ["2026年10月", "2026年11月"]


def test_backup_can_be_disabled(target_xlsx, settings):
    settings["make_backup"] = False
    res = core.write_record(target_xlsx, 2026, 12, DEC_VALUES, settings, mode="openpyxl")
    assert res.backup_path is None and backups(target_xlsx) == []


# ------------------------------------------------------------ ファイルが開かれているとき
def test_locked_file_message(target_xlsx, settings, monkeypatch):
    real_open = open

    def fake_open(path, mode="r", *a, **k):
        if str(path) == str(target_xlsx) and "+" in mode:
            raise PermissionError(13, "Permission denied")
        return real_open(path, mode, *a, **k)

    monkeypatch.setattr("builtins.open", fake_open)
    with pytest.raises(core.FileLockedError, match="閉じてから実行してください"):
        core.write_record(target_xlsx, 2026, 12, DEC_VALUES, settings, mode="openpyxl")


@requires_excel
@pytest.mark.parametrize("mode", ["openpyxl", "excel"])
def test_locked_by_excel(target_xlsx, settings, mode):
    import xlwings as xw

    app = xw.App(visible=False, add_book=False)
    try:
        wb = app.books.open(str(target_xlsx))
        digest = sha(target_xlsx)
        with pytest.raises(core.FileLockedError, match="閉じてから実行してください"):
            core.write_record(target_xlsx, 2026, 12, DEC_VALUES, settings, mode=mode)
        assert backups(target_xlsx) == []
        wb.close()
    finally:
        app.quit()
    assert sha(target_xlsx) == digest


# ------------------------------------------------------------ 6. グラフ（Excel 連携）
@requires_excel
def test_excel_mode_keeps_charts(target_with_chart, settings):
    import xlwings as xw

    res = core.write_record(target_with_chart, 2026, 12, DEC_VALUES, settings, mode="excel")
    assert res.created
    app = xw.App(visible=False, add_book=False)
    try:
        wb = app.books.open(str(target_with_chart))
        counts = {s.name: len(s.charts) for s in wb.sheets}
        dec_c5 = wb.sheets["2026年12月"].range("C5").value
        dec_d5 = wb.sheets["2026年12月"].range("D5").value
        wb.close()
    finally:
        app.quit()
    assert counts == {"2026年10月": 1, "2026年11月": 1, "2026年12月": 1}
    assert dec_c5 == 1200000
    assert dec_d5 == pytest.approx(1.2)  # 数式が再計算されている


def test_openpyxl_mode_chart_warning_flag(target_with_chart, target_xlsx):
    # openpyxl 方式ではグラフが消えることがあるので、画面で警告するための判定
    assert core.has_drawings(target_with_chart)
    assert not core.has_drawings(target_xlsx)


# ------------------------------------------------------------ 設定
def test_settings_roundtrip(tmp_path, monkeypatch):
    monkeypatch.setenv("MOKUHYO_SETTINGS_DIR", str(tmp_path / "cfg"))
    assert core.settings_path() == tmp_path / "cfg" / "settings.json"
    s = core.load_settings()
    assert core.needs_initial_setup(s)
    s["target_cells"]["sales"] = "C5"
    s["write_mode"] = "openpyxl"
    core.save_settings(s)
    s2 = core.load_settings()
    assert s2["target_cells"]["sales"] == "C5" and s2["write_mode"] == "openpyxl"
    assert not core.needs_initial_setup(s2)
    raw = json.loads(core.settings_path().read_text(encoding="utf-8"))
    assert raw["sheet_name_format"] == "{year}年{month}月"


def test_settings_default_location(monkeypatch):
    monkeypatch.delenv("MOKUHYO_SETTINGS_DIR", raising=False)
    monkeypatch.setenv("APPDATA", r"C:\Users\someone\AppData\Roaming")
    assert str(core.settings_path()) == r"C:\Users\someone\AppData\Roaming\MokuhyoTasseiApp\settings.json"


def test_broken_settings_falls_back(tmp_path):
    p = tmp_path / "settings.json"
    p.write_text("{壊れた", encoding="utf-8")
    assert core.load_settings(p) == core.DEFAULT_SETTINGS
