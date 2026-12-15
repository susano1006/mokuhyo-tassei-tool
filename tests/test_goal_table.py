"""「目標の表をアプリで作成する」機能のテスト。

元データは Desktop\\仮データ の架空データ（2026年11月・12月）をコピーして使う（元のファイルは変えない）。
"""
import copy
import shutil
from datetime import date, datetime
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

import core

DUMMY_DIR = Path.home() / "Desktop" / "仮データ"
NOV = DUMMY_DIR / "仮データ_2026年11月.xlsx"
DEC = DUMMY_DIR / "仮データ_2026年12月.xlsx"
needs_dummy = pytest.mark.skipif(not (NOV.exists() and DEC.exists()), reason="仮データがありません")
needs_excel = pytest.mark.skipif(not core.excel_available(), reason="Excel がありません")

TARGETS = {"sales": 1500000, "count": 45, "gross": 400000, "pb": 150000,
           "buy_count": 12, "buy_amount": 60000, "buy_ratio": 0.05}
KEYS = [k for k, _ in core.GOAL_ITEMS]


@pytest.fixture
def src(tmp_path):
    d = tmp_path / "元データ"
    d.mkdir()
    return shutil.copy(NOV, d), shutil.copy(DEC, d)


@pytest.fixture
def gsettings():
    s = copy.deepcopy(core.DEFAULT_SETTINGS)
    s["create_table"] = True
    s["write_mode"] = "openpyxl"
    return s


def rec(path, settings, staff="1001"):
    return core.find_record(path, "101", staff, settings).values


def actual_row(ws):
    return {k: ws[f"C{core.goal_row(k)}"].value for k in KEYS}


# ------------------------------------------------------------ 1. 新しいファイル
@needs_dummy
def test_new_file_layout_values_formulas_formats(tmp_path, src, gsettings):
    nov, _ = src
    out = tmp_path / "出力" / "目標の表.xlsx"
    v = rec(nov, gsettings)
    r = core.write_goal_table(out, date(2026, 11, 20), v, gsettings, targets=TARGETS)
    assert r.goal and r.place == "新しいファイルを作成" and r.sheet_name == "2026年11月"

    wb = load_workbook(out)
    assert wb.sheetnames == ["2026年11月"]
    ws = wb["2026年11月"]
    # 上の段
    assert ws["A1"].value == "目標達成表　山田 太郎"
    assert [ws[f"A{i}"].value for i in range(3, 7)] == ["対象年月", "データの日付", "経過日数", "残り日数"]
    assert ws["B3"].value == datetime(2026, 11, 1)
    assert ws["B4"].value == datetime(2026, 11, 20)
    assert ws["B5"].value == "=DAY(B4)"
    assert ws["B6"].value == "=DAY(EOMONTH(B4,0))-B5"
    # 見出しと項目
    assert [ws.cell(8, c).value for c in range(1, 9)] == core.GOAL_HEADERS
    assert [ws[f"A{i}"].value for i in range(9, 16)] == ["売上", "販売件数", "粗利", "PB販売（中古を含む）",
                                                        "買取件数", "買取金額", "買取比率"]
    # 目標と実績
    assert {k: ws[f"B{core.goal_row(k)}"].value for k in KEYS} == TARGETS
    assert actual_row(ws) == {k: v[k] for k in KEYS}
    assert ws["C9"].value == 1263000 and ws["C15"].value == 0.0756
    # 数式（売上の行）
    assert ws["D9"].value == '=IF(OR(B9="",B9=0,C9=""),"",C9/B9)'
    assert ws["E9"].value == '=IF(OR(C9="",$B$5=0),"",C9/$B$5*DAY(EOMONTH($B$4,0)))'
    assert ws["F9"].value == '=IF(OR(B9="",B9=0,E9=""),"",E9/B9)'
    assert ws["G9"].value == '=IF(B9="","",MAX(B9-C9,0))'
    assert ws["H9"].value == '=IF(OR(G9="",$B$6<=0),"",G9/$B$6)'
    # 買取比率の行は達成率だけ
    assert ws["D15"].value == '=IF(OR(B15="",B15=0,C15=""),"",C15/B15)'
    assert [ws[f"{c}15"].value for c in "EFGH"] == ["－"] * 4
    # 表示形式
    assert ws["B9"].number_format == "#,##0" and ws["C10"].number_format == "#,##0"
    assert ws["D9"].number_format == "0.0%" and ws["F9"].number_format == "0.0%"
    assert ws["B15"].number_format == "0.00%" and ws["C15"].number_format == "0.00%"
    # 見出しの色・列幅
    assert ws["A8"].fill.fgColor.rgb.endswith("1F4E78") and ws["A8"].font.bold
    assert ws.column_dimensions["A"].width == 22 and ws.column_dimensions["H"].width == 14
    # 条件付き書式（達成率・予測達成率に、100%以上=緑 / 80%未満=赤）
    cf = {str(c.sqref): [r.formula[0] for r in c.rules] for c in ws.conditional_formatting}
    assert cf == {"D9:D15": ["AND(ISNUMBER(D9),D9>=1)", "AND(ISNUMBER(D9),D9<0.8)"],
                  "F9:F15": ["AND(ISNUMBER(F9),F9>=1)", "AND(ISNUMBER(F9),F9<0.8)"]}


@needs_dummy
def test_new_file_blank_targets(tmp_path, src, gsettings):
    nov, _ = src
    out = tmp_path / "目標の表.xlsx"
    core.write_goal_table(out, date(2026, 11, 20), rec(nov, gsettings), gsettings, targets={})
    ws = load_workbook(out)["2026年11月"]
    assert all(ws[f"B{core.goal_row(k)}"].value is None for k in KEYS)
    assert ws["C9"].value == 1263000


def test_parse_targets_and_date():
    t = core.parse_targets({"sales": "1,500,000", "count": "４５", "buy_ratio": "5%", "pb": ""})
    assert t["sales"] == 1500000 and t["count"] == 45 and t["buy_ratio"] == 0.05 and t["pb"] is None
    assert core.parse_targets({"buy_ratio": "5"})["buy_ratio"] == 0.05
    assert core.parse_targets({"buy_ratio": "0.05"})["buy_ratio"] == 0.05
    with pytest.raises(core.AppError):
        core.parse_targets({"sales": "たくさん"})
    assert core.parse_date("2026/12/14") == date(2026, 12, 14)
    assert core.parse_date("２０２６年１２月１日") == date(2026, 12, 1)
    assert core.parse_date("20261231") == date(2026, 12, 31)
    for bad in ("12/14", "2026/2/30", ""):
        with pytest.raises(core.AppError):
            core.parse_date(bad)


# ------------------------------------------------------------ 2. 11月 → 12月
@needs_dummy
def test_next_month_copies_rightmost_sheet(tmp_path, src, gsettings):
    nov, dec = src
    out = tmp_path / "目標の表.xlsx"
    core.write_goal_table(out, date(2026, 11, 30), rec(nov, gsettings), gsettings, targets=TARGETS)
    # 利用者が Excel で目標を書き換えた想定
    wb = load_workbook(out)
    wb["2026年11月"]["B9"] = 1800000
    wb.save(out)
    assert core.goal_table_state(out, date(2026, 12, 14)) == ("new_sheet", "2026年12月")

    dec_v = rec(dec, gsettings)
    dec_v["pb"] = None  # 実績が空の項目は、前の月の値が残らず空欄になる
    r = core.write_goal_table(out, date(2026, 12, 14), dec_v, gsettings)
    assert r.created and r.place == "新しい月のシートを作成" and r.backup_path and r.backup_path.exists()

    wb = load_workbook(out)
    assert wb.sheetnames == ["2026年11月", "2026年12月"]
    n, d = wb["2026年11月"], wb["2026年12月"]
    # 目標は引き継ぎ（書き換え後の値も）
    assert d["B9"].value == 1800000
    assert [d[f"B{core.goal_row(k)}"].value for k in KEYS[1:]] == [TARGETS[k] for k in KEYS[1:]]
    # 実績と日付は12月のもの
    assert actual_row(d) == {k: dec_v[k] for k in KEYS}
    assert d["C9"].value == 1855000 and d["C12"].value is None
    assert d["B3"].value == datetime(2026, 12, 1) and d["B4"].value == datetime(2026, 12, 14)
    # 数式・書式・条件付き書式も複製されている
    assert d["E9"].value == n["E9"].value and d["H15"].value == "－"
    assert d["C9"].number_format == "#,##0" and d["A8"].fill.fgColor.rgb.endswith("1F4E78")
    assert {str(c.sqref) for c in d.conditional_formatting} == {"D9:D15", "F9:F15"}
    # 11月のシートはそのまま
    assert n["C9"].value == 1263000 and n["B4"].value == datetime(2026, 11, 30)


# ------------------------------------------------------------ 3. 同じ月の上書き
@needs_dummy
def test_same_month_overwrites_without_question(tmp_path, src, gsettings):
    nov, dec = src
    out = tmp_path / "目標の表.xlsx"
    core.write_goal_table(out, date(2026, 12, 7), rec(nov, gsettings), gsettings, targets=TARGETS)
    wb = load_workbook(out)
    wb["2026年12月"]["B10"] = 60  # 目標の手直し（上書きで消えないこと）
    wb.save(out)
    assert core.goal_table_state(out, date(2026, 12, 14)) == ("overwrite", "2026年12月")

    dec_v = rec(dec, gsettings)
    r = core.write_goal_table(out, date(2026, 12, 14), dec_v, gsettings)
    assert r.place == "上書き" and not r.created
    wb = load_workbook(out)
    assert wb.sheetnames == ["2026年12月"]
    ws = wb["2026年12月"]
    assert actual_row(ws) == {k: dec_v[k] for k in KEYS}
    assert ws["B4"].value == datetime(2026, 12, 14)
    assert ws["B10"].value == 60 and ws["B9"].value == TARGETS["sales"]


def test_refuses_sheet_not_made_by_app(tmp_path, gsettings):
    out = tmp_path / "ほかの表.xlsx"
    wb = Workbook()
    wb.active.title = "2026年11月"
    wb.active["C9"] = "大事な値"
    wb.save(out)
    for day in (date(2026, 11, 20), date(2026, 12, 14)):  # 上書きも、複製元にするのも断る
        with pytest.raises(core.AppError, match="アプリで作った"):
            core.write_goal_table(out, day, {"sales": 1}, gsettings)
    assert load_workbook(out)["2026年11月"]["C9"].value == "大事な値"
    assert load_workbook(out).sheetnames == ["2026年11月"]


def test_new_file_must_be_xlsx(tmp_path, gsettings):
    with pytest.raises(core.AppError, match=".xlsx"):
        core.write_goal_table(tmp_path / "表.csv", date(2026, 11, 1), {}, gsettings)


# ------------------------------------------------------------ 画面
@pytest.fixture
def gapp(tmp_path, gsettings):
    from test_app import new_app

    cfg = tmp_path / "cfg" / "settings.json"
    core.save_settings(gsettings, cfg)
    a = new_app(settings_file=cfg)
    a.use_thread = False
    a.errors, a.infos, a.asked, a.target_asks = [], [], [], []
    a.ask_yes_no = lambda msg: (a.asked.append(msg), True)[1]
    a.ask_targets = lambda sheet: (a.target_asks.append(sheet), dict(TARGETS))[1]
    a.show_error = a.errors.append
    a.show_info = a.infos.append
    a.withdraw()
    yield a
    a.destroy()


@needs_dummy
def test_app_create_mode_flow(gapp, tmp_path, src):
    a = gapp
    nov, dec = src
    out = tmp_path / "新しい目標の表.xlsx"
    # 画面: 年月の欄はなく、データの日付と「保存先を選ぶ…」がある
    lab, _e, btn = a.drop_widgets["target"]
    assert lab.cget("text") == "目標の表" and btn.cget("text") == "保存先を選ぶ…"
    assert a.date_frame.winfo_manager() == "pack" and a.ym_frame.winfo_manager() == ""
    t = date.today()
    assert a.v_date.get() == f"{t.year}/{t.month}/{t.day}"

    # 11月: ファイルがない → 目標を聞いてから作る
    a.v_source.set(str(nov)); a.v_target.set(str(out)); a.v_store.set("101"); a.v_staff.set("1001")
    a.v_date.set("2026/11/30")
    a.on_search()
    assert a.errors == []
    rows = [a.tree.item(i, "values") for i in a.tree.get_children()]
    assert rows[1] == ("売上", "1,263,000", "2026年11月!C9")
    assert rows[0][2] == "（書き込まない）"
    assert "新しいファイルを作成" in a.v_status.get()
    a.on_write()
    assert a.errors == [] and a.target_asks == ["2026年11月"] and a.asked == []
    assert "新しいファイルを作成" in a.infos[-1]
    assert load_workbook(out)["2026年11月"]["B9"].value == 1500000

    # 12月: シートがない → 複製（目標は聞かない）
    a.v_source.set(str(dec)); a.v_date.set("2026/12/7")
    a.on_search()
    a.on_write()
    assert a.errors == [] and a.target_asks == ["2026年11月"] and a.asked == []
    assert "新しい月のシートを作成" in a.infos[-1]

    # 12月をもう一度（週ごとの更新）→ 確認なしで上書き
    a.v_date.set("2026/12/14")
    a.on_search()
    a.on_write()
    assert a.errors == [] and a.asked == [] and "上書き" in a.infos[-1]
    ws = load_workbook(out)["2026年12月"]
    assert ws["B4"].value == datetime(2026, 12, 14) and ws["C9"].value == 1855000 and ws["B9"].value == 1500000


@needs_dummy
def test_app_cancel_targets_and_bad_date(gapp, tmp_path, src):
    a = gapp
    nov, _ = src
    out = tmp_path / "表.xlsx"
    a.ask_targets = lambda sheet: None
    a.v_source.set(str(nov)); a.v_target.set(str(out)); a.v_store.set("101"); a.v_staff.set("1001")
    a.v_date.set("2026/11/30")
    a.on_search()
    a.on_write()
    assert not out.exists() and "中止" in a.v_status.get()
    a.v_date.set("11月30日")
    a.on_search()
    assert "データの日付" in a.errors[-1]


def test_settings_checkbox_disables_cells(gapp):
    import app as app_mod

    a = gapp
    dlg = app_mod.SettingsDialog(a, a.settings, "")
    assert dlg.v_create.get() is True
    assert all(e.instate(["disabled"]) for e in dlg.e_cells)
    assert "disabled" in dlg.b_auto.state()
    dlg.v_create.set(False)
    dlg._update_layout()
    assert not any(e.instate(["disabled"]) for e in dlg.e_cells)
    dlg.v_create.set(True)
    dlg._update_layout()
    dlg._on_ok()
    assert dlg.result["create_table"] is True
    assert core.needs_initial_setup(dlg.result) is False


# ------------------------------------------------------------ 4. チェックがオフなら従来どおり
def test_off_keeps_old_behavior(tmp_path, settings, source_xlsx, target_xlsx):
    from test_app import new_app

    assert core.DEFAULT_SETTINGS["create_table"] is False
    settings["write_mode"] = "openpyxl"
    cfg = tmp_path / "cfg" / "settings.json"
    core.save_settings(settings, cfg)
    a = new_app(settings_file=cfg)
    a.use_thread = False
    a.errors, a.infos = [], []
    a.show_error, a.show_info = a.errors.append, a.infos.append
    a.ask_targets = lambda s: pytest.fail("目標を聞いてはいけない")
    a.withdraw()
    try:
        lab, _e, btn = a.drop_widgets["target"]
        assert lab.cget("text") == "目標達成表" and btn.cget("text") == "参照…"
        assert a.ym_frame.winfo_manager() == "pack" and a.date_frame.winfo_manager() == ""
        a.v_source.set(str(source_xlsx)); a.v_target.set(str(target_xlsx))
        a.v_store.set("101"); a.v_staff.set("0001"); a.v_year.set("2026"); a.v_month.set("12")
        a.on_search()
        assert [a.tree.item(i, "values") for i in a.tree.get_children()][1] == ("売上", "1,200,000", "2026年12月!C5")
        a.on_write()
        assert a.errors == []
        ws = load_workbook(target_xlsx)["2026年12月"]
        assert ws["C5"].value == 1200000 and ws["C9"].value == 12  # 従来の指定セル
    finally:
        a.destroy()


# ------------------------------------------------------------ 5. Excel で再計算して手計算と比べる
def _excel_values(path, sheet, cells):
    import xlwings as xw

    app = xw.App(visible=False, add_book=False)
    try:
        app.display_alerts = False
        wb = app.books.open(str(path))
        try:
            app.calculate()
            sh = wb.sheets[sheet]
            return {c: sh.range(c).value for c in cells}
        finally:
            wb.close()
    finally:
        app.quit()


@needs_excel
@needs_dummy
@pytest.mark.parametrize("mode", ["openpyxl", "excel"])
def test_excel_recalc_matches_hand_calc(tmp_path, src, gsettings, mode):
    nov, dec = src
    gsettings["write_mode"] = mode
    out = tmp_path / "目標の表.xlsx"
    targets = dict(TARGETS, pb=None)  # 目標が空欄の項目
    core.write_goal_table(out, date(2026, 11, 30), rec(nov, gsettings), gsettings, targets=targets)
    v = rec(dec, gsettings)
    core.write_goal_table(out, date(2026, 12, 14), v, gsettings)  # 12月は複製で作る（mode の方式で）

    cells = ["B5", "B6"] + [f"{c}{r}" for c in "DEFGH" for r in range(9, 16)]
    got = _excel_values(out, "2026年12月", cells)
    elapsed, days = 14, 31
    remain = days - elapsed
    assert got["B5"] == elapsed and got["B6"] == remain
    for k in KEYS:
        r = core.goal_row(k)
        t, act = targets[k], v[k]
        if k == "buy_ratio":
            assert got[f"D{r}"] == pytest.approx(act / t)
            assert [got[f"{c}{r}"] for c in "EFGH"] == ["－"] * 4
            continue
        land = act / elapsed * days
        assert got[f"E{r}"] == pytest.approx(land)
        if t is None:
            assert [got[f"{c}{r}"] for c in "DFGH"] == [None] * 4  # 目標が空欄なら空欄
            continue
        need = max(t - act, 0)
        assert got[f"D{r}"] == pytest.approx(act / t)
        assert got[f"F{r}"] == pytest.approx(land / t)
        assert got[f"G{r}"] == pytest.approx(need)
        assert got[f"H{r}"] == pytest.approx(need / remain)


@needs_excel
@needs_dummy
def test_excel_last_day_has_no_per_day(tmp_path, src, gsettings):
    nov, _ = src
    out = tmp_path / "目標の表.xlsx"
    core.write_goal_table(out, date(2026, 11, 30), rec(nov, gsettings), gsettings, targets=TARGETS)
    got = _excel_values(out, "2026年11月", ["B5", "B6", "H9", "E9"])
    assert got["B5"] == 30 and got["B6"] == 0 and got["H9"] is None
    assert got["E9"] == pytest.approx(1263000)
