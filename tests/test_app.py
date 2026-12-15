"""画面の動き（ダイアログは差し替えて自動で答える）。"""
from datetime import date

import pytest
from openpyxl import load_workbook

import core


def new_app(**kw):
    """同じプロセスで Tk を何度も作ると Tcl の初期化がまれに失敗する（Windows の既知の問題）ため、数回やり直す。"""
    import tkinter as tk
    import app as app_mod

    for i in range(5):
        try:
            return app_mod.MainApp(**kw)
        except tk.TclError:
            if i == 4:
                raise


@pytest.fixture
def app(tmp_path, settings):
    import app as app_mod

    cfg = tmp_path / "cfg" / "settings.json"
    settings["write_mode"] = "openpyxl"
    core.save_settings(settings, cfg)
    a = new_app(settings_file=cfg)
    a.use_thread = False
    a.answers = []
    a.errors = []
    a.infos = []
    a.asked = []
    a.ask_yes_no = lambda msg: (a.asked.append(msg), a.answers.pop(0))[1]
    a.show_error = a.errors.append
    a.show_info = a.infos.append
    a.withdraw()
    yield a
    a.destroy()


def fill(a, source, target, store="１０１", staff="0001", year=2026, month=12):
    a.v_source.set(str(source))
    a.v_target.set(str(target))
    a.v_store.set(store)
    a.v_staff.set(staff)
    a.v_year.set(str(year))
    a.v_month.set(str(month))


def test_defaults_are_this_month(app):
    t = date.today()
    assert app.v_year.get() == str(t.year) and app.v_month.get() == str(t.month)
    assert str(app.b_write["state"]) == "disabled"


def test_search_then_write_flow(app, source_xlsx, target_xlsx):
    fill(app, source_xlsx, target_xlsx)
    app.on_search()
    assert app.errors == []
    rows = [app.tree.item(i, "values") for i in app.tree.get_children()]
    assert rows[0] == ("名前", "架空 一郎", "2026年12月!B2")
    assert rows[1] == ("売上", "1,200,000", "2026年12月!C5")
    assert str(app.b_write["state"]) == "normal"

    # 条件を変えると書き込めなくなる
    app.v_staff.set("0002")
    assert str(app.b_write["state"]) == "disabled"
    app.v_staff.set("0001")
    app.on_search()

    app.on_write()
    assert app.errors == [] and app.asked == []
    assert "2026年12月" in app.infos[-1] and "バックアップ" in app.infos[-1]
    assert load_workbook(target_xlsx)["2026年12月"]["C5"].value == 1200000

    # 前回のファイルを覚えている
    saved = core.load_settings(app.settings_file)
    assert saved["last_source_path"] == str(source_xlsx)
    assert saved["last_target_path"] == str(target_xlsx)

    # 2回目: 上書き確認 →「いいえ」で中止
    app.answers = [False]
    app.on_write()
    assert len(app.asked) == 1 and "上書き" in app.asked[0]
    assert "中止" in app.v_status.get()

    # 3回目: 「はい」で上書き
    app.answers = [True]
    app.on_write()
    assert app.errors == []
    assert "上書き" in app.infos[-1]
    assert load_workbook(target_xlsx).sheetnames == ["2026年10月", "2026年11月", "2026年12月"]


def test_search_errors_are_shown(app, source_csv_sjis, target_xlsx):
    fill(app, source_csv_sjis, target_xlsx, store="909", staff="0009")
    app.on_search()
    assert "2件" in app.errors[-1]
    assert str(app.b_write["state"]) == "disabled"
    fill(app, source_csv_sjis, target_xlsx, store="101", staff="9999")
    app.on_search()
    assert "見つかりませんでした" in app.errors[-1]


def test_chart_warning_in_openpyxl_mode(app, source_xlsx, target_with_chart):
    fill(app, source_xlsx, target_with_chart)
    app.on_search()
    app.answers = [False]
    app.on_write()
    assert "グラフ" in app.asked[0]
    assert load_workbook(target_with_chart).sheetnames == ["2026年10月", "2026年11月"]


def test_first_run_guidance(tmp_path, monkeypatch):
    import app as app_mod

    shown = []
    monkeypatch.setattr(app_mod.messagebox, "showinfo", lambda *a, **k: shown.append(a[1]))
    opened = []
    monkeypatch.setattr(app_mod.MainApp, "open_settings", lambda self: opened.append(True))
    a = new_app(settings_file=tmp_path / "none" / "settings.json")
    a.withdraw()
    try:
        a.check_first_run()
    finally:
        a.destroy()
    assert shown and "はじめに設定" in shown[0] and opened == [True]


def test_settings_dialog_saves(app, target_xlsx):
    import app as app_mod

    dlg = app_mod.SettingsDialog(app, app.settings, str(target_xlsx))
    dlg.v_cells["pb"].set("ｃ８")
    dlg.v_cols["pb"].set("f")
    dlg.v_fmt.set("{year}-{month2}")
    dlg.v_mode.set("excel")
    dlg.v_backup.set(False)
    dlg._on_ok()
    assert dlg.result["target_cells"]["pb"] == "C8"
    assert dlg.result["item_columns"]["pb"] == "F"
    assert dlg.result["sheet_name_format"] == "{year}-{month2}"
    assert dlg.result["write_mode"] == "excel" and dlg.result["make_backup"] is False


# ------------------------------------------------------------ ドラッグ＆ドロップ
import dnd_win  # noqa: E402

needs_win = pytest.mark.skipif(not dnd_win.available(), reason="Windows 専用")


def drop(a, widget, paths):
    """エクスプローラーと同じ形式のドロップメッセージを置き、Tk の待ち受け（mainloop）の中で受け取らせる。

    実際のドロップは mainloop の最中に届く。ここで Tk を呼ぶと Python ごと落ちる不具合があったため、
    テストも同じ状況で行う（落ちればテストのプロセスが異常終了する）。
    """
    a.update()
    dnd_win.simulate_drop(widget, [str(p) for p in paths])
    a.after(dnd_win._POLL_MS * 4, a.quit)
    a.mainloop()


@needs_win
def test_drop_sets_source_and_target(app, source_xlsx, source_csv_sjis, target_xlsx):
    assert app.drop_enabled
    app.v_source.set("")
    app.v_target.set("")
    drop(app, app.e_source, [source_csv_sjis])
    assert app.v_source.get() == str(source_csv_sjis)
    assert "元データ" in app.v_status.get()
    # 欄の横のラベルやボタンの上でもよい
    drop(app, app.drop_widgets["target"][0], [target_xlsx])
    assert app.v_target.get() == str(target_xlsx)
    drop(app, app.drop_widgets["source"][2], [source_xlsx])
    assert app.v_source.get() == str(source_xlsx)
    assert app.errors == []
    # ドロップで指定したファイルで、そのまま検索・書き込みできる
    app.v_store.set("101")
    app.v_staff.set("0001")
    app.v_year.set("2026")
    app.v_month.set("12")
    app.on_search()
    assert str(app.b_write["state"]) == "normal"
    # 検索のあとにファイルを替えると、書き込めなくなる
    drop(app, app.e_source, [source_csv_sjis])
    assert str(app.b_write["state"]) == "disabled"
    assert "もう一度「検索」" in app.v_status.get()


@needs_win
def test_drop_japanese_and_space_path(app, tmp_path, source_xlsx):
    p = tmp_path / "フォルダ 名前" / "売上 データ（11月）.xlsx"
    p.parent.mkdir()
    p.write_bytes(source_xlsx.read_bytes())
    drop(app, app.e_source, [p])
    assert app.v_source.get() == str(p) and app.errors == []


@needs_win
def test_drop_rejects_wrong_files(app, tmp_path, source_xlsx, source_csv_utf8, target_xlsx):
    app.v_source.set("")
    app.v_target.set("")
    drop(app, app.e_target, [source_csv_utf8])          # 目標達成表に CSV
    assert ".xlsm / .xlsx" in app.errors[-1] and app.v_target.get() == ""
    txt = tmp_path / "メモ.txt"
    txt.write_text("x", encoding="utf-8")
    drop(app, app.e_source, [txt])                       # 対応していない形式
    assert "ファイルを指定してください" in app.errors[-1] and app.v_source.get() == ""
    drop(app, app.e_source, [source_xlsx, source_csv_utf8])  # 2つ同時
    assert "1つだけ" in app.errors[-1]
    drop(app, app.e_source, [tmp_path])                  # フォルダー
    assert "フォルダー" in app.errors[-1]
    # 欄の外（一覧の上など）に落とすと、Windows は受け付けている外側の枠へ届ける
    drop(app, app.frm, [target_xlsx])
    assert "欄の上にドロップ" in app.errors[-1]
    assert app.v_source.get() == "" and app.v_target.get() == ""


# ------------------------------------------------------------ 次の空いている欄に書く形（年月なし）
def test_slot_layout_hides_year_month_and_writes(app, source_xlsx, target_xlsx):
    assert app.ym_frame.winfo_manager() == "pack"          # 月ごとにシートの形では年月欄がある
    app.settings["layout"] = "rows"
    app._apply_layout()
    assert app.ym_frame.winfo_manager() == ""              # 年月欄は出さない
    fill(app, source_xlsx, target_xlsx)
    app.v_month.set("3")                                   # 隠れた年月は検索結果に影響しない
    app.on_search()
    rows = [app.tree.item(i, "values") for i in app.tree.get_children()]
    assert rows[1] == ("売上", "1,200,000", "架空 一郎!B2")
    assert "シート「架空 一郎」の2行目（新しいシート）" in app.v_status.get()
    app.on_write()
    assert app.errors == [] and app.asked == []
    assert "シート「架空 一郎」の2行目に書き込みました（末尾に追加" in app.infos[-1]

    # 同じ人をもう一度 → 同じ内容なので確認。「いいえ」で中止
    app.on_search()
    assert "3行目（末尾に追加）" in app.v_status.get()
    app.answers = [False]
    app.on_write()
    assert "2行目に、同じ内容がすでに書かれています" in app.asked[-1]
    assert load_workbook(target_xlsx)["架空 一郎"].max_row == 2
    app.answers = [True]
    app.on_write()
    assert "3行目に書き込みました" in app.infos[-1]


def test_settings_dialog_layouts(app, target_xlsx):
    import app as app_mod

    dlg = app_mod.SettingsDialog(app, app.settings, str(target_xlsx))
    # 最初は「月ごとにシート」: その欄だけ入力できる
    assert not dlg.e_cells[0].instate(["disabled"])
    assert dlg.e_rowcols[0].instate(["disabled"]) and dlg.e_colrows[0].instate(["disabled"])
    dlg.v_layout.set("cols")
    dlg._update_layout()
    assert dlg.e_cells[0].instate(["disabled"]) and dlg.e_rowcols[0].instate(["disabled"])
    assert not dlg.e_colrows[0].instate(["disabled"]) and not dlg.e_start_col.instate(["disabled"])
    assert dlg.e_header_row.instate(["disabled"])
    dlg.v_row_sheet.set("実績表")
    dlg.v_start_col.set("ｃ")
    dlg.v_colrows["name"].set("")
    dlg.v_colrows["sales"].set("１０")
    dlg._on_ok()
    r = dlg.result
    assert (r["layout"], r["row_sheet_name"], r["col_start_column"]) == ("cols", "実績表", "C")
    assert r["col_rows"]["sales"] == "10" and r["col_rows"]["name"] == ""


def test_settings_dialog_rejects_duplicate_targets(app, target_xlsx, monkeypatch):
    import app as app_mod

    shown = []
    monkeypatch.setattr(app_mod.messagebox, "showerror", lambda *a, **k: shown.append(a[1]))
    dlg = app_mod.SettingsDialog(app, app.settings, str(target_xlsx))
    dlg.v_layout.set("rows")
    dlg.v_rowcols["sales"].set("A")  # 名前と同じ列
    dlg._on_ok()
    assert dlg.result is None and "2つ以上" in shown[-1]
    dlg.v_layout.set("cols")
    dlg.v_start_col.set("A")
    dlg._on_ok()
    assert dlg.result is None and "B 列より右" in shown[-1]
    dlg.destroy()


def test_settings_dialog_auto_fill(app, tmp_path, source_xlsx):
    import app as app_mod
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "実績表"
    ws["A1"], ws["B1"] = "項目", "目標"
    for r, h in enumerate(["売上", "販売件数", "粗利", "PB販売", "買取件数", "買取金額", "買取比率"], start=2):
        ws.cell(r, 1, h)
    for c, m in enumerate(["4月", "5月", "6月"], start=3):
        ws.cell(1, c, m)
    target = tmp_path / "横.xlsx"
    wb.save(target)
    dlg = app_mod.SettingsDialog(app, app.settings, str(target), str(source_xlsx))
    infos = []
    dlg._show_info = infos.append
    dlg._show_error = lambda m: infos.append("ERR " + m)
    dlg.v_layout.set("rows")      # 縦を選んでいても、表の形を見て横に切り替える
    dlg.auto_fill()
    assert not infos[0].startswith("ERR")
    assert dlg.v_layout.get() == "cols"
    assert dlg.v_start_col.get() == "C"
    assert dlg.v_colrows["sales"].get() == "2" and dlg.v_colrows["name"].get() == ""
    assert dlg.v_cols["sales"].get() == "C" and dlg.v_code_col.get() == "A" and dlg.v_start_row.get() == "2"
    assert not dlg.e_colrows[0].instate(["disabled"])
    assert "横に並べる表" in infos[0] and "保存" in infos[0]
    dlg._on_ok()
    assert dlg.result["layout"] == "cols" and dlg.result["col_rows"]["buy_ratio"] == "8"


def test_settings_dialog_auto_fill_needs_target(app):
    import app as app_mod

    dlg = app_mod.SettingsDialog(app, app.settings, "", "")
    msgs = []
    dlg._show_error = msgs.append
    dlg.auto_fill()
    assert "目標達成表のファイルを選んで" in msgs[0]
    dlg.destroy()
