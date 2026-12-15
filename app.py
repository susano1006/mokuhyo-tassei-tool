"""目標達成表 転記ツール（画面）。"""
from __future__ import annotations

import copy
import os
import threading
import unicodedata
import traceback
from datetime import date
from pathlib import Path
from tkinter import filedialog, messagebox
import tkinter as tk
from tkinter import ttk

import core

APP_TITLE = "目標達成表 転記ツール"


def _fmt(value) -> str:
    if value is None:
        return "（空欄）"
    if isinstance(value, float):
        if value.is_integer():
            return f"{int(value):,}"
        return f"{value:,.4g}" if abs(value) < 1 else f"{value:,.2f}"
    if isinstance(value, int):
        return f"{value:,}"
    return str(value)


class SettingsDialog(tk.Toplevel):
    def __init__(self, master: "MainApp", settings: dict, target_path: str, source_path: str = ""):
        super().__init__(master)
        self.title("設定")
        self.target_path = target_path
        self.source_path = source_path
        self.transient(master)
        self.resizable(False, False)
        self.result: dict | None = None
        self.settings = copy.deepcopy(settings)
        s = self.settings

        body = ttk.Frame(self, padding=12)
        body.pack(fill="both", expand=True)

        # 元データ
        src = ttk.LabelFrame(body, text="元データ", padding=8)
        src.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        self.v_source_sheet = tk.StringVar(value=s["source_sheet"])
        self.v_start_row = tk.StringVar(value=str(s["data_start_row"]))
        self.v_code_col = tk.StringVar(value=s["code_column"])
        ttk.Label(src, text="読み取るシート名（空欄なら最初のシート）").grid(row=0, column=0, sticky="w")
        ttk.Entry(src, textvariable=self.v_source_sheet, width=18).grid(row=0, column=1, sticky="w", pady=2)
        ttk.Label(src, text="データが始まる行").grid(row=1, column=0, sticky="w")
        ttk.Entry(src, textvariable=self.v_start_row, width=6).grid(row=1, column=1, sticky="w", pady=2)
        ttk.Label(src, text="店番-担当者コードの列").grid(row=2, column=0, sticky="w")
        ttk.Entry(src, textvariable=self.v_code_col, width=6).grid(row=2, column=1, sticky="w", pady=2)
        self.v_by_header = tk.BooleanVar(value=bool(s.get("source_by_header", True)))
        ttk.Checkbutton(src, text="列は元データの見出しから毎回判断する（列の順番が違っても大丈夫）",
                        variable=self.v_by_header).grid(row=3, column=0, columnspan=2, sticky="w", pady=(4, 0))
        ttk.Label(src, text="見出しで見つからないときは、上の行・列と下の「元データの列」を使います。",
                  foreground="#555").grid(row=4, column=0, columnspan=2, sticky="w")

        # 項目
        items = ttk.LabelFrame(body, text="項目ごとの設定（空欄の項目は書きません）", padding=8)
        items.grid(row=1, column=0, sticky="nsew", padx=(0, 6), pady=(8, 0))
        heads = ["項目", "元データ\nの列", "月ごとにシート\nの書き込みセル", "縦に並べる\nの書き込み列", "横に並べる\nの書き込み行"]
        for c, h in enumerate(heads):
            ttk.Label(items, text=h, justify="center").grid(row=0, column=c, padx=4, sticky="w" if c == 0 else "")
        self.v_cols: dict[str, tk.StringVar] = {}
        self.v_cells: dict[str, tk.StringVar] = {}
        self.v_rowcols: dict[str, tk.StringVar] = {}
        self.v_colrows: dict[str, tk.StringVar] = {}
        self.e_cells: list = []
        self.e_rowcols: list = []
        self.e_colrows: list = []
        for i, (key, label, _) in enumerate(core.ITEMS, start=1):
            ttk.Label(items, text=label).grid(row=i, column=0, sticky="w", pady=1)
            self.v_cols[key] = tk.StringVar(value=s["item_columns"].get(key, ""))
            self.v_cells[key] = tk.StringVar(value=s["target_cells"].get(key, ""))
            self.v_rowcols[key] = tk.StringVar(value=s["row_columns"].get(key, ""))
            self.v_colrows[key] = tk.StringVar(value=s["col_rows"].get(key, ""))
            ttk.Entry(items, textvariable=self.v_cols[key], width=6, justify="center").grid(row=i, column=1)
            for var, lst, col, w in ((self.v_cells, self.e_cells, 2, 9), (self.v_rowcols, self.e_rowcols, 3, 7),
                                     (self.v_colrows, self.e_colrows, 4, 7)):
                e = ttk.Entry(items, textvariable=var[key], width=w, justify="center")
                e.grid(row=i, column=col)
                lst.append(e)

        # 書き込み先
        dst = ttk.LabelFrame(body, text="目標達成表", padding=8)
        dst.grid(row=0, column=1, rowspan=2, sticky="nsew")
        sheets: list[str] = [""]
        if target_path:
            try:
                sheets += core.list_sheets(target_path)
            except core.AppError:
                pass
        self.v_layout = tk.StringVar(value=s.get("layout", "sheet"))
        self.v_copy_src = tk.StringVar(value=s["copy_source_sheet"])
        self.v_fmt = tk.StringVar(value=s["sheet_name_format"])
        self.v_row_sheet = tk.StringVar(value=s["row_sheet_name"])
        self.v_header_row = tk.StringVar(value=str(s["row_header_row"]))
        self.v_start_col = tk.StringVar(value=s["col_start_column"])
        self.v_mode = tk.StringVar(value=s["write_mode"])
        self.v_backup = tk.BooleanVar(value=bool(s["make_backup"]))

        r = 0
        self.v_create = tk.BooleanVar(value=bool(s.get("create_table", False)))
        ttk.Checkbutton(dst, text="目標の表をアプリで作成する", variable=self.v_create,
                        command=self._update_layout).grid(row=r, column=0, sticky="w"); r += 1
        ttk.Label(dst, text="（オンのとき、書き込み先はアプリが作る表の配置で決まります）",
                  foreground="#555").grid(row=r, column=0, sticky="w", pady=(0, 6)); r += 1
        ttk.Label(dst, text="書き込みの形").grid(row=r, column=0, sticky="w"); r += 1
        self.r_layouts = []
        for val, label in core.LAYOUTS.items():
            rb = ttk.Radiobutton(dst, text=label, value=val, variable=self.v_layout, command=self._update_layout)
            rb.grid(row=r, column=0, sticky="w"); r += 1
            self.r_layouts.append(rb)
        self.b_auto = ttk.Button(dst, text="表の見出しから自動で設定", command=self.auto_fill)
        self.b_auto.grid(row=r, column=0, sticky="w", pady=(6, 0)); r += 1
        ttk.Label(dst, text="（選んでいる目標達成表と元データを読んで、列・行・セルを入れます）",
                  foreground="#555").grid(row=r, column=0, sticky="w"); r += 1

        self.f_sheet = ttk.LabelFrame(dst, text="月ごとにシートを作るとき", padding=6)
        self.f_sheet.grid(row=r, column=0, sticky="ew", pady=(6, 0)); r += 1
        ttk.Label(self.f_sheet, text="シート名（{year}=年 {month}=月 {month2}=2桁の月）").grid(row=0, column=0, sticky="w")
        self.e_fmt = ttk.Entry(self.f_sheet, textvariable=self.v_fmt, width=22)
        self.e_fmt.grid(row=1, column=0, sticky="w")
        self.l_preview = ttk.Label(self.f_sheet, foreground="#555")
        self.l_preview.grid(row=2, column=0, sticky="w")
        self.v_fmt.trace_add("write", lambda *_: self._update_preview())
        self._update_preview()
        ttk.Label(self.f_sheet, text="複製元のシート（空欄なら一番右）").grid(row=3, column=0, sticky="w", pady=(4, 0))
        self.c_copy = ttk.Combobox(self.f_sheet, textvariable=self.v_copy_src, values=sheets, width=20)
        self.c_copy.grid(row=4, column=0, sticky="w")

        self.f_slot = ttk.LabelFrame(dst, text="1つのシートに並べるとき（縦・横）", padding=6)
        self.f_slot.grid(row=r, column=0, sticky="ew", pady=(6, 0)); r += 1
        ttk.Label(self.f_slot, text="書き込むシート名（{name}=担当者の名前）").grid(row=0, column=0, columnspan=2, sticky="w")
        self.e_row_sheet = ttk.Combobox(self.f_slot, textvariable=self.v_row_sheet, values=["{name}"] + sheets[1:], width=20)
        self.e_row_sheet.grid(row=1, column=0, columnspan=2, sticky="w", pady=(0, 4))
        ttk.Label(self.f_slot, text="縦: 見出しの行（その下から書く）").grid(row=2, column=0, sticky="w")
        self.e_header_row = ttk.Entry(self.f_slot, textvariable=self.v_header_row, width=6)
        self.e_header_row.grid(row=2, column=1, sticky="w")
        ttk.Label(self.f_slot, text="横: 最初の列（A列は項目名）").grid(row=3, column=0, sticky="w")
        self.e_start_col = ttk.Entry(self.f_slot, textvariable=self.v_start_col, width=6)
        self.e_start_col.grid(row=3, column=1, sticky="w")
        ttk.Label(self.f_slot, text="空いている欄に上（左）から順に書きます。\n月の順番どおりに書き込んでください。",
                  foreground="#555").grid(row=4, column=0, columnspan=2, sticky="w", pady=(4, 0))

        ttk.Label(dst, text="書き込み方式").grid(row=r, column=0, sticky="w", pady=(8, 0)); r += 1
        for val, label in core.WRITE_MODES.items():
            ttk.Radiobutton(dst, text=label, value=val, variable=self.v_mode).grid(row=r, column=0, sticky="w"); r += 1
        avail = "この PC では Excel を使えます" if core.excel_available() else "この PC では Excel が見つかりません"
        ttk.Label(dst, text=avail, foreground="#555").grid(row=r, column=0, sticky="w", pady=(0, 6)); r += 1
        ttk.Checkbutton(dst, text="書き込む前にバックアップを作る", variable=self.v_backup).grid(row=r, column=0, sticky="w")

        btns = ttk.Frame(body)
        btns.grid(row=2, column=0, columnspan=2, sticky="e", pady=(12, 0))
        ttk.Button(btns, text="保存", command=self._on_ok).pack(side="right")
        ttk.Button(btns, text="キャンセル", command=self.destroy).pack(side="right", padx=6)

        self._update_layout()
        self.bind("<Escape>", lambda e: self.destroy())
        self.grab_set()

    def auto_fill(self):
        """目標達成表と元データの見出しを読み、書き込み先と元データの列を欄に入れる（保存はしない）。"""
        notes = []
        if not self.target_path:
            self._show_error("先にメイン画面で目標達成表のファイルを選んでください。")
            return
        try:
            res = core.auto_detect_target(self.target_path, self.v_layout.get(), self.v_row_sheet.get())
        except core.AppError as e:
            self._show_error(str(e))
            return
        if res.layout == "sheet":
            for k in self.v_cells:
                self.v_cells[k].set(res.positions.get(k, ""))
        else:
            self.v_layout.set(res.layout)
            target = self.v_rowcols if res.layout == "rows" else self.v_colrows
            for k in target:
                target[k].set(res.positions.get(k, ""))
            if res.layout == "rows":
                self.v_header_row.set(str(res.header_row))
            else:
                self.v_start_col.set(res.start_column)
            cur = self.v_row_sheet.get().strip()
            if cur and "{" not in cur and core.find_sheet([res.sheet], cur) is None:
                self.v_row_sheet.set(res.sheet)  # 指定のシートが表になければ、読み取ったシートにする
        self._update_layout()
        notes.append(res.summary())

        if self.source_path and os.path.exists(self.source_path):
            try:
                src = core.auto_detect_source(self.source_path, {**self.settings, "source_sheet": self.v_source_sheet.get().strip()})
                self.v_start_row.set(str(src.header_row + 1))
                self.v_code_col.set(src.code_column)
                for k in self.v_cols:
                    self.v_cols[k].set(src.columns.get(k, ""))
                notes.append(src.summary())
            except core.AppError as e:
                notes.append(f"元データ: {e}")
        else:
            notes.append("元データは選ばれていないため、元データの列は変えていません。")
        notes.append("内容を確かめて、よければ「保存」を押してください。")
        self.last_auto_message = "\n\n".join(notes)
        self._show_info(self.last_auto_message)

    def _show_error(self, msg):
        messagebox.showerror("設定", msg, parent=self)

    def _show_info(self, msg):
        messagebox.showinfo("自動で設定", msg, parent=self)

    def _update_layout(self):
        layout = self.v_layout.get()
        on, off = ("!disabled",), ("disabled",)
        groups = {
            "sheet": self.e_cells + [self.e_fmt, self.c_copy],
            "rows": self.e_rowcols + [self.e_row_sheet, self.e_header_row],
            "cols": self.e_colrows + [self.e_row_sheet, self.e_start_col],
        }
        create = bool(self.v_create.get())
        # 「目標の表をアプリで作成する」がオンなら、書き込み先の指定欄はすべて使わない（グレー表示）
        active = set() if create else set(map(id, groups[layout]))
        for ws in groups.values():
            for w in ws:
                w.state(on if id(w) in active else off)
        for w in self.r_layouts + [self.b_auto]:
            w.state(off if create else on)

    def _update_preview(self):
        today = date.today()
        try:
            name = core.build_sheet_name(self.v_fmt.get(), today.year, today.month)
            self.l_preview.config(text=f"例: {name}")
        except core.AppError:
            self.l_preview.config(text="例: （形式が正しくありません）")

    def _on_ok(self):
        s = self.settings
        layout = self.v_layout.get()
        try:
            try:
                start = int(self.v_start_row.get().strip())
                if start < 1:
                    raise ValueError
            except ValueError:
                raise core.SettingsError("「データが始まる行」は1以上の数字で入力してください。")
            s["source_sheet"] = self.v_source_sheet.get().strip()
            s["source_by_header"] = bool(self.v_by_header.get())
            s["data_start_row"] = start
            s["code_column"] = core.normalize_column(self.v_code_col.get())
            for key, label, _ in core.ITEMS:
                col = self.v_cols[key].get().strip()
                cell = self.v_cells[key].get().strip()
                rcol = self.v_rowcols[key].get().strip()
                crow = unicodedata.normalize("NFKC", self.v_colrows[key].get()).strip()
                try:
                    s["item_columns"][key] = core.normalize_column(col) if col else ""
                    s["target_cells"][key] = core.normalize_cell(cell) if cell else ""
                    s["row_columns"][key] = core.normalize_column(rcol) if rcol else ""
                    if crow and (not crow.isdigit() or int(crow) < 1):
                        raise core.SettingsError(f"書き込み行「{crow}」は1以上の数字で入力してください。")
                    s["col_rows"][key] = str(int(crow)) if crow else ""
                except core.SettingsError as e:
                    raise core.SettingsError(f"「{label}」: {e}")
                used = {"sheet": cell, "rows": rcol, "cols": crow}[layout]
                if used and not col and not self.v_create.get():
                    raise core.SettingsError(f"「{label}」は書き込み先があるので、元データの列も入力してください。")
            core.build_sheet_name(self.v_fmt.get(), 2026, 12)
            s["sheet_name_format"] = self.v_fmt.get().strip()
            s["layout"] = layout
            s["copy_source_sheet"] = self.v_copy_src.get().strip()
            try:
                header = int(self.v_header_row.get().strip())
                if header < 1:
                    raise ValueError
            except ValueError:
                raise core.SettingsError("「見出しの行」は1以上の数字で入力してください。")
            s["row_header_row"] = header
            s["col_start_column"] = core.normalize_column(self.v_start_col.get())
            s["row_sheet_name"] = self.v_row_sheet.get().strip() or "{name}"
            s["create_table"] = bool(self.v_create.get())
            if layout in core.SLOT_LAYOUTS and not s["create_table"]:
                core.row_sheet_name(s, {"name": "山田 太郎"})
                core.slot_items({}, s)  # 書き込み先が空・重複していないか
                if layout == "cols" and core.column_index(s["col_start_column"]) < 2:
                    raise core.SettingsError("「最初の列」は B 列より右にしてください（A 列には項目名を書きます）。")
            s["write_mode"] = self.v_mode.get()
            s["make_backup"] = bool(self.v_backup.get())
        except core.AppError as e:
            messagebox.showerror("設定", str(e), parent=self)
            return
        self.result = s
        self.destroy()


class TargetsDialog(tk.Toplevel):
    """新しい目標の表を作るときに、7項目の目標を入れてもらう（空欄も可）。"""

    def __init__(self, master, sheet_name: str):
        super().__init__(master)
        self.title("目標の入力")
        self.transient(master)
        self.resizable(False, False)
        self.result: dict | None = None
        body = ttk.Frame(self, padding=12)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text=f"「{sheet_name}」の目標を入力してください。\n空欄のままでもかまいません（あとで Excel で入力できます）。",
                  justify="left").grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 8))
        self.vars: dict[str, tk.StringVar] = {}
        first = None
        for i, (key, label) in enumerate(core.GOAL_ITEMS, start=1):
            ttk.Label(body, text=label).grid(row=i, column=0, sticky="w", pady=2)
            self.vars[key] = tk.StringVar()
            e = ttk.Entry(body, textvariable=self.vars[key], width=14, justify="right")
            e.grid(row=i, column=1, sticky="w", padx=(8, 0))
            first = first or e
        ttk.Label(body, text="買取比率は 25% または 25 と入力（どちらも 25%）", foreground="#555").grid(
            row=len(core.GOAL_ITEMS) + 1, column=0, columnspan=2, sticky="w", pady=(4, 0))
        btns = ttk.Frame(body)
        btns.grid(row=len(core.GOAL_ITEMS) + 2, column=0, columnspan=2, sticky="e", pady=(10, 0))
        ttk.Button(btns, text="作成する", command=self._on_ok).pack(side="right")
        ttk.Button(btns, text="キャンセル", command=self.destroy).pack(side="right", padx=6)
        self.bind("<Escape>", lambda e: self.destroy())
        if first:
            first.focus_set()
        self.grab_set()

    def _on_ok(self):
        try:
            self.result = core.parse_targets({k: v.get() for k, v in self.vars.items()})
        except core.AppError as e:
            messagebox.showerror("目標の入力", str(e), parent=self)
            return
        self.destroy()


class MainApp(tk.Tk):
    def __init__(self, settings_file: Path | None = None):
        super().__init__()
        self.title(APP_TITLE)
        self.resizable(True, False)
        self.settings_file = settings_file
        self.settings = core.load_settings(settings_file)
        self.use_thread = True  # テストでは False にして同期実行する
        self.record: core.Record | None = None
        self.search_key: tuple | None = None
        self.busy = False
        self._setup_style()
        self._build()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # -------------------------------------------------- 画面
    def _setup_style(self):
        style = ttk.Style(self)
        try:
            style.theme_use("vista")
        except tk.TclError:
            pass
        import tkinter.font as tkfont

        for name in ("TkDefaultFont", "TkTextFont", "TkHeadingFont", "TkMenuFont"):
            try:
                tkfont.nametofont(name).configure(family="Yu Gothic UI", size=10)
            except tk.TclError:
                pass
        # 画面の拡大率（DPI）に合わせて行の高さを決める（固定値だと文字が上下で切れる）
        try:
            line = tkfont.nametofont("TkDefaultFont").metrics("linespace")
        except tk.TclError:
            line = 18
        style.configure("Treeview", rowheight=line + max(6, line // 3))

    def _build(self):
        s = self.settings
        today = date.today()
        frm = ttk.Frame(self, padding=12)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(1, weight=1)

        self.v_source = tk.StringVar(value=s.get("last_source_path", ""))
        self.v_target = tk.StringVar(value=s.get("last_target_path", ""))
        self.v_store = tk.StringVar()
        self.v_staff = tk.StringVar()
        self.v_year = tk.StringVar(value=str(today.year))
        self.v_month = tk.StringVar(value=str(today.month))
        self.v_date = tk.StringVar(value=f"{today.year}/{today.month}/{today.day}")

        self.frm = frm
        self.drop_widgets: dict[str, list] = {"source": [], "target": []}
        for row, (kind, label, var, pick) in enumerate([
            ("source", "元データ", self.v_source, self._pick_source),
            ("target", "目標達成表", self.v_target, self._pick_target),
        ]):
            lab = ttk.Label(frm, text=label)
            lab.grid(row=row, column=0, sticky="w")
            ent = ttk.Entry(frm, textvariable=var)
            ent.grid(row=row, column=1, sticky="ew", padx=6, pady=3)
            btn = ttk.Button(frm, text="参照…", command=pick)
            btn.grid(row=row, column=2)
            self.drop_widgets[kind] = [lab, ent, btn]
        self.e_source, self.e_target = self.drop_widgets["source"][1], self.drop_widgets["target"][1]

        cond = ttk.Frame(frm)
        cond.grid(row=2, column=0, columnspan=3, sticky="w", pady=(8, 4))
        ttk.Label(cond, text="店番").pack(side="left")
        self.e_store = ttk.Entry(cond, textvariable=self.v_store, width=8)
        self.e_store.pack(side="left", padx=(4, 12))
        ttk.Label(cond, text="担当者コード").pack(side="left")
        self.e_staff = ttk.Entry(cond, textvariable=self.v_staff, width=10)
        self.e_staff.pack(side="left", padx=(4, 12))
        self.ym_frame = ttk.Frame(cond)  # 「月ごとにシートを作る」ときだけ出す
        ttk.Label(self.ym_frame, text="対象").pack(side="left")
        ttk.Spinbox(self.ym_frame, textvariable=self.v_year, from_=2000, to=2100, width=6).pack(side="left", padx=(4, 2))
        ttk.Label(self.ym_frame, text="年").pack(side="left")
        ttk.Combobox(self.ym_frame, textvariable=self.v_month, values=[str(m) for m in range(1, 13)], width=3).pack(side="left", padx=(6, 2))
        ttk.Label(self.ym_frame, text="月").pack(side="left")
        self.date_frame = ttk.Frame(cond)  # 「目標の表をアプリで作成する」ときだけ出す
        ttk.Label(self.date_frame, text="データの日付").pack(side="left")
        self.e_date = ttk.Entry(self.date_frame, textvariable=self.v_date, width=11)
        self.e_date.pack(side="left", padx=(4, 0))

        btns = ttk.Frame(frm)
        btns.grid(row=3, column=0, columnspan=3, sticky="ew", pady=(4, 8))
        self.b_search = ttk.Button(btns, text="検索", command=self.on_search)
        self.b_search.pack(side="left")
        self.b_write = ttk.Button(btns, text="表に書き込む", command=self.on_write, state="disabled")
        self.b_write.pack(side="left", padx=6)
        ttk.Button(btns, text="設定…", command=self.open_settings).pack(side="right")

        cols = ("item", "value", "cell")
        self.tree = ttk.Treeview(frm, columns=cols, show="headings", height=len(core.ITEMS))
        self.tree.heading("item", text="項目")
        self.tree.heading("value", text="見つかった値")
        self.tree.heading("cell", text="書き込み先")
        self.tree.column("item", width=self._px(170))
        self.tree.column("value", width=self._px(150), anchor="e")
        self.tree.column("cell", width=self._px(190))
        self.tree.grid(row=4, column=0, columnspan=3, sticky="ew")

        self.v_status = tk.StringVar(
            value="元データと目標達成表を選び（エクスプローラーから欄へドラッグ＆ドロップもできます）、"
            "店番・担当者コードを入れて「検索」を押してください。"
        )
        ttk.Label(frm, textvariable=self.v_status, wraplength=self._px(520), justify="left").grid(
            row=5, column=0, columnspan=3, sticky="w", pady=(8, 0)
        )

        for v in (self.v_source, self.v_target, self.v_store, self.v_staff, self.v_year, self.v_month, self.v_date):
            v.trace_add("write", lambda *_: self._invalidate())
        self.bind("<Return>", lambda e: self.on_search())
        self.e_store.focus_set()
        self._apply_layout()
        self._enable_drop()

    def _creates_table(self) -> bool:
        return bool(self.settings.get("create_table"))

    def _uses_month(self) -> bool:
        return not self._creates_table() and self.settings.get("layout") not in core.SLOT_LAYOUTS

    def _apply_layout(self):
        """年月の入力欄は「月ごとにシートを作る」とき、データの日付は「表をアプリで作成」のときだけ表示する。"""
        lab, _ent, btn = self.drop_widgets["target"]
        if self._creates_table():
            lab.config(text="目標の表")
            btn.config(text="保存先を選ぶ…")
            self.ym_frame.pack_forget()
            self.date_frame.pack(side="left")
        else:
            lab.config(text="目標達成表")
            btn.config(text="参照…")
            self.date_frame.pack_forget()
            if self._uses_month():
                self.ym_frame.pack(side="left")
            else:
                self.ym_frame.pack_forget()

    # -------------------------------------------------- ドラッグ＆ドロップ
    def _enable_drop(self):
        import dnd_win

        self.drop_enabled = False
        if not dnd_win.available():
            return
        ok = True
        for kind, widgets in self.drop_widgets.items():
            for w in widgets:
                ok &= dnd_win.enable_drop(w, lambda files, k=kind: self.on_drop(k, files))
        # 欄の外に落としたときは案内を出す
        ok &= dnd_win.enable_drop(self.frm, lambda files: self.on_drop(None, files))
        self.drop_enabled = ok

    def on_drop(self, kind: str | None, files: list[str]):
        if self.busy:
            return
        if kind is None:
            self.show_error("ファイルは「元データ」か「目標達成表」の欄の上にドロップしてください。")
            return
        name = "元データ" if kind == "source" else "目標達成表"
        exts = core.SOURCE_EXTS if kind == "source" else core.TARGET_EXTS
        if len(files) != 1:
            self.show_error(f"{name}には、ファイルを1つだけドロップしてください。")
            return
        path = files[0]
        if os.path.isdir(path):
            self.show_error(f"フォルダーは指定できません。{name}のファイルをドロップしてください。")
            return
        if Path(path).suffix.lower() not in exts:
            self.show_error(f"{name}には {' / '.join(sorted(exts))} のファイルを指定してください。\n{Path(path).name}")
            return
        var, ent = (self.v_source, self.e_source) if kind == "source" else (self.v_target, self.e_target)
        had_result = self.record is not None
        var.set(os.path.normpath(path))
        ent.xview_moveto(1)  # 長いパスでもファイル名が見えるように
        msg = f"{name}に「{Path(path).name}」を指定しました。"
        if had_result and self.record is None:
            msg += "もう一度「検索」を押してください。"
        self.v_status.set(msg)

    def _px(self, n: int) -> int:
        """96dpi 基準のピクセル数を、いまの画面の拡大率に合わせる。"""
        try:
            return int(n * max(1.0, self.winfo_fpixels("1i") / 96))
        except tk.TclError:
            return n

    def check_first_run(self):
        if core.needs_initial_setup(self.settings):
            messagebox.showinfo(
                APP_TITLE,
                "はじめに設定をしてください。\n\n"
                "目標達成表のどのセルに各項目を書き込むか（書き込み先セル）がまだ決まっていません。\n"
                "このあと開く設定画面で入力してください。",
                parent=self,
            )
            self.open_settings()

    # -------------------------------------------------- 操作
    def _pick_source(self):
        p = filedialog.askopenfilename(
            parent=self, title="元データを選ぶ",
            initialdir=self._initial_dir(self.v_source.get()),
            filetypes=[("Excel / CSV", "*.xlsx *.xlsm *.csv"), ("すべてのファイル", "*.*")],
        )
        if p:
            self.v_source.set(os.path.normpath(p))

    def _pick_target(self):
        if self._creates_table():
            cur = self.v_target.get().strip()
            p = filedialog.asksaveasfilename(
                parent=self, title="目標の表の保存先を選ぶ（新しいファイル名も入力できます）",
                initialdir=self._initial_dir(cur),
                initialfile=os.path.basename(cur) if cur else "目標達成表.xlsx",
                defaultextension=".xlsx", confirmoverwrite=False,
                filetypes=[("Excel", "*.xlsx"), ("すべてのファイル", "*.*")],
            )
            if p:
                self.v_target.set(os.path.normpath(p))
            return
        p = filedialog.askopenfilename(
            parent=self, title="目標達成表を選ぶ",
            initialdir=self._initial_dir(self.v_target.get()),
            filetypes=[("Excel", "*.xlsx *.xlsm"), ("すべてのファイル", "*.*")],
        )
        if p:
            self.v_target.set(os.path.normpath(p))

    @staticmethod
    def _initial_dir(path: str) -> str:
        d = os.path.dirname(path) if path else ""
        return d if d and os.path.isdir(d) else os.path.expanduser("~")

    def _current_key(self) -> tuple:
        key = (self.v_source.get().strip(), self.v_target.get().strip(), self.v_store.get().strip(),
               self.v_staff.get().strip())
        if self._uses_month():
            key += (self.v_year.get().strip(), self.v_month.get().strip())
        if self._creates_table():
            key += (self.v_date.get().strip(),)
        return key

    def _invalidate(self):
        if self.record is not None and self._current_key() != self.search_key:
            self.record = None
            self.search_key = None
            self.tree.delete(*self.tree.get_children())
            self.v_status.set("条件が変わったので、もう一度「検索」を押してください。")
        self._update_buttons()

    def _update_buttons(self):
        ok = self.record is not None and not self.busy
        self.b_write.config(state="normal" if ok else "disabled")
        self.b_search.config(state="disabled" if self.busy else "normal")

    def _remember_paths(self):
        self.settings["last_source_path"] = self.v_source.get().strip()
        self.settings["last_target_path"] = self.v_target.get().strip()
        try:
            core.save_settings(self.settings, self.settings_file)
        except OSError:
            pass

    def _year_month(self) -> tuple[int, int]:
        try:
            y = int(self.v_year.get().strip())
            m = int(self.v_month.get().strip())
        except ValueError:
            raise core.AppError("対象の年・月は数字で入力してください。")
        return y, m

    def on_search(self):
        if self.busy:
            return
        self.record = None
        self.search_key = None
        self.tree.delete(*self.tree.get_children())
        try:
            src = self.v_source.get().strip()
            if not src:
                raise core.AppError("元データのファイルを選んでください。")
            sheet = None
            if self._creates_table():
                sheet = core.goal_sheet_name(core.parse_date(self.v_date.get()))
            elif self._uses_month():
                y, m = self._year_month()
                sheet = core.build_sheet_name(self.settings["sheet_name_format"], y, m)
            rec = core.find_record(src, self.v_store.get(), self.v_staff.get(), self.settings)
        except core.AppError as e:
            self.v_status.set("検索できませんでした。")
            self._update_buttons()
            self.show_error(str(e))
            return
        except Exception as e:
            self._update_buttons()
            self.show_error(f"予期しないエラーが起きました。\n{e}")
            return

        dest, place = self._destinations(rec, sheet)
        for key, label, _ in core.ITEMS:
            self.tree.insert("", "end", values=(label, _fmt(rec.values.get(key)), dest.get(key) or "（書き込まない）"))
        self.record = rec
        self.search_key = self._current_key()
        self._remember_paths()
        n = len(dest)
        if n == 0:
            self.v_status.set(f"{rec.row_number}行目で見つかりました。書き込み先が未設定です。「設定…」で指定してください。")
        else:
            where = f"書き込み先: {place}。" if place else ""
            how = "（列は元データの見出しから判断）" if rec.by_header else ""
            warn = ""
            if rec.by_header and rec.header_missing:
                warn = f"\n※ 見出しで見つからない項目: {'、'.join(rec.header_missing)}（設定の列で読んだか、書きません）"
            self.v_status.set(f"{rec.row_number}行目で見つかりました{how}。{where}内容を確かめて「表に書き込む」を押してください（{n}項目）。{warn}")
        self._update_buttons()

    def _destinations(self, rec: core.Record, month_name: str | None) -> tuple[dict[str, str], str]:
        """項目ごとの書き込み先の表示と、書き込む場所の説明。"""
        s = self.settings
        if self._creates_table():
            cells = core.goal_actual_cells()
            place = ""
            target = self.v_target.get().strip()
            if target:
                try:
                    state, _n = core.goal_table_state(target, core.parse_date(self.v_date.get()))
                    place = f"シート「{month_name}」の実績の列（{core.GOAL_STATES[state]}）"
                except core.AppError:
                    pass
            return {k: f"{month_name}!{c}" for k, c in cells.items()}, place
        if s.get("layout") in core.SLOT_LAYOUTS:
            target = self.v_target.get().strip()
            if target and os.path.exists(target):
                try:
                    plan = core.plan_next_slot(target, rec.values, s)
                    how = "空いている枠" if plan.in_frame else ("新しいシート" if not plan.sheet_exists else "末尾に追加")
                    place = f"シート「{plan.sheet}」の{plan.place}（{how}）"
                    return {w.key: f"{plan.sheet}!{w.cell}" for w in plan.writes}, place
                except core.AppError:
                    pass
            # 目標達成表が未選択などで場所を決められないときは、列（行）だけ示す
            try:
                sheet = core.row_sheet_name(s, rec.values)
            except core.AppError:
                sheet = "（シート名を確認）"
            if s.get("layout") == "rows":
                pos = {k: str(s["row_columns"].get(k) or "").strip().upper() for k, _, _ in core.ITEMS}
                return {k: f"{sheet}!{c}列（次の空いている行）" for k, c in pos.items() if c}, ""
            pos = {k: str(s["col_rows"].get(k) or "").strip() for k, _, _ in core.ITEMS}
            return {k: f"{sheet}!{r}行目（次の空いている列）" for k, r in pos.items() if r}, ""
        cells = {k: str(s["target_cells"].get(k) or "").strip().upper() for k, _, _ in core.ITEMS}
        return {k: f"{month_name}!{c}" for k, c in cells.items() if c}, ""

    def on_write(self):
        if self.record is None or self.busy:
            return
        if self._current_key() != self.search_key:
            self._invalidate()
            return
        target = self.v_target.get().strip()
        if self._creates_table():
            self._write_goal_table(target)
            return
        try:
            if not target:
                raise core.AppError("目標達成表のファイルを選んでください。")
            y = m = None
            if self._uses_month():
                y, m = self._year_month()
                if not core.planned_writes(self.record.values, self.settings):
                    raise core.SettingsError("書き込み先が1つも設定されていません。「設定…」で指定してください。")
            question = core.question_before_write(target, y, m, self.record.values, self.settings)
            if question and not self.ask_yes_no(question):
                self.v_status.set("書き込みを中止しました。")
                return
            mode = core.resolve_mode(self.settings["write_mode"])
            if mode == "openpyxl" and core.has_drawings(target):
                if not self.ask_yes_no(
                    "Excel なしで書き込みます。\nこの目標達成表にはグラフや画像があり、書き込むと消えることがあります。\n\n続けますか？"
                ):
                    self.v_status.set("書き込みを中止しました。")
                    return
            core.check_not_locked(target)
        except core.AppError as e:
            self.show_error(str(e))
            return

        values = dict(self.record.values)
        settings = copy.deepcopy(self.settings)

        def work():
            # 確認は済んでいるので、書き込み時の上書き確認は「はい」で進める
            return core.write_record(target, y, m, values, settings, confirm_overwrite=lambda _n: True, mode=mode)

        self._run(work, self._on_write_done, "書き込んでいます…（Excel を使う場合は少し時間がかかります）")

    def _write_goal_table(self, target: str):
        """アプリで作る目標の表へ書き込む。"""
        targets = None
        try:
            if not target:
                raise core.AppError("目標の表の保存先を選んでください（「保存先を選ぶ…」）。")
            if Path(target).suffix.lower() not in core.TARGET_EXTS:
                raise core.AppError("目標の表の保存先は .xlsx のファイル名にしてください。")
            day = core.parse_date(self.v_date.get())
            state, sheet = core.goal_table_state(target, day)
            mode = None
            if state == "new_file":
                targets = self.ask_targets(sheet)
                if targets is None:
                    self.v_status.set("書き込みを中止しました。")
                    return
            else:
                mode = core.resolve_mode(self.settings["write_mode"])
                if mode == "openpyxl" and core.has_drawings(target):
                    if not self.ask_yes_no(
                        "Excel なしで書き込みます。\nこの目標の表にはグラフや画像があり、書き込むと消えることがあります。\n\n続けますか？"
                    ):
                        self.v_status.set("書き込みを中止しました。")
                        return
                core.check_not_locked(target)
        except core.AppError as e:
            self.show_error(str(e))
            return

        values = dict(self.record.values)
        settings = copy.deepcopy(self.settings)

        def work():
            return core.write_goal_table(target, day, values, settings, targets=targets, mode=mode)

        self._run(work, self._on_write_done, "書き込んでいます…（Excel を使う場合は少し時間がかかります）")

    def _on_write_done(self, result, error):
        if error is not None:
            if isinstance(error, core.AppError):
                self.show_error(str(error))
            else:
                self.show_error(f"書き込み中に予期しないエラーが起きました。\n{error}")
            self.v_status.set("書き込みに失敗しました。")
            return
        mode = core.WRITE_MODES.get(result.mode, result.mode)
        if result.goal:
            msg = [f"目標の表のシート「{result.sheet_name}」に書き込みました（{result.place}・{mode}）。"]
        elif result.place is not None:
            how = "空いている枠" if result.in_frame else "末尾に追加"
            msg = [f"シート「{result.sheet_name}」の{result.place}に書き込みました（{how}・{mode}）。"]
        else:
            how = "新しいシートを作成" if result.created else "上書き"
            msg = [f"「{result.sheet_name}」に書き込みました（{how}・{mode}）。"]
        if result.backup_path:
            msg.append(f"\nバックアップ: {result.backup_path.name}")
        self.v_status.set(msg[0])
        self.show_info("\n".join(msg))

    def _run(self, func, done, status):
        self.busy = True
        self._update_buttons()
        self.v_status.set(status)
        self.config(cursor="watch")

        def finish(result, error):
            self.busy = False
            self.config(cursor="")
            self._update_buttons()
            done(result, error)

        if not self.use_thread:
            try:
                r = func()
            except Exception as e:
                finish(None, e)
            else:
                finish(r, None)
            return

        def runner():
            try:
                r = func()
                self.after(0, finish, r, None)
            except Exception as e:  # noqa: BLE001
                traceback.print_exc()
                self.after(0, finish, None, e)

        threading.Thread(target=runner, daemon=True).start()

    def open_settings(self):
        dlg = SettingsDialog(self, self.settings, self.v_target.get().strip(), self.v_source.get().strip())
        self.wait_window(dlg)
        if dlg.result is not None:
            self.settings = dlg.result
            self._remember_paths()
            self._apply_layout()
            # 書き込み先の表示を最新の設定に合わせる
            if self.record is not None:
                self.on_search()
            else:
                self.v_status.set("設定を保存しました。")

    def _on_close(self):
        if self.busy:
            messagebox.showwarning(APP_TITLE, "書き込み中です。終わるまでお待ちください。", parent=self)
            return
        self.destroy()

    # テストで差し替えられるよう、ダイアログはここにまとめる
    def ask_yes_no(self, message: str) -> bool:
        return messagebox.askyesno(APP_TITLE, message, parent=self, icon="warning")

    def ask_targets(self, sheet_name: str):
        """目標を入れてもらう。キャンセルなら None。"""
        dlg = TargetsDialog(self, sheet_name)
        self.wait_window(dlg)
        return dlg.result

    def show_error(self, message: str) -> None:
        messagebox.showerror(APP_TITLE, message, parent=self)

    def show_info(self, message: str) -> None:
        messagebox.showinfo(APP_TITLE, message, parent=self)


def main():
    try:
        import ctypes

        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    app = MainApp()
    app.after(200, app.check_first_run)
    app.mainloop()


if __name__ == "__main__":
    main()
