"""目標達成表 転記ツールの処理部分（画面なしで使える）。

- 元データ（.xlsx / .xlsm / .csv）から店番・担当者コードで1人分の行を探す
- 目標達成表（.xlsx / .xlsm）の対象年月シートの指定セルへ値を書き込む
"""
from __future__ import annotations

import copy
import csv
import io
import json
import os
import re
import shutil
import sys
import tempfile
import unicodedata
import zipfile
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Optional

APP_DIR_NAME = "MokuhyoTasseiApp"

# (キー, 表示名, 既定の列)
ITEMS: list[tuple[str, str, str]] = [
    ("name", "名前", "B"),
    ("sales", "売上", "C"),
    ("count", "販売件数", "D"),
    ("gross", "粗利", "E"),
    ("pb", "PB販売（中古を含む）", "F"),
    ("buy_count", "買取件数", "G"),
    ("buy_amount", "買取金額", "H"),
    ("buy_ratio", "買取比率", "I"),
]
ITEM_LABELS = {k: label for k, label, _ in ITEMS}

WRITE_MODES = {"auto": "自動", "excel": "Excel連携", "openpyxl": "Excelなし"}
LAYOUTS = {
    "sheet": "月ごとにシートを作る（年月を入力）",
    "rows": "1つのシートの次の空いている行に書く（縦に並べる）",
    "cols": "1つのシートの次の空いている列に書く（横に並べる）",
}
# 次の空き欄に書く形で、引き継ぐ書式がない最初の欄に付ける表示形式
ROW_NUMBER_FORMATS = {
    "sales": "#,##0", "count": "#,##0", "gross": "#,##0", "pb": "#,##0",
    "buy_count": "#,##0", "buy_amount": "#,##0", "buy_ratio": "0.00%",
}

DEFAULT_SETTINGS: dict[str, Any] = {
    "source_sheet": "",
    "source_by_header": True,             # 元データの列は見出しから毎回判断する（列の順番が変わっても大丈夫）
    "data_start_row": 2,
    "code_column": "A",
    "item_columns": {k: col for k, _, col in ITEMS},
    "target_cells": {k: "" for k, _, _ in ITEMS},
    "copy_source_sheet": "",
    "sheet_name_format": "{year}年{month}月",
    # 書き込みの形: sheet=月ごとにシート / rows=次の空いている行 / cols=次の空いている列
    "layout": "sheet",
    "row_sheet_name": "{name}",           # rows / cols 共通の書き込むシート名
    "row_header_row": 1,                  # rows: 見出しの行（データはその下から）
    "row_columns": {k: chr(65 + i) for i, (k, _, _) in enumerate(ITEMS)},  # rows: 名前=A, 売上=B …
    "col_start_column": "B",              # cols: データを書く最初の列（A 列は項目名）
    "col_rows": {k: str(i + 1) for i, (k, _, _) in enumerate(ITEMS)},       # cols: 名前=1行目, 売上=2行目 …
    "write_mode": "auto",
    "make_backup": True,
    "create_table": False,                # 目標の表をアプリで作成する（セル位置はアプリの表で固定）
    "last_source_path": "",
    "last_target_path": "",
}

SOURCE_EXTS = {".xlsx", ".xlsm", ".csv"}
TARGET_EXTS = {".xlsx", ".xlsm"}


# ---------------------------------------------------------------- エラー
class AppError(Exception):
    """画面にそのまま表示できる日本語メッセージを持つエラー。"""


class NotFoundError(AppError):
    pass


class DuplicateError(AppError):
    pass


class FileLockedError(AppError):
    pass


class SettingsError(AppError):
    pass


# ---------------------------------------------------------------- 設定
def settings_path() -> Path:
    # MOKUHYO_SETTINGS_DIR はテスト用（指定があればそちらを使う）
    base = os.environ.get("MOKUHYO_SETTINGS_DIR")
    if not base:
        base = os.path.join(os.environ.get("APPDATA") or str(Path.home()), APP_DIR_NAME)
    return Path(base) / "settings.json"


def load_settings(path: Optional[Path] = None) -> dict[str, Any]:
    path = Path(path) if path else settings_path()
    settings = copy.deepcopy(DEFAULT_SETTINGS)
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return settings
    if not isinstance(data, dict):
        return settings
    for key, default in DEFAULT_SETTINGS.items():
        if key not in data:
            continue
        if isinstance(default, dict):
            if isinstance(data[key], dict):
                settings[key].update({k: str(v) for k, v in data[key].items() if k in default})
        else:
            settings[key] = data[key]
    return settings


def save_settings(settings: dict[str, Any], path: Optional[Path] = None) -> Path:
    path = Path(path) if path else settings_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(settings, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(tmp, path)
    return path


def needs_initial_setup(settings: dict[str, Any]) -> bool:
    if settings.get("create_table"):
        return False  # 書き込み先はアプリが作る表で決まっている
    key = {"rows": "row_columns", "cols": "col_rows"}.get(settings.get("layout"), "target_cells")
    return not any(str(v).strip() for v in settings.get(key, {}).values())


# ---------------------------------------------------------------- 文字の正規化
_DASHES = "-‐‑‒–—―−ー－ｰ﹣⁃˗➖"
_DASH_RE = re.compile("[" + re.escape(_DASHES) + "]")


def normalize_code(value: Any) -> str:
    """全角/半角・ハイフンや長音記号の違い・空白を無視した比較用の文字列。"""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    s = unicodedata.normalize("NFKC", str(value))
    s = _DASH_RE.sub("-", s)
    s = re.sub(r"\s+", "", s)
    return s.upper()


def normalize_column(col: str) -> str:
    s = unicodedata.normalize("NFKC", str(col or "")).strip().upper()
    if not re.fullmatch(r"[A-Z]{1,3}", s):
        raise SettingsError(f"列の指定「{col}」が正しくありません（例: A, B, AA）。")
    return s


def normalize_cell(cell: str) -> str:
    s = unicodedata.normalize("NFKC", str(cell or "")).strip().upper().replace("$", "")
    if not re.fullmatch(r"[A-Z]{1,3}[1-9][0-9]*", s):
        raise SettingsError(f"セルの指定「{cell}」が正しくありません（例: C5）。")
    return s


def column_index(col: str) -> int:
    idx = 0
    for ch in normalize_column(col):
        idx = idx * 26 + (ord(ch) - 64)
    return idx


def to_number(value: Any) -> Any:
    """数値らしい文字列を数値にする（"1,234"→1234、"12.5%"→0.125）。それ以外はそのまま。"""
    if not isinstance(value, str):
        return value
    s = unicodedata.normalize("NFKC", value).strip().replace(",", "").replace("¥", "").replace("\\", "")
    if s == "":
        return None
    percent = s.endswith("%")
    if percent:
        s = s[:-1].strip()
    try:
        num: Any = int(s) if re.fullmatch(r"[+-]?\d+", s) else float(s)
    except ValueError:
        return value
    if percent:
        return num / 100
    return num


# ---------------------------------------------------------------- 元データ
@dataclass
class SourceRow:
    row_number: int
    code: Any
    cells: list[Any]


@dataclass
class Record:
    row_number: int
    code: str
    values: dict[str, Any]
    sheet: str = ""
    by_header: bool = False                               # 元データの見出しから列を決めたか
    columns: dict[str, str] = field(default_factory=dict)  # 項目 → 実際に読んだ列
    header_missing: list[str] = field(default_factory=list)  # 見出しで見つからず、設定の列で読んだ項目


def _decode_csv(raw: bytes) -> str:
    for enc in ("utf-8-sig", "cp932"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    raise AppError("CSVの文字コードを判別できませんでした（UTF-8 または Shift_JIS で保存してください）。")


def read_source_rows(path: Path | str, settings: dict[str, Any]) -> tuple[str, list[SourceRow]]:
    """元データを読み、(シート名, 行の一覧) を返す。"""
    path = Path(path)
    if not path.exists():
        raise AppError(f"元データのファイルが見つかりません。\n{path}")
    ext = path.suffix.lower()
    if ext not in SOURCE_EXTS:
        raise AppError("元データは .xlsx / .xlsm / .csv のいずれかを選んでください。")
    try:
        start = int(settings.get("data_start_row") or 2)
    except (TypeError, ValueError):
        raise SettingsError("「データが始まる行」は1以上の数字で指定してください。")
    if start < 1:
        raise SettingsError("「データが始まる行」は1以上の数字で指定してください。")
    code_idx = column_index(settings.get("code_column") or "A") - 1

    rows: list[SourceRow] = []
    if ext == ".csv":
        try:
            raw = path.read_bytes()
        except PermissionError:
            raise FileLockedError(f"元データを読めませんでした。ほかのアプリで開いている場合は閉じてから実行してください。\n{path}")
        text = _decode_csv(raw)
        sheet_name = "CSV"
        for i, cells in enumerate(csv.reader(io.StringIO(text)), start=1):
            if i < start:
                continue
            rows.append(SourceRow(i, cells[code_idx] if code_idx < len(cells) else None, list(cells)))
        return sheet_name, rows

    from openpyxl import load_workbook

    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except PermissionError:
        raise FileLockedError(f"元データを読めませんでした。ほかのアプリで開いている場合は閉じてから実行してください。\n{path}")
    except Exception as e:  # 壊れたファイルなど
        raise AppError(f"元データを開けませんでした。\n{path}\n（{e}）")
    try:
        want = str(settings.get("source_sheet") or "").strip()
        if want:
            if want not in wb.sheetnames:
                raise SettingsError(
                    f"元データにシート「{want}」がありません。\nあるシート: {'、'.join(wb.sheetnames)}"
                )
            ws = wb[want]
        else:
            ws = wb.worksheets[0]
        for i, cells in enumerate(ws.iter_rows(min_row=start, values_only=True), start=start):
            cells = list(cells)
            rows.append(SourceRow(i, cells[code_idx] if code_idx < len(cells) else None, cells))
        return ws.title, rows
    finally:
        wb.close()


def find_record(path: Path | str, store: str, staff: str, settings: dict[str, Any]) -> Record:
    store_n = normalize_code(store)
    staff_n = normalize_code(staff)
    if not store_n:
        raise AppError("店番を入力してください。")
    if not staff_n:
        raise AppError("担当者コードを入力してください。")
    key = f"{store_n}-{staff_n}"

    lay = None
    if settings.get("source_by_header", True):
        sheet, all_rows = read_source_rows(path, dict(settings, data_start_row=1))
        lay = detect_source_layout(all_rows)
    if lay is not None and (lay.code_col or (lay.store_col and lay.staff_col)):
        rows = [SourceRow(r.row_number, lay.code_of(r.cells), r.cells) for r in all_rows if r.row_number > lay.header_row]
    else:
        lay = None
        sheet, rows = read_source_rows(path, settings)
    hits = [r for r in rows if r.code is not None and normalize_code(r.code) == key]
    if not hits:
        where = (f"見出し {lay.header_row}行目・コードは{lay.code_text()}" if lay
                 else "設定の「データが始まる行」「店番-担当者コードの列」")
        raise NotFoundError(
            f"店番「{store}」・担当者コード「{staff}」に一致する行が見つかりませんでした。\n"
            f"（元データ: {Path(path).name} / シート: {sheet} / {len(rows)}行を確認 / {where}）\n"
            "店番・担当者コードを確認してください。"
        )
    if len(hits) > 1:
        nums = "、".join(str(r.row_number) for r in hits)
        raise DuplicateError(
            f"店番「{store}」・担当者コード「{staff}」に一致する行が{len(hits)}件あります（{nums}行目）。\n"
            "どの行を使うか決められないため中止しました。元データの重複を確認してください。"
        )
    hit = hits[0]
    values: dict[str, Any] = {}
    used: dict[str, str] = {}
    missing: list[str] = []
    header_cells = next((r.cells for r in all_rows if r.row_number == lay.header_row), []) if lay else []
    taken = set(lay.columns.values()) | {lay.code_col, lay.store_col, lay.staff_col} if lay else set()
    for key_, label, _ in ITEMS:
        conf = str(settings.get("item_columns", {}).get(key_) or "").strip()
        if not conf:
            values[key_] = None   # 設定で「書かない」にした項目
            continue
        if lay and key_ in lay.columns:
            idx = lay.columns[key_] - 1
        else:
            idx = column_index(conf) - 1
            if lay:
                # 見出しで見つからなかった項目は設定の列で読む。ただしその列がほかの項目・コードの列なら読まない
                if idx + 1 in taken or match_item(header_cells[idx] if idx < len(header_cells) else None):
                    values[key_] = None
                    missing.append(label)
                    continue
                missing.append(label)
        used[key_] = get_column_letter(idx + 1)
        v = hit.cells[idx] if idx < len(hit.cells) else None
        if key_ == "name":
            values[key_] = None if v is None else str(v).strip()
        else:
            values[key_] = to_number(v)
    return Record(hit.row_number, str(hit.code), values, sheet, by_header=lay is not None,
                  columns=used, header_missing=missing)


# ---------------------------------------------------------------- 書き込み先
_BAD_SHEET_CHARS = re.compile(r"[\[\]:*?/\\]")


def build_sheet_name(fmt: str, year: int, month: int) -> str:
    try:
        year = int(year)
        month = int(month)
    except (TypeError, ValueError):
        raise AppError("対象の年・月は数字で入力してください。")
    if not (1 <= month <= 12):
        raise AppError("対象の月は1〜12で入力してください。")
    if not (1900 <= year <= 9999):
        raise AppError("対象の年を正しく入力してください（例: 2026）。")
    try:
        name = (fmt or DEFAULT_SETTINGS["sheet_name_format"]).format(
            year=year, month=month, month2=f"{month:02d}"
        )
    except (KeyError, IndexError, ValueError):
        raise SettingsError("シート名の形式が正しくありません。使えるのは {year} {month} {month2} です。")
    name = name.strip()
    if not name or len(name) > 31 or _BAD_SHEET_CHARS.search(name) or name.startswith("'"):
        raise SettingsError(
            f"シート名「{name}」はExcelで使えません（31文字以内、[ ] : * ? / \\ は使えません）。"
        )
    return name


@dataclass
class PlannedWrite:
    key: str
    label: str
    value: Any
    cell: str


def planned_writes(values: dict[str, Any], settings: dict[str, Any]) -> list[PlannedWrite]:
    result = []
    for key, label, _ in ITEMS:
        cell = str(settings.get("target_cells", {}).get(key) or "").strip()
        if not cell:
            continue
        result.append(PlannedWrite(key, label, values.get(key), normalize_cell(cell)))
    return result


def list_sheets(path: Path | str) -> list[str]:
    from openpyxl import load_workbook

    path = Path(path)
    if not path.exists():
        raise AppError(f"目標達成表のファイルが見つかりません。\n{path}")
    if path.suffix.lower() not in TARGET_EXTS:
        raise AppError("目標達成表は .xlsx / .xlsm を選んでください。")
    try:
        wb = load_workbook(path, read_only=True)
    except PermissionError:
        raise FileLockedError(f"目標達成表を読めませんでした。閉じてから実行してください。\n{path}")
    except Exception as e:
        raise AppError(f"目標達成表を開けませんでした。\n{path}\n（{e}）")
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def find_sheet(names: list[str], name: str) -> Optional[str]:
    """Excelと同じく大文字小文字を区別せずに探す。"""
    low = name.casefold()
    for n in names:
        if n.casefold() == low:
            return n
    return None


def has_drawings(path: Path | str) -> bool:
    """グラフ・画像・図形が含まれていそうか（openpyxl で消える可能性の目安）。"""
    try:
        with zipfile.ZipFile(path) as z:
            return any(
                n.startswith(("xl/charts/", "xl/drawings/", "xl/media/")) for n in z.namelist()
            )
    except (OSError, zipfile.BadZipFile):
        return False


def check_not_locked(path: Path | str) -> None:
    """Excel で開かれているファイルは書き込みモードで開けないことを利用して調べる。"""
    path = Path(path)
    try:
        with open(path, "r+b"):
            pass
    except PermissionError:
        raise FileLockedError(
            f"「{path.name}」が開かれているため保存できません。\nExcelなどでファイルを閉じてから実行してください。"
        )


def make_backup(path: Path | str, now: Optional[datetime] = None) -> Path:
    path = Path(path)
    stamp = (now or datetime.now()).strftime("%Y%m%d_%H%M%S")
    base = f"{path.stem}_backup_{stamp}"
    dest = path.with_name(base + path.suffix)
    n = 2
    while True:
        try:
            # 排他的に作成して、同じ秒でも上書きしない
            fd = os.open(dest, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            os.close(fd)
            break
        except FileExistsError:
            dest = path.with_name(f"{base}_{n}{path.suffix}")
            n += 1
    try:
        shutil.copy2(path, dest)
    except Exception:
        try:
            dest.unlink()
        except OSError:
            pass
        raise
    return dest


def excel_available() -> bool:
    if sys.platform != "win32":
        return False
    try:
        import winreg

        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Excel.Application\CLSID"):
            pass
    except OSError:
        return False
    try:
        import xlwings  # noqa: F401
    except Exception:
        return False
    return True


def resolve_mode(mode: str) -> str:
    mode = mode or "auto"
    if mode == "auto":
        return "excel" if excel_available() else "openpyxl"
    if mode == "excel":
        if not excel_available():
            raise AppError("Excel連携が選ばれていますが、この PC では Excel を使えません。\n設定で「Excelなし」か「自動」を選んでください。")
        return "excel"
    if mode == "openpyxl":
        return "openpyxl"
    raise SettingsError(f"書き込み方式「{mode}」が正しくありません。")


@dataclass
class WriteResult:
    sheet_name: str
    cancelled: bool = False
    created: bool = False
    mode: str = ""
    backup_path: Optional[Path] = None
    writes: list[PlannedWrite] = field(default_factory=list)
    row: Optional[int] = None      # 次の空いている行に書く形のときの行番号
    place: Optional[str] = None    # 次の空き欄に書く形のときの場所（例: 5行目 / D列）
    in_frame: bool = False         # 表の中の空いている枠に書いた
    goal: bool = False             # アプリで作る目標の表に書いた


def write_record(
    target_path: Path | str,
    year: Optional[int],
    month: Optional[int],
    values: dict[str, Any],
    settings: dict[str, Any],
    confirm_overwrite: Optional[Callable[[str], bool]] = None,
    mode: Optional[str] = None,
) -> WriteResult:
    """目標達成表へ書き込む。

    同じ月のシートがあるときは confirm_overwrite(シート名) を呼び、
    False（または関数なし）なら何もせず cancelled=True を返す。
    """
    if settings.get("layout") in SLOT_LAYOUTS:
        # 年月は使わず、次の空いている欄に書く。confirm_overwrite には質問文を渡す
        return _write_record_slots(target_path, values, settings, confirm_overwrite, mode)
    target_path = Path(target_path)
    sheet_name = build_sheet_name(settings.get("sheet_name_format"), year, month)
    writes = planned_writes(values, settings)
    if not writes:
        raise SettingsError("書き込み先のセルが1つも設定されていません。設定画面で書き込み先セルを指定してください。")

    names = list_sheets(target_path)
    existing = find_sheet(names, sheet_name)
    copy_source = str(settings.get("copy_source_sheet") or "").strip()
    if existing is None:
        if copy_source:
            found = find_sheet(names, copy_source)
            if found is None:
                raise SettingsError(f"複製元のシート「{copy_source}」が目標達成表にありません。")
            copy_source = found
        else:
            copy_source = names[-1]
    else:
        sheet_name = existing
        if confirm_overwrite is None or not confirm_overwrite(sheet_name):
            return WriteResult(sheet_name, cancelled=True, writes=writes)

    real_mode = resolve_mode(mode or settings.get("write_mode") or "auto")
    check_not_locked(target_path)

    backup = make_backup(target_path) if settings.get("make_backup", True) else None

    if real_mode == "excel":
        _write_excel(target_path, sheet_name, writes, copy_source, existing is not None)
    else:
        _write_openpyxl(target_path, sheet_name, writes, copy_source, existing is not None)

    return WriteResult(
        sheet_name,
        created=existing is None,
        mode=real_mode,
        backup_path=backup,
        writes=writes,
    )


def question_before_write(
    target_path: Path | str,
    year: Optional[int],
    month: Optional[int],
    values: dict[str, Any],
    settings: dict[str, Any],
) -> Optional[str]:
    """書き込む前に利用者へ確かめたいことがあれば、その質問文を返す。なければ None。"""
    if settings.get("layout") in SLOT_LAYOUTS:
        return plan_next_slot(target_path, values, settings).question
    names = list_sheets(target_path)
    existing = find_sheet(names, build_sheet_name(settings.get("sheet_name_format"), year, month))
    if existing:
        return (
            f"「{existing}」のシートはすでにあります。\n上書きしてよろしいですか？\n\n"
            "「はい」で上書き、「いいえ」で中止します。"
        )
    return None


# ---------------------------------------------------------------- 1つのシートの「次の空いている欄」に書く形
# rows: 1回分を1行に書く（項目ごとに列を決める）。上から順に空いている行へ。
# cols: 1回分を1列に書く（項目ごとに行を決める）。左から順に空いている列へ。
SLOT_LAYOUTS = ("rows", "cols")


@dataclass
class SlotPlan:
    layout: str
    sheet: str
    sheet_exists: bool
    index: int                 # 書き込む行番号（rows）または列番号（cols）
    in_frame: bool             # 表の中の空いている枠に書く（False なら末尾に足す）
    copy_from: Optional[int]   # 末尾に足すとき、書式と数式を引き継ぐ元の行/列
    first: int                 # データが始まる行（rows）／列（cols）
    writes: list[PlannedWrite] = field(default_factory=list)  # cell は実際のセル番地
    question: Optional[str] = None

    @property
    def place(self) -> str:
        return f"{self.index}行目" if self.layout == "rows" else f"{get_column_letter(self.index)}列"


def get_column_letter(idx: int) -> str:
    s = ""
    while idx > 0:
        idx, r = divmod(idx - 1, 26)
        s = chr(65 + r) + s
    return s


def row_sheet_name(settings: dict[str, Any], values: dict[str, Any]) -> str:
    fmt = str(settings.get("row_sheet_name") or "").strip() or "{name}"
    name = str(values.get("name") or "").strip()
    if "{name}" in fmt and not name:
        raise AppError("名前が空欄のため、書き込むシート名（{name}）を決められません。")
    try:
        sheet = fmt.format(name=name)
    except (KeyError, IndexError, ValueError):
        raise SettingsError("書き込むシート名の形式が正しくありません。使えるのは {name} です。")
    sheet = sheet.strip()
    if not sheet or len(sheet) > 31 or _BAD_SHEET_CHARS.search(sheet) or sheet.startswith("'"):
        raise SettingsError(f"シート名「{sheet}」はExcelで使えません（31文字以内、[ ] : * ? / \\ は使えません）。")
    return sheet


def _int_setting(settings, key, label, default) -> int:
    try:
        n = int(str(settings.get(key) or default).strip())
        if n < 1:
            raise ValueError
        return n
    except (TypeError, ValueError):
        raise SettingsError(f"「{label}」は1以上の数字で指定してください。")


def slot_items(values: dict[str, Any], settings: dict[str, Any]) -> list[tuple[str, str, Any, Any]]:
    """(キー, 表示名, 値, 位置) の一覧。位置は rows なら列記号、cols なら行番号。"""
    layout = settings.get("layout")
    result = []
    for key, label, _ in ITEMS:
        if layout == "rows":
            pos = str(settings.get("row_columns", {}).get(key) or "").strip()
            if pos:
                result.append((key, label, values.get(key), normalize_column(pos)))
        else:
            pos = str(settings.get("col_rows", {}).get(key) or "").strip()
            if pos:
                try:
                    n = int(unicodedata.normalize("NFKC", pos))
                    if n < 1:
                        raise ValueError
                except ValueError:
                    raise SettingsError(f"「{label}」の書き込み行「{pos}」は1以上の数字で指定してください。")
                result.append((key, label, values.get(key), n))
    if not result:
        what = "書き込み列" if layout == "rows" else "書き込み行"
        raise SettingsError(f"{what}が1つも設定されていません。設定画面で指定してください。")
    positions = [p for *_, p in result]
    if len(positions) != len(set(positions)):
        raise SettingsError("同じ書き込み先（列または行）が2つ以上の項目に設定されています。設定を確認してください。")
    return result


def _empty(v: Any) -> bool:
    return v is None or (isinstance(v, str) and not v.strip())


def _same_value(a: Any, b: Any) -> bool:
    if _empty(a) and _empty(b):
        return True
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) <= 1e-9 * max(1.0, abs(a), abs(b))
    return str(a).strip() == str(b).strip()


def plan_next_slot(target_path: Path | str, values: dict[str, Any], settings: dict[str, Any]) -> SlotPlan:
    """どのシートの何行目（何列目）に書くかを決める。ファイルは変更しない。"""
    from openpyxl import load_workbook

    layout = settings.get("layout")
    if layout not in SLOT_LAYOUTS:
        raise SettingsError("書き込みの形が正しくありません。")
    target_path = Path(target_path)
    sheet = row_sheet_name(settings, values)
    items = slot_items(values, settings)
    if layout == "rows":
        first = _int_setting(settings, "row_header_row", "見出しの行", 1) + 1
    else:
        first = column_index(settings.get("col_start_column") or "B")
        if first < 2:
            raise SettingsError("「最初の列」は B 列より右にしてください（A 列には項目名を書きます）。")

    def cell_of(pos, index):
        return f"{pos}{index}" if layout == "rows" else f"{get_column_letter(index)}{pos}"

    def make(index, exists, in_frame, copy_from, question=None):
        writes = [PlannedWrite(k, lab, v, cell_of(pos, index)) for k, lab, v, pos in items]
        return SlotPlan(layout, sheet, exists, index, in_frame, copy_from, first, writes, question)

    names = list_sheets(target_path)
    found = find_sheet(names, sheet)
    if found is None:
        return make(first, False, False, None)
    sheet = found

    try:
        wb = load_workbook(target_path, read_only=True, data_only=True)
    except PermissionError:
        raise FileLockedError(f"目標達成表を読めませんでした。閉じてから実行してください。\n{target_path}")
    try:
        grid = [list(r) for r in wb[found].iter_rows(values_only=True)]
    finally:
        wb.close()

    def get(r, c):  # 1 始まり
        if r - 1 < len(grid) and c - 1 < len(grid[r - 1]):
            return grid[r - 1][c - 1]
        return None

    if layout == "rows":
        last = max((r for r in range(first, len(grid) + 1) if any(not _empty(v) for v in grid[r - 1])), default=first - 1)
        slot_values = lambda i: [get(i, column_index(pos)) for *_, pos in items]  # noqa: E731
    else:
        width = max((len(r) for r in grid), default=0)
        last = max((c for c in range(first, width + 1) if any(not _empty(get(r, c)) for r in range(1, len(grid) + 1))),
                   default=first - 1)
        slot_values = lambda i: [get(pos, i) for *_, pos in items]  # noqa: E731

    free = next((i for i in range(first, last + 1) if all(_empty(v) for v in slot_values(i))), None)
    if free is not None:
        index, in_frame, copy_from = free, True, None
    else:
        index, in_frame, copy_from = last + 1, False, (last if last >= first else None)

    # 直前に書いた欄と同じ内容なら、二重に書き込もうとしていないか確かめる
    question = None
    prev = next((i for i in range(index - 1, first - 1, -1) if any(not _empty(v) for v in slot_values(i))), None)
    if prev is not None:
        old = slot_values(prev)
        if all(_same_value(o, v) for o, (_, _, v, _) in zip(old, items)):
            where = f"{prev}行目" if layout == "rows" else f"{get_column_letter(prev)}列"
            question = (
                f"シート「{sheet}」の{where}に、同じ内容がすでに書かれています。\n"
                "もう一度書き込みますか？\n\n「はい」で次の空いている欄に書き込み、「いいえ」で中止します。"
            )
    return make(index, True, in_frame, copy_from, question)


def _write_record_slots(target_path, values, settings, confirm, mode) -> WriteResult:
    target_path = Path(target_path)
    plan = plan_next_slot(target_path, values, settings)
    if plan.question and (confirm is None or not confirm(plan.question)):
        return WriteResult(plan.sheet, cancelled=True, writes=plan.writes, place=plan.place)
    real_mode = resolve_mode(mode or settings.get("write_mode") or "auto")
    check_not_locked(target_path)
    backup = make_backup(target_path) if settings.get("make_backup", True) else None
    if real_mode == "excel":
        _write_slot_excel(target_path, plan)
    else:
        _write_slot_openpyxl(target_path, plan)
    return WriteResult(
        plan.sheet,
        created=not plan.in_frame,
        mode=real_mode,
        backup_path=backup,
        writes=plan.writes,
        row=plan.index if plan.layout == "rows" else None,
        place=plan.place,
        in_frame=plan.in_frame,
    )


def _fresh_area(plan: SlotPlan) -> bool:
    """引き継ぐ書式がない（新しいシートの最初の欄など）。"""
    return not plan.in_frame and not plan.copy_from


def _labels(plan: SlotPlan) -> list[tuple[str, str]]:
    """新しいシートに書く見出し（セル番地, 文字）。"""
    out = []
    for w in plan.writes:
        if plan.layout == "rows":
            col = re.match(r"[A-Z]+", w.cell).group(0)
            out.append((f"{col}{plan.first - 1}", w.label))
        else:
            row = re.search(r"\d+", w.cell).group(0)
            out.append((f"A{row}", w.label))
    return out


def _write_slot_openpyxl(path: Path, plan: SlotPlan) -> None:
    from openpyxl import load_workbook
    from openpyxl.formula.translate import Translator
    from openpyxl.styles import Font

    keep_vba = path.suffix.lower() == ".xlsm"
    try:
        wb = load_workbook(path, keep_vba=keep_vba)
    except PermissionError:
        raise FileLockedError(f"「{path.name}」が開かれているため保存できません。\n閉じてから実行してください。")
    if plan.sheet_exists:
        ws = wb[plan.sheet]
    else:
        ws = wb.create_sheet(plan.sheet)
        for coord, text in _labels(plan):
            ws[coord].value = text
            ws[coord].font = Font(bold=True)
        if plan.layout == "rows":
            for coord, _ in _labels(plan):
                ws.column_dimensions[re.match(r"[A-Z]+", coord).group(0)].width = 14
        else:
            ws.column_dimensions["A"].width = 20

    if plan.copy_from:
        # 前の行（列）の書式と数式を引き継ぐ。手で入れた値は引き継がない
        if plan.layout == "rows":
            pairs = [(ws.cell(plan.copy_from, c), ws.cell(plan.index, c)) for c in range(1, ws.max_column + 1)]
            if ws.row_dimensions[plan.copy_from].height:
                ws.row_dimensions[plan.index].height = ws.row_dimensions[plan.copy_from].height
        else:
            pairs = [(ws.cell(r, plan.copy_from), ws.cell(r, plan.index)) for r in range(1, ws.max_row + 1)]
            src_w = ws.column_dimensions[get_column_letter(plan.copy_from)].width
            if src_w:
                ws.column_dimensions[get_column_letter(plan.index)].width = src_w
        for src, dst in pairs:
            if src.has_style:
                dst._style = copy.copy(src._style)
            if isinstance(src.value, str) and src.value.startswith("="):
                try:
                    dst.value = Translator(src.value, origin=src.coordinate).translate_formula(dst.coordinate)
                except Exception:
                    pass

    for w in plan.writes:
        c = ws[_top_left_openpyxl(ws, w.cell)]
        c.value = w.value
        if _fresh_area(plan) and w.key in ROW_NUMBER_FORMATS:
            c.number_format = ROW_NUMBER_FORMATS[w.key]
    try:
        wb.calculation.fullCalcOnLoad = True
    except Exception:
        pass
    _save_atomic(wb, path)


def _save_atomic(wb, path: Path) -> None:
    fd, tmp = tempfile.mkstemp(prefix="~mokuhyo_", suffix=path.suffix, dir=path.parent)
    os.close(fd)
    try:
        wb.save(tmp)
        try:
            os.replace(tmp, path)
        except PermissionError:
            raise FileLockedError(f"「{path.name}」が開かれているため保存できません。\n閉じてから実行してください。")
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


def _write_slot_excel(path: Path, plan: SlotPlan) -> None:
    def work(wb):
        if plan.sheet_exists:
            sh = wb.sheets[plan.sheet]
        else:
            sh = wb.sheets.add(name=plan.sheet, after=wb.sheets[-1])
            for coord, text in _labels(plan):
                c = sh.range(coord)
                c.value = text
                c.api.Font.Bold = True
                if plan.layout == "rows":
                    c.column_width = 14
            if plan.layout == "cols":
                sh.range("A1").column_width = 20
        if plan.copy_from:
            if plan.layout == "rows":
                src, dst = sh.range(f"{plan.copy_from}:{plan.copy_from}"), sh.range(f"{plan.index}:{plan.index}")
            else:
                a, b = get_column_letter(plan.copy_from), get_column_letter(plan.index)
                src, dst = sh.range(f"{a}:{a}"), sh.range(f"{b}:{b}")
            src.api.Copy(dst.api)  # 書式と数式（参照先は自動で合わせる）を引き継ぐ
            try:
                dst.api.SpecialCells(2).ClearContents()  # 2 = 定数。手で入れた値は消す
            except Exception:
                pass  # 定数がないとき
        for w in plan.writes:
            rng = sh.range(w.cell)
            if rng.api.MergeCells:
                rng = rng.merge_area[0]
            rng.value = w.value
            if _fresh_area(plan) and w.key in ROW_NUMBER_FORMATS:
                rng.number_format = ROW_NUMBER_FORMATS[w.key]

    _with_excel(path, work)


# ---------------------------------------------------------------- 見出しから設定を自動で探す
# 見出しの言い方の違いを吸収する（長いものから順に照合する）
_SYNONYMS: dict[str, list[str]] = {
    "name": ["担当者名", "担当者", "氏名", "名前", "担当", "スタッフ名", "社員名"],
    "sales": ["売上金額", "売上実績", "売上高", "売上額", "売上"],
    "count": ["販売件数", "販売台数", "販売数", "販売個数", "件数"],
    "gross": ["粗利益", "粗利額", "粗利金額", "粗利"],
    "pb": ["PB販売", "PB売上", "PB"],
    "buy_count": ["買取件数", "買取数", "買取台数"],
    "buy_amount": ["買取金額", "買取額", "買取高"],
    "buy_ratio": ["買取比率", "買取率", "買取割合"],
}
# 実績を書く場所ではない見出し（目標値・達成率など）
_EXCLUDE = ["目標", "達成", "予算", "計画", "前年", "昨年", "前月", "差", "累計", "平均", "見込", "予測", "ノルマ"]
# 店番・担当者コードの見出し
_STORE_WORDS = ["店番", "店舗番号", "店舗コード", "店コード", "店舗NO", "店NO", "店舗ID"]
_STAFF_WORDS = ["担当者コード", "担当者番号", "担当コード", "担当者NO", "担当者ID", "社員番号", "社員コード",
                "スタッフコード", "従業員番号", "従業員コード"]
_CODE_HINTS = ["コード", "番号", "ID"]
# 「実績」を書く列・行の見出し
_ACTUAL_WORDS = ["実績", "当月", "今月", "結果", "実数"]


def _norm_head(v: Any) -> str:
    if v is None or isinstance(v, (int, float)) or hasattr(v, "year"):
        return ""
    s = unicodedata.normalize("NFKC", str(v))
    return re.sub(r"\s+", "", s).upper()


def match_item(text: Any) -> Optional[str]:
    """見出しの文字がどの項目を指すか。目標・達成率・コードなどや、決められないときは None。"""
    t = _norm_head(text)
    if not t or len(t) > 20 or t.startswith("="):
        return None
    if any(w in t for w in _EXCLUDE) or any(w in t for w in _CODE_HINTS) or "店番" in t:
        return None
    best: list[tuple[int, str]] = []
    for key, words in _SYNONYMS.items():
        hit = max((len(w) for w in words if w.upper() in t), default=0)
        if hit:
            best.append((hit, key))
    if not best:
        return None
    best.sort(reverse=True)
    if len(best) > 1 and best[0][0] == best[1][0]:
        return None  # どちらとも取れる
    return best[0][1]


def _is_excluded_head(v: Any) -> bool:
    t = _norm_head(v)
    return bool(t) and any(w in t for w in _EXCLUDE)


def _is_actual_head(v: Any) -> bool:
    t = _norm_head(v)
    return bool(t) and not any(w in t for w in _EXCLUDE) and any(w in t for w in _ACTUAL_WORDS)


def _code_kind(v: Any) -> Optional[str]:
    """店番・担当者コードの見出しなら both / store / staff / code（どちらか分からないコード）。"""
    t = _norm_head(v)
    if not t or len(t) > 24:
        return None
    store = any(w in t for w in _STORE_WORDS)
    staff = any(w in t for w in _STAFF_WORDS)
    if store and staff:
        return "both"
    if store:
        return "store"
    if staff:
        return "staff"
    if any(w in t for w in _CODE_HINTS) and match_item(v) is None:
        return "code"
    return None


@dataclass
class AutoResult:
    sheet: str
    layout: str                      # sheet / rows / cols
    positions: dict[str, str]        # 項目 → セル番地（sheet）/ 列記号（rows）/ 行番号（cols）
    header_row: Optional[int] = None  # rows のとき
    start_column: Optional[str] = None  # cols のとき
    label_column: Optional[str] = None  # cols のとき（項目名が並ぶ列）
    missing: list[str] = field(default_factory=list)  # 見つからなかった項目の表示名
    note: str = ""                   # 読み取り方の説明（sheet のとき）

    def summary(self) -> str:
        how = {"sheet": "決まったセルに書く表", "rows": "縦に並べる表", "cols": "横に並べる表"}[self.layout]
        lines = [f"シート「{self.sheet}」を{how}として読み取りました。"]
        if self.note:
            lines.append(self.note)
        if self.layout == "rows":
            lines.append(f"見出しの行: {self.header_row}行目（その下から書きます）")
        if self.layout == "cols":
            lines.append(f"最初の列: {self.start_column}列（項目名は {self.label_column} 列）")
        unit = {"sheet": "", "rows": "列", "cols": "行目"}[self.layout]
        for key, label, _ in ITEMS:
            if key in self.positions:
                lines.append(f"  {label}: {self.positions[key]}{unit}")
        if self.missing:
            lines.append("見つからなかった項目（書きません）: " + "、".join(self.missing))
        return "\n".join(lines)


@dataclass
class _Grid:
    values: list[list[Any]]
    merges: list[tuple[int, int, int, int]]  # (min_row, min_col, max_row, max_col)

    def get(self, r: int, c: int) -> Any:
        if 0 < r <= len(self.values) and 0 < c <= len(self.values[r - 1]):
            return self.values[r - 1][c - 1]
        return None

    def merge_of(self, r: int, c: int) -> Optional[tuple[int, int, int, int]]:
        for m in self.merges:
            if m[0] <= r <= m[2] and m[1] <= c <= m[3]:
                return m
        return None

    def right_edge(self, r: int, c: int) -> int:
        m = self.merge_of(r, c)
        return m[3] if m else c

    def bottom_edge(self, r: int, c: int) -> int:
        m = self.merge_of(r, c)
        return m[2] if m else r

    def is_continuation(self, r: int, c: int) -> bool:
        """結合セルの左上以外（値を書けない場所）。"""
        m = self.merge_of(r, c)
        return bool(m) and (m[0], m[1]) != (r, c)


def _read_grids(path: Path, max_rows: int = 120, max_cols: int = 60) -> dict[str, _Grid]:
    from openpyxl import load_workbook

    try:
        wb = load_workbook(path, data_only=True)
    except PermissionError:
        raise FileLockedError(f"目標達成表を読めませんでした。閉じてから実行してください。\n{path}")
    except Exception as e:
        raise AppError(f"目標達成表を開けませんでした。\n{path}\n（{e}）")
    try:
        grids = {}
        for ws in wb.worksheets:
            rows = [list(row) for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, max_rows),
                                                       max_col=min(ws.max_column, max_cols), values_only=True)]
            merges = [(m.min_row, m.min_col, m.max_row, m.max_col) for m in ws.merged_cells.ranges]
            grids[ws.title] = _Grid(rows, merges)
        return grids
    finally:
        wb.close()


def _matches(grid: _Grid) -> list[tuple[int, int, str]]:
    out = []
    for r, row in enumerate(grid.values, start=1):
        for c, v in enumerate(row, start=1):
            key = match_item(v)
            if key:
                out.append((r, c, key))
    return out


def _best_line(found: list[tuple[int, int, str]], by_row: bool, skip_name: bool = False) -> tuple[Optional[int], dict[str, int]]:
    """見出しが最も多くそろっている行（列）と、その中の項目 → 位置。"""
    lines: dict[int, dict[str, int]] = {}
    for r, c, key in found:
        if skip_name and key == "name":
            continue
        line, pos = (r, c) if by_row else (c, r)
        lines.setdefault(line, {}).setdefault(key, pos)  # 同じ項目は最初（左・上）のもの
    if not lines:
        return None, {}
    best = max(lines, key=lambda k: (len(lines[k]), -k))
    return best, lines[best]


def _value_line(grid: _Grid, start: int, heads_of, continuation) -> tuple[int, str]:
    """項目名の隣（右または下）から、値を書く列（行）を選ぶ。(位置, 説明)。"""
    span = range(start, start + 30)
    for i in span:
        if any(_is_actual_head(h) for h in heads_of(i)):
            return i, "「実績」などの見出しがある"
    for i in span:
        if continuation(i):
            continue
        if not any(_is_excluded_head(h) for h in heads_of(i)):
            return i, "項目名のすぐ隣"
    return start, "項目名のすぐ隣"


def auto_detect_target(path: Path | str, layout: str, preferred_sheet: str = "") -> AutoResult:
    """目標達成表の見出しから、書き込む場所の設定を探す。

    layout が sheet なら「月ごとにシート」用のセル番地を、それ以外なら縦・横を判断して列（行）を返す。
    """
    path = Path(path)
    if not path.exists():
        raise AppError(f"目標達成表のファイルが見つかりません。\n{path}")
    grids = _read_grids(path)
    pref = find_sheet(list(grids), preferred_sheet) if preferred_sheet and "{" not in preferred_sheet else None

    candidates = []
    for sheet, grid in grids.items():
        found = _matches(grid)
        r_line, r_pos = _best_line(found, by_row=True)
        c_line, c_pos = _best_line(found, by_row=False)
        score = max(len(r_pos), len(c_pos))
        candidates.append((sheet == pref, score, sheet, grid, found, (r_line, r_pos), (c_line, c_pos)))
    # 指定のシートがあれば優先し、なければ見出しが最も多くそろうシート（同点なら右のシート＝最新）
    candidates.sort(key=lambda x: (x[0], x[1]))
    is_pref, score, sheet, grid, found, (r_line, r_pos), (c_line, c_pos) = candidates[-1]
    if score < 2:
        raise AppError(
            "目標達成表から「売上」「粗利」などの項目名の見出しを見つけられませんでした。\n"
            "書き込み先は手で入力してください。"
        )

    def missing_of(pos):
        return [label for key, label, _ in ITEMS if key not in pos]

    if layout == "sheet":
        return _detect_fixed_cells(sheet, grid, found, missing_of)

    if len(r_pos) >= len(c_pos):
        positions = {k: get_column_letter(c) for k, c in r_pos.items()}
        header = max(grid.bottom_edge(r_line, c) for c in r_pos.values())  # 結合した見出しはその下から
        return AutoResult(sheet, "rows", positions, header_row=header, missing=missing_of(positions))
    first_item_row = min(c_pos.values())
    label_right = max(grid.right_edge(r, c_line) for r in c_pos.values())
    start, _why = _value_line(
        grid, label_right + 1,
        heads_of=lambda c: [grid.get(r, c) for r in range(1, first_item_row)],
        continuation=lambda c: any(grid.is_continuation(r, c) for r in c_pos.values()),
    )
    # 「実績」の見出しで選んだ列でも、横に並べる表では最初の空き列から順に使う
    start = next((c for c in range(label_right + 1, label_right + 40)
                  if not any(_is_excluded_head(grid.get(r, c)) for r in range(1, first_item_row))
                  and not any(grid.is_continuation(r, c) for r in c_pos.values())), label_right + 1)
    positions = {k: str(r) for k, r in c_pos.items()}
    return AutoResult(sheet, "cols", positions, start_column=get_column_letter(start),
                      label_column=get_column_letter(c_line), missing=missing_of(positions))


def _detect_fixed_cells(sheet: str, grid: _Grid, found, missing_of) -> AutoResult:
    """「月ごとにシート」の表で、項目ごとの値のセルを探す（項目名が縦・横どちらに並んでいてもよい）。"""
    r_line, r_items = _best_line(found, by_row=True, skip_name=True)
    c_line, c_items = _best_line(found, by_row=False, skip_name=True)
    if not r_items and not c_items:
        raise AppError("項目名（売上・粗利など）が見つかりませんでした。書き込み先セルは手で入力してください。")
    positions: dict[str, str] = {}
    if len(c_items) >= len(r_items):
        # 項目名が縦に並ぶ → 右の列に書く
        rows = list(c_items.values())
        first = min(rows)
        right = max(grid.right_edge(r, c_line) for r in rows)
        col, why = _value_line(
            grid, right + 1,
            heads_of=lambda c: [grid.get(r, c) for r in range(max(1, first - 5), first)],
            continuation=lambda c: all(grid.is_continuation(r, c) for r in rows),
        )
        for k, r in c_items.items():
            positions[k] = f"{get_column_letter(col)}{r}"
        note = f"項目名は {get_column_letter(c_line)} 列に縦に並び、{get_column_letter(col)} 列に書きます（{why}列）。"
        on_line = lambda r, c: c == c_line and first - 1 <= r <= max(rows) + 1  # noqa: E731
        name_cell = lambda r, c: f"{get_column_letter(col)}{r}"  # noqa: E731
    else:
        # 項目名が横に並ぶ → 下の行に書く
        cols = list(r_items.values())
        first = min(cols)
        bottom = max(grid.bottom_edge(r_line, c) for c in cols)
        row, why = _value_line(
            grid, bottom + 1,
            heads_of=lambda r: [grid.get(r, c) for c in range(max(1, first - 5), first)],
            continuation=lambda r: all(grid.is_continuation(r, c) for c in cols),
        )
        for k, c in r_items.items():
            positions[k] = f"{get_column_letter(c)}{row}"
        note = f"項目名は {r_line} 行目に横に並び、{row} 行目に書きます（{why}行）。"
        on_line = lambda r, c: r == r_line and first - 1 <= c <= max(cols) + 1  # noqa: E731
        name_cell = lambda r, c: f"{get_column_letter(c)}{row}"  # noqa: E731

    name_hits = [(r, c) for r, c, k in found if k == "name"]
    if name_hits:
        r, c = next(((r, c) for r, c in name_hits if on_line(r, c)), name_hits[0])
        if on_line(r, c):
            positions["name"] = name_cell(r, c)
        else:
            # 「担当者」の右（結合していればその先）のセル。空でなく文字が入っていれば、さらに右の空きでもよい
            positions["name"] = f"{get_column_letter(grid.right_edge(r, c) + 1)}{r}"
    return AutoResult(sheet, "sheet", positions, missing=missing_of(positions), note=note)


# ---------------------------------------------------------------- 元データの見出し
@dataclass
class SourceLayout:
    header_row: int
    columns: dict[str, int]                # 項目 → 列番号（1 始まり）
    code_col: Optional[int] = None         # 「店番-担当者コード」が1つの列
    store_col: Optional[int] = None        # 店番と担当者コードが別の列
    staff_col: Optional[int] = None

    def code_text(self) -> str:
        if self.code_col:
            return f"{get_column_letter(self.code_col)}列"
        if self.store_col and self.staff_col:
            return f"店番 {get_column_letter(self.store_col)}列 ＋ 担当者コード {get_column_letter(self.staff_col)}列"
        return "（見つからず）"

    def code_of(self, cells: list[Any]) -> Any:
        def at(c):
            return cells[c - 1] if c and c - 1 < len(cells) else None

        if self.code_col:
            return at(self.code_col)
        if self.store_col and self.staff_col:
            store, staff = at(self.store_col), at(self.staff_col)
            if store is None or staff is None or str(store).strip() == "" or str(staff).strip() == "":
                return None
            return f"{_plain(store)}-{_plain(staff)}"
        return None


def _plain(v: Any) -> str:
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def detect_source_layout(rows: list[SourceRow], max_scan: int = 15) -> Optional[SourceLayout]:
    """元データの先頭から見出しの行を探す。項目の見出しが2つ以上そろう行がなければ None。"""
    best: Optional[SourceLayout] = None
    for src in rows[:max_scan]:
        cols: dict[str, int] = {}
        kinds: dict[str, int] = {}
        for c, v in enumerate(src.cells, start=1):
            kind = _code_kind(v)
            if kind:
                kinds.setdefault(kind, c)
                continue
            key = match_item(v)
            if key and key not in cols:
                cols[key] = c
        if len(cols) < 2 or (best and len(cols) <= len(best.columns)):
            continue
        lay = SourceLayout(src.row_number, cols)
        if "both" in kinds:
            lay.code_col = kinds["both"]
        elif "store" in kinds and "staff" in kinds:
            lay.store_col, lay.staff_col = kinds["store"], kinds["staff"]
        elif "code" in kinds:
            lay.code_col = kinds["code"]
        elif "staff" in kinds:
            lay.code_col = kinds["staff"]
        best = lay
    return best


@dataclass
class AutoSource:
    sheet: str
    header_row: int
    code_column: str
    columns: dict[str, str]
    missing: list[str] = field(default_factory=list)
    code_text: str = ""

    def summary(self) -> str:
        lines = [f"元データ（シート: {self.sheet}）の{self.header_row}行目を見出しとして読み取りました。",
                 f"  店番-担当者コード: {self.code_text or self.code_column + '列'}　データは{self.header_row + 1}行目から"]
        for key, label, _ in ITEMS:
            if key in self.columns:
                lines.append(f"  {label}: {self.columns[key]}列")
        if self.missing:
            lines.append("見つからなかった項目: " + "、".join(self.missing))
        return "\n".join(lines)


def auto_detect_source(path: Path | str, settings: dict[str, Any]) -> AutoSource:
    """元データの見出しの行から、店番-担当者コードの列と各項目の列を探す。"""
    probe = dict(settings, data_start_row=1, code_column="A")
    sheet, rows = read_source_rows(path, probe)
    lay = detect_source_layout(rows)
    if lay is None:
        raise AppError("元データから「売上」「粗利」などの見出しを見つけられませんでした。元データの列は手で入力してください。")
    columns = {k: get_column_letter(c) for k, c in lay.columns.items()}
    missing = [label for key, label, _ in ITEMS if key not in columns]
    code_letter = get_column_letter(lay.code_col or lay.staff_col or 1)
    return AutoSource(sheet, lay.header_row, code_letter, columns, missing, lay.code_text())


# ---------------------------------------------------------------- openpyxl 方式
def _copy_sheet_extras(src, dst) -> None:
    """copy_worksheet が写さない設定をできるだけ写す。"""
    try:
        for cf in src.conditional_formatting:
            for rule in cf.rules:
                dst.conditional_formatting.add(str(cf.sqref), copy.copy(rule))
    except Exception:
        pass
    try:
        for dv in src.data_validations.dataValidation:
            dst.add_data_validation(copy.copy(dv))
    except Exception:
        pass
    try:
        dst.freeze_panes = src.freeze_panes
        dst.sheet_view.showGridLines = src.sheet_view.showGridLines
        dst.sheet_view.zoomScale = src.sheet_view.zoomScale
    except Exception:
        pass
    try:
        if src.print_area:
            dst.print_area = src.print_area
        dst.print_title_rows = src.print_title_rows
        dst.print_title_cols = src.print_title_cols
    except Exception:
        pass


def _top_left_openpyxl(ws, coord: str) -> str:
    for mr in ws.merged_cells.ranges:
        if coord in mr:
            return mr.start_cell.coordinate
    return coord


def _write_openpyxl(path: Path, sheet_name: str, writes, copy_source: str, exists: bool) -> None:
    from openpyxl import load_workbook

    keep_vba = path.suffix.lower() == ".xlsm"
    try:
        wb = load_workbook(path, keep_vba=keep_vba)
    except PermissionError:
        raise FileLockedError(f"「{path.name}」が開かれているため保存できません。\n閉じてから実行してください。")
    if exists:
        ws = wb[sheet_name]
    else:
        src = wb[copy_source]
        ws = wb.copy_worksheet(src)
        ws.title = sheet_name
        _copy_sheet_extras(src, ws)
    for w in writes:
        ws[_top_left_openpyxl(ws, w.cell)].value = w.value
    try:
        wb.calculation.fullCalcOnLoad = True
    except Exception:
        pass

    fd, tmp = tempfile.mkstemp(prefix="~mokuhyo_", suffix=path.suffix, dir=path.parent)
    os.close(fd)
    try:
        wb.save(tmp)
        try:
            os.replace(tmp, path)
        except PermissionError:
            raise FileLockedError(f"「{path.name}」が開かれているため保存できません。\n閉じてから実行してください。")
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


# ---------------------------------------------------------------- Excel 方式
def _write_excel(path: Path, sheet_name: str, writes, copy_source: str, exists: bool) -> None:
    def work(wb):
        if exists:
            sh = wb.sheets[sheet_name]
        else:
            src = wb.sheets[copy_source]
            sh = src.copy(after=wb.sheets[-1], name=sheet_name)
        for w in writes:
            rng = sh.range(w.cell)
            if rng.api.MergeCells:
                rng = rng.merge_area[0]
            rng.value = w.value

    _with_excel(path, work)


def _with_excel(path: Path, work) -> None:
    """Excel 本体を裏で起動してファイルを開き、work(ブック) を実行して保存する。"""
    try:
        import pythoncom

        pythoncom.CoInitialize()
    except Exception:
        pass
    import xlwings as xw

    try:
        app = xw.App(visible=False, add_book=False)
    except Exception as e:
        raise AppError(f"Excel を起動できませんでした。\n（{e}）\n設定で「Excelなし」を選ぶと Excel なしで書き込めます。")
    try:
        app.display_alerts = False
        app.screen_updating = False
        try:
            app.enable_events = False
            app.api.AutomationSecurity = 3  # 開くときにマクロを実行しない（マクロ自体は残る）
        except Exception:
            pass
        wb = app.books.open(str(path), update_links=False, ignore_read_only_recommended=True)
        try:
            if wb.api.ReadOnly:
                raise FileLockedError(
                    f"「{path.name}」が開かれているため保存できません。\nExcelなどでファイルを閉じてから実行してください。"
                )
            work(wb)
            try:
                wb.save()
            except Exception as e:
                raise FileLockedError(
                    f"「{path.name}」を保存できませんでした。開かれている場合は閉じてから実行してください。\n（{e}）"
                )
        finally:
            try:
                wb.close()
            except Exception:
                pass
    finally:
        try:
            app.quit()
        except Exception:
            try:
                app.kill()
            except Exception:
                pass


# ---------------------------------------------------------------- 目標の表をアプリで作成する
# 1か月＝1シート（シート名「2026年12月」）。セル位置は固定。
#   A1 タイトル（担当者の名前）
#   A3:B6 対象年月 / データの日付 / 経過日数 / 残り日数
#   A8:H8 見出し、A9:H15 項目（売上〜買取比率）
#   計算はすべて Excel の数式（目標を書き換えるとその場で再計算される）
GOAL_ITEMS: list[tuple[str, str]] = [(k, label) for k, label, _ in ITEMS if k != "name"]
GOAL_HEADERS = ["項目", "目標", "実績", "達成率", "着地予測", "予測達成率", "残り必要", "1日あたり必要"]
GOAL_HEADER_ROW = 8
GOAL_FIRST_ROW = 9
GOAL_TITLE_CELL = "A1"
GOAL_MONTH_CELL = "B3"
GOAL_DATE_CELL = "B4"
GOAL_ELAPSED_CELL = "B5"
GOAL_REMAIN_CELL = "B6"
GOAL_RATIO_KEY = "buy_ratio"   # 積み上がらない数字（達成率だけ計算）
GOAL_DASH = "－"
GOAL_STATES = {"new_file": "新しいファイルを作成", "new_sheet": "新しい月のシートを作成", "overwrite": "上書き"}


def goal_row(key: str) -> int:
    return GOAL_FIRST_ROW + [k for k, _ in GOAL_ITEMS].index(key)


def goal_actual_cells() -> dict[str, str]:
    """項目 → 実績を書くセル（C列）。"""
    return {k: f"C{goal_row(k)}" for k, _ in GOAL_ITEMS}


def goal_target_cells() -> dict[str, str]:
    """項目 → 目標のセル（B列）。"""
    return {k: f"B{goal_row(k)}" for k, _ in GOAL_ITEMS}


def goal_sheet_name(data_date) -> str:
    return build_sheet_name("{year}年{month}月", data_date.year, data_date.month)


def parse_date(text: Any):
    """「2026/12/14」「2026-12-14」「2026年12月14日」「20261214」を日付にする。"""
    from datetime import date as _date

    if isinstance(text, datetime):
        return text.date()
    if isinstance(text, _date):
        return text
    s = unicodedata.normalize("NFKC", str(text or "")).strip()
    m = (re.fullmatch(r"(\d{4})[/\-.年](\d{1,2})[/\-.月](\d{1,2})日?", s)
         or re.fullmatch(r"(\d{4})(\d{2})(\d{2})", s))
    if not m:
        raise AppError(f"データの日付「{text}」が読めません。2026/12/14 の形で入力してください。")
    try:
        return _date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        raise AppError(f"データの日付「{text}」は存在しない日付です。")


def _goal_formulas(key: str) -> dict[str, str]:
    """項目の行に入れる数式（D〜H列）。"""
    r = goal_row(key)
    t, a = f"B{r}", f"C{r}"
    rate = f'=IF(OR({t}="",{t}=0,{a}=""),"",{a}/{t})'
    if key == GOAL_RATIO_KEY:
        return {"D": rate, "E": GOAL_DASH, "F": GOAL_DASH, "G": GOAL_DASH, "H": GOAL_DASH}
    el, rem, dt = "$B$5", "$B$6", "$B$4"
    return {
        "D": rate,
        "E": f'=IF(OR({a}="",{el}=0),"",{a}/{el}*DAY(EOMONTH({dt},0)))',
        "F": f'=IF(OR({t}="",{t}=0,E{r}=""),"",E{r}/{t})',
        "G": f'=IF({t}="","",MAX({t}-{a},0))',
        "H": f'=IF(OR(G{r}="",{rem}<=0),"",G{r}/{rem})',
    }


def _goal_number_formats(key: str) -> dict[str, str]:
    pct = "0.0%"
    if key == GOAL_RATIO_KEY:
        return {"B": "0.00%", "C": "0.00%", "D": pct}
    return {"B": "#,##0", "C": "#,##0", "D": pct, "E": "#,##0", "F": pct, "G": "#,##0", "H": "#,##0"}


def parse_targets(texts: dict[str, Any]) -> dict[str, Any]:
    """目標の入力（文字）を数値にする。空欄は None。買取比率は「25%」か「25」（→25%）。"""
    result: dict[str, Any] = {}
    for key, label in GOAL_ITEMS:
        raw = texts.get(key)
        if raw is None or str(raw).strip() == "":
            result[key] = None
            continue
        v = to_number(str(raw))
        if not isinstance(v, (int, float)) or isinstance(v, bool):
            raise AppError(f"「{label}」の目標「{raw}」は数字で入力してください（空欄でもかまいません）。")
        if key == GOAL_RATIO_KEY and "%" not in unicodedata.normalize("NFKC", str(raw)) and v >= 1:
            v = v / 100  # 「25」と入れたら 25% とみなす
        result[key] = v
    return result


def _goal_title(name: Any) -> str:
    name = str(name or "").strip()
    return f"目標達成表　{name}" if name else "目標達成表"


def _build_goal_sheet(ws, data_date, name: Any, targets: dict[str, Any]) -> None:
    """openpyxl のシートにアプリの表を作る（実績は書かない）。"""
    from datetime import date as _date

    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    head_fill = PatternFill("solid", fgColor="1F4E78")
    sub_fill = PatternFill("solid", fgColor="DDEBF7")
    goal_fill = PatternFill("solid", fgColor="FFF2CC")
    white = Font(bold=True, color="FFFFFF")
    thin = Side(style="thin", color="A6A6A6")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws[GOAL_TITLE_CELL] = _goal_title(name)
    ws[GOAL_TITLE_CELL].font = Font(bold=True, size=14)

    top = [
        ("対象年月", _date(data_date.year, data_date.month, 1), 'yyyy"年"m"月"'),
        ("データの日付", data_date, "yyyy/m/d"),
        ("経過日数", f"=DAY({GOAL_DATE_CELL})", '0"日"'),
        ("残り日数", f"=DAY(EOMONTH({GOAL_DATE_CELL},0))-{GOAL_ELAPSED_CELL}", '0"日"'),
    ]
    for i, (label, value, fmt) in enumerate(top, start=3):
        a, b = ws.cell(i, 1, label), ws.cell(i, 2, value)
        a.font, a.fill, a.border = Font(bold=True), sub_fill, box
        b.number_format, b.border = fmt, box
        b.alignment = Alignment(horizontal="right")

    for c, h in enumerate(GOAL_HEADERS, start=1):
        cell = ws.cell(GOAL_HEADER_ROW, c, h)
        cell.font, cell.fill, cell.border = white, head_fill, box
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for key, label in GOAL_ITEMS:
        r = goal_row(key)
        ws.cell(r, 1, label).font = Font(bold=True)
        ws.cell(r, 1).fill = sub_fill
        ws.cell(r, 2, targets.get(key)).fill = goal_fill  # 目標（入力欄）
        for col, f in _goal_formulas(key).items():
            ws[f"{col}{r}"] = f
            if f == GOAL_DASH:
                ws[f"{col}{r}"].alignment = Alignment(horizontal="center")
        for col, fmt in _goal_number_formats(key).items():
            ws[f"{col}{r}"].number_format = fmt
        for c in range(1, len(GOAL_HEADERS) + 1):
            ws.cell(r, c).border = box

    last = GOAL_FIRST_ROW + len(GOAL_ITEMS) - 1
    green = PatternFill("solid", fgColor="C6EFCE")
    red = PatternFill("solid", fgColor="FFC7CE")
    for col in ("D", "F"):
        rng = f"{col}{GOAL_FIRST_ROW}:{col}{last}"
        first = f"{col}{GOAL_FIRST_ROW}"
        ws.conditional_formatting.add(rng, FormulaRule(
            formula=[f"AND(ISNUMBER({first}),{first}>=1)"], fill=green, font=Font(color="006100")))
        ws.conditional_formatting.add(rng, FormulaRule(
            formula=[f"AND(ISNUMBER({first}),{first}<0.8)"], fill=red, font=Font(color="9C0006")))

    widths = {"A": 22, "B": 13, "C": 13, "D": 10, "E": 13, "F": 11, "G": 13, "H": 14}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws.row_dimensions[GOAL_HEADER_ROW].height = 30
    ws.freeze_panes = f"A{GOAL_FIRST_ROW}"


def _check_goal_sheet(get, sheet: str) -> None:
    """アプリで作った表か確かめる（違う表の同じセルを上書きしないため）。get(セル) で値を返す。"""
    heads = [get(f"{get_column_letter(c)}{GOAL_HEADER_ROW}") for c in range(1, 4)]
    labels = [get(f"A{goal_row(k)}") for k, _ in GOAL_ITEMS]
    if [str(h or "").strip() for h in heads] != GOAL_HEADERS[:3] or \
            [str(v or "").strip() for v in labels] != [lb for _, lb in GOAL_ITEMS]:
        raise AppError(
            f"シート「{sheet}」はこのアプリで作った目標の表の形ではないため、書き込みを中止しました。\n"
            f"（{GOAL_HEADER_ROW}行目に「項目・目標・実績」、A{GOAL_FIRST_ROW}〜に項目名がある表が対象です）\n"
            "設定の「目標の表をアプリで作成する」をオフにするか、別のファイルを保存先にしてください。"
        )


def goal_table_state(path: Path | str, data_date) -> tuple[str, str]:
    """(状態, シート名) を返す。状態は new_file / new_sheet / overwrite。"""
    path = Path(path)
    name = goal_sheet_name(data_date)
    if not path.exists():
        if path.suffix.lower() != ".xlsx":
            raise AppError("目標の表の保存先は .xlsx のファイル名にしてください。")
        return "new_file", name
    found = find_sheet(list_sheets(path), name)
    return ("overwrite", found) if found else ("new_sheet", name)


def _goal_writes(values: dict[str, Any]) -> list[PlannedWrite]:
    cells = goal_actual_cells()
    return [PlannedWrite(k, label, values.get(k), cells[k]) for k, label in GOAL_ITEMS]


def write_goal_table(
    target_path: Path | str,
    data_date,
    values: dict[str, Any],
    settings: dict[str, Any],
    targets: Optional[dict[str, Any]] = None,
    mode: Optional[str] = None,
) -> WriteResult:
    """アプリで作る目標の表へ書き込む。

    - ファイルがない: 新しいブックを作り、targets（目標）を入れたシートを作る
    - その月のシートがない: 一番右のシートを複製（目標は引き継ぎ、実績と日付は消す）
    - その月のシートがある: 確認なしで実績と日付を上書き
    """
    target_path = Path(target_path)
    data_date = parse_date(data_date)
    state, sheet = goal_table_state(target_path, data_date)
    writes = _goal_writes(values)

    if state == "new_file":
        from openpyxl import Workbook

        target_path.parent.mkdir(parents=True, exist_ok=True)
        wb = Workbook()
        ws = wb.active
        ws.title = sheet
        _build_goal_sheet(ws, data_date, values.get("name"), targets or {})
        for w in writes:
            ws[w.cell] = w.value
        try:
            wb.calculation.fullCalcOnLoad = True
        except Exception:
            pass
        _save_atomic(wb, target_path)
        return WriteResult(sheet, created=True, mode="openpyxl", writes=writes, place=GOAL_STATES[state], goal=True)

    real_mode = resolve_mode(mode or settings.get("write_mode") or "auto")
    check_not_locked(target_path)
    # 書き込む前に、対象のシート（新しい月なら複製元）がアプリの表か確かめる
    names = list_sheets(target_path)
    base = sheet if state == "overwrite" else names[-1]
    _check_goal_sheet_file(target_path, base)
    backup = make_backup(target_path) if settings.get("make_backup", True) else None
    month_first = datetime(data_date.year, data_date.month, 1)
    day = datetime(data_date.year, data_date.month, data_date.day)
    clear = [w.cell for w in writes]
    title = _goal_title(values.get("name"))

    if real_mode == "excel":
        def work(wb):
            if state == "overwrite":
                sh = wb.sheets[sheet]
            else:
                sh = wb.sheets[base].copy(after=wb.sheets[-1], name=sheet)
            for c in clear:
                sh.range(c).value = None
            sh.range(GOAL_MONTH_CELL).value = month_first
            sh.range(GOAL_DATE_CELL).value = day
            if values.get("name"):
                sh.range(GOAL_TITLE_CELL).value = title
            for w in writes:
                sh.range(w.cell).value = w.value

        _with_excel(target_path, work)
    else:
        from openpyxl import load_workbook

        keep_vba = target_path.suffix.lower() == ".xlsm"
        try:
            wb = load_workbook(target_path, keep_vba=keep_vba)
        except PermissionError:
            raise FileLockedError(f"「{target_path.name}」が開かれているため保存できません。\n閉じてから実行してください。")
        if state == "overwrite":
            ws = wb[sheet]
        else:
            src = wb[base]
            ws = wb.copy_worksheet(src)
            ws.title = sheet
            _copy_sheet_extras(src, ws)
        for c in clear:
            ws[c].value = None
        ws[GOAL_MONTH_CELL].value = month_first
        ws[GOAL_DATE_CELL].value = day
        if values.get("name"):
            ws[GOAL_TITLE_CELL].value = title
        for w in writes:
            ws[w.cell].value = w.value
        try:
            wb.calculation.fullCalcOnLoad = True
        except Exception:
            pass
        _save_atomic(wb, target_path)
    return WriteResult(sheet, created=state == "new_sheet", mode=real_mode, backup_path=backup,
                       writes=writes, place=GOAL_STATES[state], goal=True)


def _check_goal_sheet_file(path: Path, sheet: str) -> None:
    from openpyxl import load_workbook

    wb = load_workbook(path, read_only=True)
    try:
        ws = wb[sheet]
        cache: dict[str, Any] = {}
        for row in ws.iter_rows(min_row=GOAL_HEADER_ROW, max_row=GOAL_FIRST_ROW + len(GOAL_ITEMS), max_col=3):
            for c in row:
                if hasattr(c, "coordinate"):
                    cache[c.coordinate] = c.value
        _check_goal_sheet(lambda coord: cache.get(coord), sheet)
    finally:
        wb.close()
