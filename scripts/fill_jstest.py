"""Fill a JavaScript 機能テスト仕様書 workbook without rebuilding its layout."""

import json
import math
import shutil
import sys
import unicodedata
from copy import copy
from pathlib import Path

from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.cell_range import CellRange, MultiCellRange
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl import load_workbook

PLACEHOLDER_URL = "検品対象ページの URL を記載"
FEATURE_VALIDATION_COLUMNS = {1, 3, 7, 8}
SKILL_DIR = Path(__file__).resolve().parent.parent
BUNDLED_TEMPLATE = SKILL_DIR / "機能名.jstest.xlsx"
NETWORKS = {"× 通信なし", "○ 通信あり"}
SMARTPHONES = {"RWD対応", "○ 対応あり", "× 対応なし"}
ACTIONS = {
    "5秒以上継続するアニメーション",
    "一定間隔で繰り返し実行",
    "シングルポイントジェスチャー（軌跡ベースではない）",
    "上記以外のポインタ操作",
    "文字キーショートカットキー",
    "文字キー以外のキーボード操作",
    "ダウンイベント",
    "デバイスの動き",
    "その他",
}


def main() -> None:
    spec = load_spec()
    validate_spec(spec)
    template = Path(spec["template"]) if spec.get("template") else BUNDLED_TEMPLATE
    output = Path(spec["output"]) if spec.get("output") else default_output(spec)
    if output.resolve() != template.resolve():
        output = next_available(output)
    if output.resolve() == BUNDLED_TEMPLATE.resolve() or SKILL_DIR in output.resolve().parents:
        raise SystemExit("bundled template must not be overwritten")
    if output.resolve() != template.resolve():
        output.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(template, output)
    wb = load_workbook(output)
    blank = None
    validations = snapshot_validations(wb.active)
    if len(spec["sheets"]) > 1:
        blank = wb.copy_worksheet(wb.active)
        blank.title = "_blank"
    for index, sheet_spec in enumerate(spec["sheets"]):
        title = sheet_spec.get("sheet_name")
        if title and title in wb.sheetnames:
            ws = wb[title]
        elif index == 0:
            ws = wb.worksheets[0]
        else:
            ws = wb.copy_worksheet(blank)
            replace_validations(ws, validations)
        fill_sheet(ws, sheet_spec)
    if blank is not None:
        wb.remove(blank)
    wb.save(output)
    print(output)


def validate_spec(spec: dict) -> None:
    for index, sheet in enumerate(spec.get("sheets", [])):
        require_choice(sheet, "network", NETWORKS, index)
        require_choice(sheet, "smartphone", SMARTPHONES, index)
        for item in sheet.get("items", []):
            if item.get("c"):
                raise SystemExit(f"sheet {index} item {item.get('no')} c must stay empty")
        if "features" not in sheet:
            continue
        for feature in sheet["features"]:
            action = feature.get("c")
            if action not in ACTIONS:
                raise SystemExit(f"sheet {index} unknown action: {action}")


def require_choice(sheet: dict, key: str, allowed: set[str], index: int) -> None:
    if key not in sheet:
        return
    if sheet[key] not in allowed:
        raise SystemExit(f"sheet {index} unknown {key}: {sheet[key]}")


def load_spec() -> dict:
    if len(sys.argv) > 1 and sys.argv[1].strip():
        return json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"))
    raw = sys.stdin.read()
    if not raw.strip():
        raise SystemExit("JSON がありません")
    return json.loads(raw)


def project_root() -> Path:
    start = Path.cwd().resolve()
    for directory in [start, *start.parents]:
        if (directory / ".git").exists():
            return directory
    return start


def next_available(path: Path) -> Path:
    if not path.exists():
        return path
    suffix = ".jstest.xlsx"
    stem = path.name[: -len(suffix)] if path.name.endswith(suffix) else path.stem
    ext = suffix if path.name.endswith(suffix) else path.suffix
    number = 2
    while True:
        candidate = path.with_name(f"{stem}（{number}）{ext}")
        if not candidate.exists():
            return candidate
        number += 1


def default_output(spec: dict) -> Path:
    name = spec["sheets"][0].get("name") or "機能名"
    return project_root() / f"{name}.jstest.xlsx"


def fill_sheet(ws: Worksheet, spec: dict) -> None:
    if spec.get("sheet_name"):
        ws.title = spec["sheet_name"][:31]
    rows = index_rows(ws)
    written: set[int] = set()
    write(ws, rows["url"], 1, spec.get("url"), written)
    clear_placeholder_url(ws, rows["url"] + 1)
    if spec.get("notice"):
        write(ws, rows["basic"] - 1, 1, spec["notice"], written)
    write(ws, rows["name"], 2, spec.get("name"), written)
    write(ws, rows["summary"], 2, spec.get("summary"), written)
    write(ws, rows["dependency"], 2, spec.get("dependency"), written)
    write(ws, rows["dependency_change"], 2, spec.get("dependency_change"), written)
    write(ws, rows["network"], 2, spec.get("network"), written)
    write(ws, rows["smartphone"], 2, spec.get("smartphone"), written)
    for item in spec.get("items", []):
        row = find_item_row(ws, rows["basic"], rows["feature_title"], item)
        if row is None:
            raise SystemExit(f"item not found: {item}")
        for key, column in (("b", 2), ("c", 3), ("d", 4), ("e", 5), ("f", 6)):
            if key in item:
                write(ws, row, column, item[key], written)
    if "features" in spec:
        resize_features(ws, spec["features"])
        start, capture = feature_bounds(ws)
        written.update(range(start, capture))
    if "items" in spec:
        fold_unrelated_groups(ws, spec["items"])
    for row in written:
        fit_row_height(ws, row)
    print(f"{ws.title}\tfeatures={len(spec['features']) if 'features' in spec else '-'}")


def index_rows(ws: Worksheet) -> dict:
    found = {}
    for row in range(1, ws.max_row + 1):
        value = ws.cell(row, 1).value
        if value == "対象ページ":
            found["url"] = row + 1
        elif value == "基本情報":
            found["basic"] = row
        elif value == "機能名":
            found["name"] = row
        elif value == "機能概要":
            found["summary"] = row
        elif value == "依存スクリプト":
            found["dependency"] = row
        elif value == "依存スクリプトの改変":
            found["dependency_change"] = row
        elif isinstance(value, str) and value.startswith("外部ファイル"):
            found["network"] = row
        elif isinstance(value, str) and value.startswith("スマートフォン"):
            found["smartphone"] = row
        elif value == "機能固有項目":
            found["feature_title"] = row
        elif value == "10-1":
            found["feature_start"] = row
        elif isinstance(value, str) and value.startswith("キャプチャ"):
            found["capture"] = row
            break
    missing = {"url", "basic", "name", "summary", "dependency", "dependency_change", "network", "smartphone", "feature_title", "feature_start", "capture"} - found.keys()
    if missing:
        raise SystemExit(f"template rows missing: {sorted(missing)}")
    return found


def clear_placeholder_url(ws: Worksheet, row: int) -> None:
    cell = ws.cell(row, 1)
    if cell.value == PLACEHOLDER_URL:
        cell.value = None


def find_item_row(ws: Worksheet, basic_row: int, feature_title: int, item: dict) -> int | None:
    section = None
    for row in range(basic_row, feature_title):
        label = ws.cell(row, 2).value
        number = ws.cell(row, 1).value
        if label and not isinstance(number, str):
            section = label
        elif isinstance(number, str) and number.startswith("選択項目"):
            section = None
        if number == item["no"] and (not item.get("section") or section == item["section"]):
            return row
    return None


def fold_unrelated_groups(ws: Worksheet, items: list) -> None:
    expand = sections_to_expand(items)
    for header, details in outline_groups(ws):
        collapsed = header not in expand
        for row in details:
            ws.row_dimensions[row].hidden = collapsed
        ws.row_dimensions[details[-1] + 1].collapsed = collapsed


def sections_to_expand(items: list) -> set[str]:
    by_number = {
        "4-1": "画面遷移",
        "4-2": "画面遷移",
        "4-3": "画面遷移",
        "4-4": "画面遷移",
        "5-1": "更新",
        "6-1": "キャッシュ",
        "6-2": "キャッシュ",
        "7-1": "プログラム終了時のチェック",
        "8-1": "障害時チェック",
    }
    names = set()
    for item in items:
        number = item.get("no")
        if number in ("9-1", "9-2"):
            names.add(item.get("section") or "アクセシビリティ")
        elif number in by_number:
            names.add(by_number[number])
    return names


def outline_groups(ws: Worksheet) -> list[tuple[str, list[int]]]:
    groups = []
    header = None
    details: list[int] = []
    for row in range(1, ws.max_row + 1):
        level = ws.row_dimensions[row].outlineLevel or 0
        if level:
            details.append(row)
            continue
        if details and header:
            groups.append((header, details))
        label = ws.cell(row, 2).value
        header = label if isinstance(label, str) else None
        details = []
    if details and header:
        groups.append((header, details))
    return groups


def write(ws: Worksheet, row: int, column: int, value, written: set[int] | None = None) -> None:
    if value is None:
        return
    ws.cell(row, column).value = value
    if written is not None:
        written.add(row)


def fit_row_height(ws: Worksheet, row: int) -> None:
    line_count = 1
    font_size = 8.0
    for column in range(1, 9):
        cell = ws.cell(row, column)
        if isinstance(cell, MergedCell) or not isinstance(cell.value, str) or cell.value == "":
            continue
        size = cell.font.size or 8
        font_size = max(font_size, size)
        line_count = max(line_count, wrapped_lines(cell.value, merged_width(ws, row, column), size))
    line_height = font_size * 1.5
    ws.row_dimensions[row].height = line_count * line_height + 2


def merged_width(ws: Worksheet, row: int, column: int) -> float:
    for merged in ws.merged_cells.ranges:
        if merged.min_row <= row <= merged.max_row and merged.min_col <= column <= merged.max_col:
            return sum(column_width(ws, index) for index in range(merged.min_col, merged.max_col + 1))
    return column_width(ws, column)


def column_width(ws: Worksheet, column: int) -> float:
    return ws.column_dimensions[get_column_letter(column)].width or 8.89


def wrapped_lines(text: str, width: float, font_size: float) -> int:
    pixels = max(1, excel_pixels(width) - 8)
    halfwidth = font_size * 96 / 72 / 2
    capacity = max(1, pixels / halfwidth * 0.9)
    count = 0
    for paragraph in text.split("\n"):
        if paragraph == "":
            count += 1
            continue
        units = 0
        for character in paragraph:
            units += 2 if unicodedata.east_asian_width(character) in {"F", "W"} else 1
        count += max(1, math.ceil(units / capacity))
    return max(1, count)


def excel_pixels(width: float) -> float:
    return ((256 * width + int(128 / 7)) / 256) * 7


def resize_features(ws: Worksheet, features: list) -> None:
    if not features:
        raise SystemExit("features must contain at least one item")
    start, capture = feature_bounds(ws)
    current = capture - start
    delta = len(features) - current
    if delta != 0:
        if delta > 0:
            first_moved = capture
            ws.insert_rows(first_moved, delta)
        else:
            first_deleted = start + len(features)
            ws.delete_rows(first_deleted, -delta)
            first_moved = first_deleted - delta
        shift_row_dimensions(ws, first_moved, delta)
        shift_merges(ws, first_moved, delta)
        if delta > 0:
            source = start + current - 1
            for row in range(capture, capture + delta):
                copy_row_style(ws, source, row)
    start, capture = feature_bounds(ws)
    for offset, feature in enumerate(features):
        row = start + offset
        ws.cell(row, 1).value = f"10-{offset + 1}"
        for key, column in (("b", 2), ("c", 3), ("d", 4), ("e", 5), ("f", 6)):
            ws.cell(row, column).value = feature.get(key)
    retarget_feature_validations(ws, start, start + len(features) - 1)


def feature_bounds(ws: Worksheet) -> tuple[int, int]:
    start = None
    capture = None
    for row in range(1, ws.max_row + 1):
        value = ws.cell(row, 1).value
        if value == "10-1" and start is None:
            start = row
        elif isinstance(value, str) and value.startswith("キャプチャ"):
            capture = row
            break
    if start is None or capture is None or capture <= start:
        raise SystemExit("feature rows not found")
    return start, capture


def shift_row_dimensions(ws: Worksheet, first_moved: int, delta: int) -> None:
    discard_from = first_moved + delta if delta < 0 else None
    moving = []
    for index in list(ws.row_dimensions.keys()):
        if discard_from is not None and discard_from <= index < first_moved:
            del ws.row_dimensions[index]
        elif index >= first_moved:
            moving.append(ws.row_dimensions[index])
            del ws.row_dimensions[index]
    for dimension in moving:
        dimension.index += delta
        ws.row_dimensions[dimension.index] = dimension


def shift_merges(ws: Worksheet, first_moved: int, delta: int) -> None:
    updated = []
    for cell_range in ws.merged_cells.ranges:
        cell_range = CellRange(str(cell_range))
        if delta < 0 and cell_range.min_row >= first_moved + delta and cell_range.max_row < first_moved:
            continue
        if cell_range.min_row >= first_moved:
            cell_range = CellRange(
                min_col=cell_range.min_col,
                min_row=cell_range.min_row + delta,
                max_col=cell_range.max_col,
                max_row=cell_range.max_row + delta,
            )
        updated.append(cell_range)
    ws.merged_cells = MultiCellRange(updated)


def snapshot_validations(ws: Worksheet) -> list:
    return [clone_validation(item) for item in ws.data_validations.dataValidation]


def replace_validations(ws: Worksheet, validations: list) -> None:
    ws.data_validations.dataValidation = []
    for item in validations:
        ws.data_validations.append(clone_validation(item))


def clone_validation(source: DataValidation) -> DataValidation:
    return DataValidation(
        type=source.type,
        formula1=source.formula1,
        formula2=source.formula2,
        showErrorMessage=source.showErrorMessage,
        showInputMessage=source.showInputMessage,
        showDropDown=source.showDropDown,
        allowBlank=source.allowBlank,
        sqref=str(source.sqref),
        promptTitle=source.promptTitle,
        errorStyle=source.errorStyle,
        error=source.error,
        prompt=source.prompt,
        errorTitle=source.errorTitle,
        imeMode=source.imeMode,
        operator=source.operator,
    )


def copy_row_style(ws: Worksheet, source: int, target: int) -> None:
    ws.row_dimensions[target].height = ws.row_dimensions[source].height
    for column in range(1, 9):
        src = ws.cell(source, column)
        dst = ws.cell(target, column)
        if src.has_style:
            dst.font = copy(src.font)
            dst.border = copy(src.border)
            dst.fill = copy(src.fill)
            dst.alignment = copy(src.alignment)
            dst.number_format = src.number_format
            dst.protection = copy(src.protection)


def retarget_feature_validations(ws: Worksheet, start: int, end: int) -> None:
    _, capture = feature_bounds(ws)
    for validation in ws.data_validations.dataValidation:
        changed = False
        updated: list[CellRange] = []
        for cell_range in validation.sqref.ranges:
            if is_feature_validation(cell_range, start, capture):
                cell_range = CellRange(
                    min_col=cell_range.min_col,
                    min_row=start,
                    max_col=cell_range.max_col,
                    max_row=end,
                )
                changed = True
            updated.append(cell_range)
        if changed:
            validation.sqref = " ".join(str(cell_range) for cell_range in updated)


def is_feature_validation(cell_range: CellRange, start: int, capture: int) -> bool:
    return (
        cell_range.min_col == cell_range.max_col
        and cell_range.min_col in FEATURE_VALIDATION_COLUMNS
        and cell_range.min_row >= start - 1
        and cell_range.max_row >= start
        and cell_range.max_row < capture + 8
    )


if __name__ == "__main__":
    main()
