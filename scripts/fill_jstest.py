"""Fill a JavaScript 機能テスト仕様書 workbook without rebuilding its layout."""

import json
import math
import os
import re
import sys
import unicodedata
import zipfile
from copy import copy
from pathlib import Path
from xml.etree import ElementTree

from openpyxl.cell.cell import MergedCell
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.styles.cell_style import StyleArray
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.cell_range import CellRange, MultiCellRange
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl import Workbook, load_workbook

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
SPEC_KEYS = {"template", "output", "sheets"}
REQUIRED_KEYS = ("sheet_name", "url", "name", "summary", "dependency", "dependency_change", "network", "smartphone")
SHEET_KEYS = {*REQUIRED_KEYS, "new", "notice", "items", "features"}
FEATURE_KEYS = {"b", "c", "d", "e", "f"}
ITEM_KEYS = {*FEATURE_KEYS, "no", "section", "remove"}
TEXT_COLUMNS = (("b", 2), ("c", 3), ("d", 4), ("e", 5), ("f", 6))
CHECK_COLUMNS = (7, 8)
SHAPE_TAGS = {"sp", "cxnSp", "grpSp"}


def main() -> None:
    spec = load_spec()
    template = Path(spec["template"]) if spec.get("template") else BUNDLED_TEMPLATE
    editing = template.resolve() != BUNDLED_TEMPLATE.resolve()
    validate_spec(spec, editing)
    if editing:
        import PIL  # noqa: F401  openpyxl silently drops pasted captures without Pillow

        reject_drawn_shapes(template)
    output = Path(spec["output"]) if spec.get("output") else default_output(spec)
    if output.resolve() != template.resolve():
        output = next_available(output)
    if output.resolve() == BUNDLED_TEMPLATE.resolve() or SKILL_DIR in output.resolve().parents:
        raise SystemExit("bundled template must not be overwritten")
    wb = load_workbook(template)
    filled = []
    for index, sheet_spec in enumerate(spec["sheets"]):
        ws = target_sheet(wb, sheet_spec, index, editing)
        if ws in filled:
            raise SystemExit(f"duplicate sheet_name: {ws.title}")
        fill_sheet(ws, sheet_spec, fresh=not editing or bool(sheet_spec.get("new")))
        filled.append(ws)
    save(wb, output)
    sys.stdout.reconfigure(errors="backslashreplace")
    for ws, sheet_spec in zip(filled, spec["sheets"]):
        print(f"{ws.title}\tfeatures={len(sheet_spec['features']) if 'features' in sheet_spec else '-'}")
    print(output)


def save(wb: Workbook, output: Path) -> None:
    """Replace the file only after a complete save, so a failure cannot destroy a filled book."""
    output.parent.mkdir(parents=True, exist_ok=True)
    temporary = output.with_name(f".{output.name}.{os.getpid()}.tmp")
    try:
        wb.save(temporary)
        os.replace(temporary, output)
    except OSError as error:
        raise SystemExit(f"could not save {output} (is it open in Excel?): {error}")
    finally:
        temporary.unlink(missing_ok=True)


def target_sheet(wb: Workbook, spec: dict, index: int, editing: bool) -> Worksheet:
    name = spec.get("sheet_name") or ""
    if index == 0 and not editing:
        return wb.worksheets[0]
    if editing and not spec.get("new"):
        if index == 0 and not name:
            return wb.worksheets[0]
        if name not in wb.sheetnames:
            raise SystemExit(f"sheet not found: {name} (existing: {wb.sheetnames})")
        return wb[name]
    if not name:
        raise SystemExit(f"sheet {index} needs sheet_name")
    if name.casefold() in {title.casefold() for title in wb.sheetnames}:
        raise SystemExit(f"sheet already exists: {name}")
    return add_template_sheet(wb)


def add_template_sheet(wb: Workbook) -> Worksheet:
    """Copy from the bundled file; wb.copy_worksheet would carry over filled text."""
    source = load_workbook(BUNDLED_TEMPLATE).worksheets[0]
    ws = wb.create_sheet()
    for row in source.iter_rows():
        for cell in row:
            target = ws.cell(cell.row, cell.column)
            if not isinstance(cell, MergedCell):
                target.value = cell.value
            copy_style(cell, target)
    for name in ("row_dimensions", "column_dimensions"):
        dimensions = getattr(ws, name)
        for key, dimension in getattr(source, name).items():
            target = copy(dimension)
            target.parent = ws
            target._style = StyleArray()
            copy_style(dimension, target)
            dimensions[key] = target
    for name in ("sheet_format", "sheet_properties", "merged_cells", "page_margins", "page_setup", "print_options"):
        setattr(ws, name, copy(getattr(source, name)))
    for validation in source.data_validations.dataValidation:
        ws.data_validations.append(clone_validation(validation))
    ws.conditional_formatting = source.conditional_formatting
    ws.print_area = source.print_area
    ws.views = source.views
    ws.sheet_view.tabSelected = False
    return ws


def validate_spec(spec: dict, editing: bool) -> None:
    reject_unknown_keys(spec, SPEC_KEYS, "spec")
    if not spec.get("sheets"):
        raise SystemExit("sheets must contain at least one sheet")
    for index, sheet in enumerate(spec["sheets"]):
        reject_unknown_keys(sheet, SHEET_KEYS, f"sheet {index}")
        name = sheet.get("sheet_name") or ""
        if len(name.encode("utf-16-le")) // 2 > 31 or re.search(r"[\\/*?:\[\]]", name):
            raise SystemExit(f"sheet {index} sheet_name must be 31 characters or less without \\ / * ? : [ ]: {name}")
        fresh = not editing or sheet.get("new")
        if fresh:
            require_values(sheet, REQUIRED_KEYS, f"sheet {index}")
            if not isinstance(sheet.get("features"), list):
                raise SystemExit(f"sheet {index} needs features; use [] when there is nothing to add to 1-1")
            if not any(item.get("no") == "1-1" and item.get("e") for item in sheet.get("items", [])):
                raise SystemExit(f"sheet {index} needs item 1-1 with e")
        require_choice(sheet, "network", NETWORKS, index)
        require_choice(sheet, "smartphone", SMARTPHONES, index)
        for item in sheet.get("items", []):
            reject_unknown_keys(item, ITEM_KEYS, f"sheet {index} item")
            require_values(item, ("no", "e") if fresh else ("no",), f"sheet {index} item")
            if item.get("remove") and (fresh or item["no"] == "1-1"):
                raise SystemExit(f"sheet {index} item {item['no']} cannot be removed")
            if item.get("c"):
                raise SystemExit(f"sheet {index} item {item.get('no')} c must stay empty")
        if "features" not in sheet:
            continue
        for feature in sheet["features"]:
            reject_unknown_keys(feature, FEATURE_KEYS, f"sheet {index} feature")
            require_values(feature, ("b", "c", "d", "e"), f"sheet {index} feature")
            action = feature["c"]
            if action not in ACTIONS:
                raise SystemExit(f"sheet {index} unknown action: {action}")


def reject_drawn_shapes(path: Path) -> None:
    """openpyxl keeps pictures but loses frames, arrows and text boxes on save."""
    with zipfile.ZipFile(path) as archive:
        for name in archive.namelist():
            if not re.fullmatch(r"xl/drawings/[^/]+\.xml", name):
                continue
            for element in ElementTree.fromstring(archive.read(name)).iter():
                if element.tag.rpartition("}")[2] in SHAPE_TAGS:
                    raise SystemExit(f"{path.name} has drawn shapes that would be lost; edit it in Excel")


def reject_unknown_keys(values: dict, allowed: set[str], where: str) -> None:
    unknown = values.keys() - allowed
    if unknown:
        raise SystemExit(f"{where} unknown keys: {sorted(unknown)}")


def require_values(values: dict, keys: tuple[str, ...], where: str) -> None:
    missing = [key for key in keys if not values.get(key)]
    if missing:
        raise SystemExit(f"{where} missing: {missing}")


def require_choice(sheet: dict, key: str, allowed: set[str], index: int) -> None:
    if key not in sheet:
        return
    if sheet[key] not in allowed:
        raise SystemExit(f"sheet {index} unknown {key}: {sheet[key]}")


def load_spec() -> dict:
    raw = sys.stdin.buffer.read()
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
    name = re.sub(r'[\\/:*?"<>|\r\n\t]', "・", spec["sheets"][0].get("name") or "機能名")
    return project_root() / f"{name}.jstest.xlsx"


def fill_sheet(ws: Worksheet, spec: dict, fresh: bool) -> None:
    if spec.get("sheet_name"):
        ws.title = spec["sheet_name"]
    rows = index_rows(ws)
    written: set[int] = set()
    write(ws, rows["url"], 1, spec.get("url"), written)
    link = ws.cell(rows["url"], 1).hyperlink
    if spec.get("url") and link:
        link.target, link.location = spec["url"], None
    clear_placeholder_url(ws, rows["url"] + 1)
    write(ws, rows["basic"] - 1, 1, spec.get("notice"), written)
    write(ws, rows["name"], 2, spec.get("name"), written)
    write(ws, rows["summary"], 2, spec.get("summary"), written)
    write(ws, rows["dependency"], 2, spec.get("dependency"), written)
    write(ws, rows["dependency_change"], 2, spec.get("dependency_change"), written)
    write(ws, rows["network"], 2, spec.get("network"), written)
    write(ws, rows["smartphone"], 2, spec.get("smartphone"), written)
    shown: set[int] = set()
    removed: set[int] = set()
    for item in spec.get("items", []):
        row = find_item_row(ws, rows["basic"], rows["feature_title"], item)
        if row is None:
            raise SystemExit(f"item not found: {item}")
        if row in shown | removed:
            raise SystemExit(f"item given twice: {item['no']}")
        before = row_content(ws, row)
        if item.get("remove"):
            restore_template_row(ws, row, item)
            removed.add(row)
            written.add(row)
        else:
            for key, column in TEXT_COLUMNS:
                if key in item:
                    write(ws, row, column, item[key], written)
            shown.add(row)
        if row_content(ws, row) != before:
            for column in CHECK_COLUMNS:
                ws.cell(row, column).value = None
    if "features" in spec:
        resize_features(ws, spec["features"])
        start, capture = feature_bounds(ws)
        written.update(range(start, capture))
    if "items" in spec:
        update_folding(ws, shown, removed, fresh)
    for row in written:
        fit_row_height(ws, row)


def restore_template_row(ws: Worksheet, row: int, item: dict) -> None:
    template = load_workbook(BUNDLED_TEMPLATE).worksheets[0]
    rows = index_rows(template)
    source = find_item_row(template, rows["basic"], rows["feature_title"], item)
    for _, column in TEXT_COLUMNS:
        ws.cell(row, column).value = template.cell(source, column).value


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


def update_folding(ws: Worksheet, shown: set[int], removed: set[int], fresh: bool) -> None:
    """A new sheet shows only the written optional rows; an edit leaves the other rows as they are."""
    for details in outline_groups(ws):
        for row in details:
            if row in shown:
                ws.row_dimensions[row].hidden = False
            elif fresh or row in removed:
                ws.row_dimensions[row].hidden = True
        collapsed = all(ws.row_dimensions[row].hidden for row in details)
        ws.row_dimensions[details[-1] + 1].collapsed = collapsed


def outline_groups(ws: Worksheet) -> list[list[int]]:
    groups: list[list[int]] = [[]]
    for row in range(1, ws.max_row + 1):
        if ws.row_dimensions[row].outlineLevel:
            groups[-1].append(row)
        elif groups[-1]:
            groups.append([])
    return [group for group in groups if group]


def write(ws: Worksheet, row: int, column: int, value, written: set[int] | None = None) -> None:
    if value is None:
        return
    ws.cell(row, column).value = value
    if written is not None:
        written.add(row)


def row_content(ws: Worksheet, row: int) -> tuple:
    """What a tester's check covers: name, action, steps and expected result, not the remarks."""
    return tuple(ws.cell(row, column).value or "" for column in range(2, 6))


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
    features = features or [{}]  # the layout needs one row; it stays blank
    start, capture = feature_bounds(ws)
    current = capture - start
    delta = len(features) - current
    previous = [[ws.cell(row, column).value for column in range(1, 9)] for row in range(start, capture)]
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
        shift_images(ws, first_moved, delta)
        if delta > 0:
            source = start + current - 1
            for row in range(capture, capture + delta):
                copy_row_style(ws, source, row)
    start, capture = feature_bounds(ws)
    for offset, feature in enumerate(features):
        row = start + offset
        ws.cell(row, 1).value = f"10-{offset + 1}"
        for key, column in TEXT_COLUMNS:
            ws.cell(row, column).value = feature.get(key)
        for column in CHECK_COLUMNS:
            ws.cell(row, column).value = None
    keep_remarks_and_checks(ws, start, features, previous)
    retarget_feature_validations(ws, start, start + len(features) - 1)
    retarget_feature_formatting(ws, start, start + len(features) - 1)
    resize_print_area(ws, capture + 1, delta)


def keep_remarks_and_checks(ws: Worksheet, start: int, features: list, previous: list) -> None:
    """Unchanged rows keep both; a reworded row with the same name keeps only its remark."""
    reworded = []
    for row, feature in enumerate(features, start):
        same = next((old for old in previous if tuple(value or "" for value in old[1:5]) == row_content(ws, row)), None)
        if same is None:
            reworded.append((row, feature))
            continue
        previous.remove(same)
        for column in CHECK_COLUMNS:
            ws.cell(row, column).value = same[column - 1]
        if "f" not in feature:
            ws.cell(row, 6).value = same[5]
    for row, feature in reworded:
        same = next((old for old in previous if old[1] and old[1] == feature.get("b")), None)
        if same is not None:
            previous.remove(same)
            if "f" not in feature:
                ws.cell(row, 6).value = same[5]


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


def shift_images(ws: Worksheet, first_moved: int, delta: int) -> None:
    for image in ws._images:
        start = getattr(image.anchor, "_from", None)
        if start is None or start.row + 1 < first_moved:
            continue
        start.row += delta
        end = getattr(image.anchor, "to", None)
        if end is not None:
            end.row += delta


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
        copy_style(ws.cell(source, column), ws.cell(target, column))


def copy_style(source, target) -> None:
    if source.has_style:
        target.font = copy(source.font)
        target.border = copy(source.border)
        target.fill = copy(source.fill)
        target.alignment = copy(source.alignment)
        target.number_format = source.number_format
        target.protection = copy(source.protection)


def retarget_feature_validations(ws: Worksheet, start: int, end: int) -> None:
    for validation in ws.data_validations.dataValidation:
        changed = False
        updated: list[CellRange] = []
        for cell_range in validation.sqref.ranges:
            if (
                cell_range.min_col == cell_range.max_col
                and cell_range.min_col in FEATURE_VALIDATION_COLUMNS
                and cell_range.min_row >= start - 1
                and cell_range.max_row >= start
            ):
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


def retarget_feature_formatting(ws: Worksheet, start: int, end: int) -> None:
    updated = ConditionalFormattingList()
    for formatting in ws.conditional_formatting:
        ranges = [
            CellRange(min_col=item.min_col, min_row=start, max_col=item.max_col, max_row=end)
            if item.min_row == start
            else item
            for item in formatting.sqref.ranges
        ]
        for rule in formatting.rules:
            updated.add(" ".join(str(item) for item in ranges), rule)
    ws.conditional_formatting = updated


def resize_print_area(ws: Worksheet, last_row: int, delta: int) -> None:
    if len(ws._print_area.ranges) != 1:
        return
    area = CellRange(str(next(iter(ws._print_area.ranges))))
    area.max_row = max(area.max_row + delta, last_row)
    ws.print_area = area.coord


if __name__ == "__main__":
    main()
