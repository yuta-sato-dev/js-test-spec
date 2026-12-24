"""python3 scripts/test_fill_jstest.py"""

import json
import os
import subprocess
import sys
import tempfile
import unittest
import warnings
import zipfile
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.drawing.image import Image
from PIL import Image as Picture

import fill_jstest

SCRIPT = Path(__file__).resolve().parent / "fill_jstest.py"
TEMPLATE = SCRIPT.parent.parent / "機能名.jstest.xlsx"


def sheet(name: str, /, **overrides) -> dict:
    return {
        "sheet_name": name,
        "url": "https://example.com/",
        "name": "開閉メニュー",
        "summary": f"{name}の概要",
        "dependency": "なし",
        "dependency_change": "なし",
        "network": "× 通信なし",
        "smartphone": "RWD対応",
        "items": [{"no": "1-1", "e": "閉じていること。"}],
        "features": [{"b": "開く", "c": "その他", "d": "・押す", "e": "開くこと。"}],
        **overrides,
    }


def features(*names) -> list:
    return [{"b": name, "c": "その他", "d": "・押す", "e": f"{name}こと。"} for name in names]


def row_of(ws, number: str) -> int:
    return next(row for row in range(1, ws.max_row + 1) if ws.cell(row, 1).value == number)


class FillJstestTest(unittest.TestCase):
    def setUp(self):
        warnings.simplefilter("ignore")
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.directory = Path(temporary.name)

    def run_script(self, *sheets, path=None, encoding="utf-8"):
        spec = {"sheets": list(sheets)}
        if path:
            spec["template"] = spec["output"] = str(path)
        return subprocess.run(
            [sys.executable, "-B", str(SCRIPT)],
            input=json.dumps(spec, ensure_ascii=False).encode("utf-8"),
            capture_output=True,
            cwd=self.directory,
            env={**os.environ, "PYTHONIOENCODING": encoding},
        )

    def fill(self, *sheets, path=None, encoding="utf-8") -> Path:
        result = self.run_script(*sheets, path=path, encoding=encoding)
        self.assertEqual(result.returncode, 0, result.stderr.decode(encoding, "replace"))
        return Path(result.stdout.decode(encoding).strip().splitlines()[-1])

    def assert_rejected(self, *sheets, path=None):
        before = path.read_bytes() if path else None
        self.assertNotEqual(self.run_script(*sheets, path=path).returncode, 0)
        if path:
            self.assertEqual(path.read_bytes(), before)
        else:
            self.assertEqual(list(self.directory.iterdir()), [])

    def test_reads_utf8_json_when_the_locale_is_cp932(self):
        path = self.fill(sheet("pc_1"), encoding="cp932")
        self.assertEqual(load_workbook(path)["pc_1"]["B6"].value, "開閉メニュー")

    def test_unknown_sheet_name_does_not_overwrite_a_filled_book(self):
        path = self.fill(sheet("pc_1"))
        self.assert_rejected(sheet("typo_1"), path=path)

    def test_duplicate_sheet_names_are_rejected(self):
        self.assert_rejected(sheet("pc_1"), sheet("pc_1"))
        long_name = "あ" * 31
        path = self.fill(sheet(long_name))
        self.assert_rejected(sheet(long_name + "別"), path=path)
        path.unlink()
        self.assert_rejected(sheet("開閉/切替_1"))
        path = self.fill(sheet("pc_1"))
        self.assert_rejected(sheet("pc_1"), sheet("pc_1"), path=path)
        self.assert_rejected(sheet("PC_1", new=True), path=path)

    def test_named_sheet_is_updated_in_place(self):
        path = self.fill(sheet("pc_1"), sheet("sp_1"))
        self.fill(sheet("sp_1", summary="直した概要"), path=path)
        wb = load_workbook(path)
        self.assertEqual(wb.sheetnames, ["pc_1", "sp_1"])
        self.assertEqual(wb["pc_1"]["B7"].value, "pc_1の概要")
        self.assertEqual(wb["sp_1"]["B7"].value, "直した概要")

    def test_empty_strings_clear_removed_text(self):
        extra = [{"no": "1-1", "e": "閉じていること。"}, {"no": "2-1", "e": "不要な確認。"}]
        path = self.fill(sheet("pc_1", notice="注記", items=extra))
        self.fill(sheet("pc_1", notice="", items=[{"no": "2-1", "e": ""}]), path=path)
        ws = load_workbook(path)["pc_1"]
        self.assertFalse(ws.cell(row_of(ws, "2-1"), 5).value)
        self.assertFalse(ws.cell(row_of(ws, "基本情報") - 1, 1).value)

    def test_added_sheet_starts_from_the_bundled_template(self):
        only_pc = [{"no": "1-1", "e": "閉じていること。"}, {"no": "2-1", "e": "PCだけの確認。"}]
        path = self.fill(sheet("pc_1", items=only_pc))
        self.fill(sheet("sp_1", new=True), path=path)
        wb = load_workbook(path)
        self.assertEqual(wb.sheetnames, ["pc_1", "sp_1"])
        self.assertEqual(wb["pc_1"].cell(row_of(wb["pc_1"], "2-1"), 5).value, "PCだけの確認。")
        ws = wb["sp_1"]
        self.assertIsNone(ws.cell(row_of(ws, "2-1"), 5).value)
        self.assertEqual(ws["B7"].value, "sp_1の概要")

    def test_added_sheet_keeps_the_template_layout(self):
        path = self.fill(sheet("pc_1"), sheet("sp_1"))
        ws = load_workbook(path)["sp_1"]
        template = load_workbook(TEMPLATE).worksheets[0]
        for row in range(1, row_of(template, "10-1") + 1):
            self.assertEqual(ws.row_dimensions[row].outlineLevel, template.row_dimensions[row].outlineLevel)
            for column in range(1, 9):
                actual, expected = ws.cell(row, column), template.cell(row, column)
                for style in ("font", "fill", "border", "alignment", "number_format", "protection"):
                    self.assertEqual(repr(getattr(actual, style)), repr(getattr(expected, style)), actual.coordinate)
        for key, dimension in template.column_dimensions.items():
            self.assertEqual(ws.column_dimensions[key].width, dimension.width)
        self.assertEqual(len(ws.merged_cells.ranges), len(template.merged_cells.ranges))
        self.assertEqual(
            len(ws.data_validations.dataValidation),
            len(template.data_validations.dataValidation),
        )
        for ws_or_template in (ws, template):
            self.assertEqual(ws_or_template.sheet_view.zoomScale, 110)
            self.assertFalse(ws_or_template.sheet_view.showGridLines)
        self.assertFalse(ws.sheet_view.tabSelected)
        self.assertEqual(len(ws.conditional_formatting), len(template.conditional_formatting))
        fills = [
            {str(cf.sqref): repr(cf.rules[0].dxf) for cf in book.conditional_formatting} for book in (ws, template)
        ]
        self.assertEqual(fills[0]["B6:B11"], fills[1]["B6:B11"])

    def test_print_area_and_blank_highlight_follow_the_feature_rows(self):
        for count in (1, 5, 8):
            names = [f"操作{index}" for index in range(count)]
            path = self.fill(sheet("pc_1", features=features(*names)), sheet("sp_1", features=features(*names)))
            for ws in load_workbook(path):
                start, last = row_of(ws, "10-1"), row_of(ws, f"10-{count}")
                capture = row_of(ws, "キャプチャ（画像・説明）")
                self.assertEqual(ws.print_area, f"'{ws.title}'!$A$1:$H${capture + 1}")
                ranges = {str(cf.sqref) for cf in ws.conditional_formatting}
                self.assertIn(f"B{start}:E{last}", ranges)
                self.assertTrue({f"G{start}:G{last}", f"G{start}"} & ranges)

    def test_checks_follow_unchanged_features_only(self):
        path = self.fill(sheet("pc_1", features=features("開く", "閉じる")))
        wb = load_workbook(path)
        ws = wb["pc_1"]
        for number in ("1-1", "10-1", "10-2"):
            ws.cell(row_of(ws, number), 7).value = f"{number} OK"
        wb.save(path)
        self.fill(sheet("pc_1", features=features("追加", "閉じる", "開き直す")), path=path)
        ws = load_workbook(path)["pc_1"]
        checks = {number: ws.cell(row_of(ws, number), 7).value for number in ("1-1", "10-1", "10-2", "10-3")}
        self.assertEqual(checks, {"1-1": "1-1 OK", "10-1": None, "10-2": "10-2 OK", "10-3": None})
        self.fill(sheet("pc_1", items=[{"no": "1-1", "e": "別の結果。"}]), path=path)
        ws = load_workbook(path)["pc_1"]
        self.assertIsNone(ws.cell(row_of(ws, "1-1"), 7).value)

    def test_captures_move_with_the_capture_row(self):
        path = self.fill(sheet("pc_1", features=features("開く", "閉じる")))
        picture = self.directory / "capture.png"
        Picture.new("RGB", (8, 8)).save(picture)
        wb = load_workbook(path)
        ws = wb["pc_1"]
        ws.add_image(Image(str(picture)), f"A{row_of(ws, 'キャプチャ（画像・説明）') + 1}")
        wb.save(path)
        for count in (6, 1):
            self.fill(sheet("pc_1", features=features(*map(str, range(count)))), path=path)
            ws = load_workbook(path)["pc_1"]
            self.assertEqual(
                [image.anchor._from.row + 1 for image in ws._images], [row_of(ws, "キャプチャ（画像・説明）") + 1]
            )

    def test_books_with_drawn_shapes_are_left_untouched(self):
        path = self.fill(sheet("pc_1"))
        picture = self.directory / "capture.png"
        Picture.new("RGB", (8, 8)).save(picture)
        wb = load_workbook(path)
        wb["pc_1"].add_image(Image(str(picture)), "A52")
        wb.save(path)
        self.fill(sheet("pc_1"), path=path)
        with zipfile.ZipFile(path) as archive:
            parts = {name: archive.read(name) for name in archive.namelist()}
        for tag in ("sp", "cxnSp", "grpSp"):
            shape = (
                '<x:twoCellAnchor xmlns:x="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">'
                f"<x:{tag}/></x:twoCellAnchor>"
            ).encode()
            with zipfile.ZipFile(path, "w") as archive:
                for name, data in parts.items():
                    if name == "xl/drawings/drawing1.xml":
                        end = data.rindex(b"</")
                        data = data[:end] + shape + data[end:]
                    archive.writestr(name, data)
            self.assert_rejected(sheet("pc_1"), path=path)

    def test_unknown_keys_and_missing_values_are_rejected(self):
        self.assert_rejected(sheet("pc_1", sumary="打ち間違い"))
        self.assert_rejected(sheet("pc_1", summary=""))
        self.assert_rejected(sheet("pc_1", items=[]))
        self.assert_rejected(sheet("pc_1", items=[{"no": "1-1", "e": "x", "g": "OK"}]))
        without_features = sheet("pc_1")
        del without_features["features"]
        self.assert_rejected(without_features)
        self.assert_rejected(sheet("pc_1", items=[{"no": "1-1", "e": "x"}, {"no": "5-1"}]))
        self.assert_rejected(sheet("pc_1", items=[{"no": "1-1", "e": "x"}, {"no": "1-1", "e": ""}]))
        self.assert_rejected(sheet("pc_1", items=[{"no": "1-1", "e": "x"}, {"no": "1-1", "remove": True}]))
        self.assert_rejected(sheet("pc_1", features=[{"b": "開く", "c": "その他", "d": "・押す"}]))
        self.assert_rejected()
        path = self.fill(sheet("pc_1"))
        self.assert_rejected({"sheet_name": "sp_1", "new": True}, path=path)
        self.fill({"sheet_name": "pc_1", "summary": "概要だけ直す"}, path=path)

    def test_characters_not_allowed_in_file_names_are_replaced(self):
        path = self.fill(sheet("pc_1", name='開閉/切替: "メニュー"'))
        self.assertEqual(path.parent, self.directory.resolve())
        self.assertEqual(path.name, "開閉・切替・ ・メニュー・.jstest.xlsx")
        self.assertEqual(load_workbook(path)["pc_1"]["B6"].value, '開閉/切替: "メニュー"')

    def test_features_may_be_empty(self):
        path = self.fill(sheet("pc_1", features=[]))
        ws = load_workbook(path)["pc_1"]
        row = row_of(ws, "10-1")
        self.assertEqual([ws.cell(row, column).value for column in range(2, 9)], [None] * 7)
        self.assertEqual(row_of(ws, "キャプチャ（画像・説明）"), row + 1)

    def test_failed_save_keeps_the_original(self):
        class BrokenBook:
            def save(self, path):
                Path(path).write_bytes(b"partial")
                raise OSError("disk full")

        path = self.directory / "book.jstest.xlsx"
        path.write_bytes(b"original")
        with self.assertRaises(SystemExit):
            fill_jstest.save(BrokenBook(), path)
        self.assertEqual(path.read_bytes(), b"original")
        self.assertEqual(list(self.directory.iterdir()), [path])

    def test_remarks_survive_unless_given(self):
        first, second = features("開く", "閉じる")
        path = self.fill(sheet("pc_1", features=[{**first, "f": "備考1"}, {**second, "f": "備考2"}]))
        moved = [second, {**first, "e": "直した結果こと。"}, *features("追加")]
        self.fill({"sheet_name": "pc_1", "features": moved}, path=path)
        ws = load_workbook(path)["pc_1"]
        start = row_of(ws, "10-1")
        self.assertEqual([ws.cell(start + offset, 6).value for offset in range(3)], ["備考2", "備考1", None])
        self.fill({"sheet_name": "pc_1", "features": [{**second, "f": ""}]}, path=path)
        self.assertFalse(load_workbook(path)["pc_1"].cell(start, 6).value)

    def test_url_link_follows_the_text(self):
        path = self.fill(sheet("pc_1"))
        wb = load_workbook(path)
        wb["pc_1"]["A2"].hyperlink = "https://old.example.com/"
        wb.save(path)
        self.fill({"sheet_name": "pc_1", "url": "https://new.example.com/"}, path=path)
        cell = load_workbook(path)["pc_1"]["A2"]
        self.assertEqual((cell.value, cell.hyperlink.target), ("https://new.example.com/",) * 2)

    def test_only_written_optional_rows_are_visible(self):
        def hidden(path):
            ws = load_workbook(path)["pc_1"]
            return {number: bool(ws.row_dimensions[row_of(ws, number)].hidden) for number in ("4-1", "5-1", "9-1", "9-2")}

        base = {"no": "1-1", "e": "閉じていること。"}
        path = self.fill(sheet("pc_1", items=[base]))
        self.assertEqual(hidden(path), {"4-1": True, "5-1": True, "9-1": True, "9-2": True})
        path = self.fill(sheet("pc_1", items=[base, {"no": "5-1", "e": "戻ること。"}, {"no": "9-1", "e": "開くこと。"}]))
        written = {"4-1": True, "5-1": False, "9-1": False, "9-2": True}
        self.assertEqual(hidden(path), written)
        self.fill({"sheet_name": "pc_1", "items": [{"no": "1-1", "e": "直した。"}]}, path=path)
        self.assertEqual(hidden(path), written)
        self.fill({"sheet_name": "pc_1", "items": [{"no": "5-1", "remove": True}]}, path=path)
        self.assertEqual(hidden(path), {**written, "5-1": True})

    def test_removed_item_returns_to_the_template_text(self):
        custom = {"no": "2-1", "d": "・独自の手順", "e": "不要な確認。", "f": "備考"}
        path = self.fill(sheet("pc_1", items=[{"no": "1-1", "e": "閉じていること。"}, custom]))
        self.fill({"sheet_name": "pc_1", "items": [{"no": "2-1", "remove": True}]}, path=path)
        ws, template = load_workbook(path)["pc_1"], load_workbook(TEMPLATE).worksheets[0]
        row = row_of(ws, "2-1")
        self.assertEqual(
            [ws.cell(row, column).value for column in range(1, 9)],
            [template.cell(row, column).value for column in range(1, 9)],
        )

    def test_validations_shrink_with_the_feature_rows(self):
        path = self.fill(sheet("pc_1", features=features(*map(str, range(12)))))
        self.fill(sheet("pc_1", features=features("開く")), path=path)
        ws = load_workbook(path)["pc_1"]
        start = row_of(ws, "10-1")
        last = max(item.max_row for rule in ws.data_validations.dataValidation for item in rule.sqref.ranges)
        self.assertEqual(last, start)


if __name__ == "__main__":
    unittest.main()
