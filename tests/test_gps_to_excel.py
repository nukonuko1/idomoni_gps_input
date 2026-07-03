"""
gps_to_excel.py のユニットテスト。

GUI(tkinter)や実際の写真ファイルに依存しないロジック部分
（ファイル名解析・値の正規化・行の照合・秒の丸め・出力パス決定）を検証する。

実行方法:
    python -m unittest tests/test_gps_to_excel.py -v

または、プロジェクトルートで:
    python -m unittest discover -s tests -v
"""

import os
import sys
import tempfile
import unittest

import openpyxl

# gps_to_excel.py をインポートできるようにパスを追加
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import gps_to_excel as g  # noqa: E402


class TestClassifyPhotoFilename(unittest.TestCase):
    def test_pattern_1_single_point(self):
        category, point, sub1, sub2 = g.classify_photo_filename("257a")
        self.assertEqual(category, "target")
        self.assertEqual((point, sub1, sub2), ("257", None, None))

    def test_pattern_2_with_sub1(self):
        category, point, sub1, sub2 = g.classify_photo_filename("257-2a")
        self.assertEqual(category, "target")
        self.assertEqual((point, sub1, sub2), ("257", "2", None))

    def test_pattern_3_with_sub1_sub2(self):
        category, point, sub1, sub2 = g.classify_photo_filename("257-2-3a")
        self.assertEqual(category, "target")
        self.assertEqual((point, sub1, sub2), ("257", "2", "3"))

    def test_ignored_suffix_b(self):
        category, *_ = g.classify_photo_filename("257b")
        self.assertEqual(category, "ignored_suffix")

    def test_ignored_suffix_c_with_sub(self):
        category, point, sub1, sub2 = g.classify_photo_filename("257-2c")
        self.assertEqual(category, "ignored_suffix")
        self.assertEqual((point, sub1, sub2), ("257", "2", None))

    def test_invalid_pattern_no_letter(self):
        category, *_ = g.classify_photo_filename("257")
        self.assertEqual(category, "invalid_pattern")

    def test_invalid_pattern_prefix_text(self):
        category, *_ = g.classify_photo_filename("IMG_257a")
        self.assertEqual(category, "invalid_pattern")

    def test_invalid_pattern_too_many_segments(self):
        category, *_ = g.classify_photo_filename("257-2-3-4a")
        self.assertEqual(category, "invalid_pattern")


class TestNormalizeCellValue(unittest.TestCase):
    def test_none_is_empty_string(self):
        self.assertEqual(g.normalize_cell_value(None), "")

    def test_empty_string_is_empty_string(self):
        self.assertEqual(g.normalize_cell_value("   "), "")

    def test_int_value(self):
        self.assertEqual(g.normalize_cell_value(257), "257")

    def test_float_value(self):
        self.assertEqual(g.normalize_cell_value(257.0), "257")

    def test_numeric_string(self):
        self.assertEqual(g.normalize_cell_value("257"), "257")

    def test_non_numeric_string_kept_as_is(self):
        self.assertEqual(g.normalize_cell_value("abc"), "abc")


class TestRoundSeconds(unittest.TestCase):
    def test_round_up_at_third_decimal(self):
        self.assertEqual(g.round_seconds(12.345), 12.35)

    def test_round_down_at_third_decimal(self):
        self.assertEqual(g.round_seconds(12.344), 12.34)

    def test_no_rounding_needed(self):
        self.assertEqual(g.round_seconds(12.3), 12.3)

    def test_half_up_not_banker_rounding(self):
        # 銀行丸めなら12.44になりうるが、ROUND_HALF_UPでは12.45になる想定
        self.assertEqual(g.round_seconds(12.445), 12.45)


class TestFindMatchingRows(unittest.TestCase):
    def setUp(self):
        self.workbook = openpyxl.Workbook()
        self.ws = self.workbook.active
        self.ws.title = g.SHEET_NAME
        self.ws.append(["調査地点", "枝番1", "枝番2"])  # header
        self.ws.append([257, None, None])       # row2
        self.ws.append([257, 2, None])           # row3
        self.ws.append([257, 2, 3])               # row4
        self.ws.append([500, None, None])       # row5 (duplicate target below)
        self.ws.append([500, None, None])       # row6 (duplicate)

    def test_match_point_only(self):
        matches = g.find_matching_rows(self.ws, "257", None, None)
        self.assertEqual(matches, [2])

    def test_match_point_and_sub1(self):
        matches = g.find_matching_rows(self.ws, "257", "2", None)
        self.assertEqual(matches, [3])

    def test_match_point_sub1_sub2(self):
        matches = g.find_matching_rows(self.ws, "257", "2", "3")
        self.assertEqual(matches, [4])

    def test_no_match(self):
        matches = g.find_matching_rows(self.ws, "999", None, None)
        self.assertEqual(matches, [])

    def test_duplicate_matches(self):
        matches = g.find_matching_rows(self.ws, "500", None, None)
        self.assertEqual(matches, [5, 6])


class TestWriteGpsValues(unittest.TestCase):
    def test_writes_values_and_number_format(self):
        workbook = openpyxl.Workbook()
        ws = workbook.active
        g.write_gps_values(ws, 2, 35, 41, 22.345, 139, 41, 30.0)

        self.assertEqual(ws.cell(row=2, column=g.COL_LAT_DEG).value, 35)
        self.assertEqual(ws.cell(row=2, column=g.COL_LAT_MIN).value, 41)
        self.assertEqual(ws.cell(row=2, column=g.COL_LAT_SEC).value, 22.345)
        self.assertEqual(ws.cell(row=2, column=g.COL_LAT_SEC).number_format, "0.00")
        self.assertEqual(ws.cell(row=2, column=g.COL_LON_SEC).number_format, "0.00")


class TestBuildOutputExcelPath(unittest.TestCase):
    def test_path_without_conflict(self):
        with tempfile.TemporaryDirectory() as tmp_dir:
            excel_path = os.path.join(tmp_dir, "空間線量率記録表.xlsx")
            with open(excel_path, "w") as f:
                f.write("dummy")

            output_path = g.build_output_excel_path(excel_path)
            expected = os.path.join(tmp_dir, "空間線量率記録表_GPS入力済み.xlsx")
            self.assertEqual(output_path, expected)

    def test_path_with_conflict_gets_timestamp(self):
        with tempfile.TemporaryDirectory() as tmp_dir:
            excel_path = os.path.join(tmp_dir, "空間線量率記録表.xlsx")
            conflict_path = os.path.join(tmp_dir, "空間線量率記録表_GPS入力済み.xlsx")
            with open(excel_path, "w") as f:
                f.write("dummy")
            with open(conflict_path, "w") as f:
                f.write("dummy")

            output_path = g.build_output_excel_path(excel_path)
            self.assertNotEqual(output_path, conflict_path)
            self.assertTrue(output_path.startswith(
                os.path.join(tmp_dir, "空間線量率記録表_GPS入力済み_")
            ))


if __name__ == "__main__":
    unittest.main()
