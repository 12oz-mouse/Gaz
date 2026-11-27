"""Модульные тесты логики проверок src/checker.py."""

import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

import pandas as pd  # noqa: E402

from checker import (  # noqa: E402
    col_to_index,
    safe_float,
    validate_coefficients,
    validate_subsidies,
    validate_zones_by_tariffs,
)


def make_df(rows):
    """DataFrame без заголовков, все значения строками (как в read_excel(dtype=str))."""
    return pd.DataFrame(rows, dtype=object)


class TestHelpers(unittest.TestCase):
    def test_col_to_index(self):
        self.assertEqual(col_to_index("A"), 0)
        self.assertEqual(col_to_index("Z"), 25)
        self.assertEqual(col_to_index("AA"), 26)
        self.assertEqual(col_to_index("n"), 13)
        self.assertEqual(col_to_index("10"), 10)

    def test_safe_float(self):
        self.assertEqual(safe_float("1,5"), 1.5)
        self.assertEqual(safe_float("2"), 2.0)
        self.assertIsNone(safe_float(""))
        self.assertIsNone(safe_float(None))
        self.assertIsNone(safe_float(float("nan")))
        self.assertIsNone(safe_float("abc"))


class TestValidateCoefficients(unittest.TestCase):
    def setUp(self):
        # Колонки N (idx 13) и O (idx 14), старт со строки 1
        empty = [""] * 15
        self.rows = {
            "ok_single": empty[:13] + ["0.033", ""],
            "ok_dual": empty[:13] + ["", "0.144"],
            "both": empty[:13] + ["0.033", "0.144"],
            "neither": empty[:13] + ["", ""],
        }

    def _run(self, name):
        df = make_df([self.rows[name]])
        return validate_coefficients(df, "N", "O", 1, 0.033, 0.144)

    def test_valid_single(self):
        self.assertEqual(self._run("ok_single"), [])

    def test_valid_dual(self):
        self.assertEqual(self._run("ok_dual"), [])

    def test_both_filled_is_error(self):
        errors = self._run("both")
        self.assertEqual(len(errors), 1)
        self.assertEqual(errors[0][0], 1)

    def test_neither_filled_is_error(self):
        self.assertEqual(len(self._run("neither")), 1)


class TestValidateZones(unittest.TestCase):
    # Колонки: G (6) одностав., H (7) день, J (9) ночь
    def _run(self, single, day, night):
        row = [""] * 10
        row[6], row[7], row[9] = single, day, night
        df = make_df([row])
        return validate_zones_by_tariffs(df, "H", "J", "G", 1)

    def test_share_ok(self):
        # ночь 60% -> ошибок нет
        errors, invalid = self._run("", "10", "60")
        self.assertEqual(errors, [])
        self.assertEqual(invalid, set())

    def test_share_below_40_percent(self):
        errors, _ = self._run("", "80", "20")
        self.assertEqual(len(errors), 1)

    def test_zero_night_tariff(self):
        errors, invalid = self._run("", "10", "0")
        self.assertEqual(len(errors), 1)
        self.assertIn(1, invalid)

    def test_skip_single_tariff_rows(self):
        # Строка помечена как одноставочная -> пропускается
        errors, invalid = self._run("x", "80", "")
        self.assertEqual(errors, [])
        self.assertEqual(invalid, set())


class TestValidateSubsidies(unittest.TestCase):
    # Индексы: R(17) итог, G(6) одност. объём, K(10) одност. тариф,
    # N(13) одност. коэф, H(7) ден. объём, L(11) ден. тариф,
    # J(9) ноч. объём, M(12) ноч. тариф, O(14) двуст. коэф
    def _run(self, values, **kwargs):
        row = [""] * 18
        for idx, val in values.items():
            row[idx] = val
        df = make_df([row])
        return validate_subsidies(df, "R", "G", "K", "N", "H", "L", "J", "M", "O", 1, **kwargs)

    def test_single_correct(self):
        errors = self._run({6: "100", 10: "2", 13: "0.033", 17: "6.6"})
        self.assertEqual(errors, [])

    def test_single_mismatch(self):
        errors = self._run({6: "100", 10: "2", 13: "0.033", 17: "7"})
        self.assertEqual(len(errors), 1)

    def test_dual_correct(self):
        # (10*1.5 + 20*3) * 0.144 = 75 * 0.144 = 10.8
        errors = self._run({7: "10", 11: "1.5", 9: "20", 12: "3", 14: "0.144", 17: "10.8"})
        self.assertEqual(errors, [])

    def test_ignore_missing_total(self):
        errors = self._run({6: "100", 10: "2"})
        self.assertEqual(errors, [])

    def test_skips_invalid_night_rows(self):
        errors = self._run({6: "100", 10: "2", 13: "0.033", 17: "999"},
                           rows_with_invalid_night_tariff={1})
        self.assertEqual(errors, [])


if __name__ == "__main__":
    unittest.main()
