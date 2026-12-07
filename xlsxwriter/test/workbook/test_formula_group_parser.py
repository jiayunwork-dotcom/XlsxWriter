###############################################################################
#
# Tests for XlsxWriter.
#
# SPDX-License-Identifier: BSD-2-Clause
#
# Copyright (c), 2013-2025, John McNamara, jmcnamara@cpan.org
#

"""
Tests for the restricted formula grammar used by the ``formula_groups``
workbook option.
"""

import unittest

from xlsxwriter.formula_groups import (
    parse_defined_name_value,
    parse_formula,
    parse_formula_groups_config,
)


# Sheet name (lower case) -> group index.
GROUPS = {
    "summary": 0,
    "inputs": 0,
    "my sheet": 0,
    "internal": 1,
}


class TestFormulaParser(unittest.TestCase):
    def _parse(self, formula, sheet="Summary"):
        return parse_formula(
            formula, sheet, GROUPS, "ordinary", None
        )

    def test_valid_formulas(self):
        valid = [
            "123",
            "0",
            "B1",
            "$B$1",
            "A1+B2-C3*D4/E5",
            "-A1",
            "--B2",
            "1+-2",
            "((1+2)*3)",
            "SUM(A1:B2)",
            "SUM(A1,B2,C3)",
            "MIN(MAX(A1))",
            "max(min(a1:$b9))",
            "Inputs!A1",
            "Inputs!$A$1",
            "SUM(Inputs!A1:A3)+B2",
            "A1:B2",
            "$A$1:$Z$99",
            "'My Sheet'!A1",
            "'My Sheet'!X1:Z9",
            "Inputs!A1:B10",
            "rate*2",
            "_secret+1",
            "B1 + Inputs!A1 * SUM(A1:B2)",
            " SUM ( A1 , B2 ) ",
            "MIN(Inputs!A1:A2) + MAX(A1)",
            "A1: B2",
            "  -A1  ",
        ]
        for formula in valid:
            refs, names, error = self._parse(formula)
            self.assertIsNone(error, f"expected {formula!r} to parse")

    def test_leading_equals_and_braces_are_stripped(self):
        _, _, error = self._parse("=A1+1")
        self.assertIsNone(error)
        _, _, error = self._parse("{=SUM(A1:B2)}")
        self.assertIsNone(error)

    def test_sheet_references_are_collected(self):
        refs, _, error = self._parse(
            "B1+Inputs!A1*SUM(A1:B2)"
        )
        self.assertIsNone(error)
        self.assertEqual(refs, {"Summary", "Inputs"})

    def test_defined_names_are_collected(self):
        _, names, error = self._parse("rate*2+other")
        self.assertIsNone(error)
        self.assertEqual(names, {"rate", "other"})

    def test_case_insensitive_functions_and_columns(self):
        refs, _, error = self._parse("sum(a1:B2)+Min(C3)")
        self.assertIsNone(error)
        self.assertEqual(refs, {"Summary"})

    def test_whitespace_between_tokens_is_ignored(self):
        for formula in (
            "A1 + 2",
            " SUM ( A1 , B2 ) ",
            "A1: B2",
            "MIN(Inputs!A1:A2) + MAX(A1)",
        ):
            _, _, error = self._parse(formula)
            self.assertIsNone(error, formula)

    def test_disallowed_function(self):
        _, _, error = self._parse("AVERAGE(A1)")
        self.assertIsNotNone(error)
        self.assertIn("not allowed", error)

    def test_dynamic_functions_are_rejected(self):
        for formula in ("FILTER(A1)", "SORT(A1)", "UNIQUE(A1)"):
            _, _, error = self._parse(formula)
            self.assertIsNotNone(error)

    def test_cross_group_reference_rejected(self):
        _, _, error = self._parse("Internal!A1")
        self.assertIsNotNone(error)
        self.assertIn("different formula group", error)

    def test_reference_to_ungrouped_sheet_rejected(self):
        _, _, error = self._parse("Other!A1")
        self.assertIsNotNone(error)
        self.assertIn("not part of any formula group", error)

    def test_quoted_cross_group_reference_rejected(self):
        _, _, error = self._parse("'Internal'!A1")
        self.assertIsNotNone(error)

    def test_range_end_cannot_repeat_sheet_name(self):
        _, _, error = self._parse("SUM(A1:Inputs!B2)")
        self.assertIsNotNone(error)

    def test_sheet_qualified_range_end_rejected(self):
        _, _, error = self._parse("Inputs!A1:Inputs!B2")
        self.assertIsNotNone(error)

    def test_invalid_tokens(self):
        invalid = [
            "SUM()",
            "1.5",
            "A1 B2",
            "(",
            "A1)",
            "?",
            "A1::B2",
            "SUM(A1,)",
            "A1+",
            "'unterminated!A1",
            "#REF!",
            "1E3",
            "A1..B2",
        ]
        for formula in invalid:
            _, _, error = self._parse(formula)
            self.assertIsNotNone(
                error, f"expected {formula!r} to be rejected"
            )

    def test_out_of_bounds_addresses_rejected(self):
        for formula in ("XFE1", "A1048577", "AAAA1", "A0"):
            _, _, error = self._parse(formula)
            self.assertIsNotNone(
                error, f"expected {formula!r} to be rejected"
            )

    def test_boundary_addresses_accepted(self):
        for formula in ("XFD1048576", "XFD1", "A1048576"):
            _, _, error = self._parse(formula)
            self.assertIsNone(
                error, f"expected {formula!r} to parse"
            )

    def test_repeated_unary_operators_do_not_hang(self):
        # A pathological run of signs must terminate with an error rather
        # than recurse or loop forever.
        _, _, error = self._parse("+" * 5000)
        self.assertIsNotNone(error)


class TestDefinedNameValueParser(unittest.TestCase):
    def test_valid_values(self):
        for value, sheet in [
            ("Inputs!A1", "Inputs"),
            ("=Inputs!A1", "Inputs"),
            ("'My Sheet'!$B$2:$C$3", "My Sheet"),
            ("Inputs!$A$1:B10", "Inputs"),
        ]:
            resolved, error = parse_defined_name_value(value)
            self.assertIsNone(error, value)
            self.assertEqual(resolved, sheet)

    def test_invalid_values(self):
        for value in (
            "A1",
            "123",
            "Inputs!A1:B2:C3",
            "",
            "SUM(A1)",
        ):
            _, error = parse_defined_name_value(value)
            self.assertIsNotNone(error, value)


class TestFormulaGroupsConfig(unittest.TestCase):
    def test_valid_config(self):
        config = (("Summary", "Inputs"), ("Internal",))
        group_map, errors = parse_formula_groups_config(config)
        self.assertEqual(errors, [])
        self.assertEqual(
            group_map,
            {"summary": 0, "inputs": 0, "internal": 1},
        )

    def test_wrong_outer_type(self):
        _, errors = parse_formula_groups_config([("Summary",)])
        self.assertTrue(errors)

    def test_empty_outer_tuple(self):
        _, errors = parse_formula_groups_config(())
        self.assertTrue(errors)

    def test_group_must_be_tuple(self):
        _, errors = parse_formula_groups_config((["Summary"],))
        self.assertTrue(errors)

    def test_group_must_be_non_empty(self):
        _, errors = parse_formula_groups_config(((),))
        self.assertTrue(errors)

    def test_member_must_be_non_empty_string(self):
        _, errors = parse_formula_groups_config(((1,),))
        self.assertTrue(errors)
        _, errors = parse_formula_groups_config((("",),))
        self.assertTrue(errors)

    def test_duplicate_sheet_rejected_case_insensitively(self):
        _, errors = parse_formula_groups_config(
            (("summary",), ("SUMMARY",))
        )
        self.assertTrue(errors)


if __name__ == "__main__":
    unittest.main()
