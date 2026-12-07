###############################################################################
#
# Tests for XlsxWriter.
#
# SPDX-License-Identifier: BSD-2-Clause
#
# Copyright (c), 2013-2025, John McNamara, jmcnamara@cpan.org
#

"""
Integration tests for the ``formula_groups`` Workbook option.
"""

import os
import tempfile
import tracemalloc
import unittest

from xlsxwriter import Workbook
from xlsxwriter.formula_groups_workbook import FormulaGroupWorksheet
from xlsxwriter.worksheet import Worksheet


class CustomWorksheet(Worksheet):
    """A user worksheet class that is not a FormulaGroupWorksheet."""


GROUPS = (("Summary", "Inputs"), ("Internal",))
SENTINEL = b"PRECIOUS-BYTES-MUST-SURVIVE"


class FormulaGroupTestCase(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.mkdtemp()

    def path(self, name):
        return os.path.join(self.tmpdir, name)

    def make_workbook(self, name, constant_memory=False, in_memory=False):
        options = {"formula_groups": GROUPS}
        if constant_memory:
            options["constant_memory"] = True
        if in_memory:
            options["in_memory"] = True
        return Workbook(self.path(name), options)

    def add_all_sheets(self, workbook):
        return [
            workbook.add_worksheet(title)
            for title in ("Summary", "Inputs", "Internal")
        ]

    def assert_close_fails(self, workbook, path, pre_existing=False):
        if pre_existing:
            with open(path, "wb") as handle:
                handle.write(SENTINEL)
        with self.assertRaises(ValueError):
            workbook.close()
        if pre_existing:
            # An existing target file is preserved byte for byte.
            with open(path, "rb") as handle:
                self.assertEqual(handle.read(), SENTINEL)
        else:
            # A target that did not exist must never be created.
            self.assertFalse(os.path.exists(path))


class TestValidWorkbooks(FormulaGroupTestCase):
    def test_ordinary_array_and_dynamic_formulas(self):
        path = self.path("valid.xlsx")
        workbook = self.make_workbook("valid.xlsx")
        summary, inputs, internal = self.add_all_sheets(workbook)
        summary.write_formula(0, 0, "=B1+Inputs!A1*SUM(A1:B2)")
        summary.write_array_formula(
            1, 0, 1, 1, "{=SUM(Inputs!A1:A3)}"
        )
        summary.write_dynamic_array_formula(
            2, 0, 2, 0, "=SUM(Inputs!A1:A2)"
        )
        internal.write_formula(0, 0, "=MIN(Internal!A1:A2)+MAX(A1)")
        workbook.close()
        self.assertTrue(os.path.exists(path))

    def test_global_and_local_defined_names(self):
        path = self.path("names.xlsx")
        workbook = self.make_workbook("names.xlsx")
        summary, _, _ = self.add_all_sheets(workbook)
        workbook.define_name("rate", "=Inputs!$B$1")
        workbook.define_name("Summary!local", "=Inputs!A1")
        summary.write_formula(0, 0, "=rate*local")
        workbook.close()
        self.assertTrue(os.path.exists(path))

    def test_local_name_shadows_global_name(self):
        # A global name pointing outside the group is ignored when a local
        # name in the same scope resolves correctly.
        path = self.path("shadow.xlsx")
        workbook = self.make_workbook("shadow.xlsx")
        summary, _, _ = self.add_all_sheets(workbook)
        workbook.define_name("nm", "=Internal!A1")
        workbook.define_name("Summary!nm", "=Inputs!A1")
        summary.write_formula(0, 0, "=nm")
        workbook.close()
        self.assertTrue(os.path.exists(path))

    def test_case_insensitive_sheets_and_functions(self):
        path = self.path("case.xlsx")
        workbook = Workbook(
            path, {"formula_groups": (("summary", "inputs"),)}
        )
        summary = workbook.add_worksheet("Summary")
        workbook.add_worksheet("Inputs")
        summary.write_formula(0, 0, "=inputs!A1+sum(a1:b2)")
        workbook.close()
        self.assertTrue(os.path.exists(path))

    def test_unlisted_sheets_are_not_validated(self):
        path = self.path("unlisted.xlsx")
        workbook = self.make_workbook("unlisted.xlsx")
        self.add_all_sheets(workbook)
        other = workbook.add_worksheet("Other")
        # Unlisted sheets keep stock behaviour, even with bad references.
        other.write_formula(0, 0, "=Internal!A1")
        other.write_formula(1, 0, "=AVERAGE(A1)")
        workbook.close()
        self.assertTrue(os.path.exists(path))

    def test_option_omitted_uses_base_worksheet(self):
        path = self.path("plain.xlsx")
        workbook = Workbook(path)
        worksheet = workbook.add_worksheet("Sheet1")
        self.assertNotIsInstance(worksheet, FormulaGroupWorksheet)
        worksheet.write_formula(0, 0, "=UnknownFunc(A1)")
        workbook.close()
        self.assertTrue(os.path.exists(path))

    def test_in_memory_mode(self):
        path = self.path("inmem.xlsx")
        workbook = self.make_workbook("inmem.xlsx", in_memory=True)
        summary, _, _ = self.add_all_sheets(workbook)
        summary.write_formula(0, 0, "=SUM(A1:B2)")
        workbook.close()
        self.assertTrue(os.path.exists(path))

    def test_custom_worksheet_class_normal_mode(self):
        # A user worksheet class that does not inherit the validating
        # subclass is still validated through the shared cell table.
        path = self.path("custom.xlsx")
        workbook = self.make_workbook("custom.xlsx")
        summary = workbook.add_worksheet(
            "Summary", worksheet_class=CustomWorksheet
        )
        workbook.add_worksheet("Inputs")
        workbook.add_worksheet("Internal")
        summary.write_formula(0, 0, "=Internal!A1")
        self.assert_close_fails(workbook, path)


class TestInvalidWorkbooks(FormulaGroupTestCase):
    def test_cross_group_reference(self):
        workbook = self.make_workbook("a.xlsx")
        summary, _, _ = self.add_all_sheets(workbook)
        summary.write_formula(0, 0, "=Internal!A1")
        self.assert_close_fails(workbook, self.path("a.xlsx"), True)

    def test_disallowed_function(self):
        workbook = self.make_workbook("b.xlsx")
        summary, _, _ = self.add_all_sheets(workbook)
        summary.write_formula(0, 0, "=AVERAGE(A1)")
        self.assert_close_fails(workbook, self.path("b.xlsx"))

    def test_array_formula_cross_group(self):
        workbook = self.make_workbook("c.xlsx")
        summary, _, _ = self.add_all_sheets(workbook)
        summary.write_array_formula(
            0, 0, 0, 0, "{=SUM(Internal!A1:A2)}"
        )
        self.assert_close_fails(workbook, self.path("c.xlsx"), True)

    def test_dynamic_formula_cross_group(self):
        workbook = self.make_workbook("d.xlsx")
        summary, _, _ = self.add_all_sheets(workbook)
        summary.write_dynamic_array_formula(
            0, 0, 0, 0, "=SUM(Internal!A1:A2)"
        )
        self.assert_close_fails(workbook, self.path("d.xlsx"))

    def test_undefined_name(self):
        workbook = self.make_workbook("e.xlsx")
        summary, _, _ = self.add_all_sheets(workbook)
        summary.write_formula(0, 0, "=missing+1")
        self.assert_close_fails(workbook, self.path("e.xlsx"), True)

    def test_name_with_constant_value(self):
        workbook = self.make_workbook("f.xlsx")
        summary, _, _ = self.add_all_sheets(workbook)
        workbook.define_name("bad", "=123")
        summary.write_formula(0, 0, "=bad")
        self.assert_close_fails(workbook, self.path("f.xlsx"))

    def test_name_with_unqualified_value(self):
        workbook = self.make_workbook("g.xlsx")
        summary, _, _ = self.add_all_sheets(workbook)
        workbook.define_name("bad", "=A1")
        summary.write_formula(0, 0, "=bad")
        self.assert_close_fails(workbook, self.path("g.xlsx"))

    def test_name_pointing_outside_group(self):
        workbook = self.make_workbook("h.xlsx")
        summary, _, _ = self.add_all_sheets(workbook)
        workbook.define_name("bad", "=Internal!A1")
        summary.write_formula(0, 0, "=bad")
        self.assert_close_fails(workbook, self.path("h.xlsx"), True)

    def test_two_global_names_same_identifier(self):
        workbook = self.make_workbook("i.xlsx")
        summary, _, _ = self.add_all_sheets(workbook)
        workbook.define_name("nm", "=Inputs!A1")
        workbook.define_name("nm", "=Inputs!A2")
        summary.write_formula(0, 0, "=nm")
        self.assert_close_fails(workbook, self.path("i.xlsx"))

    def test_grouped_sheet_never_added(self):
        workbook = Workbook(
            self.path("j.xlsx"), {"formula_groups": GROUPS}
        )
        workbook.add_worksheet("Summary")
        # Inputs and Internal are missing.
        self.assert_close_fails(workbook, self.path("j.xlsx"), True)

    def test_chartsheet_does_not_count_as_worksheet(self):
        workbook = Workbook(
            self.path("k.xlsx"), {"formula_groups": (("Chart",),)}
        )
        workbook.add_chartsheet("Chart")
        self.assert_close_fails(workbook, self.path("k.xlsx"))

    def test_overwritten_formula_is_exempt(self):
        # The bad formula is replaced before close, so nothing is checked.
        path = self.path("overwrite.xlsx")
        workbook = self.make_workbook("overwrite.xlsx")
        summary, _, _ = self.add_all_sheets(workbook)
        summary.write_formula(0, 0, "=Internal!A1")
        summary.write_number(0, 0, 5)
        workbook.close()
        self.assertTrue(os.path.exists(path))

    def test_revoked_overwrite_leaves_cell_empty(self):
        # A revocable string replaces the formula.  Revoking it removes the
        # string but does not resurrect the overwritten formula, so the cell
        # that is finally written contains no formula and there is nothing to
        # check.
        options = {"formula_groups": GROUPS, "revocable_batches": True}
        path = self.path("revoke.xlsx")
        workbook = Workbook(path, options)
        summary, _, _ = self.add_all_sheets(workbook)
        summary.write_formula(0, 0, "=Internal!A1")
        summary.write_string(0, 0, "x", batch="b1")
        summary.revoke_batch("b1")
        workbook.close()
        self.assertTrue(os.path.exists(path))

    def test_bad_config_raises_at_close(self):
        for config in (
            (),
            [("Summary",)],
            ((),),
            (("",),),
            (("Summary", "Inputs"), ("Summary",)),
        ):
            path = self.path("cfg.xlsx")
            workbook = Workbook(path, {"formula_groups": config})
            workbook.add_worksheet("Summary")
            workbook.add_worksheet("Inputs")
            with self.assertRaises(ValueError):
                workbook.close()


class TestConstantMemory(FormulaGroupTestCase):
    def test_flushed_row_violation_is_caught(self):
        workbook = self.make_workbook("cm1.xlsx", constant_memory=True)
        summary, _, internal = self.add_all_sheets(workbook)
        for row in range(100):
            summary.write_formula(row, 0, "=B1")
        # This row flushes earlier rows; the violation must survive.
        summary.write_formula(100, 0, "=Internal!A1")
        self.assert_close_fails(
            workbook, self.path("cm1.xlsx"), True
        )

    def test_overwrite_before_flush_is_exempt(self):
        path = self.path("cm2.xlsx")
        workbook = self.make_workbook("cm2.xlsx", constant_memory=True)
        summary, _, _ = self.add_all_sheets(workbook)
        summary.write_formula(0, 0, "=Internal!A1")
        summary.write_number(0, 0, 9)
        workbook.close()
        self.assertTrue(os.path.exists(path))

    def test_late_defined_name_decides_validation(self):
        # Names may be added after the final row has been flushed.
        good = self.make_workbook("cm3.xlsx", constant_memory=True)
        summary, _, _ = self.add_all_sheets(good)
        for row in range(50):
            summary.write_formula(row, 0, "=late+1")
        good.define_name("late", "=Inputs!A1")
        good.close()
        self.assertTrue(os.path.exists(self.path("cm3.xlsx")))

        bad = self.make_workbook("cm4.xlsx", constant_memory=True)
        summary, _, _ = self.add_all_sheets(bad)
        for row in range(50):
            summary.write_formula(row, 0, "=late+1")
        bad.define_name("late", "=Internal!A1")
        self.assert_close_fails(bad, self.path("cm4.xlsx"))

    def test_peak_memory_under_limit(self):
        # The headline performance contract: 100k flushed formulas must not
        # push traced Python memory past 12 MiB.
        path = self.path("memory.xlsx")
        tracemalloc.start()
        try:
            workbook = Workbook(
                path,
                {
                    "constant_memory": True,
                    "formula_groups": (("Summary", "Inputs"),),
                },
            )
            summary = workbook.add_worksheet("Summary")
            workbook.add_worksheet("Inputs")
            for row in range(100000):
                summary.write_formula(row, 0, f"=B{row + 1}")
            workbook.define_name("late_name", "=Inputs!A1")
            workbook.close()
            _, peak = tracemalloc.get_traced_memory()
        finally:
            tracemalloc.stop()
        self.assertTrue(os.path.exists(path))
        self.assertLessEqual(peak, 12 * 1024 * 1024)

    def test_custom_worksheet_class_constant_memory(self):
        # Hooks are attached dynamically so a custom worksheet class still
        # captures flushed rows and reports cross group violations.
        path = self.path("cm_custom.xlsx")
        workbook = self.make_workbook(
            "cm_custom.xlsx", constant_memory=True
        )
        summary = workbook.add_worksheet(
            "Summary", worksheet_class=CustomWorksheet
        )
        workbook.add_worksheet("Inputs")
        workbook.add_worksheet("Internal")
        for row in range(5):
            summary.write_formula(row, 0, "=B1")
        summary.write_formula(6, 0, "=Internal!A1")
        self.assert_close_fails(workbook, path, pre_existing=True)


if __name__ == "__main__":
    unittest.main()
