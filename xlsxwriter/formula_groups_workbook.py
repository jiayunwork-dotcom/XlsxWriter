###############################################################################
#
# formula_groups_workbook - Worksheet subclass and public exports for the
# ``formula_groups`` isolation option.
#
# SPDX-License-Identifier: BSD-2-Clause
#
# Copyright (c), 2013-2025, John McNamara, jmcnamara@cpan.org
#

"""
Public classes for the ``formula_groups`` workbook option.

The validation state and all ``close()`` checks live on
:class:`xlsxwriter.Workbook` itself; this module only provides the worksheet
subclass that captures formula rows in ``constant_memory`` mode and a
convenience workbook alias.
"""

from xlsxwriter.worksheet import (
    CellArrayFormulaTuple,
    CellFormulaTuple,
    Worksheet,
)

from .formula_groups import FormulaGroupError, _SheetFormulaSummary
from .workbook import Workbook


class FormulaGroupWorksheet(Worksheet):
    """
    Worksheet variant that records formulas for group validation.

    In normal mode the full worksheet cell table is retained by XlsxWriter
    anyway, so the final cell tuples are scanned once at close - which means
    a formula that was overwritten before close is never examined.

    In ``constant_memory`` mode a row is parsed at the moment the parent
    implementation is about to flush it.  Only compact summary information
    survives the flush, keeping peak memory independent of the row count.
    """

    def _fg_initialize(self):
        workbook = self._workbook
        self._fg_enabled = getattr(
            workbook, "_formula_groups_enabled", False
        )
        self._fg_group_map = getattr(workbook, "_fg_group_map", {})
        if self._fg_enabled and self.name.lower() in self._fg_group_map:
            self._fg_summary = _SheetFormulaSummary(self.name)
        else:
            # Unlisted worksheets behave exactly like ordinary worksheets.
            self._fg_enabled = False

    def _write_single_row(self, current_row_num=0):
        # Parse the row that is about to be flushed while its cell tuples -
        # including the formula strings - are still in memory.  Any formula
        # that was overwritten by another cell value has already lost its
        # formula tuple and is therefore skipped automatically.
        if self._fg_enabled:
            self._fg_parse_row(self.previous_row)
        return super()._write_single_row(current_row_num)

    def _fg_parse_row(self, row_num):
        row_table = self.table.get(row_num)
        if not row_table:
            return
        for cell in row_table.values():
            if isinstance(cell, CellFormulaTuple):
                self._fg_summary.record(
                    cell.formula, "ordinary", None, self._fg_group_map
                )
            elif isinstance(cell, CellArrayFormulaTuple):
                kind = (
                    "dynamic array"
                    if cell.atype == "dynamic"
                    else "array"
                )
                self._fg_summary.record(
                    cell.formula, kind, None, self._fg_group_map
                )


# Backwards-friendly alias: the option is wired into Workbook directly, but
# code may also import an explicitly named class.
FormulaGroupWorkbook = Workbook

__all__ = [
    "FormulaGroupError",
    "FormulaGroupWorkbook",
    "FormulaGroupWorksheet",
]
