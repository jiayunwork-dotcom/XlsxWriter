#######################################################################
#
# Example of using the "formula_groups" Workbook option to keep several
# independent calculation tables isolated from one another inside one file.
#
# SPDX-License-Identifier: BSD-2-Clause
#
# Copyright (c), 2013-2025, John McNamara, jmcnamara@cpan.org
#
import xlsxwriter

# Summary and Inputs form one group; Internal forms a second group.  A
# formula on Summary or Inputs may only read those two sheets, and a formula
# on Internal may only read Internal.
workbook = xlsxwriter.Workbook(
    "formula_groups.xlsx",
    {"formula_groups": (("Summary", "Inputs"), ("Internal",))},
)

summary = workbook.add_worksheet("Summary")
inputs = workbook.add_worksheet("Inputs")
internal = workbook.add_worksheet("Internal")

# Source data.
inputs.write("A1", 10)
inputs.write("A2", 20)
internal.write("A1", 999)

# Same-sheet references default to the sheet the formula is written on.
summary.write_formula("A1", "=B1 + Inputs!A1 * SUM(A1:B2)")
summary.write_array_formula("A2:B2", "{=SUM(Inputs!A1:A3)}")

# A defined name that points at a sheet in the same group.
workbook.define_name("rate", "=Inputs!$B$1")
summary.write_formula("A3", "=rate * 2")

# A formula that only uses the Internal group.
internal.write_formula("B1", "=MIN(Internal!A1:A2) + MAX(A1)")

# Unlisted worksheets keep the default, unrestricted behaviour.
notes = workbook.add_worksheet("Notes")
notes.write_formula("A1", "=Internal!A1")

workbook.close()
