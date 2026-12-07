##############################################################################
#
# Example of revocable data batches.
#
# SPDX-License-Identifier: BSD-2-Clause
#
# Copyright (c) 2013-2025, John McNamara, jmcnamara@cpan.org
#
import xlsxwriter

# Enable batch tracking for the workbook.
workbook = xlsxwriter.Workbook("revocable_batches.xlsx", {"revocable_batches": True})
worksheet = workbook.add_worksheet("Batches")

# Batch names are keyword-only, case-sensitive and scoped to this worksheet.
worksheet.write_string(0, 0, "Public report", batch="B")
worksheet.write_string(1, 0, "Confidential amount", batch="A")

# A tagged URL associates both its displayed text and hyperlink with batch A.
worksheet.write_url(
    2,
    0,
    "https://internal.example/confidential",
    string="Confidential link",
    tip="Confidential tooltip",
    batch="A",
)

worksheet.write_comment(3, 0, "Confidential review note", batch="A")

# Writes without batch=None are not associated with any revocable batch.
worksheet.write_string(4, 0, "Ordinary value")

# Revoke only batch A on this worksheet.  Repeating the call is harmless and
# revoke_batch() returns None.
worksheet.revoke_batch("A")
worksheet.revoke_batch("A")

workbook.close()

print("Created revocable_batches.xlsx with batch A removed at close.")
