###############################################################################
#
# Tests for XlsxWriter.
#
# SPDX-License-Identifier: BSD-2-Clause
#
# Copyright (c), 2013-2025, John McNamara, jmcnamara@cpan.org
#

import gc
import os
import re
import tempfile
import tracemalloc
import unittest
import zipfile

from xlsxwriter.exceptions import EmptyChartSeries
from xlsxwriter.workbook import Workbook


class TestConstantMemoryRetryPeak(unittest.TestCase):
    """
    Ensure a failed-then-retried constant_memory close keeps its streaming
    memory profile even with large distinct strings.

    """

    ROWS = 16384
    STRING_BYTES = 1536
    PEAK_LIMIT = 10 * 1024 * 1024  # 10 MiB.

    def _string(self, row):
        token = f"{row:010d}"
        return (token + ("x" * self.STRING_BYTES))[: self.STRING_BYTES]

    def test_peak_memory_under_limit(self):
        """Peak Python allocation stays below 10 MiB across the retry."""

        tmpdir = tempfile.mkdtemp()
        target = os.path.join(tmpdir, "memory.xlsx")

        workbook = Workbook(target, {"constant_memory": True})
        worksheet = workbook.add_worksheet()
        chart = workbook.add_chart({"type": "line"})
        worksheet.insert_chart("E2", chart)

        gc.collect()
        tracemalloc.start(10)
        try:
            # A column of distinct, large ASCII strings.
            for row in range(self.ROWS):
                worksheet.write(row, 0, self._string(row))

            # First close fails on the empty chart.
            with self.assertRaises(EmptyChartSeries):
                workbook.close()

            # Fix the chart and append a final row before retrying.
            chart.add_series({"values": "=Sheet1!$A$1:$A$2"})
            worksheet.write_string(self.ROWS, 0, self._string(self.ROWS))
            workbook.close()

            _, peak = tracemalloc.get_traced_memory()
        finally:
            tracemalloc.stop()

        self.assertLess(peak, self.PEAK_LIMIT)

        with zipfile.ZipFile(target) as archive:
            sheet = archive.read("xl/worksheets/sheet1.xml").decode()
            rows = re.findall(r'<row[^>]*r="(\d+)"', sheet)
            self.assertEqual(len(rows), self.ROWS + 1)
            self.assertEqual(rows[0], "1")
            self.assertEqual(rows[-1], str(self.ROWS + 1))
            self.assertTrue(
                any("chart" in name for name in archive.namelist())
            )


if __name__ == "__main__":
    unittest.main()
