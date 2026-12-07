###############################################################################
#
# Tests for XlsxWriter.
#
# SPDX-License-Identifier: BSD-2-Clause
#
# Copyright (c), 2013-2025, John McNamara, jmcnamara@cpan.org
#

import hashlib
import os
import tempfile
import unittest
import warnings
import zipfile
from io import BytesIO

from xlsxwriter.exceptions import (
    EmptyChartSeries,
    FileCreateError,
    FileSizeError,
)
from xlsxwriter.workbook import Workbook


class TestCloseAtomicAndRetry(unittest.TestCase):
    """
    Test that close() never leaves a partial target file and can be retried
    after an EmptyChartSeries or FileCreateError exception.

    """

    def setUp(self):
        self.tmpdir = tempfile.mkdtemp()
        self.old_xlsx = os.path.join(
            os.path.dirname(__file__),
            "..",
            "comparison",
            "xlsx_files",
            "chart_line01.xlsx",
        )
        self.old_xlsx = os.path.abspath(self.old_xlsx)

    def _path(self, name):
        return os.path.join(self.tmpdir, name)

    def _workbook_with_empty_chart(self, path, options=None):
        workbook = Workbook(path, options or {})
        worksheet = workbook.add_worksheet()
        worksheet.write("A1", "data1")
        chart = workbook.add_chart({"type": "line"})
        worksheet.insert_chart("E2", chart)
        return workbook, worksheet, chart

    def test_empty_chart_preserves_existing_file(self):
        """A failed close leaves an existing target byte-for-byte intact."""

        target = self._path("report.xlsx")
        with open(self.old_xlsx, "rb") as old:
            old_bytes = old.read()
        with open(target, "wb") as out:
            out.write(old_bytes)
        old_hash = hashlib.sha256(old_bytes).hexdigest()

        workbook, worksheet, chart = self._workbook_with_empty_chart(target)

        with self.assertRaises(EmptyChartSeries):
            workbook.close()

        with open(target, "rb") as saved:
            saved_hash = hashlib.sha256(saved.read()).hexdigest()
        self.assertEqual(old_hash, saved_hash)

        # Fix the chart, append a row and retry the same workbook.
        chart.add_series({"values": "=Sheet1!$A$1:$A$2"})
        worksheet.write_string(1, 0, "data2")
        workbook.close()

        with zipfile.ZipFile(target) as archive:
            archive.testzip()
            names = archive.namelist()
            self.assertIn("xl/charts/chart1.xml", names)
            sheet = archive.read("xl/worksheets/sheet1.xml").decode()
            self.assertIn('r="1"', sheet)
            self.assertIn('r="2"', sheet)
            sst = archive.read("xl/sharedStrings.xml").decode()
            self.assertIn("data1", sst)
            self.assertIn("data2", sst)

    def test_empty_chart_keeps_missing_path_absent(self):
        """A missing target stays missing until the new file is complete."""

        target = self._path("new_report.xlsx")
        self.assertFalse(os.path.exists(target))

        workbook, worksheet, chart = self._workbook_with_empty_chart(target)

        with self.assertRaises(EmptyChartSeries):
            workbook.close()

        self.assertFalse(os.path.exists(target))

        chart.add_series({"values": "=Sheet1!$A$1:$A$2"})
        workbook.close()

        self.assertTrue(zipfile.is_zipfile(target))

    def test_directory_target_raises_file_create_error(self):
        """A directory blocking the target raises FileCreateError and stays."""

        target = self._path("blocked.xlsx")
        os.mkdir(target)
        keep = os.path.join(target, "keep.txt")
        with open(keep, "w") as out:
            out.write("preserve me")

        workbook = Workbook(target)
        worksheet = workbook.add_worksheet()
        worksheet.write("A1", "x")

        with self.assertRaises(FileCreateError):
            workbook.close()

        self.assertTrue(os.path.isdir(target))
        self.assertEqual(os.listdir(target), ["keep.txt"])
        with open(keep) as saved:
            self.assertEqual(saved.read(), "preserve me")

        # Move the blocking directory away and retry.
        moved = target + ".moved"
        os.rename(target, moved)
        workbook.close()

        self.assertTrue(zipfile.is_zipfile(target))

    def test_retry_after_file_create_error(self):
        """The documented retry loop works against a transient IO failure."""

        target = self._path("io_retry.xlsx")
        workbook = Workbook(target)
        worksheet = workbook.add_worksheet()
        worksheet.write("A1", "hello")

        import xlsxwriter.workbook as workbook_module

        original_replace = workbook_module.os.replace

        def fail_replace(source, destination):
            raise OSError("simulated replace failure")

        workbook_module.os.replace = fail_replace
        try:
            with self.assertRaises(FileCreateError):
                workbook.close()
        finally:
            workbook_module.os.replace = original_replace

        self.assertFalse(os.path.exists(target))
        workbook.close()
        self.assertTrue(zipfile.is_zipfile(target))

    def test_constant_memory_retry(self):
        """constant_memory workbooks can be fixed and retried."""

        target = self._path("constant_memory.xlsx")
        workbook, worksheet, chart = self._workbook_with_empty_chart(
            target, {"constant_memory": True}
        )
        worksheet.write("A2", "data2")

        with self.assertRaises(EmptyChartSeries):
            workbook.close()

        self.assertFalse(os.path.exists(target))

        chart.add_series({"values": "=Sheet1!$A$1:$A$2"})
        worksheet.write_string(2, 0, "data3")
        workbook.close()

        with zipfile.ZipFile(target) as archive:
            sheet = archive.read("xl/worksheets/sheet1.xml").decode()
            self.assertIn('r="1"', sheet)
            self.assertIn('r="2"', sheet)
            self.assertIn('r="3"', sheet)
            self.assertIn("data3", sheet)
            self.assertTrue(
                any("chart" in name for name in archive.namelist())
            )

    def test_constant_memory_temp_files_cleaned(self):
        """No temp files survive a successful constant_memory close."""

        target = self._path("cm_cleanup.xlsx")
        custom_tmp = os.path.join(self.tmpdir, "custom_tmp")
        os.mkdir(custom_tmp)

        workbook = Workbook(
            target, {"constant_memory": True, "tmpdir": custom_tmp}
        )
        worksheet = workbook.add_worksheet()
        for row in range(20):
            worksheet.write(row, 0, f"value {row}")
        workbook.close()

        self.assertEqual(os.listdir(custom_tmp), [])
        self.assertFalse(
            [
                name
                for name in os.listdir(self.tmpdir)
                if name.startswith(".xlsxwriter-")
            ]
        )

    def test_temp_files_cleaned_after_failure(self):
        """Packager and staging temp files are removed after a failure."""

        custom_tmp = os.path.join(self.tmpdir, "pack_tmp")
        os.mkdir(custom_tmp)
        target = self._path("failed_pack.xlsx")

        workbook, worksheet, chart = self._workbook_with_empty_chart(
            target, {"tmpdir": custom_tmp}
        )

        with self.assertRaises(EmptyChartSeries):
            workbook.close()

        # The packager files are gone. (A constant_memory row data file would
        # remain by design, but this is a normal-mode workbook.)
        self.assertEqual(os.listdir(custom_tmp), [])
        self.assertFalse(
            [
                name
                for name in os.listdir(self.tmpdir)
                if name.startswith(".xlsxwriter-")
            ]
        )

        chart.add_series({"values": "=Sheet1!$A$1:$A$2"})
        workbook.close()
        self.assertEqual(os.listdir(custom_tmp), [])

    def test_file_object_behavior_unchanged(self):
        """File-like objects are written to directly and still retryable."""

        filehandle = BytesIO()
        workbook = Workbook(filehandle)
        worksheet = workbook.add_worksheet()
        worksheet.write("A1", "x")
        chart = workbook.add_chart({"type": "line"})
        worksheet.insert_chart("E2", chart)

        with self.assertRaises(EmptyChartSeries):
            workbook.close()

        self.assertEqual(filehandle.getvalue(), b"")

        chart.add_series({"values": "=Sheet1!$A$1:$A$2"})
        workbook.close()
        self.assertGreater(len(filehandle.getvalue()), 0)

        with zipfile.ZipFile(filehandle) as archive:
            archive.testzip()

    def test_repeated_close_warning_unchanged(self):
        """A second close on a closed workbook still warns exactly once."""

        target = self._path("double_close.xlsx")
        workbook = Workbook(target)
        workbook.add_worksheet()
        workbook.close()

        with warnings.catch_warnings(record=True) as caught:
            warnings.simplefilter("always")
            workbook.close()

        self.assertEqual(len(caught), 1)
        self.assertIn("already closed", str(caught[0].message))

    def test_file_size_error_preserves_target(self):
        """FileSizeError leaves an existing file in place and is retryable."""

        target = self._path("size_error.xlsx")
        with open(target, "wb") as out:
            out.write(b"old bytes")

        workbook = Workbook(target)
        workbook.add_worksheet().write("A1", "x")

        import xlsxwriter.workbook as workbook_module

        original_write = workbook_module.ZipFile.write

        def fail_write(self, *args, **kwargs):
            raise workbook_module.LargeZipFile("simulated")

        workbook_module.ZipFile.write = fail_write
        try:
            with self.assertRaises(FileSizeError):
                workbook.close()
        finally:
            workbook_module.ZipFile.write = original_write

        with open(target, "rb") as saved:
            self.assertEqual(saved.read(), b"old bytes")

        workbook.close()
        self.assertTrue(zipfile.is_zipfile(target))


if __name__ == "__main__":
    unittest.main()
