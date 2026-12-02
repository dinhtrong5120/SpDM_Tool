"""Offline SQLite, mock Docker and stdlib-only launcher checks; no AWS/MySQL."""

import ast
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch

import Project_copy_project_rlist_new_for_aws as tool
import test_project_copy_project_rlist_new as baseline


class AwsRListTests(baseline.RListCopyTests):
    def setUp(self):
        for module in (baseline, baseline.fixtures):
            swap = patch.object(module, "tool", tool)
            swap.start()
            self.addCleanup(swap.stop)
        super().setUp()


class LauncherTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name).resolve()
        self.input = self.root / "input.xlsx"
        self.input.touch()
        self.output = self.root / "report.xlsx"
        self.calls = []

    def fake_run(self, code=0, report=True, copy_fails=False, race=False):
        def run(command, **kwargs):
            self.calls.append(command)
            result = 0
            if "python" in command:
                result = code
                if race:
                    self.output.write_text("keep existing")
            if "test" in command and command[-1].endswith("report.xlsx"):
                result = 0 if report else 1
            if "cp" in command and command[-2].endswith(":"):
                raise AssertionError("Unexpected source")
            if "cp" in command and ":/tmp/" in command[-2]:
                result = 1 if copy_fails else 0
                if not result:
                    Path(command[-1]).write_bytes(b"report content")
            if kwargs.get("check") and result:
                raise subprocess.CalledProcessError(result, command)
            return SimpleNamespace(returncode=result, stdout="true\n", stderr="")
        return run

    def launch(self, **options):
        with patch("subprocess.run", side_effect=self.fake_run(**options)), \
             patch("shutil.which", return_value="/usr/bin/docker"), \
             patch("os.geteuid", return_value=0), \
             patch.object(sys.stdin, "isatty", return_value=True), \
             patch.object(sys.stdout, "isatty", return_value=True):
            return tool.run_on_ec2([
                "--input", str(self.input), "--output", str(self.output), "--execute",
            ])

    def test_forward_parameters_and_preserve_exit_code_with_report_on_failure(self):
        for code in (0, 1, 130):
            with self.subTest(code=code):
                self.calls.clear()
                self.output.unlink(missing_ok=True)
                self.assertEqual(self.launch(code=code), code)
                command = next(c for c in self.calls if "python" in c)
                self.assertIn("--execute", command)
                self.assertIn("-it", command)
                self.assertIn(f"{tool.CONTAINER_MARKER}=1", command)
                self.assertNotIn(str(self.input), command)
                self.assertNotIn(str(self.output), command)
                self.assertTrue(any(str(self.input) in c and "cp" in c for c in self.calls))
                self.assertEqual(self.output.read_bytes(), b"report content")
                self.assertTrue(any("rm" in c for c in self.calls))

    def test_default_preview_and_validate_forwarding(self):
        with patch("subprocess.run", side_effect=self.fake_run(report=False)), \
             patch("shutil.which", return_value="docker"):
            code = tool.run_on_ec2(["--input", str(self.input), "--validate-excel"])
        command = next(c for c in self.calls if "python" in c)
        self.assertEqual(code, 0)
        self.assertIn("--validate-excel", command)
        self.assertNotIn("--execute", command)
        self.assertFalse(tool.RUN_EXECUTE)

    def test_copy_failure_keeps_container_files(self):
        with self.assertRaisesRegex(RuntimeError, "giữ file"):
            self.launch(code=1, copy_fails=True)
        self.assertFalse(self.output.exists())
        self.assertFalse(any("rm" in c for c in self.calls))

    def test_concurrent_output_is_not_overwritten(self):
        with self.assertRaisesRegex(RuntimeError, "giữ file"):
            self.launch(race=True)
        self.assertEqual(self.output.read_text(), "keep existing")
        self.assertFalse(any("rm" in c for c in self.calls))

    def test_missing_report_preserves_failure_code(self):
        self.assertEqual(self.launch(code=7, report=False), 7)
        self.assertFalse(self.output.exists())

    def test_existing_output_and_missing_input_block_before_docker(self):
        self.output.touch()
        for input_path in (self.input, self.root / "missing.xlsx"):
            with self.subTest(input_path=input_path), patch("subprocess.run") as run, \
                 self.assertRaises(SystemExit):
                tool.run_on_ec2(["--input", str(input_path), "--output", str(self.output)])
            run.assert_not_called()

    def test_interruption_preserves_container_directory(self):
        run = self.fake_run()

        def interrupted(command, **kwargs):
            if "python" in command:
                self.calls.append(command)
                raise KeyboardInterrupt
            return run(command, **kwargs)

        with patch("subprocess.run", side_effect=interrupted), \
             patch("shutil.which", return_value="docker"):
            code = tool.run_on_ec2(["--input", str(self.input), "--output", str(self.output)])
        self.assertEqual(code, 130)
        self.assertTrue(self.output.exists())
        self.assertFalse(any("rm" in c for c in self.calls))

    def test_help_needs_no_installed_python_dependencies(self):
        result = subprocess.run([sys.executable, "-S", tool.__file__, "--help"],
                                capture_output=True, text=True)
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn("--output", result.stdout)

    def test_business_logic_identical_to_local(self):
        local = ast.parse(Path(baseline.tool.__file__).read_text())
        aws = ast.parse(Path(tool.__file__).read_text())
        for name in ("Copier", "read_groups", "scope_filter", "write_report"):
            old = next(n for n in local.body if getattr(n, "name", "") == name)
            new = next(n for n in aws.body if getattr(n, "name", "") == name)
            self.assertEqual(ast.dump(old), ast.dump(new), name)
        self.assertEqual(tool.RLIST_TABLES, baseline.tool.RLIST_TABLES)

    def test_rollback_report_has_zero_committed_rows(self):
        from openpyxl import load_workbook

        copier = SimpleNamespace(targets=[], coverage=[], relations=[],
                                 audit=[(2, "project_r_parameter", "INSERT", 3, "=literal")])
        tool.write_report(self.output, {"status": "ROLLED_BACK"}, copier)
        workbook = load_workbook(self.output)
        self.addCleanup(workbook.close)
        self.assertEqual(workbook["Tables"]["E2"].value, 0)
        self.assertEqual(workbook["Tables"]["F2"].value, "=literal")
        self.assertEqual(workbook["Tables"]["F2"].data_type, "s")


class PlanReadTests(unittest.TestCase):
    def test_current_locking_read_detects_changed_data(self):
        cursor = Mock()
        cursor.fetchall.side_effect = [[(1, "old")], [(1, "new")]]
        reads = tool.PlanReads(cursor)
        reads.execute("SELECT id, value FROM example WHERE id=%s", [1])
        self.assertEqual(reads.fetchone(), (1, "old"))
        with self.assertRaisesRegex(ValueError, "thay đổi sau preview"):
            reads.revalidate()
        self.assertTrue(cursor.execute.call_args.args[0].endswith(" FOR UPDATE"))

    def test_row_order_and_metadata_do_not_cause_false_changes(self):
        cursor = Mock()
        cursor.fetchall.side_effect = [[("schema",)], [(1,), (2,), (2,)], [(2,), (1,), (2,)]]
        reads = tool.PlanReads(cursor)
        reads.execute("SELECT TABLE_NAME FROM information_schema.TABLES")
        reads.execute("SELECT id FROM example")
        self.assertEqual(reads.fetchall(), [(1,), (2,), (2,)])
        self.assertEqual(len(reads.snapshots), 1)
        reads.revalidate()


if __name__ == "__main__":
    unittest.main()
