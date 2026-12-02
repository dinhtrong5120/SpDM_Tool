"""Offline regression SQLite và mock Docker; không truy cập AWS/MySQL."""
import ast
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import Project_copy_project_new_for_aws as tool
import test_project_copy_project_new as baseline


class AwsCopyTests(baseline.CopyTests):
    def setUp(self):
        swap = patch.object(baseline, "tool", tool)
        swap.start()
        self.addCleanup(swap.stop)
        super().setUp()


class AwsLauncherTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name).resolve()
        self.input = self.root / "input.xlsx"
        self.input.touch()
        self.output = self.root / "report.xlsx"

    def test_forward_input_flags_output_and_failure_exit_code(self):
        for code in (0, 1, 130):
            calls = []

            def run(command, **kwargs):
                calls.append(command)
                return SimpleNamespace(returncode=code if "python" in command else 0)

            with self.subTest(code=code), patch("subprocess.run", side_effect=run), \
                 patch("shutil.which", return_value="/usr/bin/docker"), \
                 patch("os.geteuid", return_value=0), \
                 patch.object(sys.stdin, "isatty", return_value=True), \
                 patch.object(sys.stdout, "isatty", return_value=True):
                result = tool.run_on_ec2(["--input", str(self.input), "--output", str(self.output), "--execute"])
            self.assertEqual(result, code)
            execution = next(c for c in calls if "python" in c)
            self.assertIn("--execute", execution)
            self.assertIn("-it", execution)
            self.assertNotIn(str(self.input), execution)
            self.assertTrue(any(c[-1] == str(self.output) and "cp" in c for c in calls))
            self.assertTrue(any("rm" in c for c in calls))
            self.assertTrue(any(str(self.input) in c and "cp" in c for c in calls))

    def test_default_is_preview(self):
        with patch("subprocess.run", return_value=SimpleNamespace(returncode=0)) as run, \
             patch("shutil.which", return_value="/usr/bin/docker"), \
             patch("os.geteuid", return_value=0):
            tool.run_on_ec2(["--input", str(self.input), "--output", str(self.output)])
        execution = next(c.args[0] for c in run.call_args_list if "python" in c.args[0])
        self.assertNotIn("--execute", execution)
        self.assertFalse(tool.RUN_EXECUTE)

    def test_failed_report_transfer_preserves_remote_files(self):
        def run(command, **kwargs):
            failed = "cp" in command and command[-1] == str(self.output)
            return SimpleNamespace(returncode=1 if failed else 0)

        with patch("subprocess.run", side_effect=run) as process, \
             patch("shutil.which", return_value="/usr/bin/docker"), \
             self.assertRaisesRegex(RuntimeError, "giữ file"):
            tool.run_on_ec2(["--input", str(self.input), "--output", str(self.output)])
        self.assertFalse(any("rm" in c.args[0] for c in process.call_args_list))

    def test_missing_input_and_existing_output_block_before_docker(self):
        for existing in (False, True):
            self.output.touch()
            with self.subTest(existing=existing), patch("subprocess.run") as run, \
                 self.assertRaises(SystemExit):
                tool.run_on_ec2(["--input", str(self.input if existing else self.root / "missing.xlsx"),
                                 "--output", str(self.output)])
            run.assert_not_called()

    def test_business_logic_identical_to_original(self):
        original = ast.parse(Path(baseline.tool.__file__).read_text())
        variant = ast.parse(Path(tool.__file__).read_text())
        for name in ("Copier", "read_groups", "scope_filter"):
            old = next(n for n in original.body if getattr(n, "name", "") == name)
            new = next(n for n in variant.body if getattr(n, "name", "") == name)
            self.assertEqual(ast.dump(old), ast.dump(new))

    def test_report_preserves_literal_strings_and_committed_counts(self):
        from openpyxl import load_workbook

        copier = SimpleNamespace(targets=[], coverage=[], relations=[],
                                 audit=[(2, "example", "INSERT", 1, "=literal")])
        tool.write_report(self.output, {"status": "ROLLED_BACK"}, copier)
        wb = load_workbook(self.output)
        self.addCleanup(wb.close)
        self.assertEqual(wb["Tables"]["E2"].value, 0)
        self.assertEqual(wb["Tables"]["F2"].value, "=literal")
        self.assertEqual(wb["Tables"]["F2"].data_type, "s")

    def test_validate_original_input_without_database(self):
        # Optional local fixture; the uploaded script does not depend on this path.
        fixture = Path(baseline.tool.RUN_INPUT_FILE)
        if not fixture.is_file():
            self.skipTest("Local input workbook unavailable")
        self.assertEqual(tool.main(["--input", str(fixture), "--validate-excel"]), 0)


if __name__ == "__main__":
    unittest.main()
