"""Kiểm tra launcher AWS bằng mock; không gọi Docker hoặc database."""
import argparse
import ast
import sys
import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

SCRIPT = Path(__file__).with_name("Project_copy_variation_rlist_for_aws.py")


class AwsLauncherTest(unittest.TestCase):
    def setUp(self):
        tree = ast.parse(SCRIPT.read_text())
        launcher = next(
            node for node in tree.body
            if isinstance(node, ast.FunctionDef) and node.name == "run_on_ec2"
        )
        namespace = {
            "argparse": argparse, "datetime": datetime, "Path": Path,
            "sys": sys, "Sequence": list, "__file__": str(SCRIPT),
            "RUN_CONTAINER_NAME": "spdm-backend",
        }
        exec(compile(ast.Module(body=[launcher], type_ignores=[]), str(SCRIPT), "exec"), namespace)
        self.run_on_ec2 = namespace["run_on_ec2"]

    def test_execute_and_report_retrieval_even_when_copy_operation_fails(self):
        for exit_code in (0, 1, 130):
            with self.subTest(exit_code=exit_code), tempfile.TemporaryDirectory() as tmp:
                report = Path(tmp) / "report.xlsx"
                calls = []

                def fake_run(command, **kwargs):
                    calls.append(command)
                    if "python" in command:
                        return SimpleNamespace(returncode=exit_code)
                    return SimpleNamespace(returncode=0)

                with patch("shutil.which", return_value="/usr/bin/docker"), \
                     patch("os.geteuid", return_value=1000), \
                     patch("os.getegid", return_value=1000), \
                     patch("subprocess.run", side_effect=fake_run), \
                     patch.object(sys.stdin, "isatty", return_value=True), \
                     patch.object(sys.stdout, "isatty", return_value=True):
                    result = self.run_on_ec2([
                        "--output", str(report), "--execute", "--source-phase-id", "16"
                    ])
                self.assertEqual(result, exit_code)
                execution = next(call for call in calls if "python" in call)
                self.assertIn("-it", execution)
                self.assertIn("--execute", execution)
                self.assertNotIn(str(report), execution)
                self.assertTrue(any(call[-1] == str(report.resolve()) and "cp" in call for call in calls))
                self.assertTrue(any("chown" in call for call in calls))

    def test_existing_report_is_never_overwritten(self):
        with tempfile.TemporaryDirectory() as tmp:
            report = Path(tmp) / "existing.xlsx"
            report.touch()
            with patch("subprocess.run") as run, self.assertRaises(SystemExit):
                self.run_on_ec2(["--output", str(report)])
            run.assert_not_called()

    def test_report_transfer_failure_preserves_remote_files(self):
        with tempfile.TemporaryDirectory() as tmp:
            def fake_run(command, **kwargs):
                failed = "cp" in command and command[-1].endswith("report.xlsx")
                return SimpleNamespace(returncode=1 if failed else 0)

            with patch("shutil.which", return_value="/usr/bin/docker"), \
                 patch("subprocess.run", side_effect=fake_run) as run, \
                 self.assertRaises(RuntimeError):
                self.run_on_ec2(["--output", str(Path(tmp) / "report.xlsx")])
            self.assertFalse(any("rm" in call.args[0] for call in run.call_args_list))


if __name__ == "__main__":
    unittest.main()
