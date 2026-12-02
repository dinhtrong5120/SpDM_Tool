"""Tests thuần/mock; không kết nối database hoặc AWS."""
import importlib.util
import sys
import tempfile
import unittest
from contextlib import contextmanager
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

from openpyxl import load_workbook

SCRIPT = Path(__file__).with_name("Project_copy_variation_rlist_update_for_aws.py")
spec = importlib.util.spec_from_file_location("rlist_update_aws", SCRIPT)
tool = importlib.util.module_from_spec(spec)
sys.modules[spec.name] = tool
spec.loader.exec_module(tool)


class UpdateToolTest(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.config = tool.RunConfig(1053, 16, 1053, 40, True, False,
                                    Path(self.temp.name) / "report.xlsx", 50_000)
        self.source = {"project_id": 1053, "phase_id": 16,
                       "r_parameter_id": 10001, "variation_id": 1000010, "target": None}
        self.destination = {**self.source, "phase_id": 40, "target": "old value"}
        self.target = {**self.source, "phase_id": 40}
        decisions = self.classify([self.source], [self.destination])
        plans = {}
        for name in tool.TABLE_COPY_ORDER:
            plans[name] = tool.TableCopyPlan(
                name, tuple(self.source) if name == "project_r_parameter"
                else ("project_id", "phase_id", *tool.TABLE_KEY_COLUMNS[name]),
                tool.TABLE_KEY_COLUMNS[name],
                1 if name == "project_r_parameter" else 0,
                1 if name == "project_r_parameter" else 0,
                decisions if name == "project_r_parameter" else [],
            )
        self.plan = tool.CopyPlan({"project_code": "test"}, {"project_code": "test"},
                                  {"phase": "source"}, {"phase": "destination"},
                                  plans, [], [], [], [])

    def classify(self, source, destination):
        return tool.classify_rows(source, destination,
                                  key_columns=("r_parameter_id", "variation_id"),
                                  destination_project_id=1053, destination_phase_id=40)

    def test_classification_update_insert_and_no_change(self):
        self.assertEqual(self.classify([self.source], [self.destination])[0].action,
                         tool.ACTION_UPDATE)
        self.assertEqual(self.classify([self.source], [self.target])[0].action,
                         tool.ACTION_SKIP)
        self.assertEqual(self.classify([self.source], [])[0].action, tool.ACTION_COPY)
        self.assertEqual(self.classify([self.source], [self.destination])[0].target_row,
                         self.target)

    def test_duplicate_and_null_keys_remain_blocked(self):
        self.assertEqual(self.classify([self.source] * 2, [])[0].action,
                         tool.ACTION_BLOCK_SOURCE_DUPLICATE)
        self.assertEqual(self.classify([self.source], [self.destination] * 2)[0].action,
                         tool.ACTION_BLOCK_DESTINATION_DUPLICATE)
        self.assertEqual(self.classify([{**self.source, "variation_id": None}], [])[0].action,
                         tool.ACTION_BLOCK_INVALID_KEY)

    def test_update_counts_and_sql_are_scoped_and_parameterized(self):
        cursor = MagicMock(rowcount=1)
        with patch.object(tool, "fetch_primary_key_columns", return_value=[]), \
             patch.object(tool, "count_destination_rows", side_effect=[1, 0, 0, 0]), \
             patch.object(tool, "fetch_scope_rows", return_value=[self.target]):
            inserted, updated, after = tool.execute_copy(cursor, self.config, self.plan)
        self.assertEqual(inserted["project_r_parameter"], 0)
        self.assertEqual(updated["project_r_parameter"], 1)
        self.assertEqual(after["project_r_parameter"], 1)
        sql, values = cursor.execute.call_args.args
        self.assertEqual(sql, "UPDATE `project_r_parameter` SET `target` = %s WHERE "
                         "`project_id` = %s AND `phase_id` = %s AND "
                         "`r_parameter_id` = %s AND `variation_id` = %s")
        self.assertEqual(values, [None, 1053, 40, 10001, 1000010])
        cursor.executemany.assert_not_called()

    def test_insert_missing_key_and_verify_written_values(self):
        table = self.plan.table_plans["project_r_parameter"]
        table.destination_before_count = 0
        table.decisions = self.classify([self.source], [])
        cursor = MagicMock(rowcount=1)
        with patch.object(tool, "fetch_primary_key_columns", return_value=[]), \
             patch.object(tool, "count_destination_rows", side_effect=[1, 0, 0, 0]), \
             patch.object(tool, "fetch_scope_rows", return_value=[self.target]):
            inserted, updated, _ = tool.execute_copy(cursor, self.config, self.plan)
        self.assertEqual(inserted["project_r_parameter"], 1)
        self.assertEqual(updated["project_r_parameter"], 0)
        self.assertTrue(cursor.executemany.call_args.args[0].startswith("INSERT INTO"))
        cursor.execute.assert_not_called()

    def test_update_rejects_unexpected_rowcount(self):
        for count in (0, 2):
            with self.subTest(rowcount=count), \
                 patch.object(tool, "fetch_primary_key_columns", return_value=[]), \
                 self.assertRaises(RuntimeError):
                tool.execute_copy(MagicMock(rowcount=count), self.config, self.plan)

    def test_non_auto_primary_key_is_never_updated(self):
        with patch.object(tool, "fetch_primary_key_columns", return_value=["target"]), \
             self.assertRaisesRegex(RuntimeError, "cột khóa"):
            tool.execute_copy(MagicMock(rowcount=1), self.config, self.plan)

    def test_wrong_confirmation_cancels_without_writes(self):
        with patch.object(tool, "parse_args", return_value=self.config), \
             patch.object(tool, "database_identity", return_value=("test", "test")), \
             patch.object(tool, "connection", MagicMock()), \
             patch.object(tool, "build_copy_plan", return_value=self.plan), \
             patch.object(tool, "write_report") as report, \
             patch.object(tool, "execute_copy") as execute, \
             patch("builtins.input", return_value="wrong"):
            self.assertEqual(tool.main([]), 0)
        execute.assert_not_called()
        self.assertEqual(report.call_args.kwargs["status"], "CANCELLED")

    def test_post_write_mismatch_aborts(self):
        with patch.object(tool, "fetch_primary_key_columns", return_value=[]), \
             patch.object(tool, "count_destination_rows", return_value=1), \
             patch.object(tool, "fetch_scope_rows", return_value=[self.destination]), \
             self.assertRaisesRegex(RuntimeError, "dữ liệu sau ghi"):
            tool.execute_copy(MagicMock(rowcount=1), self.config, self.plan)

    def test_preview_and_committed_report_distinguish_updates(self):
        for committed in (False, True):
            headers, rows = tool.decision_report_rows(
                self.config, self.plan.table_plans["project_r_parameter"], committed=committed)
            self.assertEqual(rows[0][headers.index("copy_result")],
                             "UPDATED" if committed else "PLANNED_UPDATE")
        self.assertEqual(tool.not_copied_report_rows(self.plan)[1], [])
        tool.write_report(self.config, status="PREVIEW", message="test", database_name="test",
                          database_host="test", plan=self.plan)
        wb = load_workbook(self.config.output_path, read_only=True)
        self.addCleanup(wb.close)
        counts = list(wb["Table counts"].values)
        data = dict(zip(counts[3], counts[4], strict=True))
        self.assertEqual(data["update_planned"], 1)
        self.assertIsNone(data["updated"])
        self.assertEqual(wb["project_r_parameter"]["B5"].value, "PLANNED_UPDATE")

    def test_main_failure_rolls_back_and_reports_zero_committed_rows(self):
        events = []

        @contextmanager
        def atomic():
            try:
                events.append("begin")
                yield
            except RuntimeError:
                events.append("rollback")
                raise

        connection = MagicMock()
        with patch.object(tool, "parse_args", return_value=self.config), \
             patch.object(tool, "database_identity", return_value=("test", "test")), \
             patch.object(tool, "connection", connection), \
             patch.object(tool, "transaction", SimpleNamespace(atomic=atomic)), \
             patch.object(tool, "build_copy_plan", return_value=self.plan), \
             patch.object(tool, "write_report") as report, \
             patch.object(tool, "execute_copy", side_effect=RuntimeError("write failed")), \
             patch("builtins.input", return_value=tool.confirmation_text(self.config, "test")):
            self.assertEqual(tool.main([]), 1)
        self.assertEqual(events, ["begin", "rollback"])
        final = report.call_args.kwargs
        self.assertEqual(final["status"], "FAILED")
        self.assertTrue(all(v == 0 for v in final["inserted_counts"].values()))
        self.assertTrue(all(v == 0 for v in final["updated_counts"].values()))
        connection.close.assert_called_once()


if __name__ == "__main__":
    unittest.main()
