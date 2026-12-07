"""Offline checks for update_old_units_to_new_unit (no database connection)."""

import unittest
from unittest.mock import Mock, patch

import update_old_r_parameter_id_to_new_r_parameter_id as core
import update_old_units_to_new_unit as tool


class NormalizeGroupsTests(unittest.TestCase):
    def test_merges_repeated_target_and_dedupes(self):
        groups = tool.normalize_remap_groups([([119, "120", 119], 117), ([121], 117), ([126], 125)])
        self.assertEqual(
            groups, (tool.RemapGroup((119, 120, 121), 117), tool.RemapGroup((126,), 125))
        )

    def test_rejects_bad_groups(self):
        for groups in (
            [],
            [([], 117)],
            [([117], 117)],
            [([119], 117), ([119], 118)],
            [([119], 117), ([117], 118)],
            [([0], 117)],
        ):
            with self.subTest(groups=groups), self.assertRaises(ValueError):
                tool.normalize_remap_groups(groups)

    def test_parse_mapping_spec(self):
        self.assertEqual(tool.parse_mapping_spec("119, 120:117"), (["119", "120"], "117"))
        with self.assertRaises(ValueError):
            tool.parse_mapping_spec("119")


class PlanAndExecuteTests(unittest.TestCase):
    def make_plan(self):
        plan = tool.Plan(
            (tool.RemapGroup((119,), 117),), {119: "mΩ", 117: "g/gal"}, ["r_parameter.unit_id (FK)"]
        )
        plan.changes = [
            tool.ColumnChange("r_parameter", "unit_id", "FK", 119, 117, 3, "unit", 2, 1),
            tool.ColumnChange("prj_rfl", "rep_unit_id", "FK", 119, 117, 4),
        ]
        return plan

    def test_execute_syncs_text_only_where_it_matches_old_text(self):
        cursor = Mock()
        cursor.fetchone.return_value = (0,)
        rowcounts = iter([3, 4])

        def run(sql, params):
            cursor.rowcount = next(rowcounts, 0)

        cursor.execute.side_effect = run
        with patch.object(
            tool, "discover_unit_references", return_value=[(core.Reference("r_parameter", "unit_id"), "FK")]
        ):
            tool.execute_plan(cursor, self.make_plan())
        first_sql, first_params = cursor.execute.call_args_list[0].args
        self.assertIn("CASE WHEN `unit` <=> %s THEN %s ELSE `unit` END", first_sql)
        self.assertEqual(first_params, [117, "mΩ", "g/gal", 119])
        second_sql, _ = cursor.execute.call_args_list[1].args
        self.assertNotIn("CASE", second_sql)

    def test_execute_raises_on_unexpected_rowcount(self):
        cursor = Mock(rowcount=99)
        with self.assertRaises(RuntimeError):
            tool.execute_plan(cursor, self.make_plan())

    def test_build_plan_blocks_text_too_long(self):
        cursor = Mock()
        cursor.fetchall.return_value = [(119, "a"), (117, "x" * 40)]
        cursor.fetchone.side_effect = [(30,), (5, 5)]
        with patch.object(
            tool, "discover_unit_references", return_value=[(core.Reference("r_parameter", "unit_id"), "FK")]
        ):
            plan = tool.build_plan(cursor, (tool.RemapGroup((119,), 117),), lock_rows=False)
        self.assertEqual(plan.planned_rows, 5)
        self.assertEqual(len(plan.errors), 1)

    def test_build_plan_rejects_missing_unit(self):
        cursor = Mock()
        cursor.fetchall.return_value = [(117, "g/gal")]
        with self.assertRaises(ValueError):
            tool.build_plan(cursor, (tool.RemapGroup((119,), 117),), lock_rows=False)


if __name__ == "__main__":
    unittest.main()
