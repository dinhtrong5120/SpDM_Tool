"""Offline checks: V2 permits shared Scenario R targets without merging rows."""

import unittest
from dataclasses import fields
from unittest.mock import Mock, patch

import update_old_r_parameter_id_to_new_r_parameter_id as core
import update_old_r_parameter_id_to_new_r_parameter_id_v2 as v2


class ScenarioRemapV2Tests(unittest.TestCase):
    def setUp(self):
        self.ref = core.Reference("test_senario_list_parameter", "rflid")
        self.mapping = ((50043, 51083),)
        self.cursor = Mock()
        self.cursor.fetchone.return_value = (2,)

    def test_default_keeps_v1_block(self):
        with (
            patch.object(core, "find_unique_conflicts", return_value=()),
            patch.object(
                core, "select_reference_values", return_value=[(50043,), (51083,)]
            ),
        ):
            plan = core.build_reference_plan(
                self.cursor, self.ref, self.mapping, lock_rows=False
            )
        self.assertIn("Scenario Master đã có liên kết R", plan.unique_conflicts[0])

    def test_v2_allows_shared_target(self):
        with (
            patch.object(core, "find_unique_conflicts", return_value=()) as check,
            patch.object(core, "select_reference_values") as semantic_check,
        ):
            plan = core.build_reference_plan(
                self.cursor,
                self.ref,
                self.mapping,
                lock_rows=False,
                allow_shared_scenario_target=True,
            )
        self.assertEqual(plan.unique_conflicts, ())
        self.assertEqual(plan.row_counts, (2,))
        check.assert_called_once()
        semantic_check.assert_not_called()

    def test_real_unique_conflict_still_blocks(self):
        with patch.object(
            core, "find_unique_conflicts", return_value=("actual unique collision",)
        ):
            plan = core.build_reference_plan(
                self.cursor,
                self.ref,
                self.mapping,
                lock_rows=False,
                allow_shared_scenario_target=True,
            )
        self.assertEqual(plan.unique_conflicts, ("actual unique collision",))

    def test_update_only_rewires_rflid(self):
        plan = core.ReferencePlan(self.ref, self.mapping, (2,))
        self.cursor.rowcount = 2
        core.execute_reference_plan(self.cursor, plan)
        sql, params = self.cursor.execute.call_args.args
        self.assertEqual(
            sql,
            "UPDATE `test_senario_list_parameter` SET `rflid` = %s WHERE `rflid` = %s AND rflcategory = 'R'",
        )
        self.assertEqual(params, [51083, 50043])
        self.cursor.rowcount = 1
        with self.assertRaises(RuntimeError):
            core.execute_reference_plan(self.cursor, plan)

    def test_preview_and_locked_plans_enable_v2_option(self):
        values = {field.name: () for field in fields(core.MigrationPlan)}
        values.update(old_ids=(50043,), new_id=51083)
        fake = core.MigrationPlan(**values)
        groups = v2.normalize_remap_groups([([50043], 51083)])
        for lock in (False, True):
            with (
                self.subTest(lock=lock),
                patch.object(core, "build_plan", return_value=fake) as build,
                patch.object(core, "build_master_list_changes", return_value=()),
            ):
                plan = v2.build_batch_plan(self.cursor, groups, lock_rows=lock)
                self.assertEqual(plan.conflicts, ())
                build.assert_called_once_with(
                    self.cursor,
                    (50043,),
                    51083,
                    lock_rows=lock,
                    allow_shared_scenario_target=True,
                )

    def test_safe_defaults(self):
        self.assertFalse(v2.RUN_EXECUTE)
        self.assertFalse(v2.RUN_ASSUME_YES)
        self.assertFalse(v2.RUN_DELETE_REPLACED_PARAMETERS)
        self.assertFalse(v2.RUN_ASSUME_DELETE_YES)


if __name__ == "__main__":
    unittest.main()
