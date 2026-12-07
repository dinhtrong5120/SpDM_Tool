"""Offline checks for Lot_edit; no Django setup or MySQL connection."""

import unittest

import Lot_edit as tool

HEADER = ("Project", "Destination", "Drivetrain", "Powertrain", "Body type", "Lot", "Phase", "Family")


def sheet(before, after):
    return [("変更前",), HEADER, *before, (None, None, None, None, "⇩"), ("変更後",), HEADER, *after]


ROW_OLD = ("CLW_A", "MEX", "2WD", "HEV", "Pre-Pro", "CrossoverSUV", "P#2", "F#2")
ROW_NEW = ("CLW_A", "MEX", "2WD", "HEV", "CrossoverSUV", "Pre-Pro", "P#2", "F#2")


def snapshot(setup_users=None):
    return {
        "masters": {
            "Destination": {1: "MEX"},
            "Drivetrain": {1: "2WD"},
            "Powertrain": {3: "HEV"},
            "Body type": {8: "CrossoverSUV", 1000008: "CrossoverSUV", 1000011: "Pre-Pro"},
            "Lot": {11: "Pre-Pro", 16: "CrossoverSUV"},
            "Phase": {16: "P#2"},
            "Family": {5: "F#2"},
        },
        "projects": [{"id": 1079, "project_code": "CLW_A ", "setup_id": 1029, "lot_id": 16,
                      "destination_id": 1, "drivetrain_id": 1, "architecture_id": 3,
                      "body_type_id": 1000011}],
        "families": {(1079, 16): 5},
        "setup_users": setup_users or {1029: {1079}},
        "os_counts": {1079: 2},
    }


class LotEditTests(unittest.TestCase):
    def test_swap_body_type_and_lot(self):
        plan = tool.build_plan(tool.pair_rows(sheet([ROW_OLD], [ROW_NEW])), snapshot())
        self.assertEqual(plan["setup_updates"][1029]["body_type_id"], (1000011, 8))
        self.assertEqual(plan["lot_updates"], {1079: (16, 11)})
        self.assertEqual(plan["family_updates"], {})
        self.assertEqual(plan["planned_counts"],
                         {"setup": 1, "project_info": 1, "project_family": 0, "operational_state": 2})
        self.assertTrue(any("trùng id" in w for w in plan["warnings"]))

    def test_rerun_after_update_is_noop(self):
        snap = snapshot()
        snap["projects"][0].update(lot_id=11, body_type_id=8)
        plan = tool.build_plan(tool.pair_rows(sheet([ROW_OLD], [ROW_NEW])), snap)
        self.assertEqual(plan["targets"][0]["changes"], "ALREADY_APPLIED")
        self.assertEqual(sum(plan["planned_counts"].values()), 0)

    def test_shared_setup_is_refused(self):
        with self.assertRaisesRegex(ValueError, "ngoài input"):
            tool.build_plan(tool.pair_rows(sheet([ROW_OLD], [ROW_NEW])),
                            snapshot({1029: {1079, 9999}}))

    def test_unmatched_before_row_is_refused(self):
        wrong = ROW_OLD[:5] + ("UC-Lot",) + ROW_OLD[6:]
        with self.assertRaisesRegex(ValueError, "khớp 0"):
            tool.build_plan(tool.pair_rows(sheet([wrong], [ROW_NEW])), snapshot())

    def test_phase_change_is_refused(self):
        moved = ROW_NEW[:6] + ("P#3", "F#2")
        with self.assertRaisesRegex(ValueError, "Phase"):
            tool.pair_rows(sheet([ROW_OLD], [moved]))

    def test_row_count_mismatch(self):
        with self.assertRaisesRegex(ValueError, "Số dòng"):
            tool.pair_rows(sheet([ROW_OLD, ROW_OLD], [ROW_NEW]))

    def test_empty_in_clause_rejected(self):
        with self.assertRaises(ValueError):
            tool.make_placeholders([])


if __name__ == "__main__":
    unittest.main()
