"""Offline checks: SQLite in memory only; never initialize Django or MySQL."""

import sqlite3
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

import Project_copy_project_new as tool


class Cursor:
    def __init__(self, db):
        self.cursor = db.cursor()
        self.information_schema = False

    def execute(self, sql, params=()):
        self.information_schema = "information_schema" in sql
        if self.information_schema:
            return
        sql = sql.replace("<=>", "IS").replace("%s", "?")
        # SQLite builds without UPDATE_DELETE_LIMIT still support this equivalent.
        if sql.startswith("DELETE") and " LIMIT " in sql:
            prefix, rest = sql.split(" WHERE ", 1)
            table = prefix.split()[-1]
            sql = f"{prefix} WHERE rowid IN (SELECT rowid FROM {table} WHERE {rest})"
        self.cursor.execute(sql, params)

    def fetchall(self):
        return [] if self.information_schema else self.cursor.fetchall()

    def fetchone(self):
        return self.cursor.fetchone()

    @property
    def rowcount(self):
        return self.cursor.rowcount


class CopyTests(unittest.TestCase):
    def setUp(self):
        self.db = sqlite3.connect(":memory:")
        self.db.execute("PRAGMA foreign_keys=ON")
        self.db.executescript("""
            CREATE TABLE destination(id INTEGER PRIMARY KEY, destination TEXT);
            CREATE TABLE drivetrain(id INTEGER PRIMARY KEY, drivetrain TEXT);
            CREATE TABLE architecture(id INTEGER PRIMARY KEY, architecturename TEXT);
            CREATE TABLE body_type(id INTEGER PRIMARY KEY, body_type TEXT);
            CREATE TABLE lot(id INTEGER PRIMARY KEY, lot TEXT);
            CREATE TABLE phase(id INTEGER PRIMARY KEY, phase TEXT);
            CREATE TABLE variation(id INTEGER PRIMARY KEY, variation TEXT);
            CREATE TABLE setup(id INTEGER PRIMARY KEY, destination_id INTEGER,
                drivetrain_id INTEGER, architecture_id INTEGER, body_type_id INTEGER);
            CREATE TABLE project_info(id INTEGER PRIMARY KEY, project_code TEXT,
                setup_id INTEGER REFERENCES setup(id), lot_id INTEGER);
            CREATE TABLE se_parameter(id INTEGER PRIMARY KEY);
            CREATE TABLE r_parameter(id INTEGER PRIMARY KEY);
            CREATE TABLE usecase(id INTEGER PRIMARY KEY);
            CREATE TABLE setup_r_relation(id INTEGER PRIMARY KEY, setup_id INTEGER,
                r_parameter_id INTEGER, usecase_id INTEGER,
                UNIQUE(setup_id, r_parameter_id, usecase_id));
            CREATE TABLE project_parameter(project_id INTEGER REFERENCES project_info(id),
                phase_id INTEGER, variation_id INTEGER, se_parameter_id INTEGER,
                value TEXT, PRIMARY KEY(project_id,phase_id,variation_id,se_parameter_id));
            CREATE TABLE project_r_parameter(project_id INTEGER REFERENCES project_info(id),
                phase_id INTEGER, variation_id INTEGER, r_parameter_id INTEGER,
                value TEXT, PRIMARY KEY(project_id,phase_id,variation_id,r_parameter_id));
            CREATE TABLE detail_data(project_id INTEGER, phase_id INTEGER,
                variation_id INTEGER, se_parameter_id INTEGER, value TEXT);
            CREATE TABLE study_group(id INTEGER, project_id INTEGER, phase_id INTEGER,
                variation_id INTEGER, study_id TEXT,
                PRIMARY KEY(id,project_id,phase_id,variation_id,study_id));
            CREATE TABLE study_group_statement(id INTEGER PRIMARY KEY,
                study_group_id INTEGER, statement TEXT);
            CREATE TABLE comments_table(id INTEGER PRIMARY KEY,
                statement_id INTEGER REFERENCES study_group_statement(id), comment TEXT);
            CREATE TABLE project_statement(project_id INTEGER, phase_id INTEGER, statement TEXT);
            INSERT INTO destination VALUES(1,'US/CAN');
            INSERT INTO drivetrain VALUES(1,'2WD'),(2,'4WD');
            INSERT INTO architecture VALUES(1,'HEV');
            INSERT INTO body_type VALUES(1,'SUV');
            INSERT INTO lot VALUES(1,'Pre-Pro');
            INSERT INTO phase VALUES(1,'Phase');
            INSERT INTO variation VALUES(1,'Base'),(2,'Other');
            INSERT INTO setup VALUES(1,1,1,1,1);
            INSERT INTO project_info VALUES(1,'SOURCE',1,1),(2,'TARGET',1,1);
            INSERT INTO se_parameter VALUES(10);
            INSERT INTO r_parameter VALUES(20);
            INSERT INTO usecase VALUES(1);
            INSERT INTO setup_r_relation VALUES(1,1,20,1);
            INSERT INTO project_parameter VALUES(1,1,1,10,'new'),(2,1,1,10,'old'),(2,1,2,10,'keep');
            INSERT INTO project_r_parameter VALUES(1,1,1,20,'R');
            INSERT INTO detail_data VALUES(1,1,1,10,'history'),(1,1,1,10,'history');
            INSERT INTO study_group VALUES(1,1,1,1,'S'),(2,2,1,1,'S');
            INSERT INTO study_group_statement VALUES(1,1,'source study'),(2,2,'old study');
            INSERT INTO comments_table VALUES(1,1,'source comment'),(2,2,'old comment');
            INSERT INTO project_statement VALUES(2,1,'shared');
        """)
        tables, declared = {}, []
        for (table,) in self.db.execute(
            "SELECT name FROM sqlite_master WHERE type='table'"
        ):
            cols = list(self.db.execute(f"PRAGMA table_info({table})"))
            uniques = []
            pk = tuple(c[1] for c in sorted(cols, key=lambda c: c[5]) if c[5])
            if pk:
                uniques.append(pk)
            for idx in self.db.execute(f"PRAGMA index_list({table})"):
                if idx[2]:
                    key = tuple(
                        r[2] for r in self.db.execute(f"PRAGMA index_info({idx[1]})")
                    )
                    if key not in uniques:
                        uniques.append(key)
            tables[table] = tool.core.Table(
                tuple(c[1] for c in cols),
                tuple((c[1], c[2], "YES", "", None, "") for c in cols),
                tuple(uniques),
                "InnoDB",
            )
            for fk in self.db.execute(f"PRAGMA foreign_key_list({table})"):
                declared.append(
                    tool.core.Relation(table, (fk[3],), fk[2], (fk[4],), "FK:offline")
                )
        self.cursor = Cursor(self.db)
        with patch.object(tool.core, "metadata", return_value=(tables, declared)):
            self.copier = tool.Copier(self.cursor, "offline")
        self.item = dict(
            zip(
                tool.HEADERS,
                ("SOURCE", "US/CAN", "2WD", "HEV", "SUV", "Pre-Pro", "Phase", "Base"),
            )
        )
        self.item["row"] = 2
        self.source = self.copier.resolve(self.item)

    def tearDown(self):
        self.db.close()

    def plan(self, **overrides):
        item = dict(self.item, Project="TARGET", row=3, **overrides)
        target = self.copier.resolve(item, self.source)
        old = self.copier.graph(target)
        self.copier.clone(self.copier.graph(self.source), self.source, target)
        self.copier.check_inserts(old)
        return target, old

    def test_replace_remaps_children_and_preserves_other_variation(self):
        _, old = self.plan()
        self.copier.apply(old)
        self.assertEqual(
            self.db.execute(
                "SELECT value FROM project_parameter WHERE project_id=2 ORDER BY variation_id"
            ).fetchall(),
            [("new",), ("keep",)],
        )
        self.assertEqual(
            self.db.execute(
                "SELECT COUNT(*) FROM detail_data WHERE project_id=2"
            ).fetchone()[0],
            2,
        )
        self.assertEqual(
            self.db.execute(
                "SELECT statement FROM project_statement WHERE project_id=2"
            ).fetchone()[0],
            "shared",
        )
        self.assertEqual(
            self.db.execute(
                "SELECT c.comment FROM comments_table c JOIN study_group_statement s ON s.id=c.statement_id JOIN study_group g ON g.id=s.study_group_id WHERE g.project_id=2"
            ).fetchall(),
            [("source comment",)],
        )
        self.assertEqual(
            self.db.execute(
                "SELECT value FROM project_parameter WHERE project_id=1"
            ).fetchone()[0],
            "new",
        )

    def test_create_project_setup_variation_and_support_relation(self):
        target, old = self.plan(Drivetrain="4WD", Variation="Renamed")
        self.copier.apply(old)
        self.assertEqual(target["project"]["id"], 3)
        self.assertEqual(
            self.db.execute("SELECT drivetrain_id FROM setup WHERE id=2").fetchone()[0],
            2,
        )
        self.assertEqual(
            self.db.execute(
                "SELECT r_parameter_id FROM setup_r_relation WHERE setup_id=2"
            ).fetchall(),
            [(20,)],
        )
        self.assertEqual(
            self.db.execute(
                "SELECT variation FROM variation WHERE id=?",
                (target["variation"]["id"],),
            ).fetchone()[0],
            "Renamed",
        )

    def test_preview_does_not_mutate(self):
        before = list(self.db.iterdump())
        self.plan()
        self.assertEqual(before, list(self.db.iterdump()))

    def test_duplicate_body_type_names_resolve_by_existing_project_setup(self):
        self.db.execute("INSERT INTO body_type VALUES(8, 'SUV')")
        self.db.execute("INSERT INTO setup VALUES(8,1,1,1,8)")
        self.db.execute("UPDATE project_info SET setup_id=8 WHERE id=2")
        source = self.copier.resolve(self.item)
        target = self.copier.resolve(dict(self.item, Project="TARGET", row=3), source)
        self.assertEqual(source["setup"]["body_type_id"], 1)
        self.assertEqual(target["project"]["id"], 2)
        self.assertEqual(target["setup"]["body_type_id"], 8)

    def test_new_target_with_duplicate_body_type_reuses_source_identity(self):
        self.db.execute("INSERT INTO body_type VALUES(8, 'SUV')")
        target = self.copier.resolve(
            dict(self.item, Project="NEW", Drivetrain="4WD", row=3), self.source
        )
        self.assertEqual(target["setup"]["body_type_id"], 1)
        self.assertEqual(target["setup"]["drivetrain_id"], 2)

    def test_duplicate_projects_with_same_named_setup_remain_blocked(self):
        self.db.execute("INSERT INTO body_type VALUES(8, 'SUV')")
        self.db.execute("INSERT INTO setup VALUES(8,1,1,1,8)")
        self.db.execute("INSERT INTO project_info VALUES(8,'SOURCE',8,1)")
        with self.assertRaisesRegex(ValueError, "nhiều project khớp đầy đủ"):
            self.copier.resolve(self.item)

    def test_new_body_type_with_multiple_unused_ids_uses_smallest(self):
        self.db.execute("INSERT INTO body_type VALUES(8, 'Sedan'),(9,'Sedan')")
        target = self.copier.resolve(
            dict(self.item, Project="NEW", **{"Body type": "Sedan"}), self.source
        )
        self.assertEqual(target["setup"]["body_type_id"], 8)

    def test_source_body_type_id_wins_over_smaller_id(self):
        self.db.execute("INSERT INTO body_type VALUES(8, 'SUV')")
        self.db.execute("UPDATE setup SET body_type_id=8 WHERE id=1")
        source = self.copier.resolve(self.item)
        target = self.copier.resolve(
            dict(self.item, Project="NEW", Drivetrain="4WD", row=3), source
        )
        self.assertEqual(target["setup"]["body_type_id"], 8)

    def test_existing_setups_use_smallest_body_type_id_before_setup_id(self):
        self.db.execute("INSERT INTO body_type VALUES(8, 'Sedan'),(9,'Sedan')")
        self.db.execute("INSERT INTO setup VALUES(2,1,1,1,9),(3,1,1,1,8)")
        target = self.copier.resolve(
            dict(self.item, Project="NEW", **{"Body type": "Sedan"}), self.source
        )
        self.assertEqual(target["setup"]["id"], 3)
        self.assertEqual(target["setup"]["body_type_id"], 8)

    def test_remaining_references_include_other_variations(self):
        target, _ = self.plan()
        self.assertEqual(
            self.copier.remaining_references(target),
            {"project_parameter": 1, "project_statement": 1},
        )

    def test_two_variations_reuse_planned_project_and_setup(self):
        target, old = self.plan(Drivetrain="4WD", Variation="Renamed")
        other = self.copier.resolve(
            dict(
                self.item, Project="TARGET", Drivetrain="4WD", Variation="Next", row=4
            ),
            self.source,
        )
        self.copier.clone(self.copier.graph(self.source), self.source, other)
        self.assertEqual(target["project"]["id"], other["project"]["id"])
        self.copier.check_inserts(old)
        self.copier.apply(old)
        self.assertEqual(
            self.db.execute(
                "SELECT COUNT(*) FROM setup_r_relation WHERE setup_id=2"
            ).fetchone()[0],
            1,
        )
        self.assertEqual(
            self.db.execute(
                "SELECT COUNT(DISTINCT variation_id) FROM project_parameter WHERE project_id=3"
            ).fetchone()[0],
            2,
        )

    def test_transaction_rolls_back_mid_insert_failure(self):
        _, old = self.plan()
        before = list(self.db.iterdump())
        execute = self.cursor.execute

        def fail(sql, params=()):
            if sql.startswith("INSERT INTO `comments_table`"):
                raise RuntimeError("injected failure after deletes and inserts")
            return execute(sql, params)

        with self.assertRaises(RuntimeError), self.db:
            with patch.object(self.cursor, "execute", side_effect=fail):
                self.copier.apply(old)
        self.assertEqual(before, list(self.db.iterdump()))

    def test_cross_scope_indirect_child_blocks(self):
        self.db.execute("ALTER TABLE comments_table ADD COLUMN variation_id INTEGER")
        meta = self.copier.tables["comments_table"]
        meta.columns += ("variation_id",)
        self.db.execute("UPDATE comments_table SET variation_id=2 WHERE id=2")
        target = self.copier.resolve(
            dict(self.item, Project="TARGET", row=3), self.source
        )
        with self.assertRaisesRegex(ValueError, "ngoài phạm vi"):
            self.copier.graph(target)

    def test_colliding_unique_key_blocks_before_deletion(self):
        _, old = self.plan()
        table, data = self.copier.pending[0]
        self.copier.pending.append((table, dict(data)))
        with self.assertRaisesRegex(ValueError, "unique key bị trùng"):
            self.copier.check_inserts(old)
        self.assertEqual(
            self.db.execute(
                "SELECT value FROM project_parameter WHERE project_id=2 AND variation_id=1"
            ).fetchone()[0],
            "old",
        )

    def test_ambiguous_legacy_parent_blocks(self):
        self.db.execute("INSERT INTO study_group VALUES(1,2,1,2,'other')")
        with self.assertRaisesRegex(ValueError, "parent không duy nhất"):
            self.copier.graph(self.source)

    def test_s3_attachment_blocks(self):
        self.db.execute("ALTER TABLE project_parameter ADD COLUMN s3_key TEXT")
        self.copier.tables["project_parameter"].columns += ("s3_key",)
        self.db.execute("UPDATE project_parameter SET s3_key='file' WHERE project_id=1")
        with self.assertRaisesRegex(ValueError, "s3_key"):
            self.copier.graph(self.source)

    def test_reports_rollback_as_zero_committed(self):
        self.plan()
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "report.xlsx"
            tool.write_report(
                path, {"status": "ROLLED_BACK", "error": "=formula"}, self.copier
            )
            book = load_workbook(path)
            self.assertEqual(book["Summary"]["B3"].data_type, "s")
            self.assertTrue(
                all(
                    row[4] == 0
                    for row in book["Tables"].iter_rows(min_row=2, values_only=True)
                )
            )
            book.close()


class ExcelTests(unittest.TestCase):
    def test_actual_input_has_four_groups_and_twenty_two_targets(self):
        groups = tool.read_groups(tool.RUN_INPUT_FILE)
        self.assertEqual([s["row"] for s, _ in groups], [2, 11, 20, 30])
        self.assertEqual([len(ts) for _, ts in groups], [5, 5, 6, 6])
        self.assertEqual(groups[0][0]["Destination"], "US/CAN")

    def test_reject_duplicate_source_target_and_bad_marker(self):
        base = ("P", "US", "2WD", "HEV", "SUV", "Lot", "Phase", "V")
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "input.xlsx"
            for marker in ("コピー元をコピーして名前を変更", "ignored text"):
                wb = Workbook()
                ws = wb.active
                ws.append((*tool.HEADERS, "備考/依頼"))
                ws.append((*base, "コピー元"))
                ws.append((*base, marker))
                wb.save(path)
                with self.assertRaises(ValueError):
                    tool.read_groups(path, expected=1)

    def test_multiple_project_columns_filter(self):
        where, params = tool.scope_filter(
            ("phase_id", "variation_id"), ("project_id", "project_info_id"), 7, 8, 9
        )
        self.assertIn(" OR ", where)
        self.assertEqual(params, [7, 7, 8, 9])


if __name__ == "__main__":
    unittest.main()
