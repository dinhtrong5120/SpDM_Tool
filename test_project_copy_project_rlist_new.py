"""Offline R-list replacement checks; SQLite only, no Django/MySQL connection."""

import unittest
from unittest.mock import patch

import Project_copy_project_rlist_new as tool
import test_project_copy_project_new as fixtures


class RListCopyTests(unittest.TestCase):
    def setUp(self):
        fixtures.CopyTests.setUp(self)
        self.db.executescript("""
            INSERT INTO project_r_parameter VALUES(2,1,1,20,'old R'),(2,1,2,20,'keep R');
            CREATE TABLE detail_data_rlist(project_id INTEGER, phase_id INTEGER,
                variation_id INTEGER, r_parameter_id INTEGER, value TEXT);
            INSERT INTO detail_data_rlist VALUES(1,1,1,20,'history'),(1,1,1,20,'history'),
                (2,1,1,20,'old history'),(2,1,2,20,'keep history');
            CREATE TABLE temp_data(id INTEGER PRIMARY KEY,
                project_id INTEGER REFERENCES project_info(id),
                phase_id INTEGER REFERENCES phase(id),
                variation_id INTEGER REFERENCES variation(id),
                r_parameter_id INTEGER REFERENCES r_parameter(id), value TEXT);
            INSERT INTO temp_data VALUES(1,1,1,1,20,'pending'),(2,2,1,1,20,'old');
            CREATE TABLE project_r_parameter_history(id INTEGER PRIMARY KEY,
                project_id INTEGER, phase_id INTEGER, variation_id INTEGER,
                r_parameter_id INTEGER, value TEXT);
            INSERT INTO project_r_parameter_history VALUES(1,1,1,1,20,'audit'),
                (2,2,1,1,20,'old audit');
            CREATE TABLE project_r_parameter_manager_approval_history(
                project_id INTEGER, phase_id INTEGER, variation_id INTEGER,
                r_parameter_id INTEGER, value TEXT,
                FOREIGN KEY(project_id,phase_id,variation_id,r_parameter_id)
                REFERENCES project_r_parameter(project_id,phase_id,variation_id,r_parameter_id)
                ON DELETE CASCADE);
            INSERT INTO project_r_parameter_manager_approval_history VALUES
                (1,1,1,20,'approved'),(2,1,1,20,'old approval');
            CREATE TABLE project_parameter_attachments(id INTEGER PRIMARY KEY,
                project_id INTEGER, phase_id INTEGER, variation_id INTEGER,
                r_parameter_id INTEGER, s3_key TEXT);
            CREATE TABLE project_summary(project_id INTEGER, phase_id INTEGER,
                r_parameter_id INTEGER, category TEXT, value TEXT);
            INSERT INTO project_summary VALUES(1,1,20,'R','source shared'),
                (2,1,20,'R','keep shared'),(2,1,20,'SE','keep SE');
        """)
        self.refresh_copier()

    def refresh_copier(self):
        tables = dict(self.copier.tables)
        declared = list(self.copier.declared)
        for table, in self.db.execute("SELECT name FROM sqlite_master WHERE type='table'"):
            if table in tables:
                continue
            cols = list(self.db.execute(f"PRAGMA table_info({table})"))
            pk = tuple(c[1] for c in sorted(cols, key=lambda c: c[5]) if c[5])
            tables[table] = tool.core.Table(
                tuple(c[1] for c in cols),
                tuple((c[1], c[2], "YES", "", None, "") for c in cols),
                (pk,) if pk else (), "InnoDB",
            )
            foreign_keys = {}
            for fk in self.db.execute(f"PRAGMA foreign_key_list({table})"):
                foreign_keys.setdefault(fk[0], []).append(fk)
            for keys in foreign_keys.values():
                keys.sort(key=lambda k: k[1])
                declared.append(tool.core.Relation(
                    table, tuple(k[3] for k in keys), keys[0][2],
                    tuple(k[4] for k in keys), "FK:offline",
                ))
        with patch.object(tool.core, "metadata", return_value=(tables, declared)):
            self.copier = tool.Copier(self.cursor, "offline")

    def tearDown(self):
        self.db.close()

    def plan(self, **overrides):
        return fixtures.CopyTests.plan(self, **overrides)

    def test_replace_rlist_preserves_other_features_and_variations(self):
        keep_tables = ("project_parameter", "detail_data", "study_group",
                       "study_group_statement", "comments_table", "project_summary")
        before = {t: self.db.execute(f"SELECT * FROM {t}").fetchall() for t in keep_tables}
        _, old = self.plan()
        self.assertLessEqual({t for t, _ in old}, tool.RLIST_TABLES)
        self.copier.apply(old)
        for table in keep_tables:
            self.assertEqual(before[table], self.db.execute(f"SELECT * FROM {table}").fetchall())
        self.assertEqual(self.db.execute(
            "SELECT value FROM project_r_parameter WHERE project_id=2 ORDER BY variation_id"
        ).fetchall(), [("R",), ("keep R",)])
        self.assertEqual(self.db.execute(
            "SELECT value FROM detail_data_rlist WHERE project_id=2 AND variation_id=1"
        ).fetchall(), [("history",), ("history",)])
        for table, value in (("temp_data", "pending"),
                             ("project_r_parameter_history", "audit"),
                             ("project_r_parameter_manager_approval_history", "approved")):
            self.assertEqual(self.db.execute(
                f"SELECT value FROM {table} WHERE project_id=2"
            ).fetchall(), [(value,)])

    def test_preview_does_not_mutate(self):
        before = list(self.db.iterdump())
        self.plan()
        self.assertEqual(before, list(self.db.iterdump()))
        self.assertFalse(tool.RUN_EXECUTE)

    def test_new_setup_copies_only_selected_r_relations(self):
        self.db.executescript("""
            INSERT INTO r_parameter VALUES(21);
            INSERT INTO setup_r_relation VALUES(2,1,21,1);
        """)
        # The full-project copier would also query these logic/RFL tables.
        with patch.object(self.copier, "select", wraps=self.copier.select) as select:
            target, old = self.plan(Drivetrain="4WD", Variation="Renamed")
        self.assertFalse(any(call.args[0] in {"setup_l_relation", "l_r_relation", "rfl"}
                             for call in select.call_args_list))
        self.copier.apply(old)
        self.assertEqual(self.db.execute(
            "SELECT r_parameter_id FROM setup_r_relation WHERE setup_id=?",
            (target["setup"]["id"],),
        ).fetchall(), [(20,)])
        self.assertEqual(self.db.execute(
            "SELECT COUNT(*) FROM project_parameter WHERE project_id=?",
            (target["project"]["id"],),
        ).fetchone()[0], 0)

    def test_external_attachment_blocks_source_and_target(self):
        for project_id in (1, 2):
            with self.subTest(project_id=project_id):
                self.db.execute("DELETE FROM project_parameter_attachments")
                self.db.execute("INSERT INTO project_parameter_attachments VALUES(1,?,1,1,20,'key')",
                                (project_id,))
                with self.assertRaisesRegex(ValueError, "s3_key"):
                    self.plan()

    def test_attachment_without_external_key_is_copied(self):
        self.db.execute("INSERT INTO project_parameter_attachments VALUES(1,1,1,1,20,NULL)")
        _, old = self.plan()
        self.copier.apply(old)
        self.assertEqual(self.db.execute(
            "SELECT COUNT(*) FROM project_parameter_attachments WHERE project_id=2"
        ).fetchone()[0], 1)

    def test_unknown_child_blocks_instead_of_cascading(self):
        self.db.executescript("""
            CREATE TABLE outside_rlist(id INTEGER PRIMARY KEY, project_id INTEGER,
                phase_id INTEGER, variation_id INTEGER, r_parameter_id INTEGER,
                FOREIGN KEY(project_id,phase_id,variation_id,r_parameter_id)
                REFERENCES project_r_parameter(project_id,phase_id,variation_id,r_parameter_id)
                ON DELETE CASCADE);
            INSERT INTO outside_rlist VALUES(1,2,1,1,20);
        """)
        self.refresh_copier()
        with self.assertRaisesRegex(ValueError, "child ngoài R-list"):
            self.plan()


if __name__ == "__main__":
    unittest.main()
