"""Thay dữ liệu R-list theo Project + Phase + Variation trong Excel.

Cùng định dạng Excel và cơ chế resolve/tạo project, setup, variation như
Project_copy_project_new.py. Chỉ thay thế các bảng trong RLIST_TABLES.
Giữ nguyên SE, study/design, RFL, scenario và bảng dùng chung project/phase
(kể cả project_summary không có variation_id).
Copy lịch sử R-list và attachment metadata thuộc scope; có s3_key thì chặn.
Khi đổi setup chỉ bổ sung setup_r_relation cho R parameter được copy.
Mặc định preview, xuất Excel; --execute cần xác nhận chính xác.
Chạy lúc application writers đã dừng do có quan hệ legacy không có FK.
Bản AWS một file: tự chạy qua container spdm-backend và lấy Excel về EC2.
Dùng --input <Excel trên EC2> --output <báo cáo trên EC2> [--execute].
DB lấy từ backend.settings trong container, không sửa configs.ini.
"""

from __future__ import annotations

import argparse
import os
import sys
import uuid
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path


RUN_CONTAINER_NAME = "spdm-backend"
RUN_BACKEND_ROOT = Path("/app")
RUN_INPUT_FILE = Path("QR0112.xlsx")
RUN_REPORT_DIR = Path.cwd() / "output" / "project_copy_rlist_new"
RUN_EXECUTE = False
RUN_EXPECTED_GROUPS = 4
CONTAINER_MARKER = "SPDM_RLIST_PROJECT_COPY_CONTAINER"


def run_on_ec2(argv):
    """Host launcher uses only stdlib; input/report paths belong to EC2."""
    import shutil
    import subprocess
    import tempfile

    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, default=RUN_INPUT_FILE)
    parser.add_argument("--output", type=Path)
    parser.add_argument("--report-dir", type=Path, default=RUN_REPORT_DIR)
    parser.add_argument("--execute", action="store_true")
    parser.add_argument("--validate-excel", action="store_true")
    args = parser.parse_args(argv)
    input_path = args.input.expanduser().resolve()
    if not input_path.is_file():
        parser.error(f"Không tìm thấy Excel: {input_path}. Tải input từ S3 trước.")
    run_id = datetime.now().strftime("%Y%m%d_%H%M%S_") + uuid.uuid4().hex
    output_path = (
        args.output.expanduser().resolve() if args.output else
        args.report_dir.expanduser().resolve()
        / f"Project_copy_project_rlist_new_{run_id}.xlsx"
    )
    if output_path.exists() or output_path == input_path:
        parser.error(f"Không ghi đè input/báo cáo có sẵn: {output_path}")
    if output_path.suffix.lower() != ".xlsx":
        parser.error("--output phải có đuôi .xlsx")
    if shutil.which("docker") is None:
        parser.error("Không tìm thấy Docker; chạy trên EC2 backend.")

    docker = ["docker"]
    inspect_args = ["inspect", "--format", "{{.State.Running}}", RUN_CONTAINER_NAME]
    probe = subprocess.run(docker + inspect_args, capture_output=True, text=True)
    if probe.returncode and os.geteuid() != 0:
        docker = ["sudo", "docker"]
        probe = subprocess.run(docker + inspect_args, capture_output=True, text=True)
    if probe.returncode or probe.stdout.strip() != "true":
        raise RuntimeError(f"Không truy cập được container đang chạy: {RUN_CONTAINER_NAME}")
    subprocess.run(docker + ["exec", RUN_CONTAINER_NAME, "test", "-f",
                             str(RUN_BACKEND_ROOT / "backend" / "settings.py")], check=True)

    remote_dir = f"/tmp/spdm_rlist_project_copy_{run_id}"
    remote_script = f"{remote_dir}/{Path(__file__).name}"
    remote_input = f"{remote_dir}/input.xlsx"
    remote_report = f"{remote_dir}/report.xlsx"
    output_path.parent.mkdir(parents=True, exist_ok=True)
    created = False
    interrupted = False
    code = 1
    try:
        subprocess.run(docker + ["exec", RUN_CONTAINER_NAME, "mkdir", remote_dir], check=True)
        created = True
        for local, remote in ((Path(__file__).resolve(), remote_script),
                              (input_path, remote_input)):
            subprocess.run(docker + ["cp", str(local), f"{RUN_CONTAINER_NAME}:{remote}"], check=True)
        interactive = ["-it"] if sys.stdin.isatty() and sys.stdout.isatty() else ["-i"]
        command = docker + ["exec", *interactive, "-e", f"{CONTAINER_MARKER}=1",
                            "-w", str(RUN_BACKEND_ROOT), RUN_CONTAINER_NAME,
                            "python", "-u", remote_script,
                            "--input", remote_input, "--output", remote_report]
        if args.execute:
            command.append("--execute")
        if args.validate_excel:
            command.append("--validate-excel")
        code = subprocess.run(command, check=False).returncode
        print(f"Tool exit code: {code}", flush=True)
    except KeyboardInterrupt:
        interrupted = True
        code = 130
        print("Đã ngắt launcher; tiến trình container có thể còn chạy. "
              "Kiểm tra DB/trạng thái trước khi chạy lại.", file=sys.stderr)
    finally:
        if created:
            try:
                probe = subprocess.run(docker + ["exec", RUN_CONTAINER_NAME, "test", "-f",
                                                 remote_report], check=False)
                if probe.returncode == 0:
                    # Stage then link atomically: a file created meanwhile is never overwritten.
                    with tempfile.TemporaryDirectory(dir=output_path.parent) as staging:
                        staged = Path(staging) / "report.xlsx"
                        subprocess.run(docker + ["cp", f"{RUN_CONTAINER_NAME}:{remote_report}",
                                                 str(staged)], check=True)
                        if staged.stat().st_uid != os.geteuid():
                            subprocess.run(["sudo", "chown", f"{os.geteuid()}:{os.getegid()}",
                                            str(staged)], check=True)
                        staged.chmod(0o600)
                        os.link(staged, output_path)
                    print(f"Excel trên EC2: {output_path}", flush=True)
                elif probe.returncode != 1:
                    raise RuntimeError("Không kiểm tra được Excel trong container")
                elif not args.validate_excel:
                    print("Chưa có Excel; xem lỗi phía trên.", file=sys.stderr)
                    code = code or 1
                if interrupted:
                    print(f"Giữ thư mục để kiểm tra: {RUN_CONTAINER_NAME}:{remote_dir}",
                          file=sys.stderr)
                else:
                    subprocess.run(docker + ["exec", RUN_CONTAINER_NAME, "rm", "-rf",
                                             remote_dir], check=True)
            except (OSError, RuntimeError, subprocess.SubprocessError) as error:
                raise RuntimeError(
                    f"Lấy báo cáo/dọn file thất bại ({type(error).__name__}); giữ file tại "
                    f"{RUN_CONTAINER_NAME}:{remote_report}. "
                    "Dùng docker cp lấy lại Excel; kiểm tra DB đã commit chưa trước khi chạy lại."
                ) from error
    return code


if __name__ == "__main__":
    if os.environ.get(CONTAINER_MARKER) == "1":
        if not (RUN_BACKEND_ROOT / "backend" / "settings.py").is_file():
            print(f"Backend không phù hợp: thiếu {RUN_BACKEND_ROOT}/backend/settings.py",
                  file=sys.stderr)
            raise SystemExit(1)
    elif not (RUN_BACKEND_ROOT / "backend" / "settings.py").is_file():
        import subprocess

        try:
            raise SystemExit(run_on_ec2(sys.argv[1:]))
        except KeyboardInterrupt:
            raise SystemExit(130)
        except (OSError, RuntimeError, subprocess.SubprocessError) as error:
            print(f"AWS launcher: {error}", file=sys.stderr)
            raise SystemExit(1)

from dataclasses import dataclass, replace  # noqa: E402
from types import SimpleNamespace  # noqa: E402
import re  # noqa: E402

from openpyxl import Workbook, load_workbook  # noqa: E402
from openpyxl.styles import Font, PatternFill  # noqa: E402

# Helper metadata/FK được gộp từ Project_copy_from_old.py để upload một file.
LEGACY_PROJECT_TABLES = {
    "project_parameter",
    "project_r_parameter",
    "detail_data",
    "detail_data_rlist",
    "detail_data_design",
    "test_project_senario_parameter",
    "project_statement",
    "project_parameter_attachments",
    "parameter_map_relation",
    "prj_rfl",
    "project_scenario_parameter",
    "project_r_parameter_history",
    "project_r_parameter_manager_approval_history",
    "studies_comparison_dashboard_settings",
    "temp_project_parameter",
    "project_se_notification",
    "project_se_notification_target",
    "project_se_input_completion",
    "project_se_confirmation_history",
    "study_id_note",
    "study_group",
}

SNAPSHOT_TABLES = {
    "bk_prj_rfl_20260901", "bk_project_parameter_20260901",
    "bk_project_r_parameter_20260901", "bk_test_project_senario_parameter_20260901",
    "zz_oos_pp", "zz_oos_prp", "zz_oos_rfl", "zz_oos_tsp",
}

LEGACY_RELATIONS = [
    ("comments_table", ("statement_id",), "study_group_statement", ("id",), True),
    ("se_parameter_target_list", ("se_parameter_id",), "se_parameter", ("id",), True),
    ("se_parameter_usage_domain", ("se_parameter_id",), "se_parameter", ("id",), True),
    ("se_parameter_target_list", ("target_list_id",), "target_list", ("id",), False),
    ("se_parameter_usage_domain", ("usage_domain_id",), "usage_domain", ("id",), False),
    ("study_id_links", ("study_links_note",), "study_id_note", ("id",), True),
    ("study_group_statement", ("study_group_id",), "study_group", ("id",), True),
    ("statement_history", ("study_group_id",), "study_group", ("id",), True),
    ("statement_history", ("statement_id",), "study_group_statement", ("id",), False),
    (
        "project_parameter_attachments",
        ("type_id",),
        "project_parameter_attachment_types",
        ("id",),
        False,
    ),
    ("detail_data_sim", ("id",), "test_project_senario_parameter", ("id",), True),
    (
        "project_se_notification_target",
        ("notification_id",),
        "project_se_notification",
        ("id",),
        False,
    ),
    ("prj_rfl", ("rfl_id",), "rfl", ("id",), False),
    ("rfl", ("requirement_s_id",), "setup_r_relation", ("id",), False),
    ("rfl", ("logic_s_id",), "setup_l_relation", ("id",), False),
    ("rfl", ("function_id",), "f_parameter", ("id",), False),
    ("l_r_relation", ("l_s_id",), "setup_l_relation", ("id",), True),
    ("l_r_relation", ("r_s_id",), "setup_r_relation", ("id",), False),
    ("usecase_detail", ("usecase_id",), "usecase", ("id",), True),
]

LEGACY_COLUMNS = {
    "project_id": "project_info",
    "project_info_id": "project_info",
    "phase_id": "phase",
    "variation_id": "variation",
    "setup_id": "setup",
    "lot_id": "lot",
    "family_id": "family",
    "architecture_id": "architecture",
    "destination_id": "destination",
    "drivetrain_id": "drivetrain",
    "body_type_id": "body_type",
    "se_parameter_id": "se_parameter",
    "r_parameter_id": "r_parameter",
    "f_parameter_id": "f_parameter",
    "l_parameter_id": "l_parameter",
    "wp_id": "wp",
    "unit_id": "units",
    "hierarchy_id": "hierarchy",
    "usecase_id": "usecase",
    "usecase_parameter_id": "usecase_parameter",
    "map_variable_id": "map_variable",
    "senario_parameter_id": "test_senario_list_parameter",
    "scenario_parameter_id": "test_senario_list_parameter",
}

LEGACY_COLUMN_TABLES = LEGACY_PROJECT_TABLES | {
    "project_info",
    "setup",
    "se_parameter",
    "r_parameter",
    "f_parameter",
    "l_parameter",
    "setup_r_relation",
    "setup_l_relation",
    "usecase_detail",
    "map_structure",
    "detail_data_map_name",
    "detail_data_map",
    "test_senario_list_parameter",
}

def ident(value):
    if not isinstance(value, str) or not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", value):
        raise ValueError(f"Invalid SQL identifier: {value!r}")
    return f"`{value}`"

def predicate(columns, values, json_columns=frozenset()):
    if not columns or len(columns) != len(values):
        raise ValueError("Nonempty columns and matching values required")
    # A bound JSON document is a SQL string; explicitly parse it before comparison.
    conditions = [
        f"{ident(c)} <=> CAST(%s AS JSON)"
        if c in json_columns
        else f"{ident(c)} <=> %s"
        for c in columns
    ]
    return " AND ".join(conditions), list(values)

@dataclass(frozen=True)
class Relation:
    child: str
    columns: tuple
    parent: str
    parent_columns: tuple
    source: str
    children: bool = False
    when: tuple = ()

    def applies(self, data):
        return not self.when or data.get(self.when[0]) == self.when[1]

@dataclass
class Table:
    columns: tuple
    signature: tuple
    unique: tuple
    engine: str
    generated: frozenset = frozenset()
    triggers: tuple = ()
    json_columns: frozenset = frozenset()

def metadata(cur, schema):
    cur.execute(
        """
        SELECT TABLE_NAME, ENGINE FROM information_schema.TABLES
        WHERE TABLE_SCHEMA = %s AND TABLE_TYPE = 'BASE TABLE'
    """,
        [schema],
    )
    engines = dict(cur.fetchall())
    cur.execute(
        """
        SELECT TABLE_NAME, COLUMN_NAME, COLUMN_TYPE, IS_NULLABLE, EXTRA,
               COLLATION_NAME, GENERATION_EXPRESSION
        FROM information_schema.COLUMNS WHERE TABLE_SCHEMA = %s
        ORDER BY TABLE_NAME, ORDINAL_POSITION
    """,
        [schema],
    )
    columns = defaultdict(list)
    for row in cur.fetchall():
        if row[0] in engines:
            ident(row[0])
            ident(row[1])
            columns[row[0]].append(row[1:])
    cur.execute(
        """
        SELECT TABLE_NAME, INDEX_NAME, COLUMN_NAME, SUB_PART
        FROM information_schema.STATISTICS
        WHERE TABLE_SCHEMA = %s AND NON_UNIQUE = 0
        ORDER BY TABLE_NAME, INDEX_NAME, SEQ_IN_INDEX
    """,
        [schema],
    )
    indexes = defaultdict(lambda: defaultdict(list))
    for table, name, column, prefix in cur.fetchall():
        indexes[table][name].append((column, prefix))
    tables = {}
    for name, cols in columns.items():
        keys = []
        for index, parts in sorted(
            indexes[name].items(), key=lambda x: x[0] != "PRIMARY"
        ):
            if any(c is None or prefix is not None for c, prefix in parts):
                raise ValueError(
                    f"Unsupported expression/prefix unique index: {schema}.{name}.{index}"
                )
            keys.append(tuple(c for c, _ in parts))
        generated = frozenset(c[0] for c in cols if c[5])
        tables[name] = Table(
            tuple(c[0] for c in cols),
            tuple(cols),
            tuple(keys),
            engines[name],
            generated,
            json_columns=frozenset(c[0] for c in cols if c[1].lower() == "json"),
        )
    cur.execute(
        """
        SELECT k.TABLE_NAME, k.CONSTRAINT_NAME, k.COLUMN_NAME,
               k.REFERENCED_TABLE_SCHEMA, k.REFERENCED_TABLE_NAME,
               k.REFERENCED_COLUMN_NAME
        FROM information_schema.KEY_COLUMN_USAGE k
        JOIN information_schema.TABLES t
          ON t.TABLE_SCHEMA = k.TABLE_SCHEMA AND t.TABLE_NAME = k.TABLE_NAME
        WHERE k.TABLE_SCHEMA = %s AND k.REFERENCED_TABLE_NAME IS NOT NULL
          AND t.TABLE_TYPE = 'BASE TABLE'
        ORDER BY k.TABLE_NAME, k.CONSTRAINT_NAME, k.ORDINAL_POSITION
    """,
        [schema],
    )
    groups = defaultdict(list)
    for child, name, col, parent_schema, parent, parent_col in cur.fetchall():
        groups[child, name, parent_schema, parent].append((col, parent_col))
    relations = []
    for (child, name, parent_schema, parent), pairs in groups.items():
        if parent_schema != schema:
            raise ValueError(f"Cross-schema FK unsupported: {schema}.{child}.{name}")
        relations.append(
            Relation(
                child,
                tuple(p[0] for p in pairs),
                parent,
                tuple(p[1] for p in pairs),
                f"FK:{name}",
            )
        )
    cur.execute(
        """
        SELECT EVENT_OBJECT_TABLE, TRIGGER_NAME FROM information_schema.TRIGGERS
        WHERE TRIGGER_SCHEMA = %s
    """,
        [schema],
    )
    triggers = defaultdict(list)
    for table, trigger in cur.fetchall():
        triggers[table].append(trigger)
    for table, names in triggers.items():
        tables[table] = replace(tables[table], triggers=tuple(sorted(names)))
    return tables, relations

def add_legacy(tables, relations):
    result = list(relations)
    specs = list(LEGACY_RELATIONS)
    for table in sorted(LEGACY_COLUMN_TABLES & tables.keys()):
        for column, parent in LEGACY_COLUMNS.items():
            if column in tables[table].columns:
                specs.append((table, (column,), parent, ("id",), False))
    for child, columns, parent, parent_columns, children in specs:
        if child not in tables or not set(columns) <= set(tables[child].columns):
            continue
        # A declared FK on these columns takes precedence over the legacy mapping.
        declared = [r for r in result if r.child == child and r.columns == columns]
        if declared:
            if children:
                for rel in declared:
                    if rel.parent != parent or rel.parent_columns != parent_columns:
                        raise ValueError(
                            f"Reviewed relationship disagrees with FK: {child}{columns}"
                        )
                    result[result.index(rel)] = replace(rel, children=True)
            continue
        if parent not in tables or not set(parent_columns) <= set(
            tables[parent].columns
        ):
            raise ValueError(
                f"Legacy parent missing: {child}{columns} -> {parent}{parent_columns}"
            )
        result.append(
            Relation(child, columns, parent, parent_columns, "LEGACY", children)
        )
    if "test_senario_list_parameter" in tables:
        for column, parent, discriminator, value in (
            ("parent_id", "se_parameter", "category", "SE"),
            ("rflid", "r_parameter", "rflcategory", "R"),
            ("rflid", "f_parameter", "rflcategory", "F"),
            ("rflid", "l_parameter", "rflcategory", "L"),
        ):
            if (
                column in tables["test_senario_list_parameter"].columns
                and parent in tables
            ):
                result.append(
                    Relation(
                        "test_senario_list_parameter",
                        (column,),
                        parent,
                        ("id",),
                        "LEGACY:DISCRIMINATOR",
                        when=(discriminator, value),
                    )
                )
    return result

def dependency_order(dependencies):
    remaining = {key: set(values) for key, values in dependencies.items()}
    order = []
    while remaining:
        ready = [key for key, values in remaining.items() if not values]
        if not ready:
            raise ValueError("Cyclic dependencies require explicit review")
        order.extend(ready)
        for key in ready:
            del remaining[key]
        for values in remaining.values():
            values.difference_update(ready)
    return order

def excel_value(value):
    # Always store strings as text, preventing formula injection from DB contents.
    if value is None or isinstance(value, (int, float, bool)):
        return value
    return str(value)[:32000]

core = SimpleNamespace(LEGACY_COLUMNS=LEGACY_COLUMNS, LEGACY_COLUMN_TABLES=LEGACY_COLUMN_TABLES, LEGACY_PROJECT_TABLES=LEGACY_PROJECT_TABLES, LEGACY_RELATIONS=LEGACY_RELATIONS, Relation=Relation, SNAPSHOT_TABLES=SNAPSHOT_TABLES, Table=Table, add_legacy=add_legacy, dependency_order=dependency_order, excel_value=excel_value, ident=ident, metadata=metadata, predicate=predicate)



class PlanReads:
    """Recheck every data read with current locking reads after confirmation."""

    def __init__(self, cursor):
        self.cursor = cursor
        self.snapshots = {}
        self.rows = iter(())

    @staticmethod
    def digest(rows):
        import hashlib

        return hashlib.sha256(repr(sorted(map(repr, rows))).encode()).digest()

    def execute(self, sql, params=()):
        self.cursor.execute(sql, params)
        rows = list(self.cursor.fetchall())
        self.rows = iter(rows)
        if "information_schema" not in sql.lower():
            key = (sql.strip().rstrip(";"), tuple(params))
            digest = self.digest(rows)
            if key in self.snapshots and self.snapshots[key] != digest:
                raise ValueError("Dữ liệu thay đổi khi lập kế hoạch; hãy preview lại")
            self.snapshots[key] = digest

    def fetchall(self):
        return list(self.rows)

    def fetchone(self):
        return next(self.rows, None)

    def revalidate(self):
        for (sql, params), expected in self.snapshots.items():
            self.cursor.execute(sql + " FOR UPDATE", params)
            if self.digest(self.cursor.fetchall()) != expected:
                raise ValueError("Dữ liệu đã thay đổi sau preview; hủy trước khi ghi. "
                                 "Hãy kiểm tra và chạy preview lại.")

HEADERS = (
    "Project",
    "Destination",
    "Drivetrain",
    "Powertrain",
    "Body type",
    "Lot",
    "Phase",
    "Variation",
)
MASTER_FIELDS = {
    "Destination": ("destination", "destination"),
    "Drivetrain": ("drivetrain", "drivetrain"),
    "Powertrain": ("architecture", "architecturename"),
    "Body type": ("body_type", "body_type"),
    "Lot": ("lot", "lot"),
    "Phase": ("phase", "phase"),
    "Variation": ("variation", "variation"),
}
SETUP_FIELDS = {
    "Destination": "destination_id",
    "Drivetrain": "drivetrain_id",
    "Powertrain": "architecture_id",
    "Body type": "body_type_id",
}
# R-list tables reviewed against backend schema and rlist/views.py.
RLIST_TABLES = frozenset({
    "project_r_parameter",
    "detail_data_rlist",
    "temp_data",
    "project_r_parameter_history",
    "project_r_parameter_manager_approval_history",
    "project_parameter_attachments",
})
REVIEWED = RLIST_TABLES
q = core.ident


def read_groups(path, expected=RUN_EXPECTED_GROUPS):
    """Repeated headers delimit groups; only exact request markers are accepted."""
    groups, source, targets, positions = [], None, [], None
    workbook = load_workbook(path, read_only=True, data_only=False)
    try:
        for number, row in enumerate(workbook.active.iter_rows(values_only=True), 1):
            if not any(v is not None and str(v).strip() for v in row):
                continue
            values = [str(v).strip() if v is not None else "" for v in row]
            if "Project" in values and "備考/依頼" in values:
                if source:
                    if not targets:
                        raise ValueError(f"Nguồn dòng {source['row']} không có đích")
                    groups.append((source, targets))
                positions = {v: i for i, v in enumerate(values) if v}
                if not set((*HEADERS, "備考/依頼")) <= positions.keys():
                    raise ValueError(f"Thiếu header ở dòng {number}")
                source, targets = None, []
                continue
            if positions is None:
                raise ValueError(f"Dữ liệu trước header ở dòng {number}")
            item = {h: values[positions[h]] for h in (*HEADERS, "備考/依頼")}
            if any(not item[h] or item[h].startswith("=") for h in item):
                raise ValueError(f"Dòng {number}: ô trống/formula không được hỗ trợ")
            item["row"] = number
            marker = item.pop("備考/依頼")
            if marker == "コピー元":
                if source:
                    raise ValueError(f"Hai nguồn trong cùng cụm, dòng {number}")
                source = item
            elif marker == "コピー元をコピーして名前を変更" and source:
                targets.append(item)
            else:
                raise ValueError(f"Dòng {number}: marker hoặc thứ tự nguồn/đích sai")
        if source:
            if not targets:
                raise ValueError("Cụm cuối không có đích")
            groups.append((source, targets))
    finally:
        workbook.close()
    if len(groups) != expected:
        raise ValueError(f"Cần {expected} cụm; tìm thấy {len(groups)}")
    sources = [tuple(s[h] for h in HEADERS) for s, _ in groups]
    destinations = [tuple(t[h] for h in HEADERS) for _, ts in groups for t in ts]
    if len(set(sources)) != len(sources):
        raise ValueError("Nguồn bị lặp")
    if len(set(destinations)) != len(destinations):
        raise ValueError("Đích bị lặp")
    if set(sources) & set(destinations):
        raise ValueError("Đích trùng nguồn; không được thay dữ liệu nguồn")
    return groups


def scope_filter(columns, project_columns, project, phase, variation):
    if not project_columns:
        raise ValueError("Thiếu cột project")
    clauses = ["(" + " OR ".join(f"{q(c)} = %s" for c in project_columns) + ")"]
    params = [project] * len(project_columns)
    for column, value in (("phase_id", phase), ("variation_id", variation)):
        if column in columns:
            clauses.append(f"{q(column)} = %s")
            params.append(value)
    return " AND ".join(clauses), params


class Copier:
    def __init__(self, cursor, database):
        self.cur, self.database = cursor, database
        self.tables, declared = core.metadata(cursor, database)
        self.declared = declared
        self.relations = core.add_legacy(self.tables, declared)
        self.pending, self.next_ids, self.audit, self.targets = [], {}, [], []
        self.coverage = []

    def select(self, table, columns=(), values=()):
        meta = self.tables[table]
        where, params = (
            core.predicate(columns, values, meta.json_columns)
            if columns
            else ("1=1", [])
        )
        self.cur.execute(
            f"SELECT {', '.join(map(q, meta.columns))} FROM {q(table)} WHERE {where}",
            params,
        )
        return [dict(zip(meta.columns, row)) for row in self.cur.fetchall()]

    def validate_table(self, table):
        meta = self.tables[table]
        if meta.engine != "InnoDB" or meta.triggers or meta.generated:
            raise ValueError(
                f"{table}: cần InnoDB, không trigger/generated column chưa review"
            )

    def allocate(self, table):
        if table not in self.next_ids:
            self.cur.execute(f"SELECT MAX(`id`) FROM {q(table)}")
            self.next_ids[table] = int(self.cur.fetchone()[0] or 0)
        self.next_ids[table] += 1
        return self.next_ids[table]

    def insert_plan(self, table, data, row_number, action="INSERT"):
        self.validate_table(table)
        self.pending.append((table, data))
        self.audit.append(
            (row_number, table, action, 1, "FK + reviewed legacy; remapped IDs")
        )
        return data

    def find(self, table, columns, values):
        rows = self.select(table, columns, values)
        rows += [
            r
            for t, r in self.pending
            if t == table and all(r[c] == v for c, v in zip(columns, values))
        ]
        if len(rows) > 1:
            raise ValueError(f"{table}: nhiều bản ghi khớp {columns}; cần làm rõ")
        return rows[0] if rows else None

    def resolve(self, item, template=None):
        candidates = {}
        for label, (table, column) in MASTER_FIELDS.items():
            rows = self.select(table, (column,), (item[label],))
            rows += [
                r for t, r in self.pending if t == table and r[column] == item[label]
            ]
            # A name is not necessarily unique (notably body_type). Resolve the
            # complete project/setup first rather than rejecting duplicate names.
            rows = [r for r in rows if str(r[column]).strip() == item[label]]
            if not rows:
                if label != "Variation" or template is None:
                    raise ValueError(
                        f"Dòng {item['row']}: thiếu master {label}={item[label]}"
                    )
                master = dict(template["variation"])
                master.update(id=self.allocate(table), variation=item[label])
                self.insert_plan(table, master, item["row"], "CREATE_VARIATION")
                rows = [master]
            candidates[label] = {r["id"]: r for r in rows}

        setups = self.select("setup") + [r for t, r in self.pending if t == "setup"]
        setups = {
            r["id"]: r
            for r in setups
            if all(r[c] in candidates[h] for h, c in SETUP_FIELDS.items())
        }
        projects = self.select("project_info", ("project_code",), (item["Project"],))
        projects += [
            r
            for t, r in self.pending
            if t == "project_info" and r["project_code"] == item["Project"]
        ]
        projects = [
            r
            for r in projects
            if str(r["project_code"]).strip() == item["Project"]
            and r["setup_id"] in setups
            and r["lot_id"] in candidates["Lot"]
        ]
        if len(projects) > 1:
            raise ValueError(
                f"Dòng {item['row']}: nhiều project khớp đầy đủ tổ hợp: {[r['id'] for r in projects]}"
            )

        def choose(label, preferred=None):
            rows = candidates[label]
            if preferred in rows:
                return rows[preferred]
            return rows[min(rows)]

        project = projects[0] if projects else None
        if project:
            setup = setups[project["setup_id"]]
            lot = candidates["Lot"][project["lot_id"]]
        else:
            if template is None:
                raise ValueError(f"Dòng {item['row']}: không tìm thấy project nguồn")
            if len(setups) > 1:
                # Preserve the source identity for unchanged setup dimensions.
                setups = {
                    i: s
                    for i, s in setups.items()
                    if all(
                        template["setup"][c] not in candidates[h]
                        or s[c] == template["setup"][c]
                        for h, c in SETUP_FIELDS.items()
                    )
                }
            setup = (
                min(
                    setups.values(),
                    key=lambda s: (*[s[c] for c in SETUP_FIELDS.values()], s["id"]),
                )
                if setups
                else None
            )
            if setup is None:
                setup = dict(template["setup"])
                setup.update(
                    {
                        c: choose(h, template["setup"][c])["id"]
                        for h, c in SETUP_FIELDS.items()
                    }
                )
                setup["id"] = self.allocate("setup")
                self.insert_plan("setup", setup, item["row"], "CREATE_SETUP")
            lot = choose("Lot", template["project"]["lot_id"])
            project = dict(template["project"])
            project.update(
                id=self.allocate("project_info"),
                project_code=item["Project"],
                setup_id=setup["id"],
                lot_id=lot["id"],
            )
            self.insert_plan("project_info", project, item["row"], "CREATE_PROJECT")
        return {
            "project": project,
            "setup": setup,
            "phase": choose("Phase", template["phase"]["id"] if template else None),
            "variation": choose(
                "Variation", template["variation"]["id"] if template else None
            ),
            "row": item["row"],
        }

    def project_columns(self, table):
        cols = set()
        for rel in self.declared:
            if (
                rel.child == table
                and rel.parent == "project_info"
                and rel.parent_columns == ("id",)
            ):
                cols.update(rel.columns)
        cols.update(set(self.tables[table].columns) & {"project_id", "project_info_id"})
        return sorted(cols)

    def in_scope(self, table, data, entity):
        for c in self.project_columns(table):
            if data[c] is not None and data[c] != entity["project"]["id"]:
                return False
        return all(
            c not in data or data[c] == entity[k]["id"]
            for c, k in (("phase_id", "phase"), ("variation_id", "variation"))
        )

    def graph(self, entity):
        records = {}

        def add(table, rows):
            self.validate_table(table)
            counts = Counter(
                tuple(r[c] for c in self.tables[table].columns) for r in rows
            )
            changed = False
            for values, count in counts.items():
                key = (table, values)
                if key not in records:
                    records[key] = (
                        dict(zip(self.tables[table].columns, values)),
                        count,
                    )
                    changed = True
            return changed

        for table, meta in self.tables.items():
            cols = self.project_columns(table)
            if not cols or table in core.SNAPSHOT_TABLES:
                continue
            where, params = scope_filter(
                meta.columns,
                cols,
                entity["project"]["id"],
                entity["phase"]["id"],
                entity["variation"]["id"],
            )
            self.cur.execute(
                f"SELECT {', '.join(map(q, meta.columns))} FROM {q(table)} WHERE {where}",
                params,
            )
            rows = [dict(zip(meta.columns, r)) for r in self.cur.fetchall()]
            scoped = {"phase_id", "variation_id"} <= set(meta.columns)
            self.coverage.append(
                (
                    entity["row"],
                    table,
                    len(rows),
                    "REPLACE_SCOPE" if scoped else "KEEP_SHARED_PROJECT_OR_PHASE",
                )
            )
            if table not in RLIST_TABLES:
                self.coverage[-1] = (
                    entity["row"], table, len(rows), "KEEP_OUTSIDE_RLIST"
                )
                continue
            if not scoped or not rows:
                continue
            declared_cols = {
                c
                for r in self.declared
                if r.child == table and r.parent == "project_info"
                for c in r.columns
            }
            if table not in REVIEWED and not set(cols) <= declared_cols:
                raise ValueError(f"{table}: project reference chưa review")
            if any(not self.in_scope(table, r, entity) for r in rows):
                raise ValueError(f"{table}: một record liên kết nhiều project")
            add(table, rows)
        changed, queried = True, set()
        while changed:
            changed = False
            for (table, _), (data, _) in list(records.items()):
                for rel in self.relations:
                    if rel.parent != table:
                        continue
                    values = tuple(data[c] for c in rel.parent_columns)
                    query = (rel, values)
                    if None in values or query in queried:
                        continue
                    queried.add(query)
                    # Legacy joins to non-unique IDs must identify one parent globally.
                    if len(self.select(table, rel.parent_columns, values)) != 1:
                        raise ValueError(
                            f"{table}{rel.parent_columns}: parent không duy nhất"
                        )
                    rows = [
                        r
                        for r in self.select(rel.child, rel.columns, values)
                        if rel.applies(r)
                    ]
                    if rows and rel.child not in RLIST_TABLES:
                        raise ValueError(
                            f"{table} -> {rel.child}: child ngoài R-list; "
                            "chặn để tránh xóa/copy dữ liệu ngoài phạm vi"
                        )
                    for child in rows:
                        if not self.in_scope(rel.child, child, entity):
                            raise ValueError(
                                f"{table} -> {rel.child}: child nằm ngoài phạm vi đích"
                            )
                    changed |= add(rel.child, rows)
        for (table, _), (data, _) in records.items():
            if data.get("s3_key"):
                raise ValueError(
                    f"{table}: có s3_key; cần copy file/S3 và cấp key riêng trước"
                )
            covered = {
                c
                for r in self.relations
                if r.child == table and r.applies(data)
                for c in r.columns
            }
            for col, value in data.items():
                if (
                    value is not None
                    and value != ""
                    and col.endswith("_id")
                    and col not in covered | {"study_id", "auto_judge_id"}
                ):
                    if (col,) not in self.tables[table].unique:
                        raise ValueError(
                            f"{table}.{col}: populated reference chưa review"
                        )
        return records

    def remaining_references(self, entity):
        """Direct references retained outside this exact phase/variation."""
        retained = {}
        for table, meta in self.tables.items():
            cols = self.project_columns(table)
            if not cols:
                continue
            project = entity["project"]["id"]
            where = "(" + " OR ".join(f"{q(c)} = %s" for c in cols) + ")"
            params = [project] * len(cols)
            if {"phase_id", "variation_id"} <= set(meta.columns):
                # NULL scope keys are also retained; SQL NOT (=) would miss them.
                where += " AND NOT (`phase_id` <=> %s AND `variation_id` <=> %s)"
                params += [entity["phase"]["id"], entity["variation"]["id"]]
            self.cur.execute(f"SELECT COUNT(*) FROM {q(table)} WHERE {where}", params)
            count = self.cur.fetchone()[0]
            if count:
                retained[table] = count
        return retained

    def order(self, graph):
        deps = {key: set() for key in graph}
        for key, (data, _) in graph.items():
            for rel in self.relations:
                if rel.child != key[0] or not rel.applies(data):
                    continue
                values = tuple(data[c] for c in rel.columns)
                if None in values:
                    continue
                parents = {
                    p
                    for p, (r, _) in graph.items()
                    if p[0] == rel.parent
                    and tuple(r[c] for c in rel.parent_columns) == values
                }
                if len(parents) > 1:
                    raise ValueError(f"{rel.parent}: parent mapping không duy nhất")
                deps[key].update(parents - {key})
                if key in parents:
                    raise ValueError(f"{key[0]}: self reference cần review riêng")
        return core.dependency_order(deps)

    def support_parent(self, table, data, source, target, cache):
        """Copy setup-specific dependencies; all other masters remain shared."""
        key = (table, tuple(data[c] for c in self.tables[table].columns))
        if key in cache:
            return cache[key]
        if table in {"setup_l_relation", "l_r_relation", "rfl"}:
            raise ValueError(f"{table}: setup dependency ngoài phạm vi R-list")
        if table != "setup_r_relation":
            if self.project_columns(table):
                raise ValueError(
                    f"{table}: parent dùng chung có project, không thể suy ra phạm vi"
                )
            return data
        if source["setup"]["id"] == target["setup"]["id"]:
            return data
        result = dict(data)
        if "setup_id" in result:
            if result["setup_id"] != source["setup"]["id"]:
                raise ValueError(f"{table}: setup dependency nằm ngoài nguồn")
            result["setup_id"] = target["setup"]["id"]
        for rel in self.relations:
            if rel.child != table or rel.parent == "setup" or not rel.applies(data):
                continue
            values = tuple(data[c] for c in rel.columns)
            if None in values:
                continue
            parents = self.select(rel.parent, rel.parent_columns, values)
            if len(parents) != 1:
                raise ValueError(
                    f"{table} -> {rel.parent}: thiếu/không duy nhất parent"
                )
            parent = self.support_parent(rel.parent, parents[0], source, target, cache)
            result.update(zip(rel.columns, (parent[c] for c in rel.parent_columns)))
        keys = [k for k in self.tables[table].unique if "id" not in k]
        if not keys:
            raise ValueError(
                f"{table}: thiếu business unique key để tái sử dụng setup relation"
            )
        natural = keys[0]
        existing = self.find(table, natural, tuple(result[c] for c in natural))
        if existing:
            # Never change a shared setup relation's payload.
            if any(existing[c] != result[c] for c in result if c != "id"):
                raise ValueError(f"{table}: setup đích có cùng key nhưng khác nội dung")
            result = existing
        else:
            result["id"] = self.allocate(table)
            self.insert_plan(table, result, target["row"], "CREATE_SETUP_RELATION")
        cache[key] = result
        return result

    def clone(self, graph, source, target):
        mapped, cache = {}, {}
        # R-list joins need the target setup/R links, not logic or RFL links.
        if source["setup"]["id"] != target["setup"]["id"]:
            r_ids = {
                data["r_parameter_id"]
                for (table, _), (data, _) in graph.items()
                if table == "project_r_parameter"
            }
            if "setup_r_relation" in self.tables:
                for relation in self.select(
                    "setup_r_relation", ("setup_id",), (source["setup"]["id"],)
                ):
                    if relation["r_parameter_id"] in r_ids:
                        self.support_parent(
                            "setup_r_relation", relation, source, target, cache
                        )
        for key in self.order(graph):
            table = key[0]
            original, count = graph[key]
            data = dict(original)
            for col in self.project_columns(table):
                if data[col] is not None:
                    data[col] = target["project"]["id"]
            for col, label in (("phase_id", "phase"), ("variation_id", "variation")):
                if col in data:
                    data[col] = target[label]["id"]
            if "id" in data and data["id"] is not None:
                col_type = next(
                    s[1] for s in self.tables[table].signature if s[0] == "id"
                )
                if "int" in col_type.lower():
                    data["id"] = self.allocate(table)
                elif "char" in col_type.lower():
                    length = int(col_type.split("(")[1].split(")")[0])
                    data["id"] = uuid.uuid4().hex[: min(length, 32)]
                    if self.select(table, ("id",), (data["id"],)):
                        raise ValueError(f"{table}: ID mới bị trùng; chạy lại preview")
                else:
                    raise ValueError(f"{table}.id: kiểu dữ liệu chưa hỗ trợ")
            for rel in self.relations:
                if rel.child != table or not rel.applies(original):
                    continue
                values = tuple(original[c] for c in rel.columns)
                if None in values or rel.parent in {
                    "project_info",
                    "phase",
                    "variation",
                }:
                    continue
                parents = [
                    k
                    for k, (r, _) in graph.items()
                    if k[0] == rel.parent
                    and tuple(r[c] for c in rel.parent_columns) == values
                ]
                if parents:
                    parent = mapped[parents[0]]
                else:
                    found = self.select(rel.parent, rel.parent_columns, values)
                    if len(found) != 1:
                        raise ValueError(
                            f"{table} -> {rel.parent}: parent thiếu/không duy nhất"
                        )
                    parent = self.support_parent(
                        rel.parent, found[0], source, target, cache
                    )
                data.update(zip(rel.columns, (parent[c] for c in rel.parent_columns)))
            mapped[key] = data
            for _ in range(count):
                self.insert_plan(table, data, target["row"])

    def check_inserts(self, deletions):
        """Validate every unique key before any DELETE; allow only planned replacements."""
        modified = {t for t, _ in self.pending} | {t for t, _ in deletions}
        self.cur.execute(
            """
            SELECT TABLE_SCHEMA, TABLE_NAME, REFERENCED_TABLE_NAME
            FROM information_schema.KEY_COLUMN_USAGE
            WHERE REFERENCED_TABLE_SCHEMA = %s AND TABLE_SCHEMA <> %s
        """,
            [self.database, self.database],
        )
        if any(parent in modified for _, _, parent in self.cur.fetchall()):
            raise ValueError("Có incoming FK từ schema khác; cần review riêng")
        seen = defaultdict(dict)
        for table, data in self.pending:
            for columns in self.tables[table].unique:
                values = tuple(data[c] for c in columns)
                if None in values:
                    continue
                key = (columns, values)
                if key in seen[table]:
                    raise ValueError(f"{table}: planned unique key bị trùng")
                seen[table][key] = True
                for existing in self.select(table, columns, values):
                    row_key = (
                        table,
                        tuple(existing[c] for c in self.tables[table].columns),
                    )
                    if row_key not in deletions:
                        raise ValueError(
                            f"{table}: unique key xung đột với dữ liệu ngoài phạm vi thay thế"
                        )

    def apply(self, deletions):
        for table, values in reversed(self.order(deletions)):
            _, count = deletions[(table, values)]
            where, params = core.predicate(
                self.tables[table].columns, values, self.tables[table].json_columns
            )
            self.cur.execute(
                f"DELETE FROM {q(table)} WHERE {where} LIMIT %s", [*params, count]
            )
            if self.cur.rowcount != count:
                raise ValueError(f"{table}: DELETE rowcount thay đổi")
        for table, data in self.pending:
            cols = self.tables[table].columns
            self.cur.execute(
                f"INSERT INTO {q(table)} ({', '.join(map(q, cols))}) VALUES ({', '.join(['%s'] * len(cols))})",
                [data[c] for c in cols],
            )
            if self.cur.rowcount != 1:
                raise ValueError(f"{table}: INSERT rowcount sai")
        expected = Counter(
            (t, tuple(r[c] for c in self.tables[t].columns)) for t, r in self.pending
        )
        for (table, values), count in expected.items():
            rows = self.select(table, self.tables[table].columns, values)
            exact = sum(
                tuple(r[c] for c in self.tables[table].columns) == values for r in rows
            )
            if exact < count:
                raise ValueError(f"{table}: kiểm tra sau INSERT không đạt")


def write_report(path, info, copier):
    wb = Workbook()
    wb.remove(wb.active)
    sheets = [("Summary", ("Field", "Value"), list(info.items()))]
    if copier:
        committed = info["status"] == "COMMITTED"
        sheets += [
            (
                "Targets",
                (
                    "excel_row",
                    "source_project_id",
                    "project_id",
                    "phase_id",
                    "variation_id",
                    "project_code",
                    "destination",
                    "drivetrain",
                    "powertrain",
                    "body_type",
                    "lot",
                    "phase",
                    "variation",
                    "decision",
                    "remaining_reference_count",
                    "retained_tables",
                ),
                copier.targets,
            ),
            (
                "Tables",
                (
                    "excel_row",
                    "table",
                    "action",
                    "planned_rows",
                    "committed_rows",
                    "relation_source",
                ),
                [
                    (r, t, a, n, n if committed else 0, reason)
                    for r, t, a, n, reason in copier.audit
                ],
            ),
            (
                "Coverage",
                ("excel_row", "table", "matching_rows", "decision"),
                copier.coverage,
            ),
            (
                "Relations",
                ("child", "columns", "parent", "parent_columns", "source"),
                [
                    (
                        r.child,
                        ",".join(r.columns),
                        r.parent,
                        ",".join(r.parent_columns),
                        r.source,
                    )
                    for r in copier.relations
                ],
            ),
        ]
    for name, headers, rows in sheets:
        ws = wb.create_sheet(name)
        ws.append(headers)
        for row in rows:
            ws.append([core.excel_value(v) for v in row])
            for cell in ws[ws.max_row]:
                if isinstance(cell.value, str):
                    cell.data_type = "s"
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="24476B")
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = min(
                70, max(16, max(len(str(c.value or "")) for c in col) + 2)
            )
    path.parent.mkdir(parents=True, exist_ok=True)
    temp = path.with_suffix(".tmp.xlsx")
    try:
        wb.save(temp)
        temp.replace(path)
    finally:
        temp.unlink(missing_ok=True)
    print(f"Report: {path.resolve()}")


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, default=RUN_INPUT_FILE)
    parser.add_argument("--report-dir", type=Path, default=RUN_REPORT_DIR)
    parser.add_argument("--output", type=Path, help="Excel báo cáo; không ghi đè")
    parser.add_argument("--execute", action="store_true", default=RUN_EXECUTE)
    parser.add_argument(
        "--validate-excel",
        action="store_true",
        help="Chỉ kiểm tra Excel, không khởi tạo Django/DB",
    )
    args = parser.parse_args(argv)
    groups = read_groups(args.input)
    print(f"Excel: {len(groups)} nguồn, {sum(len(ts) for _, ts in groups)} đích")
    if args.validate_excel:
        for s, ts in groups:
            print(
                f"Source row {s['row']} ({s['Variation']}) -> rows {[t['row'] for t in ts]}"
            )
        return 0
    if not (RUN_BACKEND_ROOT / "backend" / "settings.py").is_file():
        raise ValueError(f"Backend root không hợp lệ: {RUN_BACKEND_ROOT}")
    sys.path.insert(0, str(RUN_BACKEND_ROOT))
    os.environ.setdefault("DJANGO_SETTINGS_MODULE", "backend.settings")
    import django
    from django.apps import apps

    if not apps.ready:
        django.setup()
    from django.db import connection, transaction

    path = (
        args.output.expanduser().resolve() if args.output else
        args.report_dir.expanduser().resolve()
        / f"Project_copy_project_rlist_new_{datetime.now():%Y%m%d_%H%M%S_%f}.xlsx"
    )
    if path.exists():
        raise ValueError(f"Không ghi đè report có sẵn: {path}")
    if path.suffix.lower() != ".xlsx":
        raise ValueError("Report phải có phần mở rộng .xlsx")
    if path == args.input.resolve():
        raise ValueError("Report không được ghi đè input")
    info = {
        "timestamp": datetime.now().astimezone().isoformat(),
        "status": "FAILED",
        "mode": "EXECUTE" if args.execute else "DRY_RUN",
        "input_filename": str(args.input.resolve()),
        "host": connection.settings_dict.get("HOST", ""),
        "database": "",
        "target_count": sum(len(ts) for _, ts in groups),
        "planned_insert_rows": 0,
        "planned_delete_rows": 0,
        "committed_insert_rows": 0,
        "committed_deleted_rows": 0,
        "external_resources": "Database only; no file/S3 mutation",
        "copy_scope": ", ".join(sorted(RLIST_TABLES)),
        "shared_tables": "KEEP project/phase tables without variation_id",
        "error": "",
    }
    copier, lock_name, code = None, None, 0
    try:
        # Fail before writes if report directory/dependency is unusable.
        write_report(path, info, None)
        if connection.in_atomic_block or not connection.get_autocommit():
            raise ValueError("Cần chạy ngoài transaction có sẵn")
        with connection.cursor() as cur:
            cur.execute(
                "SELECT DATABASE(), @@SESSION.foreign_key_checks, @@SESSION.sql_mode"
            )
            database, fk, mode = cur.fetchone()
            q(database)
            info["database"] = database
            if not fk or not {"STRICT_TRANS_TABLES", "STRICT_ALL_TABLES"} & set(
                mode.split(",")
            ):
                raise ValueError("Cần bật FK checks và strict SQL mode")
            lock_name = f"project_copy_new:{database}"[:64]
            cur.execute("SELECT GET_LOCK(%s, 0)", [lock_name])
            if cur.fetchone()[0] != 1:
                lock_name = None
                raise ValueError("Tool khác đang chạy; chưa lấy được advisory lock")
            cur.execute("SET TRANSACTION ISOLATION LEVEL REPEATABLE READ")
        with transaction.atomic():
            with connection.cursor() as cur:
                plan_reads = PlanReads(cur)
                copier = Copier(plan_reads, database)
                sources = [(copier.resolve(s), ts) for s, ts in groups]
                source_scopes = {
                    (s["project"]["id"], s["phase"]["id"], s["variation"]["id"])
                    for s, _ in sources
                }
                deletions, source_graphs, seen_targets = {}, {}, set()
                for source, targets in sources:
                    source_key = (
                        source["project"]["id"],
                        source["phase"]["id"],
                        source["variation"]["id"],
                    )
                    source_graphs[source_key] = copier.graph(source)
                    if not any(
                        k[0] == "project_r_parameter"
                        for k in source_graphs[source_key]
                    ):
                        raise ValueError(
                            f"Dòng nguồn {source['row']}: không có R-list trong đúng phase/variation"
                        )
                    for item in targets:
                        target = copier.resolve(item, source)
                        scope = tuple(
                            target[k]["id"] for k in ("project", "phase", "variation")
                        )
                        if scope in source_scopes or scope in seen_targets:
                            raise ValueError(
                                f"Dòng {item['row']}: đích trùng nguồn/đích khác sau khi resolve ID"
                            )
                        seen_targets.add(scope)
                        graph = copier.graph(target)
                        if set(graph) & set(deletions):
                            raise ValueError(
                                "Các đích có chung indirect child; không thay thế tự động"
                            )
                        deletions.update(graph)
                        for (table, _), (_, count) in graph.items():
                            copier.audit.append(
                                (
                                    item["row"],
                                    table,
                                    "DELETE",
                                    count,
                                    "FK + reviewed legacy",
                                )
                            )
                        retained = copier.remaining_references(target)
                        created = any(
                            t == "project_info" and r["id"] == scope[0]
                            for t, r in copier.pending
                        )
                        decision = (
                            "CREATE_PROJECT" if created else "KEEP_PROJECT_PARENT"
                        )
                        copier.targets.append(
                            (
                                item["row"],
                                source["project"]["id"],
                                *scope,
                                item["Project"],
                                *(item[h] for h in HEADERS[1:]),
                                f"REPLACE_SCOPE; {decision}",
                                sum(retained.values()),
                                ", ".join(retained),
                            )
                        )
                        copier.clone(source_graphs[source_key], source, target)
                if any(set(g) & set(deletions) for g in source_graphs.values()):
                    raise ValueError(
                        "Nguồn và đích chia sẻ indirect child; thao tác bị chặn"
                    )
                copier.check_inserts(deletions)
                info.update(
                    planned_insert_rows=len(copier.pending),
                    planned_delete_rows=sum(n for _, n in deletions.values()),
                    status="PREVIEW_READY",
                )
                print(f"DB={database} @ {info['host']}; targets={sorted(seen_targets)}")
                print(
                    f"Planned DELETE={info['planned_delete_rows']}; INSERT={len(copier.pending)}"
                )
                for row in copier.audit:
                    print(f"  Excel {row[0]}: {row[2]} {row[1]}: {row[3]}")
                write_report(path, info, copier)
                if not args.execute:
                    info["status"] = "DRY_RUN"
                else:
                    token = f"REPLACE {database} TARGETS " + ",".join(
                        f"{p}:{ph}:{v}" for p, ph, v in sorted(seen_targets)
                    )
                    print(
                        "Dừng application writers trước khi xác nhận. Nhập chính xác:\n"
                        + token
                    )
                    try:
                        answer = input("> ")
                    except EOFError:
                        answer = ""
                    if answer != token:
                        info["status"] = "CANCELLED"
                    else:
                        info["status"] = "WRITING"
                        print("Đọc lại và khóa dữ liệu để kiểm tra preview...", flush=True)
                        plan_reads.revalidate()
                        copier.cur = cur
                        copier.apply(deletions)
                        info["status"] = "COMMIT_PENDING"
        if info["status"] == "COMMIT_PENDING":
            info.update(
                status="COMMITTED",
                committed_insert_rows=info["planned_insert_rows"],
                committed_deleted_rows=info["planned_delete_rows"],
            )
    except (Exception, KeyboardInterrupt) as exc:
        code = 1
        previous = info["status"]
        info["status"] = (
            "ROLLED_BACK"
            if previous == "WRITING"
            else "COMMIT_FAILED_OR_UNKNOWN"
            if previous == "COMMIT_PENDING"
            else "BLOCKED"
        )
        info["error"] = str(exc) if isinstance(exc, ValueError) else type(exc).__name__
        print(f"{info['status']}: {info['error']}")
    finally:
        if lock_name:
            try:
                with connection.cursor() as cur:
                    cur.execute("SELECT RELEASE_LOCK(%s)", [lock_name])
            except Exception as exc:
                info["lock_release_error"] = type(exc).__name__
        try:
            write_report(path, info, copier)
        except Exception as report_error:
            print(f"Status DB: {info['status']}; lỗi ghi Excel: {type(report_error).__name__}",
                  file=sys.stderr, flush=True)
            if info["status"] in {"COMMITTED", "COMMIT_FAILED_OR_UNKNOWN"}:
                print("DB có thể đã commit. Kiểm tra DB trước khi chạy lại; "
                      "báo cáo còn lại có thể chỉ là preview.", file=sys.stderr)
            raise
    print(f"Status: {info['status']}")
    return code


if __name__ == "__main__":
    raise SystemExit(main())
