"""Batch-remap SE IDs; preview by default, Excel audit, one transaction.

PyCharm: configure RUN_* below. CLI: --map 783:533 (repeatable).
Run beside the existing R remap core; no R-specific relation logic is executed.
Conflicting child records are blocked, never silently discarded or merged.
"""

from __future__ import annotations

import argparse
import json
import os
import sys
from datetime import datetime
from pathlib import Path

RUN_BACKEND_ROOT = Path("/Users/TrongKieu/untitled/XX0_SPDM-Backend-")
RUN_REMAP_GROUPS = [([783], 533)]
RUN_EXECUTE = False
RUN_ASSUME_YES = False
RUN_DELETE_REPLACED_PARAMETERS = False
RUN_ASSUME_DELETE_YES = False
RUN_REPORT_DIRECTORY = None

# Reviewed legacy references from the SE read/write paths, not inferred by name.
LEGACY_REFERENCES = (
    ("project_parameter", "se_parameter_id"),
    ("detail_data_selist", "se_parameter_id"),
    ("se_parameter_history", "se_parameter_id"),
    ("parameter_map_relation", "se_parameter_id"),
    ("map_folder_url", "se_parameter_id"),
    ("l_parameter", "related_se_parameter_id"),
    ("se_parameter_target_list", "se_parameter_id"),
    ("se_parameter_usage_domain", "se_parameter_id"),
    ("test_senario_list_parameter", "parent_id"),
)
SCENARIO = ("test_senario_list_parameter", "parent_id")


def setup_django():
    if not (RUN_BACKEND_ROOT / "backend/settings.py").is_file():
        raise ValueError(f"Invalid RUN_BACKEND_ROOT: {RUN_BACKEND_ROOT}")
    sys.path.insert(0, str(RUN_BACKEND_ROOT))
    os.environ.setdefault("DJANGO_SETTINGS_MODULE", "backend.settings")
    import django

    django.setup()


def normalize_groups(raw_groups):
    import update_old_r_parameter_id_to_new_r_parameter_id as core

    mapping = {}
    for olds, new in raw_groups:
        new = core.normalize_positive_id(new, label="new SE ID")
        olds = list(olds)
        if not olds:
            raise ValueError("Source IDs cannot be empty")
        for old in olds:
            old = core.normalize_positive_id(old, label="old SE ID")
            if old == new or (old in mapping and mapping[old] != new):
                raise ValueError(f"Invalid or conflicting mapping for {old}")
            mapping[old] = new
    if not mapping or set(mapping).intersection(mapping.values()):
        raise ValueError("Empty, chained or cyclic mappings are not allowed")
    return tuple(mapping.items())


def parse_mapping(spec):
    if spec.count(":") != 1:
        raise ValueError("Expected OLD[,OLD...]:NEW")
    old, new = spec.split(":")
    return old.split(","), new


def remap_order(values, mapping):
    if not isinstance(values, list) or any(type(v) is not int for v in values):
        raise ValueError("SE master list_order must be an integer JSON array")
    return list(dict.fromkeys(mapping.get(v, v) for v in values))


def scope(table, column):
    return " AND category='SE'" if (table, column) == SCENARIO else ""


def build_plan(cursor, mappings, *, lock=False):
    import update_old_r_parameter_id_to_new_r_parameter_id as core

    ids = tuple(sorted(set(dict(mappings)) | set(dict(mappings).values())))
    marks = core.make_placeholders(ids)
    suffix = " FOR UPDATE" if lock else ""
    cursor.execute(
        f"SELECT * FROM se_parameter WHERE id IN ({marks}) ORDER BY id{suffix}", ids
    )
    columns = [c[0] for c in cursor.description]
    parameters = tuple(cursor.fetchall())
    id_index = columns.index("id")
    if {r[id_index] for r in parameters} != set(ids):
        raise ValueError("Some source/target SE IDs do not exist")
    references = set(core.discover_references(cursor, "se_parameter"))
    for table, column in LEGACY_REFERENCES:
        ref = core.Reference(table, column)
        if core.column_exists(cursor, ref):
            references.add(ref)
    plans, conflicts, targets = [], [], []
    # Reject unknown legacy references rather than silently leaving an old ID behind.
    cursor.execute("""SELECT c.TABLE_NAME,c.COLUMN_NAME FROM information_schema.COLUMNS c
        JOIN information_schema.TABLES t ON t.TABLE_SCHEMA=c.TABLE_SCHEMA AND t.TABLE_NAME=c.TABLE_NAME
        WHERE c.TABLE_SCHEMA=DATABASE() AND t.TABLE_TYPE='BASE TABLE'
        AND c.COLUMN_NAME IN ('se_parameter_id','related_se_parameter_id')""")
    known = {(r.table, r.column) for r in references}
    for table, column in cursor.fetchall():
        if (table, column) not in known:
            conflicts.append(
                f"Unreviewed SE reference: {table}.{column}; review before executing"
            )
    for ref in sorted(references):
        table, column = ref.table, ref.column
        qt, qc = core.quote_identifier(table), core.quote_identifier(column)
        extra = scope(table, column)
        counts = []
        for old, new in mappings:
            cursor.execute(f"SELECT {qc} FROM {qt} WHERE {qc}=%s{extra}{suffix}", [old])
            counts.append(len(cursor.fetchall()))
        if any(counts):
            for index_name, index_cols in core.discover_unique_indexes(cursor, ref):
                selected = ",".join(core.quote_identifier(c) for c in index_cols)
                cursor.execute(
                    f"SELECT {selected} FROM {qt} WHERE {qc} IN ({marks}){extra}{suffix}",
                    ids,
                )
                rows = cursor.fetchall()
                seen = set()
                pos = index_cols.index(column)
                for row in rows:
                    key = list(row)
                    key[pos] = dict(mappings).get(key[pos], key[pos])
                    key = tuple(key)
                    if None in key:
                        continue
                    if key in seen:
                        conflicts.append(
                            f"{table}.{index_name}: remap causes unique collision"
                        )
                    seen.add(key)
            if (table, column) == SCENARIO:
                cursor.execute(
                    f"SELECT parent_id FROM {qt} WHERE parent_id IN ({marks}){extra}{suffix}",
                    ids,
                )
                parents = {int(r[0]) for r in cursor.fetchall()}
                mapped = [dict(mappings).get(v, v) for v in parents]
                if len(set(mapped)) != len(mapped):
                    conflicts.append(
                        "Scenario Master has both source and target links; explicit scenario merge required"
                    )
            # Available project/phase context, without assumptions about every child schema.
            ctx = [
                c
                for c in ("project_id", "phase_id")
                if core.column_exists(cursor, core.Reference(table, c))
            ]
            selected = ",".join([qc, *(core.quote_identifier(c) for c in ctx)])
            cursor.execute(
                f"SELECT DISTINCT {selected} FROM {qt} WHERE {qc} IN ({core.make_placeholders(tuple(dict(mappings)))}){extra} ORDER BY {selected}{suffix}",
                tuple(dict(mappings)),
            )
            for row in cursor.fetchall():
                context = dict(zip(ctx, row[1:]))
                targets.append(
                    (
                        table,
                        row[0],
                        dict(mappings)[row[0]],
                        context.get("project_id"),
                        context.get("phase_id"),
                    )
                )
        plans.append((table, column, tuple(counts)))
    cursor.execute(f"SELECT list_order FROM master_list_order WHERE id=1{suffix}")
    row = cursor.fetchone()
    order_change = None
    if row:
        raw = row[0]
        values = json.loads(raw) if isinstance(raw, str) else raw
        changed = remap_order(values, dict(mappings))
        if changed != values:
            order_change = (raw, json.dumps(changed, ensure_ascii=False))
    return dict(
        columns=columns,
        parameters=parameters,
        references=tuple(plans),
        conflicts=tuple(sorted(set(conflicts))),
        contexts=tuple(targets),
        order_change=order_change,
    )


def write_report(
    path, plan, mappings, *, status, database, host, execute, delete, error=""
):
    import update_old_r_parameter_id_to_new_r_parameter_id_v1 as batch
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    committed = status == "COMMITTED"
    count = sum(sum(counts) for _, _, counts in plan["references"])
    for row in [
        ("Field", "Value"),
        ("Timestamp", datetime.now().astimezone().isoformat()),
        ("Mode", "EXECUTE" if execute else "PREVIEW"),
        ("Status", status),
        ("Database", database),
        ("Host", host),
        ("Input", "RUN_REMAP_GROUPS / --map"),
        ("Source count", len(mappings)),
        ("Planned reference updates", count),
        ("Committed reference updates", count if committed else 0),
        ("Planned master deletes", len(mappings) if delete else 0),
        ("Committed master deletes", len(mappings) if committed and delete else 0),
        ("Error", error),
    ]:
        summary.append(row)
    sheets = {
        "Parameters": [("Role", *plan["columns"])]
        + [
            (
                "SOURCE"
                if row[plan["columns"].index("id")] in dict(mappings)
                else "TARGET",
                *row,
            )
            for row in plan["parameters"]
        ],
        "References": [
            (
                "Table",
                "Column",
                "Old SE ID",
                "New SE ID",
                "Planned rows",
                "Committed updates",
                "Relation source",
                "Status",
            )
        ],
        "Project context": [
            (
                "Table",
                "Old SE ID",
                "New SE ID",
                "Project ID",
                "Phase ID",
                "Parent decision",
            )
        ]
        + [(*r, "DELETE_AFTER_REMAP" if delete else "KEEP") for r in plan["contexts"]],
        "Conflicts": [("Blocking conflict",)] + [(s,) for s in plan["conflicts"]],
        "Master order": [
            ("Changed", "Old JSON", "New JSON"),
            (bool(plan["order_change"]), *(plan["order_change"] or ("", ""))),
        ],
    }
    if plan["order_change"]:
        old_chunks = batch.split_excel_text(str(plan["order_change"][0]))
        new_chunks = batch.split_excel_text(plan["order_change"][1])
        sheets["Master order"] = [("Chunk", "Old JSON", "New JSON")] + [
            (
                i + 1,
                old_chunks[i] if i < len(old_chunks) else "",
                new_chunks[i] if i < len(new_chunks) else "",
            )
            for i in range(max(len(old_chunks), len(new_chunks)))
        ]
    sheets["Mappings"] = [
        ("Old SE ID", "New SE ID", "Parent decision", "Remaining references")
    ] + [
        (old, new, "DELETE" if delete else "KEEP", 0 if committed else "NOT_VERIFIED")
        for old, new in mappings
    ]
    for table, column, counts in plan["references"]:
        for (old, new), n in zip(mappings, counts):
            sheets["References"].append(
                (
                    table,
                    column,
                    old,
                    new,
                    n,
                    n if committed else 0,
                    "FK / reviewed legacy",
                    status,
                )
            )
    for title, rows in sheets.items():
        ws = wb.create_sheet(title)
        for row in rows:
            ws.append([batch.safe_excel_value(v) for v in row])
    for ws in wb:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")
        for col in ws.columns:
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(
                60, max(14, max(len(str(c.value or "")) for c in col) + 2)
            )
    temp = path.with_suffix(".tmp.xlsx")
    wb.save(temp)
    temp.replace(path)
    print(f"Excel report: {path}")


def run(
    raw_groups,
    *,
    execute=False,
    assume_yes=False,
    delete=False,
    assume_delete_yes=False,
    report_directory=None,
):
    import update_old_r_parameter_id_to_new_r_parameter_id as core
    from django.db import connection, transaction

    mappings = normalize_groups(raw_groups)
    database, host = core.database_identity()
    directory = (
        Path(
            report_directory or RUN_BACKEND_ROOT / "outputs/se_parameter_remap_reports"
        )
        .expanduser()
        .resolve()
    )
    directory.mkdir(parents=True, exist_ok=True)
    path = directory / f"se_parameter_remap_{datetime.now():%Y%m%d_%H%M%S_%f}.xlsx"
    with transaction.atomic():
        with connection.cursor() as c:
            plan = build_plan(c, mappings)
    print(f"Database: {database}; host: {host}; mappings: {mappings}")
    print("Selected master records:", plan["parameters"])
    for table, column, counts in plan["references"]:
        print(f"{table}.{column}: {sum(counts)} planned row updates")
    print(f"Delete source masters: {delete}; conflicts: {plan['conflicts']}")
    status = "BLOCKED" if plan["conflicts"] else "PREVIEW"

    def report(status, error=""):
        write_report(
            path,
            plan,
            mappings,
            status=status,
            database=database,
            host=host,
            execute=execute,
            delete=delete,
            error=error,
        )

    report(status)
    if plan["conflicts"]:
        raise RuntimeError("Blocking conflicts; see Excel report")
    if not execute:
        return plan
    report("READY_TO_EXECUTE")
    expected = f"SE_REMAP{'_DELETE_OLD' if delete else ''} {database} " + ";".join(
        f"{a}->{b}" for a, b in mappings
    )
    if not assume_yes or (delete and not assume_delete_yes):
        try:
            if input(f"Type exactly: {expected}\n> ").strip() != expected:
                raise RuntimeError("Confirmation mismatch; no changes")
        except (Exception, KeyboardInterrupt) as exc:
            report("CANCELLED", str(exc))
            raise
    try:
        with transaction.atomic():
            with connection.cursor() as c:
                if build_plan(c, mappings, lock=True) != plan:
                    raise RuntimeError("Database changed since preview; run again")
                for table, column, counts in plan["references"]:
                    qt, qc = core.quote_identifier(table), core.quote_identifier(column)
                    extra = scope(table, column)
                    for (old, new), n in zip(mappings, counts):
                        if n:
                            c.execute(
                                f"UPDATE {qt} SET {qc}=%s WHERE {qc}=%s{extra}",
                                [new, old],
                            )
                            core.expect_row_count(c, n, f"{table}.{column}")
                if plan["order_change"]:
                    c.execute(
                        "UPDATE master_list_order SET list_order=%s WHERE id=1",
                        [plan["order_change"][1]],
                    )
                    core.expect_row_count(c, 1, "master_list_order")
                for table, column, _ in plan["references"]:
                    qt, qc = core.quote_identifier(table), core.quote_identifier(column)
                    c.execute(
                        f"SELECT COUNT(*) FROM {qt} WHERE {qc} IN ({core.make_placeholders(mappings)}){scope(table, column)}",
                        [old for old, _ in mappings],
                    )
                    if c.fetchone()[0]:
                        raise RuntimeError(
                            f"Remaining old SE references: {table}.{column}"
                        )
                if delete:
                    c.execute(
                        f"DELETE FROM se_parameter WHERE id IN ({core.make_placeholders(mappings)})",
                        [old for old, _ in mappings],
                    )
                    core.expect_row_count(c, len(mappings), "delete source SE masters")
    except (Exception, KeyboardInterrupt) as exc:
        report("ROLLED_BACK", str(exc))
        raise
    try:
        report("COMMITTED")
    except Exception as exc:
        raise RuntimeError(f"DB COMMITTED, but final report failed: {path}") from exc
    return plan


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--map", action="append", dest="maps", metavar="OLD_IDS:NEW_ID")
    parser.add_argument("--execute", action="store_true")
    parser.add_argument("--yes", action="store_true")
    parser.add_argument("--delete-replaced-parameters", action="store_true")
    parser.add_argument("--yes-delete-replaced-parameters", action="store_true")
    parser.add_argument("--report-directory")
    args = parser.parse_args(argv)
    # --help exits before Django setup and never opens a database connection.
    setup_django()
    run(
        [parse_mapping(s) for s in args.maps] if args.maps else RUN_REMAP_GROUPS,
        execute=args.execute or RUN_EXECUTE,
        assume_yes=args.yes or RUN_ASSUME_YES,
        delete=args.delete_replaced_parameters or RUN_DELETE_REPLACED_PARAMETERS,
        assume_delete_yes=args.yes_delete_replaced_parameters or RUN_ASSUME_DELETE_YES,
        report_directory=args.report_directory or RUN_REPORT_DIRECTORY,
    )


if __name__ == "__main__":
    main()
