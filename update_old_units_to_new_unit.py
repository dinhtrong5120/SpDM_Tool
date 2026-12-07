"""Preview or remap old unit IDs (units.id) to new unit IDs, many groups at once.

Examples::

    [119, 120, 121] -> 117
    [126] -> 125

Every column that references ``units.id`` is updated in one transaction:
declared FKs (discovered from information_schema) plus reviewed legacy columns
without an FK. The unit text the backend stores next to ``unit_id``
(``r_parameter.unit``, ``se_parameter.parameter_unit``) is switched to the new
unit text only where it still equals the old unit text. Rows in ``units`` are
never deleted. Default is read-only preview; every run writes an Excel report.
"""

from __future__ import annotations

import argparse
import sys
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Iterable, Sequence

RUN_BACKEND_ROOT = Path("/Users/TrongKieu/untitled/XX0_SPDM-Backend-")
PROJECT_ROOT = RUN_BACKEND_ROOT

if __name__ == "__main__":
    import os

    import django

    if not (RUN_BACKEND_ROOT / "backend" / "settings.py").is_file():
        raise ValueError(f"Invalid RUN_BACKEND_ROOT: {RUN_BACKEND_ROOT}")
    if str(PROJECT_ROOT) not in sys.path:
        sys.path.insert(0, str(PROJECT_ROOT))
    os.environ.setdefault("DJANGO_SETTINGS_MODULE", "backend.settings")
    django.setup()

from django.db import connection, transaction  # noqa: E402

if __package__:
    from . import update_old_r_parameter_id_to_new_r_parameter_id as remap_core
else:
    import update_old_r_parameter_id_to_new_r_parameter_id as remap_core

# PyCharm Run-button configuration. Preview before enabling execution.
# Each item: ([old unit IDs], new unit ID).
RUN_REMAP_GROUPS: list[tuple[list[int], int]] = [
    (list(range(207, 389)), 12),
]
RUN_EXECUTE = True
RUN_ASSUME_YES = True
# ``None`` writes reports under ``<project>/outputs/unit_remap_reports``.
RUN_REPORT_DIRECTORY: str | None = None

DEFAULT_REPORT_DIRECTORY = PROJECT_ROOT / "outputs" / "unit_remap_reports"
# Reviewed unit_id columns without a declared FK. bk_* backup tables are
# deliberately left untouched.
LEGACY_UNIT_COLUMNS = (remap_core.Reference("temp_se_parameter", "unit_id"),)
# Unit text the backend writes together with unit_id in the same row.
UNIT_TEXT_COLUMNS = {
    "r_parameter": "unit",
    "se_parameter": "parameter_unit",
    "temp_se_parameter": "parameter_unit",
}


class ConfirmationCancelled(RuntimeError):
    pass


@dataclass(frozen=True)
class RemapGroup:
    old_ids: tuple[int, ...]
    new_id: int

    def display(self) -> str:
        return f"[{','.join(map(str, self.old_ids))}]->{self.new_id}"


@dataclass
class ColumnChange:
    table: str
    column: str
    source: str
    old_id: int
    new_id: int
    rows: int
    text_column: str | None = None
    text_sync_rows: int = 0
    text_kept_rows: int = 0
    committed_rows: int = 0


@dataclass
class Plan:
    groups: tuple[RemapGroup, ...]
    unit_text: dict[int, str | None]
    scanned_columns: list[str]
    changes: list[ColumnChange] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)

    @property
    def planned_rows(self) -> int:
        return sum(change.rows for change in self.changes)


def normalize_remap_groups(
    raw_groups: Iterable[tuple[Iterable[object], object]],
) -> tuple[RemapGroup, ...]:
    """Validate groups, merge repeated targets, and reject chained mappings."""
    old_ids_by_target: dict[int, list[int]] = {}
    target_of: dict[int, int] = {}
    for index, (raw_old_ids, raw_new_id) in enumerate(raw_groups, start=1):
        raw_old_ids = list(raw_old_ids)
        if not raw_old_ids:
            raise ValueError(f"Group #{index} has no old unit IDs.")
        new_id = remap_core.normalize_positive_id(
            raw_new_id, label=f"new unit ID in group #{index}"
        )
        old_ids = old_ids_by_target.setdefault(new_id, [])
        for raw_old_id in raw_old_ids:
            old_id = remap_core.normalize_positive_id(
                raw_old_id, label=f"old unit ID in group #{index}"
            )
            if old_id == new_id:
                raise ValueError(f"Group #{index}: unit {old_id} maps to itself.")
            previous = target_of.setdefault(old_id, new_id)
            if previous != new_id:
                raise ValueError(
                    f"Old unit ID {old_id} maps to both {previous} and {new_id}."
                )
            if old_id not in old_ids:
                old_ids.append(old_id)
    if not old_ids_by_target:
        raise ValueError("At least one remap group is required.")
    chained = sorted(set(target_of) & set(old_ids_by_target))
    if chained:
        raise ValueError(
            f"Chained mappings are not allowed; IDs used as source and target: {chained}"
        )
    return tuple(
        RemapGroup(tuple(old_ids), new_id)
        for new_id, old_ids in old_ids_by_target.items()
    )


def parse_mapping_spec(raw_value: str) -> tuple[list[str], str]:
    """Parse ``OLD[,OLD...]:NEW`` used by the repeatable --map option."""
    if raw_value.count(":") != 1:
        raise ValueError(f"Invalid mapping {raw_value!r}; expected OLD[,OLD...]:NEW.")
    raw_old_ids, raw_new_id = raw_value.split(":")
    return [p.strip() for p in raw_old_ids.split(",") if p.strip()], raw_new_id.strip()


def discover_unit_references(cursor: Any) -> list[tuple[Any, str]]:
    references = [(ref, "FK") for ref in remap_core.discover_references(cursor, "units")]
    known = {ref for ref, _ in references}
    for ref in LEGACY_UNIT_COLUMNS:
        if ref not in known and remap_core.column_exists(cursor, ref):
            references.append((ref, "legacy (no FK)"))
    return references


def text_column_info(cursor: Any, table: str) -> tuple[str | None, int | None]:
    column = UNIT_TEXT_COLUMNS.get(table)
    if column is None:
        return None, None
    cursor.execute(
        """
        SELECT CHARACTER_MAXIMUM_LENGTH FROM information_schema.COLUMNS
        WHERE TABLE_SCHEMA = DATABASE() AND TABLE_NAME = %s AND COLUMN_NAME = %s
        """,
        [table, column],
    )
    row = cursor.fetchone()
    return (column, row[0]) if row else (None, None)


def build_plan(
    cursor: Any, groups: Sequence[RemapGroup], *, lock_rows: bool
) -> Plan:
    lock = " FOR UPDATE" if lock_rows else ""
    all_ids = sorted({g.new_id for g in groups} | {i for g in groups for i in g.old_ids})
    cursor.execute(
        f"SELECT id, unit FROM units WHERE id IN ({remap_core.make_placeholders(all_ids)}){lock}",
        all_ids,
    )
    unit_text = {int(row[0]): row[1] for row in cursor.fetchall()}
    missing = [unit_id for unit_id in all_ids if unit_id not in unit_text]
    if missing:
        raise ValueError(f"Unit IDs do not exist in units: {missing}")

    references = discover_unit_references(cursor)
    plan = Plan(tuple(groups), unit_text, [f"{r.table}.{r.column} ({s})" for r, s in references])
    for ref, source in references:
        table = remap_core.quote_identifier(ref.table)
        column = remap_core.quote_identifier(ref.column)
        text_name, text_max = text_column_info(cursor, ref.table)
        text_sql = remap_core.quote_identifier(text_name) if text_name else None
        for group in groups:
            new_text = unit_text[group.new_id]
            for old_id in group.old_ids:
                old_text = unit_text[old_id]
                if text_sql:
                    cursor.execute(
                        f"SELECT COUNT(*), COALESCE(SUM({text_sql} <=> %s), 0) "
                        f"FROM {table} WHERE {column} = %s{lock}",
                        [old_text, old_id],
                    )
                    rows, same_text = (int(v) for v in cursor.fetchone())
                else:
                    cursor.execute(
                        f"SELECT COUNT(*) FROM {table} WHERE {column} = %s{lock}", [old_id]
                    )
                    rows, same_text = int(cursor.fetchone()[0]), 0
                if rows == 0:
                    continue
                change = ColumnChange(ref.table, ref.column, source, old_id, group.new_id, rows)
                if text_sql:
                    change.text_column = text_name
                    change.text_kept_rows = rows - same_text
                    if old_text != new_text:
                        change.text_sync_rows = same_text
                    if change.text_sync_rows and text_max and len(new_text or "") > text_max:
                        plan.errors.append(
                            f"{ref.table}.{text_name} is {text_max} chars; new unit "
                            f"{group.new_id} text {new_text!r} does not fit."
                        )
                plan.changes.append(change)
    return plan


def print_plan(plan: Plan, *, database: str, host: str) -> None:
    print(f"Database: {database} @ {host}")
    print("Groups:")
    for group in plan.groups:
        olds = ", ".join(f"{i}({plan.unit_text[i]!r})" for i in group.old_ids)
        print(f"  {olds} -> {group.new_id}({plan.unit_text[group.new_id]!r})")
    print("Scanned columns: " + ", ".join(plan.scanned_columns))
    if not plan.changes:
        print("No rows reference the old unit IDs; this is a successful no-op.")
    for c in plan.changes:
        text = (
            f", {c.text_column}: sync {c.text_sync_rows}, keep {c.text_kept_rows}"
            if c.text_column
            else ""
        )
        print(f"  {c.table}.{c.column}: {c.old_id} -> {c.new_id}: {c.rows} rows{text}")
    print(f"Planned rows: {plan.planned_rows}")
    for error in plan.errors:
        print(f"BLOCKED: {error}")


def require_confirmation(database: str, groups: Sequence[RemapGroup]) -> None:
    expected = f"UNIT_REMAP {database} " + ";".join(g.display() for g in groups)
    print("\nMutation requested. Type the following text exactly to continue:")
    print(expected)
    if input("> ").strip() != expected:
        raise ConfirmationCancelled("Confirmation did not match; nothing was changed.")


def execute_plan(cursor: Any, plan: Plan) -> None:
    for c in plan.changes:
        table = remap_core.quote_identifier(c.table)
        column = remap_core.quote_identifier(c.column)
        if c.text_sync_rows:
            text = remap_core.quote_identifier(c.text_column)
            cursor.execute(
                f"UPDATE {table} SET {column} = %s, "
                f"{text} = CASE WHEN {text} <=> %s THEN %s ELSE {text} END "
                f"WHERE {column} = %s",
                [c.new_id, plan.unit_text[c.old_id], plan.unit_text[c.new_id], c.old_id],
            )
        else:
            cursor.execute(
                f"UPDATE {table} SET {column} = %s WHERE {column} = %s", [c.new_id, c.old_id]
            )
        # Django's MySQL backend uses CLIENT.FOUND_ROWS, so rowcount = matched rows.
        remap_core.expect_row_count(cursor, c.rows, f"{c.table}.{c.column} {c.old_id}->{c.new_id}")

    old_ids = [i for g in plan.groups for i in g.old_ids]
    for ref, _ in discover_unit_references(cursor):
        cursor.execute(
            f"SELECT COUNT(*) FROM {remap_core.quote_identifier(ref.table)} "
            f"WHERE {remap_core.quote_identifier(ref.column)} "
            f"IN ({remap_core.make_placeholders(old_ids)})",
            old_ids,
        )
        remaining = int(cursor.fetchone()[0])
        if remaining:
            raise RuntimeError(f"{ref.table}.{ref.column} still has {remaining} old unit IDs.")


def make_report_path(report_directory: str | Path | None) -> Path:
    directory = Path(report_directory).expanduser() if report_directory else DEFAULT_REPORT_DIRECTORY
    directory.mkdir(parents=True, exist_ok=True)
    return directory / f"unit_remap_{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}.xlsx"


def excel_value(value: Any) -> Any:
    if isinstance(value, str) and value.startswith(("=", "+", "-", "@")):
        return f"'{value}"
    return value


def write_report(
    path: Path, plan: Plan, *, mode: str, status: str, database: str, host: str,
    error: str | None = None,
) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Font

    committed = sum(c.committed_rows for c in plan.changes)
    workbook = Workbook()
    summary = workbook.active
    summary.title = "Summary"
    sheets = {
        "Summary": [
            ("timestamp", datetime.now().astimezone().isoformat(timespec="seconds")),
            ("mode", mode),
            ("status", status),
            ("database", database),
            ("host", host),
            ("groups", "; ".join(g.display() for g in plan.groups)),
            ("old_unit_count", sum(len(g.old_ids) for g in plan.groups)),
            ("scanned_columns", ", ".join(plan.scanned_columns)),
            ("planned_rows", plan.planned_rows),
            ("text_sync_rows", sum(c.text_sync_rows for c in plan.changes)),
            ("committed_rows", committed),
            ("blocked_reasons", "\n".join(plan.errors) or None),
            ("error", error),
        ],
        "Groups": [("new_id", "new_unit", "old_id", "old_unit", "planned_rows")]
        + [
            (
                g.new_id, plan.unit_text[g.new_id], old_id, plan.unit_text[old_id],
                sum(c.rows for c in plan.changes if c.old_id == old_id),
            )
            for g in plan.groups
            for old_id in g.old_ids
        ],
        "Changes": [
            ("table", "column", "source", "old_id", "old_unit", "new_id", "new_unit",
             "planned_rows", "text_column", "text_sync_rows", "text_kept_rows",
             "committed_rows")
        ]
        + [
            (c.table, c.column, c.source, c.old_id, plan.unit_text[c.old_id], c.new_id,
             plan.unit_text[c.new_id], c.rows, c.text_column, c.text_sync_rows,
             c.text_kept_rows, c.committed_rows)
            for c in plan.changes
        ],
    }
    for name, rows in sheets.items():
        sheet = summary if name == "Summary" else workbook.create_sheet(name)
        for row in rows:
            sheet.append([excel_value(v) for v in row])
        header_row = 1 if name != "Summary" else None
        if header_row:
            for cell in sheet[1]:
                cell.font = Font(bold=True)
            sheet.freeze_panes = "A2"
            sheet.auto_filter.ref = sheet.dimensions
        else:
            for cell in sheet["A"]:
                cell.font = Font(bold=True)
        for column_cells in sheet.columns:
            width = max(len(str(c.value or "")) for c in column_cells)
            sheet.column_dimensions[column_cells[0].column_letter].width = min(max(width + 2, 10), 80)
    workbook.save(path)


def remap_unit_groups(
    raw_groups: Iterable[tuple[Iterable[object], object]],
    *,
    execute: bool = False,
    assume_yes: bool = False,
    report_directory: str | Path | None = None,
) -> Plan | None:
    groups = normalize_remap_groups(raw_groups)
    database, host = remap_core.database_identity()
    mode = "execute" if execute else "preview"
    plan: Plan | None = None
    status, error = "rolled_back", None
    try:
        with transaction.atomic(), connection.cursor() as cursor:
            plan = build_plan(cursor, groups, lock_rows=execute)
            print_plan(plan, database=database, host=host)
            if plan.errors:
                if execute:
                    raise RuntimeError("Plan is blocked; nothing was changed.")
                status = "blocked"
            elif not execute:
                status = "preview"
            elif plan.planned_rows:
                if not assume_yes:
                    require_confirmation(database, groups)
                execute_plan(cursor, plan)
        if execute:
            status = "committed" if plan.planned_rows else "no_op"
            for change in plan.changes:
                change.committed_rows = change.rows
    except ConfirmationCancelled as exc:
        status, error = "cancelled", str(exc)
        print(exc)
    except Exception as exc:
        status = "blocked" if plan is not None and plan.errors else "rolled_back"
        error = str(exc)
        raise
    finally:
        if plan is not None:
            report_path = make_report_path(report_directory)
            write_report(report_path, plan, mode=mode, status=status,
                         database=database, host=host, error=error)
            print(f"\nStatus: {status}. Report: {report_path.resolve()}")
    return plan


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Remap old units.id values to new ones in every referencing column."
    )
    parser.add_argument(
        "--map", dest="mapping_specs", action="append", metavar="OLD_IDS:NEW_ID",
        help="Repeatable, e.g. --map 119,120:117 --map 126:125. Defaults to RUN_REMAP_GROUPS.",
    )
    parser.add_argument("--execute", action="store_true",
                        help="Apply all groups atomically; without it only preview.")
    parser.add_argument("--yes", action="store_true",
                        help="Skip the typed confirmation (audited non-interactive runs).")
    parser.add_argument("--report-directory", metavar="DIRECTORY",
                        help="Excel report directory (default <project>/outputs/unit_remap_reports).")
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    raw_groups = (
        [parse_mapping_spec(spec) for spec in args.mapping_specs]
        if args.mapping_specs
        else RUN_REMAP_GROUPS
    )
    remap_unit_groups(
        raw_groups,
        execute=args.execute or RUN_EXECUTE,
        assume_yes=args.yes or RUN_ASSUME_YES,
        report_directory=args.report_directory or RUN_REPORT_DIRECTORY,
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
