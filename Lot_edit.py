"""Xem trước hoặc sửa Destination/Drivetrain/Powertrain/Body type/Lot/Family của project.

Input là workbook có hai khối 変更前 (giá trị hiện tại) và 変更後 (giá trị mới),
mỗi khối gồm header Project, Destination, Drivetrain, Powertrain, Body type, Lot,
Phase, Family. Dòng thứ N của 変更前 được ghép với dòng thứ N của 変更後.

Chỉ UPDATE tại chỗ, không tạo hoặc xóa record:
- setup.(destination_id, body_type_id, architecture_id, drivetrain_id)
  (từ chối nếu setup đang được dùng bởi project ngoài danh sách)
- project_info.lot_id
- project_family.family_id của (project, phase)
- operational_state của project (đồng bộ lot/setup mới)

Để chạy bằng PyCharm, sửa RUN_INPUT_FILE/RUN_EXECUTE rồi bấm Run.
Mặc định RUN_EXECUTE=False nên chỉ xem trước và ghi báo cáo Excel.
"""

from __future__ import annotations

import argparse
import sys
from datetime import datetime
from pathlib import Path
from typing import Mapping, Sequence

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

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

TOOL_DIR = Path(__file__).resolve().parent

# Cấu hình khi chạy bằng nút Run của PyCharm. Chạy False trước, kiểm tra báo cáo,
# rồi mới đổi RUN_EXECUTE = True.
RUN_INPUT_FILE = TOOL_DIR / "Form" / "body_type_lot_edit" / "CLW_bodytype_lot変更.xlsx"
RUN_REPORT_DIR = TOOL_DIR / "output"
RUN_EXECUTE = True
RUN_ASSUME_YES = True  # Nên giữ False để xác nhận trong Run console.

BEFORE_MARKER = "変更前"
AFTER_MARKER = "変更後"
HEADERS = (
    "Project",
    "Destination",
    "Drivetrain",
    "Powertrain",
    "Body type",
    "Lot",
    "Phase",
    "Family",
)
# Excel header -> (master table, cột tên, cột id trong setup/project_info).
SETUP_FIELDS = {
    "Destination": ("destination", "destination", "destination_id"),
    "Drivetrain": ("drivetrain", "drivetrain", "drivetrain_id"),
    "Powertrain": ("architecture", "architecturename", "architecture_id"),
    "Body type": ("body_type", "body_type", "body_type_id"),
}
MASTER_TABLES = {
    **{field: (table, name_col) for field, (table, name_col, _) in SETUP_FIELDS.items()},
    "Lot": ("lot", "lot"),
    "Phase": ("phase", "phase"),
    "Family": ("family", "family_code"),
}
MUTATION_TABLES = ("setup", "project_info", "project_family", "operational_state")


def norm(value: object) -> str:
    return "" if value is None else str(value).strip()


# ---------------------------------------------------------------- Excel input
def read_block(rows: Sequence[Sequence[object]], marker: str) -> list[dict[str, str]]:
    """Đọc một khối 変更前/変更後: dòng marker, dòng header, rồi data tới dòng trống."""
    starts = [i for i, row in enumerate(rows) if row and norm(row[0]) == marker]
    if len(starts) != 1:
        raise ValueError(f"Phải có đúng một ô '{marker}' ở cột A (tìm thấy {len(starts)}).")
    header_index = starts[0] + 1
    if header_index >= len(rows):
        raise ValueError(f"Thiếu dòng header sau '{marker}'.")
    header = [norm(v) for v in rows[header_index]]
    missing = [h for h in HEADERS if h not in header]
    if missing:
        raise ValueError(f"Header của '{marker}' thiếu cột: {missing}")
    columns = {h: header.index(h) for h in HEADERS}
    records: list[dict[str, str]] = []
    for row in rows[header_index + 1 :]:
        values = {h: norm(row[c]) if c < len(row) else "" for h, c in columns.items()}
        if not values["Project"]:
            break
        empty = [h for h, v in values.items() if not v]
        if empty:
            raise ValueError(f"'{marker}' dòng {values['Project']} thiếu giá trị: {empty}")
        records.append(values)
    if not records:
        raise ValueError(f"Khối '{marker}' không có dòng dữ liệu.")
    return records


def pair_rows(rows: Sequence[Sequence[object]]) -> list[tuple[dict[str, str], dict[str, str]]]:
    before = read_block(rows, BEFORE_MARKER)
    after = read_block(rows, AFTER_MARKER)
    if len(before) != len(after):
        raise ValueError(
            f"Số dòng 変更前 ({len(before)}) khác số dòng 変更後 ({len(after)})."
        )
    for index, (old, new) in enumerate(zip(before, after), start=1):
        for key in ("Project", "Phase"):
            if old[key] != new[key]:
                raise ValueError(
                    f"Cặp dòng {index}: không hỗ trợ đổi {key} "
                    f"({old[key]!r} -> {new[key]!r})."
                )
    return list(zip(before, after))


def load_pairs(input_path: Path) -> list[tuple[dict[str, str], dict[str, str]]]:
    workbook = load_workbook(input_path, read_only=True, data_only=True)
    try:
        rows = [tuple(r) for r in workbook.worksheets[0].iter_rows(values_only=True)]
    finally:
        workbook.close()
    return pair_rows(rows)


# ------------------------------------------------------------- DB snapshot
def make_placeholders(values: Sequence[object]) -> str:
    if not values:
        raise ValueError("Không thể tạo IN () rỗng.")
    return ", ".join(["%s"] * len(values))


def fetch_snapshot(cursor, project_codes: Sequence[str]) -> dict[str, object]:
    masters: dict[str, dict[int, str]] = {}
    for field, (table, name_col) in MASTER_TABLES.items():
        # table/name_col lấy từ allowlist MASTER_TABLES ở trên, không từ input.
        cursor.execute(f"SELECT `id`, `{name_col}` FROM `{table}`")
        masters[field] = {int(i): norm(n) for i, n in cursor.fetchall()}

    codes = sorted(set(project_codes))
    cursor.execute(
        f"""
        SELECT p.id, p.project_code, p.setup_id, p.lot_id,
               s.destination_id, s.drivetrain_id, s.architecture_id, s.body_type_id
        FROM project_info p JOIN setup s ON s.id = p.setup_id
        WHERE TRIM(p.project_code) IN ({make_placeholders(codes)})
        ORDER BY p.id
        """,
        codes,
    )
    keys = [c[0] for c in cursor.description]
    projects = [dict(zip(keys, row)) for row in cursor.fetchall()]

    families: dict[tuple[int, int], int] = {}
    setup_users: dict[int, set[int]] = {}
    os_counts: dict[int, int] = {}
    if projects:
        ids = [int(p["id"]) for p in projects]
        cursor.execute(
            f"SELECT project_id, phase_id, family_id FROM project_family "
            f"WHERE project_id IN ({make_placeholders(ids)})",
            ids,
        )
        families = {(int(p), int(ph)): int(f) for p, ph, f in cursor.fetchall()}
        setup_ids = sorted({int(p["setup_id"]) for p in projects})
        cursor.execute(
            f"SELECT setup_id, id FROM project_info "
            f"WHERE setup_id IN ({make_placeholders(setup_ids)})",
            setup_ids,
        )
        for setup_id, project_id in cursor.fetchall():
            setup_users.setdefault(int(setup_id), set()).add(int(project_id))
        cursor.execute(
            f"SELECT project_id, COUNT(*) FROM operational_state "
            f"WHERE project_id IN ({make_placeholders(ids)}) GROUP BY project_id",
            ids,
        )
        os_counts = {int(p): int(n) for p, n in cursor.fetchall()}
    return {
        "masters": masters,
        "projects": projects,
        "families": families,
        "setup_users": setup_users,
        "os_counts": os_counts,
    }


# ------------------------------------------------------------- planning
def resolve_id(masters: Mapping[str, Mapping[int, str]], field: str, name: str,
               warnings: list[str]) -> int:
    ids = sorted(i for i, n in masters[field].items() if n == name)
    if not ids:
        raise ValueError(f"Không tìm thấy {field} = {name!r} trong master.")
    if len(ids) > 1:
        warnings.append(f"{field} {name!r} trùng id {ids}; dùng id nhỏ nhất {ids[0]}.")
    return ids[0]


def build_plan(pairs, snapshot: Mapping[str, object]) -> dict[str, object]:
    """Pure: ghép input với snapshot, trả về các UPDATE cần chạy."""
    masters = snapshot["masters"]
    families = snapshot["families"]
    warnings: list[str] = []
    targets: list[dict[str, object]] = []
    seen: set[tuple[int, int]] = set()
    setup_updates: dict[int, dict[str, tuple[int, int]]] = {}
    lot_updates: dict[int, tuple[int, int]] = {}
    family_updates: dict[tuple[int, int], tuple[int, int]] = {}

    def find_matches(row: Mapping[str, str]) -> list[tuple[dict, int, int]]:
        phase_ids = [i for i, n in masters["Phase"].items() if n == row["Phase"]]
        matches = []
        for project in snapshot["projects"]:
            if norm(project["project_code"]) != row["Project"]:
                continue
            if masters["Lot"].get(int(project["lot_id"])) != row["Lot"]:
                continue
            if any(
                masters[field].get(int(project[id_col])) != row[field]
                for field, (_, _, id_col) in SETUP_FIELDS.items()
            ):
                continue
            for phase_id in phase_ids:
                family_id = families.get((int(project["id"]), phase_id))
                if family_id is not None and masters["Family"].get(family_id) == row["Family"]:
                    matches.append((project, phase_id, family_id))
        return matches

    for row_no, (old, new) in enumerate(pairs, start=1):
        matches = find_matches(old)
        already_applied = not matches and len(find_matches(new)) == 1
        if already_applied:
            # Chạy lại cùng file sau khi đã cập nhật: 変更後 đã khớp, coi như no-op.
            matches = find_matches(new)
            old = new
        if len(matches) != 1:
            raise ValueError(
                f"Cặp dòng {row_no}: 変更前 khớp {len(matches)} project/phase "
                f"(cần đúng 1): {old}"
            )
        project, phase_id, family_id = matches[0]
        project_id = int(project["id"])
        if (project_id, phase_id) in seen:
            raise ValueError(f"Cặp dòng {row_no}: project {project_id}/phase {phase_id} bị lặp.")
        seen.add((project_id, phase_id))

        changes: list[str] = []
        setup_id = int(project["setup_id"])
        new_setup = {}
        for field, (_, _, id_col) in SETUP_FIELDS.items():
            new_setup[id_col] = (
                int(project[id_col]),
                resolve_id(masters, field, new[field], warnings),
            )
            if old[field] != new[field]:
                changes.append(f"{field}: {old[field]} -> {new[field]}")
        if any(a != b for a, b in new_setup.values()):
            if setup_updates.get(setup_id, new_setup) != new_setup:
                raise ValueError(f"Setup {setup_id} có hai giá trị đích khác nhau.")
            setup_updates[setup_id] = new_setup

        new_lot = resolve_id(masters, "Lot", new["Lot"], warnings)
        if new_lot != int(project["lot_id"]):
            if lot_updates.get(project_id, (0, new_lot))[1] != new_lot:
                raise ValueError(f"Project {project_id} có hai Lot đích khác nhau.")
            lot_updates[project_id] = (int(project["lot_id"]), new_lot)
            changes.append(f"Lot: {old['Lot']} -> {new['Lot']}")

        new_family = resolve_id(masters, "Family", new["Family"], warnings)
        if new_family != family_id:
            family_updates[(project_id, phase_id)] = (family_id, new_family)
            changes.append(f"Family: {old['Family']} -> {new['Family']}")

        targets.append(
            {
                "row_no": row_no,
                "project_id": project_id,
                "project_code": old["Project"],
                "phase_id": phase_id,
                "phase": old["Phase"],
                "setup_id": setup_id,
                "changes": "; ".join(changes)
                or ("ALREADY_APPLIED" if already_applied else "NO_CHANGE"),
                "after": new,
            }
        )

    target_projects = {t["project_id"] for t in targets}
    for setup_id in setup_updates:
        outsiders = snapshot["setup_users"].get(setup_id, set()) - target_projects
        if outsiders:
            raise ValueError(
                f"Setup {setup_id} còn được dùng bởi project ngoài input {sorted(outsiders)}; "
                "sửa tại chỗ sẽ đổi cả các project đó."
            )

    # operational_state lưu lại lot + setup dims theo project, nên đồng bộ theo project.
    os_projects = sorted(
        {p for p in lot_updates}
        | {t["project_id"] for t in targets if t["setup_id"] in setup_updates}
    )
    os_rows = sum(snapshot["os_counts"].get(p, 0) for p in os_projects)
    return {
        "targets": targets,
        "setup_updates": setup_updates,
        "lot_updates": lot_updates,
        "family_updates": family_updates,
        "os_projects": os_projects,
        "planned_counts": {
            "setup": len(setup_updates),
            "project_info": len(lot_updates),
            "project_family": len(family_updates),
            "operational_state": os_rows,
        },
        "warnings": sorted(set(warnings)),
    }


def plan_fingerprint(plan: Mapping[str, object]) -> tuple:
    return (
        sorted(plan["setup_updates"].items()),
        sorted(plan["lot_updates"].items()),
        sorted(plan["family_updates"].items()),
        plan["planned_counts"],
    )


# ------------------------------------------------------------- execution
def apply_plan(cursor, plan: Mapping[str, object]) -> dict[str, int]:
    counts = dict.fromkeys(MUTATION_TABLES, 0)
    for setup_id, cols in plan["setup_updates"].items():
        set_sql = ", ".join(f"`{c}` = %s" for c in cols)
        where_sql = " AND ".join(f"`{c}` = %s" for c in cols)
        cursor.execute(
            f"UPDATE setup SET {set_sql} WHERE id = %s AND {where_sql}",
            [new for _, new in cols.values()] + [setup_id] + [old for old, _ in cols.values()],
        )
        if cursor.rowcount != 1:
            raise RuntimeError(f"setup {setup_id}: cập nhật {cursor.rowcount} dòng (cần 1).")
        counts["setup"] += 1
    for project_id, (old_lot, new_lot) in plan["lot_updates"].items():
        cursor.execute(
            "UPDATE project_info SET lot_id = %s WHERE id = %s AND lot_id = %s",
            (new_lot, project_id, old_lot),
        )
        if cursor.rowcount != 1:
            raise RuntimeError(f"project_info {project_id}: cập nhật {cursor.rowcount} dòng.")
        counts["project_info"] += 1
    for (project_id, phase_id), (old_f, new_f) in plan["family_updates"].items():
        cursor.execute(
            "UPDATE project_family SET family_id = %s "
            "WHERE project_id = %s AND phase_id = %s AND family_id = %s",
            (new_f, project_id, phase_id, old_f),
        )
        if cursor.rowcount != 1:
            raise RuntimeError(f"project_family {project_id}/{phase_id}: {cursor.rowcount} dòng.")
        counts["project_family"] += 1
    for project_id in plan["os_projects"]:
        cursor.execute(
            """
            UPDATE operational_state os
            JOIN project_info p ON p.id = os.project_id
            JOIN setup s ON s.id = p.setup_id
            SET os.lot_id = p.lot_id, os.destination_id = s.destination_id,
                os.drivetrain_id = s.drivetrain_id, os.architecture_id = s.architecture_id,
                os.body_type_id = s.body_type_id
            WHERE os.project_id = %s
            """,
            (project_id,),
        )
        counts["operational_state"] += cursor.rowcount
    if counts["operational_state"] != plan["planned_counts"]["operational_state"]:
        raise RuntimeError("Số dòng operational_state khác bản xem trước.")
    return counts


def verify_after(cursor, plan: Mapping[str, object]) -> None:
    """Đọc lại DB và yêu cầu mọi target khớp đúng giá trị 変更後."""
    targets = plan["targets"]
    snapshot = fetch_snapshot(cursor, [t["project_code"] for t in targets])
    projects = {int(p["id"]): p for p in snapshot["projects"]}
    masters = snapshot["masters"]
    for target in targets:
        project = projects[target["project_id"]]
        after = target["after"]
        actual = {field: masters[field][int(project[c])] for field, (_, _, c) in SETUP_FIELDS.items()}
        actual["Lot"] = masters["Lot"][int(project["lot_id"])]
        actual["Family"] = masters["Family"][
            snapshot["families"][(target["project_id"], target["phase_id"])]
        ]
        wrong = {k: v for k, v in actual.items() if v != after[k]}
        if wrong:
            raise RuntimeError(f"Kiểm tra sau UPDATE sai ở dòng {target['row_no']}: {wrong}")


# ------------------------------------------------------------- report
def make_report_path(report_dir: Path) -> Path:
    timestamp = datetime.now().astimezone().strftime("%Y%m%d_%H%M%S_%f")
    return report_dir / f"lot_edit_report_{timestamp}.xlsx"


def write_report(report_path: Path, *, db_connection, input_path: Path, mode: str,
                 status: str, plan: Mapping[str, object],
                 committed: Mapping[str, int] | None, message: str = "") -> None:
    """Báo cáo audit Excel; không chứa credential hoặc connection URL."""
    report_path.parent.mkdir(parents=True, exist_ok=True)
    settings = db_connection.settings_dict
    run_at = datetime.now().astimezone()
    committed = committed if status == "COMPLETED" else {}
    workbook = Workbook()
    summary = workbook.active
    summary.title = "Summary"
    targets_sheet = workbook.create_sheet("Targets")
    tables_sheet = workbook.create_sheet("Table details")

    summary["A2"] = "SPDM lot / body type edit report"
    summary_rows = [
        ("Run time", run_at.replace(tzinfo=None)),
        ("Time zone", run_at.strftime("UTC%z")),
        ("Mode", mode),
        ("Status", status),
        ("Database", settings.get("NAME") or ""),
        ("Host", settings.get("HOST") or ""),
        ("Input file", input_path.name),
        ("Target rows", len(plan["targets"])),
        ("Planned rows", sum(plan["planned_counts"].values())),
        ("Committed updated rows", sum(committed.values())),
        ("Warnings", "\n".join(plan["warnings"])),
        ("Message", message),
    ]
    for row_index, (label, value) in enumerate(summary_rows, start=4):
        summary.cell(row_index, 1, label)
        summary.cell(row_index, 2, value)
    summary["B4"].number_format = "yyyy-mm-dd hh:mm:ss"

    action = {"COMPLETED": "UPDATED", "ROLLED_BACK": "ROLLED_BACK",
              "CANCELLED": "NOT_EXECUTED"}.get(status, "PLANNED")
    targets_sheet.append(("row_no", "project_id", "project_code", "phase_id", "phase",
                          "setup_id", "changes", "action"))
    for t in plan["targets"]:
        targets_sheet.append((t["row_no"], t["project_id"], t["project_code"], t["phase_id"],
                              t["phase"], t["setup_id"], t["changes"],
                              t["changes"] if t["changes"] in ("NO_CHANGE", "ALREADY_APPLIED")
                              else action))

    tables_sheet.append(("table_name", "planned_rows", "committed_updated_rows", "status"))
    for table in MUTATION_TABLES:
        planned = plan["planned_counts"][table]
        if status == "COMPLETED":
            done, table_status = committed.get(table, 0), "UPDATED" if planned else "NO_ROWS"
        elif status == "ROLLED_BACK":
            done, table_status = 0, "ROLLED_BACK"
        else:
            done, table_status = None, (action if planned else "NO_ROWS")
        tables_sheet.append((table, planned, done, table_status))

    body_font = Font(name="Arial", size=10, color="1F2937")
    header_fill = PatternFill("solid", fgColor="1F4E78")
    for sheet in workbook.worksheets:
        sheet.sheet_view.showGridLines = False
        for row in sheet.iter_rows():
            for cell in row:
                cell.font = body_font
                cell.alignment = Alignment(vertical="top", wrap_text=True)
    summary["A2"].font = Font(name="Arial", size=14, bold=True, color="1F2937")
    for row_index in range(4, 4 + len(summary_rows)):
        summary.cell(row_index, 1).font = Font(name="Arial", size=10, bold=True)
    summary.column_dimensions["A"].width = 26
    summary.column_dimensions["B"].width = 70
    for sheet, widths in ((targets_sheet, (8, 12, 30, 10, 18, 10, 60, 14)),
                          (tables_sheet, (22, 14, 24, 14))):
        for cell in sheet[1]:
            cell.fill = header_fill
            cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
            cell.border = Border(right=Side(style="thin", color="FFFFFF"))
        for col, width in zip("ABCDEFGH", widths):
            sheet.column_dimensions[col].width = width
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
    workbook.save(report_path)


# ------------------------------------------------------------- main flow
def print_plan(db_connection, plan: Mapping[str, object]) -> None:
    settings = db_connection.settings_dict
    print(f"Database: {settings.get('NAME')}")
    print(f"Host: {settings.get('HOST')}:{settings.get('PORT') or 3306}")
    print(f"Affected tables: {', '.join(MUTATION_TABLES)}")
    print("Targets:")
    for t in plan["targets"]:
        print(f"- dòng {t['row_no']}: project {t['project_id']} {t['project_code']}, "
              f"phase {t['phase_id']} {t['phase']}, setup {t['setup_id']}: {t['changes']}")
    print("Planned UPDATE rows:")
    for table, count in plan["planned_counts"].items():
        print(f"    {table}: {count}")
    for warning in plan["warnings"]:
        print(f"WARNING: {warning}")


def edit_lots(input_path: Path, *, execute: bool = False, assume_yes: bool = False,
              report_dir: Path = RUN_REPORT_DIR, db_connection=connection) -> Path:
    pairs = load_pairs(input_path)
    codes = [old["Project"] for old, _ in pairs]
    with db_connection.cursor() as cursor:
        plan = build_plan(pairs, fetch_snapshot(cursor, codes))
    print_plan(db_connection, plan)
    report_path = make_report_path(report_dir)
    mode = "EXECUTE" if execute else "DRY_RUN"

    def report(status: str, committed=None, message: str = "") -> Path:
        write_report(report_path, db_connection=db_connection, input_path=input_path,
                     mode=mode, status=status, plan=plan, committed=committed,
                     message=message)
        print(f"\nReport: {report_path.resolve()}")
        return report_path

    if not execute:
        print("\nDRY RUN: chưa có dữ liệu nào bị thay đổi. Đặt RUN_EXECUTE=True để cập nhật.")
        return report("PREVIEW")
    if not any(plan["planned_counts"].values()):
        print("\nKhông có thay đổi nào cần cập nhật.")
        return report("NO_CHANGE")

    database_name = db_connection.settings_dict.get("NAME") or "<unknown>"
    targets = ",".join(f"{t['project_id']}@{t['phase_id']}" for t in plan["targets"])
    confirmation = f"LOT_EDIT {database_name}:{targets}"
    if not assume_yes:
        answer = input(f"\nGõ chính xác '{confirmation}' để tiếp tục: ").strip()
        if answer != confirmation:
            print("Đã hủy. Không có dữ liệu nào bị thay đổi.")
            return report("CANCELLED")

    try:
        with transaction.atomic(using=db_connection.alias):
            with db_connection.cursor() as cursor:
                current = build_plan(pairs, fetch_snapshot(cursor, codes))
                if plan_fingerprint(current) != plan_fingerprint(plan):
                    raise RuntimeError("Dữ liệu đã thay đổi sau khi xem trước; rollback.")
                committed = apply_plan(cursor, current)
                verify_after(cursor, current)
    except Exception as exc:
        report("ROLLED_BACK", message=f"{type(exc).__name__}: {exc}")
        raise
    print("\nCập nhật thành công:", committed)
    return report("COMPLETED", committed)


def parse_args(argv: Sequence[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Preview or update project lot/setup/family from a 変更前/変更後 workbook."
    )
    parser.add_argument("--input", type=Path, default=RUN_INPUT_FILE)
    parser.add_argument("--report-dir", type=Path, default=RUN_REPORT_DIR)
    parser.add_argument("--execute", action="store_true")
    parser.add_argument("--yes", action="store_true")
    return parser.parse_args(argv)


def main() -> None:
    args = parse_args()
    execute = args.execute or RUN_EXECUTE
    assume_yes = args.yes or RUN_ASSUME_YES
    if assume_yes and not execute:
        raise ValueError("RUN_ASSUME_YES/--yes chỉ hợp lệ khi bật chế độ cập nhật.")
    edit_lots(args.input, execute=execute, assume_yes=assume_yes, report_dir=args.report_dir)


if __name__ == "__main__":
    main()
