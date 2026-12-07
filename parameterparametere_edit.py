"""Đổi Body type và Lot của các project trong hai khối 変更前 / 変更後.

Chạy bằng PyCharm hoặc CLI. Mặc định đọc DB để xem trước và xuất Excel.
Dùng --input-only để kiểm tra Excel và xuất báo cáo mà không cần Django.
"""

from __future__ import annotations

import argparse
import os
import sys
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import NamedTuple
from zoneinfo import ZoneInfo

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

TOOL_DIR = Path(__file__).resolve().parent
RUN_BACKEND_ROOT = Path("/Users/TrongKieu/untitled/XX0_SPDM-Backend-")
RUN_INPUT_FILE = TOOL_DIR / "Form/body_type_lot_edit/CLW_bodytype_lot変更.xlsx"
RUN_REPORT_DIR = TOOL_DIR / "output"
RUN_EXECUTE = True
# Chỉ định ID đã xác minh nếu tên đích trùng trong master. Ví dụ {"Tên": 123}.
RUN_BODY_TYPE_IDS: dict[str, int] = {"CrossoverSUV": 8}
RUN_LOT_IDS: dict[str, int] = {}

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
MARKERS = ("変更前", "変更後")
TABLES = ("setup", "project_info", "operational_state")


class Target(NamedTuple):
    row: int
    values: tuple[str, ...]

    @property
    def key(self):
        return self.values[:4] + self.values[6:]

    @property
    def dimensions(self):
        return self.values[4:6]


class Project(NamedTuple):
    project_id: int
    setup_id: int
    phase_id: int
    body_id: int
    lot_id: int
    destination_id: int
    drivetrain_id: int
    architecture_id: int
    values: tuple[str, ...]

    @property
    def key(self):
        return self.values[:4] + self.values[6:]


class Change(NamedTuple):
    table: str
    row_id: int
    project_id: int | None
    phase_id: int | None
    before: tuple
    after: tuple


def load_pairs(path):
    workbook = load_workbook(path, read_only=True)
    try:
        rows = list(workbook.worksheets[0].values)
    finally:
        workbook.close()

    markers = []
    for marker in MARKERS:
        positions = [i for i, row in enumerate(rows) if row and row[0] == marker]
        if len(positions) != 1:
            raise ValueError(f"Cần đúng một ô {marker} ở cột A.")
        markers.append(positions[0])
    if markers[0] >= markers[1]:
        raise ValueError("Khối 変更前 phải đứng trước 変更後.")

    blocks = []
    for marker, start, end in zip(MARKERS, markers, (markers[1], len(rows))):
        if start + 1 >= end:
            raise ValueError(f"Thiếu hàng tiêu đề sau {marker}.")
        header = tuple(str(value).strip() for value in rows[start + 1])
        if any(header.count(name) != 1 for name in HEADERS):
            raise ValueError(
                f"Tiêu đề của {marker} phải có đúng một cột cho từng mục {HEADERS}."
            )
        columns = [header.index(name) for name in HEADERS]
        records = {}
        for index in range(start + 2, end):
            raw = [rows[index][col] for col in columns]
            if all(value is None or str(value).strip() in ("", "⇩") for value in raw):
                continue
            if any(
                not isinstance(value, str)
                or not value.strip()
                or value.startswith(("=", "#REF!", "#VALUE!"))
                for value in raw
            ):
                raise ValueError(
                    f"Excel dòng {index + 1} cần điền đủ 8 mục bằng văn bản."
                )
            item = Target(index + 1, tuple(value.strip() for value in raw))
            if item.key in records:
                raise ValueError(
                    f"Excel dòng {index + 1} bị trùng khóa project trong {marker}."
                )
            records[item.key] = item
        blocks.append(records)
    before, after = blocks
    if not before or before.keys() != after.keys():
        raise ValueError(
            "Hai khối cần có cùng bộ Project/Destination/Drivetrain/Powertrain/Phase/Family."
        )
    return [(item, after[key]) for key, item in before.items()]


def placeholders(values):
    if not values:
        raise ValueError("Danh sách điều kiện SQL trống.")
    return ", ".join(["%s"] * len(values))


def resolve_master(cursor, table, column, name, overrides, *, lock):
    if (table, column) not in {("body_type", "body_type"), ("lot", "lot")}:
        raise ValueError("Master nằm ngoài danh sách cho phép.")
    cursor.execute(
        f"SELECT id, `{column}` FROM `{table}` WHERE TRIM(`{column}`) = %s"
        + (" ORDER BY id FOR SHARE" if lock else " ORDER BY id"),
        (name,),
    )
    ids = [row_id for row_id, label in cursor.fetchall() if label.strip() == name]
    if name in overrides:
        selected = overrides[name]
        if type(selected) is int and selected > 0 and selected in ids:
            return selected
        raise ValueError(f"ID cấu hình cho {table} {name!r} phải khớp master {ids}.")
    if len(ids) != 1:
        raise ValueError(
            f"Master {table} {name!r} có các ID {ids}. "
            "Nếu trùng tên, điền ID đã xác minh vào RUN_BODY_TYPE_IDS/RUN_LOT_IDS."
        )
    return ids[0]


def find_projects(cursor, codes):
    cursor.execute(
        f"""
        SELECT p.id, s.id, pf.phase_id, s.body_type_id, p.lot_id,
               s.destination_id, s.drivetrain_id, s.architecture_id,
               p.project_code, d.destination, dt.drivetrain, a.architecturename,
               bt.body_type, l.lot, ph.phase, f.family_code
        FROM project_info p
        JOIN setup s ON s.id = p.setup_id
        JOIN destination d ON d.id = s.destination_id
        JOIN drivetrain dt ON dt.id = s.drivetrain_id
        JOIN architecture a ON a.id = s.architecture_id
        JOIN body_type bt ON bt.id = s.body_type_id
        JOIN lot l ON l.id = p.lot_id
        LEFT JOIN project_family pf ON pf.project_id = p.id
        LEFT JOIN phase ph ON ph.id = pf.phase_id
        LEFT JOIN family f ON f.id = pf.family_id
        WHERE TRIM(p.project_code) IN ({placeholders(codes)})
        ORDER BY p.id, pf.phase_id
        """,
        codes,
    )
    return [
        Project(*row[:8], tuple((value or "").strip() for value in row[8:]))
        for row in cursor.fetchall()
    ]


def build_plan(cursor, pairs, *, lock=False):
    projects = find_projects(cursor, sorted({old.values[0] for old, _ in pairs}))
    details = []
    changes = {}
    errors = []
    requested = {}

    for old, new in pairs:
        matches = [
            p
            for p in projects
            if p.key == old.key and p.values[4:6] in (old.dimensions, new.dimensions)
        ]
        if len(matches) != 1:
            message = f"Khớp {len(matches)} project/phase, cần đúng một."
            if matches:
                message += f" Ứng viên project/phase: {[(p.project_id, p.phase_id) for p in matches]}."
            details.append((old, new, None, None, None, "BLOCKED", message))
            errors.append(f"Dòng {old.row}: {message}")
            continue
        project = matches[0]
        if project.values[4:6] == new.dimensions:
            details.append(
                (
                    old,
                    new,
                    project,
                    project.body_id,
                    project.lot_id,
                    "ALREADY_APPLIED"
                    if old.dimensions != new.dimensions
                    else "NO_CHANGE",
                    "",
                )
            )
            continue
        try:
            body_id, lot_id = project.body_id, project.lot_id
            if old.dimensions[0] != new.dimensions[0]:
                body_id = resolve_master(
                    cursor,
                    "body_type",
                    "body_type",
                    new.dimensions[0],
                    RUN_BODY_TYPE_IDS,
                    lock=lock,
                )
            if old.dimensions[1] != new.dimensions[1]:
                lot_id = resolve_master(
                    cursor, "lot", "lot", new.dimensions[1], RUN_LOT_IDS, lock=lock
                )
            other_ids = {
                p.project_id
                for p in projects
                if p.project_id != project.project_id and p.values[:6] == new.values[:6]
            }
            if other_ids:
                raise ValueError(f"Giá trị đích trùng project {sorted(other_ids)}.")
            if project.project_id in requested:
                raise ValueError(
                    f"Project {project.project_id} được yêu cầu đổi ở nhiều dòng."
                )
        except ValueError as exc:
            details.append((old, new, project, None, None, "BLOCKED", str(exc)))
            errors.append(f"Dòng {old.row}: {exc}")
            continue
        requested[project.project_id] = (project, body_id, lot_id)
        details.append((old, new, project, body_id, lot_id, "PLANNED", ""))

    for project, body_id, lot_id in requested.values():
        project_id, setup_id = project.project_id, project.setup_id
        if body_id != project.body_id and ("setup", setup_id) not in changes:
            cursor.execute(
                "SELECT id FROM project_info WHERE setup_id = %s ORDER BY id"
                + (" FOR UPDATE" if lock else ""),
                (setup_id,),
            )
            users = [row_id for (row_id,) in cursor.fetchall()]
            conflicting = [
                row_id
                for row_id in users
                if row_id not in requested or requested[row_id][1] != body_id
            ]
            if conflicting:
                errors.append(
                    f"Setup {setup_id} còn dùng bởi project có đích khác "
                    f"hoặc ngoài phạm vi: {conflicting}."
                )
                continue
            changes["setup", setup_id] = Change(
                "setup", setup_id, None, None, (project.body_id,), (body_id,)
            )
        if lot_id != project.lot_id:
            changes["project_info", project_id] = Change(
                "project_info",
                project_id,
                project_id,
                None,
                (project.lot_id,),
                (lot_id,),
            )

        # Chỉ chuyển các trạng thái có đúng cấu hình đang hiển thị của project.
        cursor.execute(
            """
            SELECT id, phase_id, body_type_id, lot_id FROM operational_state
            WHERE project_id = %s AND destination_id = %s AND drivetrain_id = %s
              AND architecture_id = %s
            ORDER BY id
            """
            + (" FOR UPDATE" if lock else ""),
            (
                project_id,
                project.destination_id,
                project.drivetrain_id,
                project.architecture_id,
            ),
        )
        states = cursor.fetchall()
        target_phases = {
            phase_id for _, phase_id, b, lot in states if (b, lot) == (body_id, lot_id)
        }
        for state_id, phase_id, b, lot in states:
            if (b, lot) != (project.body_id, project.lot_id):
                continue
            if phase_id in target_phases:
                errors.append(
                    f"Project {project_id}, phase {phase_id}: trạng thái đích đã tồn tại."
                )
                continue
            changes["operational_state", state_id] = Change(
                "operational_state",
                state_id,
                project_id,
                phase_id,
                (b, lot),
                (body_id, lot_id),
            )

    pending = [
        new.values[:6] for _, new, _, _, _, status, _ in details if status == "PLANNED"
    ]
    if len(set(pending)) != len(pending):
        errors.append("Nhiều project trong Excel có cùng cấu hình đích.")
    operations = sorted(
        changes.values(), key=lambda item: (TABLES.index(item.table), item.row_id)
    )
    return details, operations, errors


def lock_targets(cursor, details):
    selected = [project for _, _, project, *_ in details if project is not None]
    setup_ids = sorted({project.setup_id for project in selected})
    projects = sorted({project.project_id for project in selected})
    # Khóa setup trước để FK chặn việc gắn thêm project vào setup đang chỉnh sửa.
    cursor.execute(
        f"SELECT id FROM setup WHERE id IN ({placeholders(setup_ids)}) "
        "ORDER BY id FOR UPDATE",
        setup_ids,
    )
    cursor.fetchall()
    cursor.execute(
        f"SELECT id FROM project_info WHERE id IN ({placeholders(projects)}) "
        "ORDER BY id FOR UPDATE",
        projects,
    )
    cursor.fetchall()
    cursor.execute(
        f"SELECT project_id FROM project_family WHERE project_id IN ({placeholders(projects)}) "
        "ORDER BY project_id, phase_id FOR UPDATE",
        projects,
    )
    cursor.fetchall()


def apply_changes(cursor, operations):
    for change in operations:
        table, row_id, _, _, before, after = change
        if table == "setup":
            sql = (
                "UPDATE setup SET body_type_id = %s WHERE id = %s AND body_type_id = %s"
            )
        elif table == "project_info":
            sql = "UPDATE project_info SET lot_id = %s WHERE id = %s AND lot_id = %s"
        else:
            sql = (
                "UPDATE operational_state SET body_type_id = %s, lot_id = %s "
                "WHERE id = %s AND body_type_id = %s AND lot_id = %s"
            )
        cursor.execute(sql, (*after, row_id, *before))
        if cursor.rowcount != 1:
            raise RuntimeError(
                f"{table}, ID {row_id}: cần UPDATE đúng 1 dòng, nhận {cursor.rowcount}."
            )
        if table == "operational_state":
            cursor.execute(
                "SELECT body_type_id, lot_id FROM operational_state WHERE id = %s",
                (row_id,),
            )
            if cursor.fetchone() != after:
                raise RuntimeError(
                    f"operational_state {row_id}: giá trị sau UPDATE sai."
                )


def write_report(path, started, input_path, mode, status, db, plan, message=""):
    details, operations, errors = plan
    has_db_plan = bool(db) and not db.get("PLAN_UNAVAILABLE")
    planned = Counter(change.table for change in operations)
    committed = planned if status == "COMMITTED" else Counter()
    workbook = Workbook()
    summary = workbook.active
    summary.title = "Tổng quan"
    summary.append(("Thông tin", "Giá trị"))
    for field, value in (
        ("Thời điểm", started.strftime("%Y-%m-%d %H:%M:%S %Z")),
        ("Tệp đầu vào", input_path.name),
        ("Chế độ", mode),
        ("Kết quả", status),
        ("Database", db.get("NAME")),
        ("Host", db.get("HOST")),
        ("Số cặp Excel", len(details)),
        ("Số project đã xác định", len({p.project_id for _, _, p, *_ in details if p})),
        ("Số dòng dự kiến UPDATE", sum(planned.values()) if has_db_plan else None),
        ("Số dòng đã commit", sum(committed.values())),
        ("Thông tin bổ sung", message),
    ):
        summary.append((field, value))
    targets = workbook.create_sheet("Project")
    targets.append(
        (
            "Dòng 変更前",
            "Dòng 変更後",
            *HEADERS[:4],
            *HEADERS[6:],
            "Project ID",
            "Phase ID",
            "Setup ID",
            "Body type trước",
            "Body type sau",
            "Lot trước",
            "Lot sau",
            "Body type ID DB",
            "Body type ID đích",
            "Lot ID DB",
            "Lot ID đích",
            "Kế hoạch",
            "Kết quả",
            "Chi tiết",
        )
    )
    target_status = {
        "PREVIEW": "PLANNED",
        "COMMITTED": "UPDATED",
        "ROLLED_BACK": "ROLLED_BACK",
        "CANCELLED": "CANCELLED",
        "BLOCKED": "BLOCKED",
        "INPUT_READY": "INPUT_ONLY",
    }
    for old, new, project, body, lot, action, note in details:
        targets.append(
            (
                old.row,
                new.row,
                *old.key,
                project.project_id if project else None,
                project.phase_id if project else None,
                project.setup_id if project else None,
                old.dimensions[0],
                new.dimensions[0],
                old.dimensions[1],
                new.dimensions[1],
                project.body_id if project else None,
                body,
                project.lot_id if project else None,
                lot,
                action,
                target_status.get(status, status) if action == "PLANNED" else action,
                note,
            )
        )
    tables = workbook.create_sheet("Theo bảng")
    tables.append(("Bảng", "Cột cập nhật", "Dự kiến", "Đã commit", "Kết quả"))
    for table, columns in zip(
        TABLES, ("body_type_id", "lot_id", "body_type_id, lot_id")
    ):
        tables.append(
            (
                table,
                columns,
                planned[table] if has_db_plan else None,
                committed[table],
                status if planned[table] or not has_db_plan else "NO_ROWS",
            )
        )
    updates = workbook.create_sheet("Dòng cập nhật")
    updates.append(
        (
            "Bảng",
            "ID dòng",
            "Project ID",
            "Phase ID",
            "Body type ID trước",
            "Body type ID sau",
            "Lot ID trước",
            "Lot ID sau",
            "Kết quả",
        )
    )
    for table, row_id, project_id, phase_id, old, new in operations:
        body = (old[0], new[0]) if table != "project_info" else (None, None)
        lot = (old[-1], new[-1]) if table != "setup" else (None, None)
        updates.append(
            (table, row_id, project_id, phase_id, *body, *lot, target_status[status])
        )
    issues = workbook.create_sheet("Vấn đề")
    issues.append(("Chi tiết",))
    for error in errors:
        issues.append((error,))
    if message:
        issues.append((message,))

    for sheet in workbook:
        sheet.sheet_view.showGridLines = False
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for column in sheet.columns:
            width = min(84, max(14, max(len(str(c.value or "")) for c in column) + 5))
            sheet.column_dimensions[get_column_letter(column[0].column)].width = width
            for cell in column:
                if isinstance(cell.value, str):
                    cell.data_type = (
                        "s"  # Giữ văn bản nguồn, kể cả giá trị bắt đầu bằng '='.
                    )
                is_header = cell.row == 1
                cell.font = Font(
                    name="Arial",
                    size=10,
                    bold=is_header,
                    color="FFFFFF" if is_header else "1F2937",
                )
                if is_header:
                    cell.fill = PatternFill("solid", fgColor="24435C")
                cell.alignment = Alignment(vertical="center", wrap_text=True)
                if len(str(cell.value or "")) > width - 3:
                    lines = (len(str(cell.value)) + width - 4) // (width - 3)
                    sheet.row_dimensions[cell.row].height = max(
                        sheet.row_dimensions[cell.row].height or 15,
                        15 * lines + 4,
                    )
    # Tạo mới độc quyền để không thể ghi đè input hoặc báo cáo cũ.
    with path.open("xb") as output:
        workbook.save(output)


def run(input_path, report_dir, *, execute=False, input_only=False):
    started = datetime.now(ZoneInfo("Asia/Ho_Chi_Minh"))
    report_dir = report_dir.expanduser().resolve()
    input_path = input_path.expanduser().resolve()
    report_path = (
        report_dir / f"parameterparametere_edit_{started:%Y%m%d_%H%M%S_%f}.xlsx"
    )
    pairs = load_pairs(input_path)
    report_dir.mkdir(parents=True, exist_ok=True)
    mode = "INPUT_ONLY" if input_only else "EXECUTE" if execute else "DRY_RUN"
    plan = (
        [(old, new, None, None, None, "INPUT_ONLY", "") for old, new in pairs],
        [],
        [],
    )
    db = {}

    def finish(status, message=""):
        write_report(report_path, started, input_path, mode, status, db, plan, message)
        print(f"{status} | Báo cáo: {report_path}")
        return status

    if input_only:
        return finish(
            "INPUT_READY",
            "Đã đối chiếu hai khối Excel. Chưa tra cứu project và master trong DB.",
        )

    import django
    from django.apps import apps
    from django.db import Error, connection, transaction

    if not apps.ready:
        if not (RUN_BACKEND_ROOT / "backend/settings.py").is_file():
            raise ValueError(f"Không tìm thấy backend.settings ở {RUN_BACKEND_ROOT}.")
        sys.path.insert(0, str(RUN_BACKEND_ROOT))
        os.environ.setdefault("DJANGO_SETTINGS_MODULE", "backend.settings")
        django.setup()

    db = {key: connection.settings_dict.get(key) for key in ("NAME", "HOST")}
    try:
        with connection.cursor() as cursor:
            plan = build_plan(cursor, pairs)
    except Error as exc:
        db = {**db, "PLAN_UNAVAILABLE": True}
        return finish("BLOCKED", database_error(exc))
    details, operations, errors = plan
    print(f"Database {db['NAME']} | Host {db['HOST']}")
    for old, new, project, body, lot, action, note in details:
        identity = (
            f"{project.project_id}@{project.phase_id} (setup {project.setup_id})"
            if project
            else "?"
        )
        print(
            f"Excel {old.row} → {new.row} | {old.values[0]} | {identity} | "
            f"{old.dimensions} → {new.dimensions} | ID đích {body}, {lot} | {action} {note}"
        )
    counts = Counter(change.table for change in operations)
    print("Dự kiến UPDATE", {table: counts[table] for table in TABLES})
    if errors:
        return finish("BLOCKED")
    if not execute:
        return finish("PREVIEW")
    if not operations:
        return finish("NO_CHANGE")

    ids = sorted({(p.project_id, p.phase_id) for _, _, p, *_ in details if p})
    confirmation = f"UPDATE {db['NAME']} " + ",".join(f"{p}@{ph}" for p, ph in ids)
    try:
        answer = input(f"Nhập chính xác [{confirmation}] để thực thi: ")
    except (EOFError, KeyboardInterrupt):
        answer = ""
    if answer != confirmation:
        return finish("CANCELLED")

    try:
        with transaction.atomic(durable=True):
            with connection.cursor() as cursor:
                lock_targets(cursor, details)
                if build_plan(cursor, pairs, lock=True) != plan:
                    raise RuntimeError("Dữ liệu đã thay đổi kể từ bản xem trước.")
                apply_changes(cursor, operations)
                after, remaining, problems = build_plan(cursor, pairs)
                if (
                    problems
                    or remaining
                    or [p[:3] for _, _, p, *_ in after if p]
                    != [p[:3] for _, _, p, *_ in details if p]
                ):
                    raise RuntimeError(
                        "Giá trị hoặc ID project sau UPDATE không khớp kế hoạch."
                    )
    except Error as exc:
        return finish("ROLLED_BACK", database_error(exc))
    except (Exception, KeyboardInterrupt) as exc:
        return finish("ROLLED_BACK", f"{type(exc).__name__}: {exc}")
    return finish("COMMITTED")


def database_error(exc):
    # Một số thông báo kết nối từ MySQL chứa tên tài khoản.
    code = exc.args[0] if exc.args and isinstance(exc.args[0], int) else "?"
    descriptions = {
        1045: "MySQL từ chối kết nối.",
        1062: "Trùng khóa duy nhất.",
        1205: "Hết thời gian chờ khóa.",
        1213: "Xung đột khóa.",
        1452: "Vi phạm khóa ngoại.",
    }
    return f"{type(exc).__name__} | MySQL {code} | {descriptions.get(code, 'Lỗi truy vấn MySQL.')}"


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, default=RUN_INPUT_FILE)
    parser.add_argument("--report-dir", type=Path, default=RUN_REPORT_DIR)
    modes = parser.add_mutually_exclusive_group()
    modes.add_argument("--execute", action="store_true")
    modes.add_argument("--input-only", action="store_true")
    args = parser.parse_args()
    status = run(
        args.input,
        args.report_dir,
        input_only=args.input_only,
        execute=(args.execute or RUN_EXECUTE) and not args.input_only,
    )
    return 1 if status in {"BLOCKED", "ROLLED_BACK"} else 0


if __name__ == "__main__":
    raise SystemExit(main())
