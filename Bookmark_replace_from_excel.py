"""Replace ALL bookmark rows from the project-matched query on the same database.
Preview by default. The Excel workbook is a report and backup only.

PyCharm: set RUN_BACKEND_ROOT to a checkout containing backend/settings.py,
preview, then set RUN_EXECUTE=True and type the displayed confirmation.
Uses that backend's configs.ini. No database access during import or --help.
Requires Django and openpyxl in the selected Python interpreter.
"""
from __future__ import annotations

import argparse
import os
import sys
from collections import Counter
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill

RUN_BACKEND_ROOT = Path('/Users/TrongKieu/untitled/XX0_SPDM-Backend-')
RUN_EXECUTE = True
RUN_REPORT_DIR = Path(__file__).resolve().parent / 'output' / 'bookmark_replace'
HEADERS = ('Username', 'Project', 'Destination', 'Drivetrain', 'Powertrain',
           'Body type', 'Lot', 'Phase', 'Family')
REPORT_ONLY_FIELDS = {'Body type', 'Family'}


SOURCE_QUERY = """
    WITH bookmarks AS (
        SELECT
            employee_number AS username,
            bookmark_number,
            MAX(CASE WHEN category = 0 THEN value END) AS powertrain,
            MAX(CASE WHEN category = 1 THEN value END) AS project_code,
            MAX(CASE WHEN category = 2 THEN value END) AS destination_id,
            MAX(CASE WHEN category = 3 THEN value END) AS drivetrain_id,
            MAX(CASE WHEN category = 4 THEN value END) AS lot_id,
            MAX(CASE WHEN category = 5 THEN value END) AS phase_id
        FROM bookmark
        GROUP BY employee_number, bookmark_number
    ),
    projects AS (
        SELECT
            pjf.id AS project_id,
            pjf.project_code,
            stp.destination_id,
            stp.drivetrain_id,
            pjf.lot_id,
            archi.architecturename AS powertrain,
            dest.destination,
            dt.drivetrain,
            bt.body_type,
            lt.lot,
            fam.family_code
        FROM project_info AS pjf
        JOIN setup AS stp ON stp.id = pjf.setup_id
        JOIN architecture AS archi ON archi.id = stp.architecture_id
        JOIN destination AS dest ON dest.id = stp.destination_id
        JOIN drivetrain AS dt ON dt.id = stp.drivetrain_id
        JOIN body_type AS bt ON bt.id = stp.body_type_id
        JOIN lot AS lt ON lt.id = pjf.lot_id
        LEFT JOIN family AS fam ON fam.id = pjf.family_id
    )
    SELECT
        b.username, p.project_code, p.destination, p.drivetrain, p.powertrain,
        p.body_type, p.lot, ph.phase, p.family_code,
        b.bookmark_number, p.project_id, p.destination_id, p.drivetrain_id, p.lot_id, ph.id
    FROM bookmarks AS b
    JOIN projects AS p
        ON p.project_code = b.project_code
       AND p.powertrain = b.powertrain
       AND CAST(p.destination_id AS CHAR) = b.destination_id
       AND CAST(p.drivetrain_id AS CHAR) = b.drivetrain_id
       AND CAST(p.lot_id AS CHAR) = b.lot_id
    LEFT JOIN phase AS ph ON CAST(ph.id AS CHAR) = b.phase_id
    ORDER BY b.username, b.bookmark_number, p.project_id
"""


def read_source_rows(cur):
    cur.execute(SOURCE_QUERY)
    rows = cur.fetchall()
    if not rows:
        raise ValueError('Source query returned no rows; refusing to erase bookmark.')
    return rows


def build_plan(cur, rows):
    """Encode the query result using its IDs and keep display values for the report."""
    cur.execute('SELECT employee_number FROM user_table')
    employees = {str(r[0]) for r in cur.fetchall()}
    cur.execute('SELECT username FROM auth_user')
    users = {str(r[0]) for r in cur.fetchall()}
    counters, identities, inserts, details = Counter(), {}, [], []
    seen = set()
    for number, row in enumerate(rows, 1):
        display = row[:len(HEADERS)]
        username, project, _, _, power, _, _, _, _ = display
        old_number, project_id, dest_id, drive_id, lot_id, phase_id = row[len(HEADERS):]
        if username not in employees or username not in users:
            raise ValueError(f'Query row {number}: user {username!r} missing from '
                             'user_table or auth_user; no users will be created.')
        if phase_id is None:
            raise ValueError(f'Query row {number}: {username!r} bookmark {old_number} '
                             'has no matching phase.')
        for name, value in zip(HEADERS, display):
            if name not in REPORT_ONLY_FIELDS and (not isinstance(value, str) or not value.strip()):
                raise ValueError(f'Query row {number}: {name} is required.')
        values = (power, project, str(dest_id), str(drive_id), str(lot_id), str(phase_id))
        if any(len(value) > 255 for value in (username, *values)):
            raise ValueError(f'Query row {number}: exceeds bookmark varchar(255).')
        key = (username, values)
        display_key = (display, key)
        if display_key in seen:
            decision = 'SKIP_EXACT_DUPLICATE'
        elif key in identities:
            decision = 'MERGE_SAME_STORED_BOOKMARK'
        else:
            counters[username] += 1
            identities[key] = counters[username]
            decision = 'REPLACE_BOOKMARK'
            inserts.extend((username, identities[key], category, value)
                           for category, value in enumerate(values))
        seen.add(display_key)
        details.append([number, *display, project_id, phase_id, old_number, identities[key],
                        decision, 'N/A (bookmark only)', ''])
    return inserts, details


def read_bookmarks(cur, lock=False):
    cur.execute('SELECT employee_number, bookmark_number, category, value FROM bookmark '
                'ORDER BY employee_number, bookmark_number, category, value'
                + (' FOR UPDATE' if lock else ''))
    return [tuple(r) for r in cur.fetchall()]


def validate_schema(cur):
    cur.execute("SELECT ENGINE FROM information_schema.TABLES "
                "WHERE TABLE_SCHEMA = DATABASE() AND TABLE_NAME = 'bookmark' "
                "AND TABLE_TYPE = 'BASE TABLE'")
    if cur.fetchone() != ('InnoDB',):
        raise ValueError('bookmark must be an InnoDB base table for rollback safety.')
    cur.execute('''
        SELECT k.TABLE_NAME, k.COLUMN_NAME, k.CONSTRAINT_NAME
        FROM information_schema.KEY_COLUMN_USAGE k
        JOIN information_schema.TABLES t
          ON t.TABLE_SCHEMA = k.TABLE_SCHEMA AND t.TABLE_NAME = k.TABLE_NAME
        WHERE k.REFERENCED_TABLE_SCHEMA = DATABASE()
          AND k.REFERENCED_TABLE_NAME = 'bookmark' AND t.TABLE_TYPE = 'BASE TABLE'
    ''')
    if cur.fetchall():
        raise ValueError('Other tables reference bookmark; refusing automatic child deletion.')
    cur.execute("SELECT TRIGGER_NAME FROM information_schema.TRIGGERS "
                "WHERE EVENT_OBJECT_SCHEMA = DATABASE() AND EVENT_OBJECT_TABLE = 'bookmark'")
    if cur.fetchall():
        raise ValueError('bookmark has triggers; review their effects before replacement.')


def write_report(path, metadata, details, backup, inserts):
    wb = openpyxl.Workbook()
    summary = wb.active
    summary.title = 'Summary'
    summary.append(['Item', 'Value'])
    for key, value in metadata.items():
        summary.append([key, value])
    ws = wb.create_sheet('Targets')
    ws.append(['Query row', *HEADERS, 'project_id', 'phase_id', 'source_bookmark_number',
               'bookmark_number',
               'Decision', 'Remaining references', 'Retaining tables'])
    for row in details:
        ws.append(row)
    ws = wb.create_sheet('Tables')
    ws.append(['Table', 'Relation source', 'Planned delete', 'Committed delete',
               'Planned insert', 'Committed insert', 'Status'])
    ws.append(['bookmark', 'Full replacement requested by user', len(backup),
               metadata['committed_deleted'], len(inserts), metadata['committed_inserted'],
               metadata['status']])
    for name, data in [('Backup_before', backup), ('Planned_rows', inserts)]:
        ws = wb.create_sheet(name)
        ws.append(['employee_number', 'bookmark_number', 'category', 'value'])
        for row in data:
            ws.append(row)
    for ws in wb:
        ws.freeze_panes = 'A2'
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.font = Font(bold=True, color='FFFFFF')
            cell.fill = PatternFill('solid', fgColor='234E70')
        for column in ws.columns:
            width = min(65, max(14, max(len(str(c.value or '')) for c in column) + 2))
            ws.column_dimensions[column[0].column_letter].width = width
            for cell in column:
                if isinstance(cell.value, str):
                    cell.data_type = 's'  # DB/Excel strings must never become formulas.
    temporary = path.with_suffix('.tmp.xlsx')
    wb.save(temporary)
    temporary.replace(path)
    wb.close()


def run(args):
    root = args.backend_root.resolve()
    if not (root / 'backend' / 'settings.py').is_file():
        raise ValueError(f'No backend/settings.py under {root}; set --backend-root.')
    sys.path.insert(0, str(root))
    os.environ.setdefault('DJANGO_SETTINGS_MODULE', 'backend.settings')
    import django
    django.setup()
    from django.db import connection, transaction

    metadata = {
        'timestamp': datetime.now().astimezone().isoformat(),
        'mode': 'EXECUTE' if args.execute else 'DRY_RUN', 'status': 'VALIDATING',
        'database': str(connection.settings_dict['NAME']),
        'host': str(connection.settings_dict.get('HOST') or 'localhost'),
        'source': 'Project-matched bookmark query on the same database',
        'input_rows': 0, 'target_count': 0, 'exact_duplicates_skipped': 0,
        'planned_deleted': 0, 'planned_inserted': 0,
        'committed_deleted': 0, 'committed_inserted': 0, 'error': '',
    }
    args.report_dir.mkdir(parents=True, exist_ok=True)
    report = args.report_dir / f'bookmark_replace_{datetime.now():%Y%m%d_%H%M%S_%f}.xlsx'
    details, backup, inserts = [], [], []
    try:
        with connection.cursor() as cur:
            validate_schema(cur)
            backup = read_bookmarks(cur)
            rows = read_source_rows(cur)
            users = {r[0] for r in rows}
            source_bookmarks = {(r[0], r[len(HEADERS)]) for r in rows}
            existing_bookmarks = {(r[0], r[1]) for r in backup}
            metadata.update(input_rows=len(rows), target_count=len(users),
                            bookmarks_excluded_by_query=len(existing_bookmarks - source_bookmarks))
            inserts, details = build_plan(cur, rows)
        metadata.update(planned_deleted=len(backup), planned_inserted=len(inserts),
                        bookmarks_to_import=len(inserts) // 6, status='PREVIEW')
        metadata['merged_dimension_variants'] = sum(
            d[-3] == 'MERGE_SAME_STORED_BOOKMARK' for d in details)
        metadata['exact_duplicates_skipped'] = sum(d[-3] == 'SKIP_EXACT_DUPLICATE' for d in details)
        print(f"Database: {metadata['database']} | Host: {metadata['host']}")
        print(f"Table: bookmark (ALL users) | DELETE {len(backup)} | INSERT {len(inserts)}")
        print(f"Bookmarks: {len(inserts) // 6} | Users: {metadata['target_count']}")
        print('Users: ' + ', '.join(sorted(users)))
        print(f"Existing bookmarks excluded by source query: {metadata['bookmarks_excluded_by_query']}")
        print(f"Exact duplicate rows skipped: {metadata['exact_duplicates_skipped']}")
        print(f"Body/Family variants sharing stored identity: {metadata['merged_dimension_variants']}")
        write_report(report, metadata, details, backup, inserts)  # Backup before DELETE.
        print(f'Preview and full backup: {report.resolve()}')
        if not args.execute:
            metadata['status'] = 'DRY_RUN_COMPLETE'
            return
        confirmation = f"REPLACE {metadata['database']} bookmark ALL_USERS"
        print('Stop bookmark edits in the application until this run finishes.')
        print(f'Type exactly: {confirmation}')
        try:
            confirmed = input('Confirm: ') == confirmation
        except (EOFError, KeyboardInterrupt):
            confirmed = False
        if not confirmed:
            metadata['status'] = 'CANCELLED'
            return
        metadata['status'] = 'EXECUTING'
        with transaction.atomic():
            with connection.cursor() as cur:
                validate_schema(cur)
                if read_bookmarks(cur, lock=True) != backup:
                    raise ValueError('bookmark changed after preview. Run again.')
                current_rows = read_source_rows(cur)
                if current_rows != rows:
                    raise ValueError('Source query result changed after preview. Run again.')
                current_inserts, _ = build_plan(cur, current_rows)
                if current_inserts != inserts:
                    raise ValueError('Lookup data changed after preview. Run again.')
                cur.execute('DELETE FROM bookmark')
                if cur.rowcount != len(backup):
                    raise ValueError('Unexpected DELETE row count.')
                cur.executemany('INSERT INTO bookmark '
                                '(employee_number, bookmark_number, category, value) '
                                'VALUES (%s, %s, %s, %s)', inserts)
                if cur.rowcount != len(inserts):
                    raise ValueError('Unexpected INSERT row count.')
                if sorted(read_bookmarks(cur)) != sorted(inserts):
                    raise ValueError('Final bookmark data differs from planned rows.')
        metadata.update(status='COMMITTED', committed_deleted=len(backup),
                        committed_inserted=len(inserts))
        print('Replacement committed.')
    except BaseException as exc:
        metadata['status'] = ('ROLLED_BACK' if metadata['status'] == 'EXECUTING'
                              else 'FAILED_BEFORE_MUTATION')
        # Do not dump arbitrary DB exceptions, which can contain connection details.
        metadata['error'] = str(exc) if isinstance(exc, ValueError) else type(exc).__name__
        print(f"{metadata['status']}: {metadata['error']}")
        raise SystemExit(1) from None
    finally:
        write_report(report, metadata, details, backup, inserts)
        print(f"Report: {report.resolve()} | Status: {metadata['status']}")
        connection.close()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--backend-root', type=Path, default=RUN_BACKEND_ROOT)
    parser.add_argument('--report-dir', type=Path, default=RUN_REPORT_DIR)
    parser.add_argument('--execute', action='store_true', default=RUN_EXECUTE,
                        help='Replace ALL bookmark data after exact interactive confirmation.')
    run(parser.parse_args())


if __name__ == '__main__':
    main()
