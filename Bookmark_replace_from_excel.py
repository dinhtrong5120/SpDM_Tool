"""Replace ALL bookmark rows from the named Excel sheet; preview by default.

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
RUN_INPUT_FILE = Path('/Users/TrongKieu/Downloads/all_bookmarks.xlsx')
RUN_SHEET = 'Result 1'
RUN_EXECUTE = False
RUN_REPORT_DIR = Path(__file__).resolve().parent / 'output' / 'bookmark_replace'
HEADERS = ('Username', 'Project', 'Destination', 'Drivetrain', 'Powertrain',
           'Body type', 'Lot', 'Phase', 'Family')


def load_rows(path, sheet):
    """Preserve text identifiers; ignore blank rows and flag exact duplicates."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=False)
    try:
        ws = wb[sheet]
        iterator = ws.iter_rows(values_only=True)
        header = next(iterator, ())
        if tuple(header) != HEADERS:
            raise ValueError(f'Expected exactly these headers: {HEADERS}; got {header}')
        rows, seen = [], set()
        for number, raw in enumerate(iterator, 2):
            if not any(v is not None and v != '' for v in raw):
                continue
            if len(raw) != len(HEADERS):
                raise ValueError(f'Excel row {number}: expected 9 columns.')
            values = []
            for name, value in zip(HEADERS, raw):
                if value is None or value == '':
                    if name != 'Family':
                        raise ValueError(f'Excel row {number}: {name} is required.')
                    value = ''
                if not isinstance(value, str) or value.startswith('='):
                    raise ValueError(f'Excel row {number}: {name} must be literal text.')
                value = value.strip()
                if not value and name != 'Family':
                    raise ValueError(f'Excel row {number}: {name} is blank after trimming.')
                values.append(value)
            values = tuple(values)
            rows.append({'row': number, 'values': values, 'duplicate': values in seen,
                         'trimmed': any(isinstance(v, str) and v != v.strip() for v in raw)})
            seen.add(values)
        if not rows:
            raise ValueError('Empty input: refusing to erase bookmark.')
        return rows
    finally:
        wb.close()


def one_id(cur, table, column, value):
    # Identifiers come exclusively from the hard-coded calls below.
    cur.execute(f'SELECT id FROM `{table}` WHERE `{column}` = %s', [value])
    matches = cur.fetchall()
    if len(matches) != 1:
        raise ValueError(f'{table}: {value!r} resolves to {len(matches)} IDs; expected 1.')
    return int(matches[0][0])


def build_plan(cur, rows):
    """Validate every distinct input row, then encode the six-category schema."""
    cur.execute('SELECT employee_number FROM user_table')
    employees = {str(r[0]) for r in cur.fetchall()}
    cur.execute('SELECT username FROM auth_user')
    users = {str(r[0]) for r in cur.fetchall()}
    counters, identities, inserts, details = Counter(), {}, [], []
    cache = {}
    for row in rows:
        username, project, dest, drive, power, body, lot, phase, family = row['values']
        detail = [row['row'], *row['values'], None, None, None, '',
                  'N/A (bookmark only)', '']
        details.append(detail)
        if row['duplicate']:
            detail[-3] = 'SKIP_EXACT_DUPLICATE'
            continue
        if username not in employees or username not in users:
            raise ValueError(f'Excel row {row["row"]}: user {username!r} missing from '
                             'user_table or auth_user; no users will be created.')
        ids = []
        for table, column, value in (
            ('destination', 'destination', dest), ('drivetrain', 'drivetrain', drive),
            ('lot', 'lot', lot), ('phase', 'phase', phase),
        ):
            key = table, value
            if key not in cache:
                cache[key] = one_id(cur, table, column, value)
            ids.append(cache[key])
        dest_id, drive_id, lot_id, phase_id = ids
        cur.execute('''
            SELECT p.id FROM project_info p
            JOIN setup s ON s.id = p.setup_id
            JOIN architecture a ON a.id = s.architecture_id
            JOIN body_type bt ON bt.id = s.body_type_id
            LEFT JOIN family f ON f.id = p.family_id
            WHERE p.project_code = %s AND a.architecturename = %s
              AND s.destination_id = %s AND s.drivetrain_id = %s
              AND p.lot_id = %s AND bt.body_type = %s
              AND COALESCE(f.family_code, '') = %s
            ORDER BY p.id
        ''', [project, power, dest_id, drive_id, lot_id, body, family])
        project_ids = [int(r[0]) for r in cur.fetchall()]
        if not project_ids:
            raise ValueError(f'Excel row {row["row"]}: no project matches all dimensions, '
                             'including Body type and Family.')
        values = (power, project, str(dest_id), str(drive_id), str(lot_id), str(phase_id))
        if any(len(v) > 255 for v in values) or len(username) > 255:
            raise ValueError(f'Excel row {row["row"]}: exceeds bookmark varchar(255).')
        key = (username, values)
        detail[10:13] = [','.join(map(str, project_ids)), phase_id, None]
        if key in identities:
            detail[12] = identities[key]
            detail[-3] = 'MERGE_SAME_STORED_BOOKMARK'
        else:
            counters[username] += 1
            bookmark_number = counters[username]
            identities[key] = bookmark_number
            detail[12] = bookmark_number
            detail[-3] = 'REPLACE_BOOKMARK'
            inserts.extend((username, bookmark_number, category, value)
                           for category, value in enumerate(values))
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
    ws.append(['Excel row', *HEADERS, 'project_id', 'phase_id', 'bookmark_number',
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
    rows = load_rows(args.input, args.sheet)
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
        'input': str(args.input.resolve()), 'sheet': args.sheet,
        'input_rows': len(rows), 'target_count': len({r['values'][0] for r in rows}),
        'exact_duplicates_skipped': sum(r['duplicate'] for r in rows),
        'rows_normalized': sum(r['trimmed'] for r in rows),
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
            inserts, details = build_plan(cur, rows)
        metadata.update(planned_deleted=len(backup), planned_inserted=len(inserts),
                        bookmarks_to_import=len(inserts) // 6, status='PREVIEW')
        metadata['merged_dimension_variants'] = sum(
            d[-3] == 'MERGE_SAME_STORED_BOOKMARK' for d in details)
        print(f"Database: {metadata['database']} | Host: {metadata['host']}")
        print(f"Table: bookmark (ALL users) | DELETE {len(backup)} | INSERT {len(inserts)}")
        print(f"Bookmarks: {len(inserts) // 6} | Users: {metadata['target_count']}")
        print('Users: ' + ', '.join(sorted({r['values'][0] for r in rows})))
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
                current_inserts, _ = build_plan(cur, rows)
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
    parser.add_argument('--input', type=Path, default=RUN_INPUT_FILE)
    parser.add_argument('--sheet', default=RUN_SHEET)
    parser.add_argument('--backend-root', type=Path, default=RUN_BACKEND_ROOT)
    parser.add_argument('--report-dir', type=Path, default=RUN_REPORT_DIR)
    parser.add_argument('--execute', action='store_true', default=RUN_EXECUTE,
                        help='Replace ALL bookmark data after exact interactive confirmation.')
    run(parser.parse_args())


if __name__ == '__main__':
    main()
