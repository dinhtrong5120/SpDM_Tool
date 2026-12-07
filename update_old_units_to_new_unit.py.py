from django.db import connection, transaction

OLD_UNIT_IDS = list(range(119, 137))
NEW_UNIT_ID = 117
if not OLD_UNIT_IDS:
    raise Exception("OLD_UNIT_IDS is empty.")
with transaction.atomic():
    with connection.cursor() as cursor:
        # Check NEW_UNIT_ID tồn tại
        cursor.execute("SELECT COUNT(*) FROM units WHERE id = %s", [NEW_UNIT_ID])
        if cursor.fetchone()[0] == 0:
            raise Exception(f"Unit id {NEW_UNIT_ID} does not exist.")
        # Check các OLD_UNIT_ID tồn tại
        placeholders = ", ".join(["%s"] * len(OLD_UNIT_IDS))
        cursor.execute(
            f"SELECT id FROM units WHERE id IN ({placeholders})", OLD_UNIT_IDS
        )
        existing_old_ids = {row[0] for row in cursor.fetchall()}
        missing_old_ids = set(OLD_UNIT_IDS) - existing_old_ids
        if missing_old_ids:
            raise Exception(f"Old unit ids do not exist: {missing_old_ids}")
        # Tìm tất cả FK tham chiếu tới units(id)
        cursor.execute("""
            SELECT TABLE_NAME, COLUMN_NAME
            FROM information_schema.KEY_COLUMN_USAGE
            WHERE 
                TABLE_SCHEMA = DATABASE()
                AND REFERENCED_TABLE_NAME = 'units'
                AND REFERENCED_COLUMN_NAME = 'id'
        """)
        refs = cursor.fetchall()
        # Update tất cả bảng/cột FK
        for table_name, column_name in refs:
            placeholders = ", ".join(["%s"] * len(OLD_UNIT_IDS))
            sql = f"""
                UPDATE `{table_name}`
                SET `{column_name}` = %s
                WHERE `{column_name}` IN ({placeholders})
            """
            cursor.execute(sql, [NEW_UNIT_ID] + OLD_UNIT_IDS)
            print(f"{table_name}.{column_name}: updated {cursor.rowcount} rows")
