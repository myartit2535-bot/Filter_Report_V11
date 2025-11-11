import sqlite3
import os

DB_SCHEMA = """
CREATE TABLE IF NOT EXISTS reports (
    _SourceFile TEXT PRIMARY KEY,
    ReportID TEXT,
    ReportNumber TEXT,
    ItemsReceived TEXT
);
"""

def _get_connection(db_path):
    try:
        os.makedirs(os.path.dirname(db_path), exist_ok=True)
        conn = sqlite3.connect(db_path)
        conn.execute(DB_SCHEMA)
        conn.commit()
        return conn
    except Exception as e:
        raise Exception(f"ไม่สามารถเชื่อมต่อฐานข้อมูล SQLite ที่ {db_path}: {e}")

def update_database_data(processed_data_list, deleted_files_list, db_path):
    """(V11) อัปเดตฐานข้อมูล (Transactional)"""
    conn = None
    try:
        conn = _get_connection(db_path)
        cursor = conn.cursor()
        
        cursor.execute("BEGIN TRANSACTION")

        if deleted_files_list:
            delete_tuples = [(file_path,) for file_path in deleted_files_list]
            cursor.executemany("DELETE FROM reports WHERE _SourceFile = ?", delete_tuples)
            
        if processed_data_list:
            insert_tuples = []
            for data in processed_data_list:
                
                # --- START V11 FIX (V10.3.5) ---
                # (แปลง List กลับเป็น String (คั่นด้วย \n) เพื่อบันทึกลง DB)
                items_value = data.get('สิ่งที่ได้รับ')
                if isinstance(items_value, list):
                    items_text = "\n".join(items_value)
                else:
                    items_text = str(items_value)
                # --- END V11 FIX ---
                
                insert_tuples.append((
                    data.get('_SourceFile'),
                    data.get('เลขรายงาน'),
                    data.get('เลขที่รายงาน'),
                    items_text # (V11 Fix)
                ))
            
            cursor.executemany("""
                INSERT OR REPLACE INTO reports (_SourceFile, ReportID, ReportNumber, ItemsReceived)
                VALUES (?, ?, ?, ?)
            """, insert_tuples)

        conn.commit()
        
    except Exception as e:
        if conn:
            conn.rollback()
        raise Exception(f"ล้มเหลวในการอัปเดต SQLite (ทำการ Rollback): {e}")
    finally:
        if conn:
            conn.close()
