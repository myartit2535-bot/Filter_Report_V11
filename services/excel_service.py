import pandas as pd
import os
import openpyxl
from openpyxl.styles import Font, Alignment
# (V10.3.8 Fix) เราไม่ต้องการ Import PageSetup
# from openpyxl.worksheet.page import PageSetup 

KEY_COLUMN = "_SourceFile" 
MAIN_SHEET_NAME = "Filter_Report_Data"
FONT_NAME = 'TH Sarabun New'

def _load_excel(output_path):
    """(V10.4) โหลดไฟล์ Excel ที่มีอยู่ (ถ้ามี)"""
    if os.path.exists(output_path):
        try:
            return pd.read_excel(output_path, sheet_name=MAIN_SHEET_NAME, dtype={KEY_COLUMN: str})
        except Exception as e:
            try:
                return pd.read_excel(output_path, dtype={KEY_COLUMN: str})
            except Exception as e2:
                print(f"Warning: ไม่สามารถอ่านไฟล์ Excel เดิม, จะสร้างใหม่: {e2}")
                return pd.DataFrame() # สร้างใหม่
    else:
        return pd.DataFrame()

def _save_and_format_excel(df, output_path):
    """
    (V10.4) บันทึกและจัดรูปแบบ Excel โดยใช้ Openpyxl
    """
    
    if df.empty:
        print("Warning: ไม่มีข้อมูลสำหรับบันทึก Excel")
        df = pd.DataFrame(columns=["เลขรายงาน", "เลขที่รายงาน", "สิ่งที่ได้รับ"])
        
    try:
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            # 1. บันทึกข้อมูล
            df.to_excel(writer, sheet_name=MAIN_SHEET_NAME, index=False)
            
            # 2. โหลด Workbook และ Worksheet
            wb = writer.book
            ws = writer.sheets[MAIN_SHEET_NAME]

            # 3. กำหนดสไตล์
            font_header = Font(name=FONT_NAME, size=18, bold=True)
            font_data = Font(name=FONT_NAME, size=16, bold=False)
            align_ab = Alignment(wrap_text=False, vertical='top', horizontal='left')
            align_c = Alignment(wrap_text=True, vertical='top', horizontal='left')

            # 4. ตั้งค่าหน้ากระดาษ (A4 แนวนอน)
            ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
            ws.page_setup.paperSize = ws.PAPERSIZE_A4
            
            # 5. ตั้งค่าคอลัมน์ (A, B Auto-fit, C ขยายเต็ม)
            ws.column_dimensions['A'].auto_size = True
            ws.column_dimensions['B'].auto_size = True
            ws.column_dimensions['C'].width = 80 

            # 6. วนลูปจัดรูปแบบทุกเซลล์
            for row_idx, row in enumerate(ws.iter_rows(), 1):
                for col_idx, cell in enumerate(row, 1):
                    if row_idx == 1:
                        cell.font = font_header
                    else:
                        cell.font = font_data
                        if col_idx in [1, 2]: # คอลัมน์ A, B
                            cell.alignment = align_ab
                        elif col_idx == 3: # คอลัมน์ C
                            cell.alignment = align_c

    except PermissionError:
        raise Exception(f"ไม่สามารถบันทึกไฟล์ Excel ได้\n\nกรุณาตรวจสอบว่าไฟล์ '{os.path.basename(output_path)}' \nไม่ได้ถูกเปิดใช้งานอยู่")
    except Exception as e:
        raise Exception(f"ไม่สามารถบันทึกและจัดรูปแบบ Excel: {e}")

def update_excel_data(processed_data_list, deleted_files_list, output_path):
    """
    (V10.4) อัปเดตข้อมูล, Explode, ซ่อนค่าซ้ำ และเรียกใช้การจัดรูปแบบ
    """
    df_old = _load_excel(output_path)
    
    # 1. สร้าง df_new_raw (ยังไม่ Explode)
    if processed_data_list:
        df_new_raw = pd.DataFrame(processed_data_list)
    else:
        df_new_raw = pd.DataFrame()

    # 2. กรอง df_old
    df_old_filtered = df_old.copy()
    
    if not df_old_filtered.empty and KEY_COLUMN in df_old_filtered.columns:
        if not df_new_raw.empty:
            df_old_filtered = df_old_filtered[~df_old_filtered[KEY_COLUMN].isin(df_new_raw[KEY_COLUMN])]
            
        if deleted_files_list:
            df_old_filtered = df_old_filtered[~df_old_filtered[KEY_COLUMN].isin(deleted_files_list)]
    
    # 3. รวมข้อมูลเก่า (ที่กรองแล้ว) + ข้อมูลใหม่ (ดิบ)
    df_final_raw = pd.concat([df_old_filtered, df_new_raw], ignore_index=True)

    if df_final_raw.empty:
        print("Excel Service: ไม่มีข้อมูล (เก่า หรือ ใหม่) ที่จะประมวลผล")
        _save_and_format_excel(pd.DataFrame(), output_path)
        return

    # 4. ระเบิด (Explode) คอลัมน์ "สิ่งที่ได้รับ"
    df_final_exploded = df_final_raw.explode("สิ่งที่ได้รับ", ignore_index=True)
    
    # 5. (V10.4 Fix) ซ่อนแถวซ้ำ โดยอ้างอิงจาก KEY_COLUMN
    if KEY_COLUMN in df_final_exploded.columns:
        is_duplicate = df_final_exploded[KEY_COLUMN].duplicated()
        
        df_final_exploded['เลขรายงาน'] = df_final_exploded['เลขรายงาน'].mask(is_duplicate, '')
        df_final_exploded['เลขที่รายงาน'] = df_final_exploded['เลขที่รายงาน'].mask(is_duplicate, '')
    
    # 6. เลือกเฉพาะคอลัมน์ที่จะแสดงผล
    human_columns_order = ["เลขรายงาน", "เลขที่รายงาน", "สิ่งที่ได้รับ"]
    
    # (V11 Fix) ตรวจสอบว่าคอลัมน์มีอยู่จริงหรือไม่ ก่อนที่จะเลือก
    final_columns_to_show = [col for col in human_columns_order if col in df_final_exploded.columns]
    df_to_save = df_final_exploded[final_columns_to_show]
    
    # 7. บันทึกและจัดรูปแบบ
    _save_and_format_excel(df_to_save, output_path)
