import os
import tkinter as tk
from tkinter import messagebox
import json
from services import file_service, excel_service, converter_service, database_service
from parsing import data_parser
from utils import logger_utils, state_manager

try:
    import win32com.client
    import pythoncom
    PYWIN32_AVAILABLE = True
except ImportError:
    PYWIN32_AVAILABLE = False

# (V10.3.7 Fix)
APP_SETTINGS_FILE = 'frv_settings.json'

def run_core_processor(folder_path, output_excel_file, output_db_file,
                        log_func, stats_callback, 
                       is_gui=False):
    
    state_data = {}
    processed_files_map = {}
    temp_files_to_delete = []
    
    try:
        # --- Step 0: Load State ---
        log_func("กำลังโหลด 'ความจำ' (frv_state.json)...")
        state_data = state_manager.load_state()
        stats_callback(len(state_data), 0, 0)

        if not os.path.isdir(folder_path):
            log_func(f"[ERROR] ไม่พบโฟลเดอร์ต้นทาง: {folder_path}")
            return

        # --- Step 1: Scan ---
        log_func(f"กำลังสแกนโฟลเดอร์ (Full Scan): {folder_path}")
        original_docx_files, doc_files_to_convert = file_service.scan_folder_for_reports(folder_path)

        # --- Step 2: Convert (Only New/Modified) ---
        temp_files_created = []
        if doc_files_to_convert:
            doc_to_check = {f: state_manager.get_file_mtime(f) for f in doc_files_to_convert if state_manager.get_file_mtime(f) is not None}
            doc_new, doc_mod, _, _ = state_manager.find_changed_files(doc_to_check, state_data)
            doc_to_actually_convert = doc_new + doc_mod
            
            if doc_to_actually_convert:
                if not PYWIN32_AVAILABLE:
                    log_func("[WARNING] ข้ามการแปลง .doc (ไม่พบ pywin32)")
                else:
                    log_func(f"--- กำลังแปลงไฟล์ .doc ที่ใหม่/แก้ไข {len(doc_to_actually_convert)} ไฟล์... ---")
                    temp_files_created = converter_service.convert_doc_to_docx(doc_to_actually_convert, log_func)
                    temp_files_to_delete.extend(temp_files_created)

        # --- Step 3: Find Work (Incremental) ---
        all_files_on_disk_map = {}
        for f in original_docx_files: all_files_on_disk_map[f] = state_manager.get_file_mtime(f)
        for f in doc_files_to_convert: all_files_on_disk_map[f] = state_manager.get_file_mtime(f)
        all_files_on_disk_map = {k: v for k, v in all_files_on_disk_map.items() if v is not None}

        files_new, files_mod, files_del, _ = state_manager.find_changed_files(all_files_on_disk_map, state_data)
        files_to_process_paths = files_new + files_mod
        
        total_to_process = len(files_to_process_paths)
        stats_callback(len(state_data), total_to_process, 0) 

        if not files_to_process_paths and not files_del:
            log_func("--- ไม่พบไฟล์ใหม่, แก้ไข, หรือลบ ---")
            log_func("ทุกอย่างอัปเดตล่าสุดแล้ว")
            return

        log_func(f"--- พบการเปลี่ยนแปลง: [ใหม่: {len(files_new)}, แก้ไข: {len(files_mod)}, ลบ: {len(files_del)}] ---")
        log_func(f"--- เริ่มประมวลผลไฟล์ทั้งหมด {total_to_process} ไฟล์ ---")

        # --- Step 4: Process (Loop) ---
        all_processed_data = []
        processed_count = 0
        temp_file_map = {os.path.basename(f).split('.doc.')[0]+'.doc': f for f in temp_files_created}

        for file_path in files_to_process_paths:
            short_name_for_log = logger_utils.get_short_filename(file_path.replace(".temp.docx", ""))
            log_func(f"{short_name_for_log}")
            
            path_to_read = file_path
            
            if file_path.endswith('.doc'):
                base_name = os.path.basename(file_path)
                if base_name not in temp_file_map: 
                     log_func(f"  [WARN] ข้าม {short_name_for_log} (ไม่พบไฟล์ temp ที่แปลงแล้ว)")
                     continue
                path_to_read = temp_file_map[base_name]

            try:
                file_text_content = file_service.read_docx_text(path_to_read)
                original_filename = os.path.basename(file_path)
                parsed_data = data_parser.parse_data(file_text_content, original_filename, file_path)
                
                all_processed_data.append(parsed_data)
                processed_files_map[file_path] = all_files_on_disk_map[file_path]
                processed_count += 1
                
                stats_callback(len(state_data), total_to_process, processed_count)
            except Exception as e:
                log_func(f"  [ERROR] ไม่สามารถประมวลผลไฟล์: {short_name_for_log} ({e})")
        
        log_func(f"--- ประมวลผลเสร็จสิ้น {processed_count}/{total_to_process} ไฟล์ ---")

        # --- Step 5, 6, 7 (Transactional Commit Points) ---
        log_func(f"--- [1/3] กำลังอัปเดตฐานข้อมูล: {os.path.basename(output_db_file)} ---")
        database_service.update_database_data(all_processed_data, files_del, output_db_file)
        log_func("--- [1/3] อัปเดตฐานข้อมูล สำเร็จ ---")

        log_func(f"--- [2/3] กำลังอัปเดตไฟล์ Excel: {os.path.basename(output_excel_file)} ---")
        excel_service.update_excel_data(all_processed_data, files_del, output_excel_file)
        log_func("--- [2/3] อัปเดต Excel สำเร็จ ---")

        log_func("--- [3/3] กำลังบันทึก 'ความจำ' (frv_state.json) ---")
        state_data = state_manager.update_state_data(state_data, processed_files_map, files_del)
        state_manager.save_state(state_data)
        log_func("--- [3/3] บันทึก 'ความจำ' สำเร็จ ---")
        
        stats_callback(len(state_data), total_to_process, processed_count)

        if is_gui:
            messagebox.showinfo("สำเร็จ", "ดำเนินการประมวลผล, อัปเดตฐานข้อมูล, และไฟล์ Excel เรียบร้อยแล้ว")

    except Exception as e:
        log_func(f"[ERROR] เกิดข้อผิดพลาดร้ายแรงใน Core Processor: {e}")
        if is_gui: 
             if 'PermissionError' in str(e) or 'ถูกเปิดใช้งานอยู่' in str(e) or 'database is locked' in str(e):
                 messagebox.showerror("ล้มเหลว (Transactional)", f"การทำงานล้มเหลว (Excel/DB อาจถูกล็อค?):\n{e}\n\n'ความจำ' (State) จะไม่ถูกบันทึก และจะลองใหม่ในรอบหน้า")
             else:
                 messagebox.showerror("ข้อผิดพลาดร้ายแรง", f"เกิดข้อผิดพลาด: {e}")
        else: # Auto mode
             print(f"AUTOMATION FAILED: {e}. State not saved. Will retry next cycle.")
                
    finally:
        if temp_files_to_delete:
            log_func(f"--- กำลังลบไฟล์ชั่วคราว {len(temp_files_to_delete)} ไฟล์ ---")
            converter_service.cleanup_temp_files(temp_files_to_delete, log_func)
        
        log_func("===== จบการทำงานรอบนี้ =====")


def run_automated():
    """Headless (Auto) Mode"""
    print("FRv.11: กำลังรันโหมดอัตโนมัติ (Headless)...")
    
    settings = {}
    try:
        # (V10.3.7 Fix)
        with open(APP_SETTINGS_FILE, 'r', encoding='utf-8') as f:
            settings = json.load(f)
    except Exception as e:
        print(f"AUTO: ไม่พบ {APP_SETTINGS_FILE}, ยกเลิกการทำงาน: {e}")
        return

    if settings.get('mode') != 'automatic':
        print("AUTO: โหมด Auto ปิดอยู่, ข้ามการทำงาน")
        return
        
    folder_path = settings.get('auto_input_folder')
    output_file = settings.get('auto_output_file')
    output_db = settings.get('auto_db_file')

    if not all([folder_path, output_file, output_db]):
        print("AUTO: ไม่ได้ตั้งค่า Input/Output/DB, ยกเลิกการทำงาน")
        return

    def auto_log(message):
        print(f"AUTO-LOG: {message}")
        
    def auto_stats_callback(state, todo, done):
        pass # Auto mode doesn't need GUI updates

    try:
        print(f"AUTO: เริ่มต้น Core Processor (Input: {folder_path}, Output: {output_file}, DB: {output_db})")
        run_core_processor(folder_path, output_file, output_db,
                            auto_log, auto_stats_callback,
                           is_gui=False)
    except Exception as e:
        print(f"AUTO: Core Processor ล้มเหลวทั้งหมด: {e}")
    
    print("FRv.11: จบการทำงานโหมดอัตโนมัติ")
