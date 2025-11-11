import sys
import os

# --- START V10.3.6: Python Path Fix ---
# (บอก Python ให้รู้จักโฟลเดอร์แม่ (V11) เพื่อหา services, processing)
project_root = os.path.dirname(os.path.abspath(__file__))
sys.path.append(project_root)
# --- END V10.3.6 ---

import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
import argparse
import json
from services import scheduler_service
from utils import logger_utils, state_manager
from processing import core_processor

# (V10.3.7 Fix)
APP_SETTINGS_FILE = 'frv_settings.json'

class ReportExtractorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("โปรแกรมกรองรายงาน FRv.11 (Stable)")
        self.root.geometry("850x650")
        self.root.minsize(700, 500)

        self.notebook = ttk.Notebook(root)
        self.main_frame = ttk.Frame(self.notebook, padding=10)
        self.settings_frame = ttk.Frame(self.notebook, padding=10)

        self.notebook.add(self.main_frame, text=' ประมวลผล (Manual) ')
        self.notebook.add(self.settings_frame, text=' ตั้งค่าอัตโนมัติ (Auto) ')
        self.notebook.pack(expand=True, fill='both')

        self.settings_data = self._load_app_settings()
        self._create_main_tab()
        self._create_settings_tab()

        if not core_processor.PYWIN32_AVAILABLE:
            self.log("[WARNING] ไม่พบ Library 'pywin32' (จำเป็นสำหรับการแปลง .doc)")

    def _create_main_tab(self):
        """Builds the GUI for the Manual tab"""
        path_frame = tk.Frame(self.main_frame, pady=10)
        path_frame.pack(fill='x', padx=10, pady=5)

        tk.Label(path_frame, text="เลือกโฟลเดอร์รายงาน (Input):", width=25, anchor='w').pack(side=tk.LEFT)
        self.folder_path_var = tk.StringVar(value=self.settings_data.get('manual_input_folder', os.getcwd()))
        self.path_entry = tk.Entry(path_frame, textvariable=self.folder_path_var, state='readonly')
        self.path_entry.pack(side=tk.LEFT, fill='x', expand=True, padx=5)
        self.browse_btn = ttk.Button(path_frame, text="เลือก...", command=self.browse_folder)
        self.browse_btn.pack(side=tk.RIGHT, padx=5)

        output_frame = tk.Frame(self.main_frame)
        output_frame.pack(fill='x', padx=10, pady=5)
        tk.Label(output_frame, text="บันทึกไฟล์ Excel เป็น (Output):", width=25, anchor='w').pack(side=tk.LEFT)
        self.output_path_var = tk.StringVar(value=self.settings_data.get('manual_output_file', os.path.join(os.getcwd(), "FRv11_Report.xlsx")))
        self.output_path_entry = tk.Entry(output_frame, textvariable=self.output_path_var, state='readonly')
        self.output_path_entry.pack(side=tk.LEFT, fill='x', expand=True, padx=5)
        self.browse_output_btn = ttk.Button(output_frame, text="บันทึกเป็น...", command=self.browse_output_file)
        self.browse_output_btn.pack(side=tk.RIGHT, padx=5)

        db_output_frame = tk.Frame(self.main_frame)
        db_output_frame.pack(fill='x', padx=10, pady=5)
        tk.Label(db_output_frame, text="ไฟล์ฐานข้อมูล (DB Output):", width=25, anchor='w').pack(side=tk.LEFT)
        self.db_path_var = tk.StringVar(value=self.settings_data.get('manual_db_file', os.path.join(os.getcwd(), "FRv11_Report.sqlite")))
        self.db_output_entry = tk.Entry(db_output_frame, textvariable=self.db_path_var, state='readonly')
        self.db_output_entry.pack(side=tk.LEFT, fill='x', expand=True, padx=5)
        self.db_output_btn = ttk.Button(db_output_frame, text="บันทึกเป็น...", command=self.browse_db_file)
        self.db_output_btn.pack(side=tk.RIGHT, padx=5)

        stats_frame = tk.Frame(self.main_frame, pady=5)
        stats_frame.pack(fill='x', padx=10)

        self.total_files_var = tk.StringVar(value="ไฟล์ใน 'ความจำ' (State): 0")
        self.total_files_label = tk.Label(stats_frame, textvariable=self.total_files_var, font=("Arial", 10, "bold"), fg="blue", anchor='w')
        self.total_files_label.pack(side=tk.LEFT, fill='x', expand=True)

        self.processed_files_var = tk.StringVar(value="ไฟล์ที่จะดำเนินการ (รอบนี้): 0/0")
        self.processed_files_label = tk.Label(stats_frame, textvariable=self.processed_files_var, font=("Arial", 10, "bold"), fg="green", anchor='e')
        self.processed_files_label.pack(side=tk.RIGHT, fill='x', expand=True)

        try:
            self.total_files_var.set(f"ไฟล์ใน 'ความจำ' (State): {len(state_manager.load_state())}")
        except:
            self.total_files_var.set("ไฟล์ใน 'ความจำ' (State): 0")

        self.start_btn = ttk.Button(self.main_frame, text="เริ่มทำงาน (Start Manual Processing)", command=self.start_processing_thread)
        self.start_btn.pack(pady=10, padx=10, fill='x')

        log_frame = tk.Frame(self.main_frame)
        log_frame.pack(fill='both', expand=True, padx=10, pady=10)
        log_label = tk.Label(log_frame, text="หน้าต่างแสดงผล (Log):")
        log_label.pack(anchor='w')
        self.log_text = scrolledtext.ScrolledText(log_frame, height=10, wrap=tk.WORD, font=("Consolas", 9))
        self.log_text.pack(fill='both', expand=True)
        self.log_text.configure(state='disabled')

    def _create_settings_tab(self):
        """Builds the GUI for the Settings tab"""
        mode_frame = ttk.LabelFrame(self.settings_frame, text="โหมดการทำงาน", padding=10)
        mode_frame.pack(fill='x', padx=10, pady=10)

        self.auto_mode_var = tk.StringVar(value=self.settings_data.get('mode', 'manual'))

        ttk.Radiobutton(mode_frame, text="เมนนวล (Manual) - (รันเมื่อฉันกดปุ่ม 'เริ่มทำงาน' เท่านั้น)",
                         variable=self.auto_mode_var, value='manual', command=self._toggle_settings_ui).pack(anchor='w')
        ttk.Radiobutton(mode_frame, text="อัตโนมัติ (Automatic) - (รันในเบื้องหลังตามกำหนดเวลา)",
                         variable=self.auto_mode_var, value='automatic', command=self._toggle_settings_ui).pack(anchor='w')

        self.auto_settings_frame = ttk.LabelFrame(self.settings_frame, text="ตัวเลือกโหมดอัตโนมัติ", padding=10)
        self.auto_settings_frame.pack(fill='x', padx=10, pady=5)

        auto_path_frame = tk.Frame(self.auto_settings_frame)
        auto_path_frame.pack(fill='x', pady=5)
        tk.Label(auto_path_frame, text="โฟลเดอร์ที่ตรวจสอบ:", width=20, anchor='w').pack(side=tk.LEFT)
        self.auto_folder_var = tk.StringVar(value=self.settings_data.get('auto_input_folder', ''))
        self.auto_path_entry = tk.Entry(auto_path_frame, textvariable=self.auto_folder_var, state='readonly', width=60)
        self.auto_path_entry.pack(side=tk.LEFT, fill='x', expand=True, padx=5)
        self.auto_browse_btn = ttk.Button(auto_path_frame, text="เลือก...", command=self.browse_auto_folder)
        self.auto_browse_btn.pack(side=tk.RIGHT, padx=5)

        auto_output_frame = tk.Frame(self.auto_settings_frame)
        auto_output_frame.pack(fill='x', pady=5)
        tk.Label(auto_output_frame, text="ไฟล์ Excel ปลายทาง:", width=20, anchor='w').pack(side=tk.LEFT)
        self.auto_output_var = tk.StringVar(value=self.settings_data.get('auto_output_file', ''))
        self.auto_output_entry = tk.Entry(auto_output_frame, textvariable=self.auto_output_var, state='readonly', width=60)
        self.auto_output_entry.pack(side=tk.LEFT, fill='x', expand=True, padx=5)
        self.auto_output_btn = ttk.Button(auto_output_frame, text="บันทึกเป็น...", command=self.browse_auto_output_file)
        self.auto_output_btn.pack(side=tk.RIGHT, padx=5)

        auto_db_frame = tk.Frame(self.auto_settings_frame)
        auto_db_frame.pack(fill='x', pady=5)
        tk.Label(auto_db_frame, text="ไฟล์ฐานข้อมูล (DB):", width=20, anchor='w').pack(side=tk.LEFT)
        self.auto_db_var = tk.StringVar(value=self.settings_data.get('auto_db_file', ''))
        self.auto_db_entry = tk.Entry(auto_db_frame, textvariable=self.auto_db_var, state='readonly', width=60)
        self.auto_db_entry.pack(side=tk.LEFT, fill='x', expand=True, padx=5)
        self.auto_db_btn = ttk.Button(auto_db_frame, text="บันทึกเป็น...", command=self.browse_auto_db_file)
        self.auto_db_btn.pack(side=tk.RIGHT, padx=5)

        freq_frame = tk.Frame(self.auto_settings_frame)
        freq_frame.pack(fill='x', pady=5)
        tk.Label(freq_frame, text="ความถี่ในการรัน:", width=20, anchor='w').pack(side=tk.LEFT)
        self.freq_var = tk.StringVar(value=self.settings_data.get('frequency_hours', '24'))
        self.freq_combo = ttk.Combobox(freq_frame, textvariable=self.freq_var, state='readonly')
        self.freq_combo['values'] = [
            ('1', '1 ชั่วโมง (ทดสอบ)'),
            ('6', '6 ชั่วโมง (วันละ 4 ครั้ง)'),
            ('12', '12 ชั่วโมง (วันละ 2 ครั้ง)'),
            ('24', '24 ชั่วโมง (วันละ 1 ครั้ง)'),
            ('168', '168 ชั่วโมง (สัปดาห์ละ 1 ครั้ง)')
        ]
        self.freq_combo.pack(side=tk.LEFT, padx=5)

        self.save_settings_btn = ttk.Button(self.settings_frame, text="บันทึกการตั้งค่า (Save & Apply Settings)", command=self.save_settings)
        self.save_settings_btn.pack(pady=10, padx=10, fill='x')

        self.status_var = tk.StringVar(value="สถานะ: กำลังตรวจสอบ...")
        tk.Label(self.settings_frame, textvariable=self.status_var, anchor='w').pack(fill='x', padx=10)

        self._toggle_settings_ui()
        self._check_task_status()

    def update_stats_display(self, state_count, todo_count, done_count):
        """Callback function to update GUI stats"""
        try:
            self.total_files_var.set(f"ไฟล์ใน 'ความจำ' (State): {state_count}")
            self.processed_files_var.set(f"ไฟล์ที่จะดำเนินการ (รอบนี้): {done_count}/{todo_count}")
        except tk.TclError:
            pass # GUI already closed

    def log(self, message):
        """Sends a log message to the GUI ScrolledText"""
        logger_utils.log_message(self.log_text, message)
        try:
            self.root.update_idletasks()
        except tk.TclError:
            pass # GUI already closed

    def _load_app_settings(self):
        """Loads APP_SETTINGS_FILE"""
        try:
            with open(APP_SETTINGS_FILE, 'r', encoding='utf-8') as f:
                return json.load(f)
        except:
            return {}

    def _save_app_settings(self, settings_dict):
        """Saves APP_SETTINGS_FILE"""
        try:
            with open(APP_SETTINGS_FILE, 'w', encoding='utf-8') as f:
                json.dump(settings_dict, f, indent=2)
        except Exception as e:
            self.log(f"[ERROR] ไม่สามารถบันทึกการตั้งค่า GUI: {e}")

    def save_settings(self):
        """Saves settings and creates/deletes the Task Scheduler"""
        mode = self.auto_mode_var.get()
        settings_to_save = {
            'mode': mode,
            'auto_input_folder': self.auto_folder_var.get(),
            'auto_output_file': self.auto_output_var.get(),
            'auto_db_file': self.auto_db_var.get(),
            'frequency_hours': self.freq_var.get().split(' ')[0],
            'manual_input_folder': self.folder_path_var.get(),
            'manual_output_file': self.output_path_var.get(),
            'manual_db_file': self.db_path_var.get()
        }
        self._save_app_settings(settings_to_save)

        try:
            if mode == 'automatic':
                if not all([settings_to_save['auto_input_folder'], 
                             settings_to_save['auto_output_file'], 
                             settings_to_save['auto_db_file']]):
                    messagebox.showerror("ผิดพลาด", "กรุณาตั้งค่า Input, Excel Output, และ DB Output สำหรับโหมดอัตโนมัติ")
                    return
                
                exe_path = scheduler_service.get_exe_path()
                freq_h = int(settings_to_save['frequency_hours'])
                success, message = scheduler_service.create_task(exe_path, freq_h)
                if success: messagebox.showinfo("สำเร็จ", message)
                else: messagebox.showerror("ล้มเหลว", message)
            else: # manual mode
                success, message = scheduler_service.delete_task()
                messagebox.showinfo("สำเร็จ", message)
            self._check_task_status()
        except Exception as e:
            messagebox.showerror("ข้อผิดพลาด", f"เกิดข้อผิดพลาดในการจัดการ Task: {e}")

    # --- Browse Functions ---
    def browse_folder(self):
        folder_selected = filedialog.askdirectory(initialdir=self.folder_path_var.get())
        if folder_selected:
            self.folder_path_var.set(folder_selected)
            self.path_entry.config(state='normal'); self.path_entry.delete(0, tk.END); self.path_entry.insert(0, folder_selected); self.path_entry.config(state='readonly')

    def browse_output_file(self):
        file_selected = filedialog.asksaveasfilename(initialdir=os.path.dirname(self.output_path_var.get()), initialfile=os.path.basename(self.output_path_var.get()), defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")])
        if file_selected:
            self.output_path_var.set(file_selected)
            self.output_path_entry.config(state='normal'); self.output_path_entry.delete(0, tk.END); self.output_path_entry.insert(0, file_selected); self.output_path_entry.config(state='readonly')
            # Auto-fill DB path
            db_path = os.path.splitext(file_selected)[0] + ".sqlite"
            self.db_path_var.set(db_path)
            self.db_output_entry.config(state='normal'); self.db_output_entry.delete(0, tk.END); self.db_output_entry.insert(0, db_path); self.db_output_entry.config(state='readonly')

    def browse_db_file(self):
        file_selected = filedialog.asksaveasfilename(initialdir=os.path.dirname(self.db_path_var.get()), initialfile="FRv11_Report.sqlite", defaultextension=".sqlite", filetypes=[("SQLite Database", "*.sqlite"), ("All Files", "*.*")])
        if file_selected:
            self.db_path_var.set(file_selected)
            self.db_output_entry.config(state='normal'); self.db_output_entry.delete(0, tk.END); self.db_output_entry.insert(0, file_selected); self.db_output_entry.config(state='readonly')

    def browse_auto_folder(self):
        folder_selected = filedialog.askdirectory(initialdir=self.auto_folder_var.get())
        if folder_selected:
            self.auto_folder_var.set(folder_selected)
            self.auto_path_entry.config(state='normal'); self.auto_path_entry.delete(0, tk.END); self.auto_path_entry.insert(0, folder_selected); self.auto_path_entry.config(state='readonly')

    def browse_auto_output_file(self):
        file_selected = filedialog.asksaveasfilename(initialdir=os.path.dirname(self.auto_output_var.get()) if self.auto_output_var.get() else os.getcwd(), initialfile="FRv11_Auto_Report.xlsx", defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")])
        if file_selected:
            self.auto_output_var.set(file_selected)
            self.auto_output_entry.config(state='normal'); self.auto_output_entry.delete(0, tk.END); self.auto_output_entry.insert(0, file_selected); self.auto_output_entry.config(state='readonly')
            # Auto-fill DB path
            db_path = os.path.splitext(file_selected)[0] + ".sqlite"
            self.auto_db_var.set(db_path)
            self.auto_db_entry.config(state='normal'); self.auto_db_entry.delete(0, tk.END); self.auto_db_entry.insert(0, db_path); self.auto_db_entry.config(state='readonly')

    def browse_auto_db_file(self):
        file_selected = filedialog.asksaveasfilename(initialdir=os.path.dirname(self.auto_db_var.get()) if self.auto_db_var.get() else os.getcwd(), initialfile="FRv11_Auto_Report.sqlite", defaultextension=".sqlite", filetypes=[("SQLite Database", "*.sqlite"), ("All Files", "*.*")])
        if file_selected:
            self.auto_db_var.set(file_selected)
            self.auto_db_entry.config(state='normal'); self.auto_db_entry.delete(0, tk.END); self.auto_db_entry.insert(0, file_selected); self.auto_db_entry.config(state='readonly')
            
    def _toggle_settings_ui(self):
        state = 'normal' if self.auto_mode_var.get() == 'automatic' else 'disabled'
        widgets_to_toggle = [self.auto_path_entry, self.auto_browse_btn,
                              self.auto_output_entry, self.auto_output_btn,
                             self.auto_db_entry, self.auto_db_btn,
                             self.freq_combo]
        for w in widgets_to_toggle:
            try: w.config(state=state)
            except: pass
        
        # Always set read-only widgets
        if state == 'normal':
            self.auto_path_entry.config(state='readonly')
            self.auto_output_entry.config(state='readonly')
            self.auto_db_entry.config(state='readonly')
            self.freq_combo.config(state='readonly')
            
    def _check_task_status(self):
        if scheduler_service.is_task_active():
            self.status_var.set(f"สถานะ: Task '{scheduler_service.TASK_NAME}' ทำงานอยู่")
            if self.auto_mode_var.get() != 'automatic':
                self.status_var.set(f"สถานะ: Task ทำงานอยู่ แต่ GUI อยู่ในโหมด Manual (Task จะยังคงรัน)")
        else:
            self.status_var.set("สถานะ: ไม่พบ Task อัตโนมัติ")

    # --- Core Processing Thread ---
    def start_processing_thread(self):
        """Starts the (Manual) processing thread"""
        self.start_btn.config(text="...กำลังทำงาน...", state="disabled")
        self.log_text.configure(state='normal')
        self.log_text.delete(1.0, tk.END)
        self.log_text.configure(state='disabled')

        self.settings_data['manual_input_folder'] = self.folder_path_var.get()
        self.settings_data['manual_output_file'] = self.output_path_var.get()
        self.settings_data['manual_db_file'] = self.db_path_var.get()
        self._save_app_settings(self.settings_data)

        try:
            processing_thread = threading.Thread(
                target=core_processor.run_core_processor, 
                args=(
                    self.folder_path_var.get(), 
                    self.output_path_var.get(),
                    self.db_path_var.get(),
                    self.log, 
                    self.update_stats_display, # The Callback
                    True # is_gui = True
                ),
                daemon=True
            )
            processing_thread.start()
            self._monitor_thread(processing_thread)
            
        except Exception as e:
            self.log(f"[ERROR] ไม่สามารถเริ่ม Thread: {e}")
            self.start_btn.config(text="เริ่มทำงาน (Start Manual Processing)", state="normal")

    def _monitor_thread(self, thread):
        """Monitors the thread and re-enables the button"""
        if thread.is_alive():
            self.root.after(100, lambda: self._monitor_thread(thread))
        else:
            self.start_btn.config(text="เริ่มทำงาน (Start Manual Processing)", state="normal")
            # Final state update (in case of crash)
            try:
                state_len = len(state_manager.load_state())
                self.total_files_var.set(f"ไฟล์ใน 'ความจำ' (State): {state_len}")
            except:
                pass

if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument('--run-auto', action='store_true')
    args = parser.parse_args()

    if args.run_auto:
        # Run auto-mode (headless)
        core_processor.run_automated()
    else:
        # Run GUI mode
        try:
            root = tk.Tk()
            app = ReportExtractorApp(root)
            root.mainloop()
        except ImportError as e:
            print(f"ImportError: {e}")
            messagebox.showerror("ImportError", f"ไม่พบ Library ที่จำเป็น: {e}\nกรุณาติดตั้งด้วย: pip install pandas openpyxl pywin32")
        except Exception as e:
             print(f"เกิดข้อผิดพลาด: {e}")
             messagebox.showerror("ข้อผิดพลาด", f"เกิดข้อผิดพลาดในการรัน GUI: {e}")
