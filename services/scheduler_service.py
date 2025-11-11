import subprocess
import sys
import os

TASK_NAME = "FRv11_Auto_Task"

def get_exe_path():
    """
    Returns the path to the currently running executable (or python script).
    This ensures the task scheduler runs the .exe file, not the python.exe
    """
    if getattr(sys, 'frozen', False):
        # We are running in a bundle (e.g., PyInstaller)
        return sys.executable
    else:
        # We are running in a normal Python environment
        # We must return the .py file to be run with python.exe
        # (This is tricky, we point to the main app.py)
        # A better way is to point to python.exe AND the script
        
        # (V11 Fix) ให้ชี้ไปที่ python.exe เสมอ
        # และให้ command สร้าง path ไปยัง app.py
        
        # (V11 Simpler) sys.executable คือ python.exe
        return sys.executable


def create_task(exe_path, frequency_hours):
    """Creates a Task Scheduler entry"""
    
    if getattr(sys, 'frozen', False):
        # We are running as an .EXE
        command_to_run = f'"{exe_path}" --run-auto'
    else:
        # We are running as .py script
        # We must find app.py
        app_py_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'app.py')
        app_py_path = os.path.normpath(app_py_path)
        command_to_run = f'"{exe_path}" "{app_py_path}" --run-auto'

    minutes = frequency_hours * 60
    
    schtasks_cmd = [
        'schtasks', '/Create',
        '/SC', 'MINUTE', '/MO', str(minutes),
        '/TN', TASK_NAME,
        '/TR', command_to_run,
        '/F'
    ]
    try:
        subprocess.run(schtasks_cmd, check=True, capture_output=True, text=True, shell=True)
        return True, f"สร้าง Task '{TASK_NAME}' ให้รันทุก {frequency_hours} ชั่วโมง สำเร็จ"
    except subprocess.CalledProcessError as e:
        return False, f"ไม่สามารถสร้าง Task: {e.output}"

def delete_task():
    """Deletes the Task Scheduler entry"""
    schtasks_cmd = ['schtasks', '/Delete', '/TN', TASK_NAME, '/F']
    try:
        subprocess.run(schtasks_cmd, check=True, capture_output=True, text=True, shell=True)
        return True, f"ลบ Task '{TASK_NAME}' สำเร็จ"
    except subprocess.CalledProcessError as e:
        if "ERROR: The specified task name" in e.output:
            return True, "Task ไม่มีอยู่ (ไม่ต้องลบ)"
        return False, f"ไม่สามารถลบ Task: {e.output}"

def is_task_active():
    """Checks if the task exists"""
    schtasks_cmd = ['schtasks', '/Query', '/TN', TASK_NAME]
    try:
        subprocess.run(schtasks_cmd, check=True, capture_output=True, text=True, shell=True)
        return True
    except subprocess.CalledProcessError:
        return False
