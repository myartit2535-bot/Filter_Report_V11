import os
import json

STATE_FILE = 'frv_state.json'

def load_state():
    """Loads the 'memory' (file state) from frv_state.json"""
    if not os.path.exists(STATE_FILE):
        return {}
    try:
        with open(STATE_FILE, 'r', encoding='utf-8') as f:
            return json.load(f)
    except json.JSONDecodeError:
        print(f"WARNING: {STATE_FILE} เสียหาย, จะเริ่มต้นใหม่")
        return {}

def save_state(state_data):
    """Saves the 'memory' to file"""
    try:
        with open(STATE_FILE, 'w', encoding='utf-8') as f:
            json.dump(state_data, f, indent=2)
    except Exception as e:
        print(f"ERROR: ไม่สามารถบันทึก state ได้: {e}")

def get_file_mtime(file_path):
    """Gets the last modification time (mtime) of a file"""
    try:
        return os.path.getmtime(file_path)
    except FileNotFoundError:
        return None

def find_changed_files(disk_files_map, state_data):
    """Compares disk files against state 'memory'"""
    files_new = []
    files_modified = []
    files_deleted = []
    files_unchanged = []

    state_files_set = set(state_data.keys())
    disk_files_set = set(disk_files_map.keys())

    for file_path, disk_mtime in disk_files_map.items():
        if file_path not in state_files_set:
            files_new.append(file_path)
        elif disk_mtime != state_data.get(file_path):
            files_modified.append(file_path)
        else:
            files_unchanged.append(file_path)
            
    files_deleted = list(state_files_set - disk_files_set)
    
    return files_new, files_modified, files_deleted, files_unchanged

def update_state_data(state_data, processed_files_map, deleted_files):
    """Updates the 'memory' (dict) after a successful run"""
    for file_path, mtime in processed_files_map.items():
        state_data[file_path] = mtime
        
    for file_path in deleted_files:
        if file_path in state_data:
            del state_data[file_path]
            
    return state_data
