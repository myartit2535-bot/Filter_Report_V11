import os
import re
import tkinter as tk

def log_message(log_widget, message):
    """Function to write logs to the ScrolledText widget"""
    if not log_widget:
        print(message)
        return
        
    try:
        log_widget.configure(state='normal')
        log_widget.insert(tk.END, message + "\n")
        log_widget.see(tk.END)
        log_widget.configure(state='disabled')
    except tk.TclError:
        pass # Widget is destroyed

def get_short_filename(file_path):
    """Shortens a filename for display in logs"""
    base_name = os.path.basename(file_path)
    match = re.match(r'(\d+[-_]\d+-[^\s-]+)', base_name)
    if match:
        return match.group(1)
    else:
        return os.path.splitext(base_name)[0]
