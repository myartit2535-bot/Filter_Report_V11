import os
try:
    import win32com.client
    import pythoncom
except ImportError:
    pass # (จะถูกเช็คใน core_processor)

import tempfile

def convert_doc_to_docx(doc_files, log_func):
    """Converts .doc to temporary .docx using system Temp folder"""
    temp_docx_files = []
    
    try:
        pythoncom.CoInitialize()
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
    except Exception as e:
        raise Exception(f"ไม่สามารถเริ่ม MS Word. กรุณาตรวจสอบว่าติดตั้งถูกต้อง: {e}")

    temp_dir = tempfile.gettempdir()
    
    try:
        for doc_path in doc_files:
            abs_doc_path = os.path.abspath(doc_path)
            base_name = os.path.basename(abs_doc_path)
            temp_docx_path = os.path.join(temp_dir, f"{base_name}.{os.getpid()}.temp.docx")
            
            try:
                log_func(f"  > Converting: {base_name}")
                doc = word.Documents.Open(abs_doc_path)
                doc.SaveAs2(temp_docx_path, FileFormat=16) # wdFormatXMLDocument
                doc.Close(False)
                temp_docx_files.append(temp_docx_path)
            except Exception as e:
                log_func(f"  [ERROR] ข้ามไฟล์ {base_name} ไม่สามารถแปลงได้ (อาจเสียหายหรือติดรหัสผ่าน): {e}")
    finally:
        if 'word' in locals():
            word.Quit(False)
            
    return temp_docx_files

def cleanup_temp_files(temp_file_paths, log_func=None):
    """Deletes all .temp.docx files"""
    for file_path in temp_file_paths:
        try:
            os.remove(file_path)
        except OSError as e:
            if log_func:
                log_func(f"  [WARN] ไม่สามารถลบไฟล์ชั่วคราว: {file_path} ({e})")
