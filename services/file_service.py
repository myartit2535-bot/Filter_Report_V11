import os
from docx import Document
from docx.opc.exceptions import OpcError
from lxml.etree import XMLSyntaxError

def scan_folder_for_reports(folder_path):
    """Scans for all .docx and .doc files"""
    docx_files = []
    doc_files = []
    
    for root_dir, _, files in os.walk(folder_path):
        for file in files:
            file_lower = file.lower()
            if file_lower.endswith('.docx'):
                if not file_lower.endswith('.temp.docx'):
                    full_path = os.path.join(root_dir, file)
                    docx_files.append(full_path)
                    
            elif file_lower.endswith('.doc'):
                full_path = os.path.join(root_dir, file)
                doc_files.append(full_path)
                
    return docx_files, doc_files

def read_docx_text(file_path):
    """Reads text from .docx (handles corrupted/password files)"""
    try:
        doc = Document(file_path)
        full_text = []
        for para in doc.paragraphs:
            full_text.append(para.text)
        return '\n'.join(full_text)
    except (OpcError, XMLSyntaxError, ValueError, KeyError) as e:
        raise Exception("ไฟล์อาจเสียหายหรือติดรหัสผ่าน")
    except Exception as e:
        raise Exception(f"ไม่สามารถอ่านไฟล์ docx: {e}")
