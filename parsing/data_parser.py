import re
import os
import json

def _load_parsing_config():
    """โหลด Regex patterns จากไฟล์ JSON"""
    current_dir = os.path.dirname(os.path.abspath(__file__))
    config_path = os.path.join(current_dir, '..', 'config', 'parsing_config.json')
    try:
        with open(config_path, 'r', encoding='utf-8') as f:
            config = json.load(f)
        return config['patterns']
    except Exception:
        print("CRITICAL: ไม่สามารถโหลด config/parsing_config.json")
        return {
            "report_no": "รายงานการตรวจพิสูจน์ที่\\s+ป\\.\\s*(\\S+)",
            "item_received": []
        }

CONFIG_PATTERNS = _load_parsing_config()

def _extract_report_id_from_filename(filename):
    """(V10.3) ตรรกะใหม่ที่ทนทาน (Robust) ต่อชื่อไฟล์"""
    base_name = os.path.basename(filename)
    if base_name.endswith('.doc.temp.docx'):
        base_name = base_name.replace('.doc.temp.docx', '')
    elif base_name.endswith('.docx'):
        base_name = os.path.splitext(base_name)[0]
    elif base_name.endswith('.doc'):
        base_name = os.path.splitext(base_name)[0]
    
    match = re.search(r'(\d+)[-_](\d+)', base_name)
        
    if match:
        return f"{match.group(1)}{match.group(2)}"
    else:
        return base_name

def _clean_and_split_items(text_block):
    """
    (V10.3.11) The Robust Parser
    Fixes .doc files that use spaces/tabs instead of newlines.
    """
    if not text_block:
        return ["ไม่พบ"]

    # 1. Standardize text: Replace tabs, multiple spaces, and newlines
    text = text_block.replace('\t', ' ')
    text = text.replace('\r\n', '\n').replace('\r', '\n')
    text = re.sub(r' +', ' ', text).strip() # Replace multiple spaces with one

    # 2. Force newlines after "quantity" units (the core logic fix)
    pattern = r'(จำนวน\s*[\d,]+\s*(?:กระบอก|นัด|ปลอก|อัน|ชิ้น|ลูก|แผ่น|ชุด|เส้น))'
    
    # (V10.3.11) ใช้ r'\g<1>\n' เพื่อแก้ Linter Error
    text = re.sub(pattern, r'\g<1>\n', text, flags=re.IGNORECASE)

    # 3. Split by the newlines we just forced
    lines = text.split('\n')
    
    clean_items = []
    item_counter = 1
    
    for line in lines:
        s = line.strip()
        
        if not s or s.lower() == 'จำนวน':
            continue
            
        s = re.sub(r'^\s*[\d-]+\.\s*', '', s)
        s = re.sub(r'^\s*-\s*', '', s)
        s = re.sub(r'\s+', ' ', s).strip()

        if s:
            clean_items.append(f"{item_counter}. {s}")
            item_counter += 1
            
    if not clean_items:
        if text.strip():
            return [re.sub(r'\s+', ' ', text).strip()]
        return ["ไม่พบ"]
        
    return clean_items

def parse_data(text_content, original_filename, file_path):
    report_id = _extract_report_id_from_filename(original_filename)
    
    report_no = "ไม่พบ"
    report_no_pattern = CONFIG_PATTERNS.get('report_no', '')
    match_report_no = re.search(report_no_pattern, text_content, re.IGNORECASE) 
    
    # --- START V10.4: Clean ReportNo (แก้ปัญหาคอลัมน์ 2) ---
    if match_report_no:
        cleaned_report_no = match_report_no.group(1).strip()
        cleaned_report_no = cleaned_report_no.rstrip(')').strip()
        cleaned_report_no = cleaned_report_no.split(' ')[0]
        report_no = "ป." + cleaned_report_no
    # --- END V10.4 ---

    item_list = ["ไม่พบ"]
    item_patterns = CONFIG_PATTERNS.get('item_received', [])
    for pattern in item_patterns:
        match_item = re.search(pattern, text_content, re.IGNORECASE) 
        if match_item:
            raw_block = match_item.group(1).strip()
            item_list = _clean_and_split_items(raw_block)
            break
            
    return {
        "_SourceFile": file_path,
        "เลขรายงาน": report_id,
        "เลขที่รายงาน": report_no,
        "สิ่งที่ได้รับ": item_list # (V10.3.5) คืนค่าเป็น List
    }
