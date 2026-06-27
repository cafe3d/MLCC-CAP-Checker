import os
import re
import logging
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

logger = logging.getLogger(__name__)

def extract_uf_value(description):
    """從敘述中提取 UF 前方的數值，若無則回傳 None"""
    if not isinstance(description, str):
        return None
    # 匹配數字（包含小數點）加上可選的空白，再接 UF（不區分大小寫）
    match = re.search(r'(\d+(?:\.\d+)?)\s*[uU][fF]', description)
    if match:
        try:
            return float(match.group(1))
        except ValueError:
            return None
    return None

def parse_qty(qty_val):
    """解析 T 欄位數量，轉換為 float，失敗回傳 0.0"""
    if pd.isna(qty_val):
        return 0.0
    try:
        return float(qty_val)
    except Exception:
        # 若包含文字，嘗試提取數字
        match = re.search(r'(\d+(?:\.\d+)?)', str(qty_val))
        if match:
            return float(match.group(1))
        return 0.0

def read_bom_file(filepath):
    """讀取 BOM 檔案，相容 HTML 偽裝的 XLS 以及真正的 XLSX 格式"""
    # 嘗試作為 HTML 讀取 (Agile 導出的 XLS 很多是 HTML 格式)
    for encoding in ['utf-8', 'utf-16', 'gbk']:
        try:
            with open(filepath, 'r', encoding=encoding, errors='ignore') as f:
                head = f.read(1000)
                if 'html' in head.lower() or 'xml' in head.lower() or 'table' in head.lower():
                    dfs = pd.read_html(filepath)
                    if dfs:
                        logger.info(f"成功以 HTML ({encoding}) 格式讀取 {filepath}")
                        return dfs[0]
        except Exception:
            continue

    # 嘗試作為標準 Excel 讀取
    try:
        df = pd.read_excel(filepath, header=None)
        logger.info(f"成功以標準 Excel 格式讀取 {filepath}")
        return df
    except Exception as e:
        raise ValueError(f"無法讀取檔案 {filepath}。錯誤: {e}")

def process_single_bom(filepath):
    """解析單一 BOM 檔案，過濾出符合條件的電容，回傳字典 {part_no: (desc, qty)}"""
    df = read_bom_file(filepath)
    
    # 確保列數足夠，T 欄位是第 20 欄 (Index 19)
    if df.shape[1] < 20:
        raise ValueError(f"BOM 檔案欄位不足 20 欄 (現有 {df.shape[1]} 欄)，無法讀取 T 欄位。")
        
    capacitors = {}
    
    # 尋找數據起點：有時第一行是欄位名稱（如 Number, Qty），有時是無效資訊。
    # 我們逐行掃描，如果 B 欄位 (index 1) 符合 '45C' 開頭，或者我們先過濾掉非資料行。
    for idx, row in df.iterrows():
        part_no = str(row.iloc[1]).strip() if not pd.isna(row.iloc[1]) else ""
        desc = str(row.iloc[3]).strip() if not pd.isna(row.iloc[3]) else ""
        qty_raw = row.iloc[19]
        
        # 篩選條件：B 欄位以 45C 開頭
        if part_no.startswith("45C"):
            # 篩選條件：D 欄位開頭必須是 "CAP M/C" (不區分大小寫)
            if desc.upper().startswith("CAP M/C"):
                uf_val = extract_uf_value(desc)
                # 篩選條件：D 欄位含有 UF 且數值大於 2.2 (不包含 2.2)
                if uf_val is not None and uf_val > 2.2:
                    qty = parse_qty(qty_raw)
                    # 若同一個 BOM 中有重複的料號，累加其用量
                    if part_no in capacitors:
                        capacitors[part_no] = (desc, capacitors[part_no][1] + qty)
                    else:
                        capacitors[part_no] = (desc, qty)
                    
    return capacitors

def generate_excel_report(bom_inputs, output_filepath):
    """
    合併多個 BOM 的電容，並產出 Excel 報表
    bom_inputs 格式: [{"bom_pn": "BOM_A", "qty": 100, "file_path": "path/to/file"}, ...]
    """
    # 1. 讀取並解析所有 BOM 資料
    all_boms_data = {} # {bom_pn: {part_no: qty}}
    capacitors_meta = {} # {part_no: desc}
    
    for bom in bom_inputs:
        bom_pn = bom["bom_pn"]
        filepath = bom["file_path"]
        try:
            caps = process_single_bom(filepath)
            all_boms_data[bom_pn] = caps
            for part_no, (desc, _) in caps.items():
                capacitors_meta[part_no] = desc
        except Exception as e:
            logger.error(f"解析 BOM {bom_pn} 失敗: {e}")
            raise RuntimeError(f"解析 BOM {bom_pn} 失敗：{e}")
            
    # 2. 建立 openpyxl 工作簿
    wb = Workbook()
    ws = wb.active
    ws.title = "電容需求統計"
    
    # 啟用格線
    ws.views.sheetView[0].showGridLines = True
    
    # 樣式定義
    font_title = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_bold = Font(name="Calibri", size=11, bold=True)
    font_regular = Font(name="Calibri", size=11)
    
    fill_header = PatternFill(start_color="366092", end_color="366092", fill_type="solid") # 藍灰色
    fill_qty_header = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid") # 淡藍色
    
    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")
    
    border_thin = Border(
        left=Side(style='thin', color='BFBFBF'),
        right=Side(style='thin', color='BFBFBF'),
        top=Side(style='thin', color='BFBFBF'),
        bottom=Side(style='thin', color='BFBFBF')
    )
    
    # 3. 填寫表頭
    # Row 1: 欄位標題 (電容 PN | 電容敘述 | BOM_A | BOM_B | ... | 需求總量)
    # Row 2: 需求數量 (BOM 需求數 | | 100 | 50 | ... | )
    
    headers_r1 = ["電容 PN", "電容敘述"]
    for bom in bom_inputs:
        headers_r1.append(bom["bom_pn"])
    headers_r1.append("需求總量")
    
    ws.append(headers_r1)
    
    # 設定 Row 1 樣式
    for col_idx in range(1, len(headers_r1) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = font_title
        cell.fill = fill_header
        cell.alignment = align_center
        cell.border = border_thin
        
    # 填寫 Row 2 (BOM 需求數量)
    headers_r2 = ["BOM 需求數量", ""]
    for bom in bom_inputs:
        headers_r2.append(bom["qty"])
    headers_r2.append("") # 需求總量下方留白或公式
    
    ws.append(headers_r2)
    
    # 合併 A2 與 B2
    ws.merge_cells("A2:B2")
    
    # 設定 Row 2 樣式
    cell_a2 = ws.cell(row=2, column=1)
    cell_a2.font = font_bold
    cell_a2.alignment = align_center
    cell_a2.border = border_thin
    
    cell_b2 = ws.cell(row=2, column=2)
    cell_b2.border = border_thin
    
    # 設定 BOM 需求數量的儲存格樣式
    for idx, bom in enumerate(bom_inputs):
        col_idx = 3 + idx
        cell = ws.cell(row=2, column=col_idx)
        cell.font = font_bold
        cell.fill = fill_qty_header
        cell.alignment = align_right
        cell.border = border_thin
        cell.number_format = '#,##0'
        
    cell_total_r2 = ws.cell(row=2, column=len(headers_r1))
    cell_total_r2.border = border_thin
    
    # 4. 填寫電容明細資料
    sorted_caps = sorted(list(capacitors_meta.keys()))
    
    for r_idx, part_no in enumerate(sorted_caps, start=3):
        desc = capacitors_meta[part_no]
        
        # 寫入電容資訊
        ws.cell(row=r_idx, column=1, value=part_no).alignment = align_left
        ws.cell(row=r_idx, column=2, value=desc).alignment = align_left
        
        # 寫入各 BOM 的用量
        for b_idx, bom in enumerate(bom_inputs):
            bom_pn = bom["bom_pn"]
            cap_info = all_boms_data[bom_pn].get(part_no, None)
            qty = cap_info[1] if cap_info else 0.0
            col_idx = 3 + b_idx
            ws.cell(row=r_idx, column=col_idx, value=qty).alignment = align_right
            ws.cell(row=r_idx, column=col_idx).number_format = '#,##0.###'
            
        # 寫入需求總量公式 (SUMPRODUCT)
        # 例如若有 2 個 BOM，公式為 =SUMPRODUCT(C3:D3, $C$2:$D$2)
        start_col = get_column_letter(3)
        end_col = get_column_letter(2 + len(bom_inputs))
        
        formula = f"=SUMPRODUCT({start_col}{r_idx}:{end_col}{r_idx}, ${start_col}$2:${end_col}$2)"
        
        cell_total = ws.cell(row=r_idx, column=3 + len(bom_inputs), value=formula)
        cell_total.font = font_bold
        cell_total.alignment = align_right
        cell_total.border = border_thin
        cell_total.number_format = '#,##0.###'
        
        # 套用框線與字型
        for col_idx in range(1, 4 + len(bom_inputs)):
            cell = ws.cell(row=r_idx, column=col_idx)
            cell.font = font_regular if col_idx != (3 + len(bom_inputs)) else font_bold
            cell.border = border_thin
            
    # 5. 自動調整欄寬
    for col in ws.columns:
        # 計算最長字串
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        
        # 為了避免公式字串拉長欄寬，只計算非公式的值
        for cell in col:
            val = str(cell.value or '')
            if val.startswith('='):
                # 預留長度
                max_len = max(max_len, 12)
            else:
                # 考慮中文字元長度
                val_len = sum(2 if ord(c) > 127 else 1 for c in val)
                max_len = max(max_len, val_len)
                
        ws.column_dimensions[col_letter].width = max(max_len + 3, 10)
        
    # 儲存檔案
    wb.save(output_filepath)
    logger.info(f"產出 Excel 表格成功: {output_filepath}")

if __name__ == "__main__":
    # 測試腳本
    import sys
    logging.basicConfig(level=logging.INFO)
    
    # 判斷是否為獨立測試
    if len(sys.argv) > 1 and sys.argv[1] == "test":
        inputs = [
            {"bom_pn": "BOM_MOCK_1", "qty": 100, "file_path": "C:/Users/RICHARD/.gemini/antigravity-ide/brain/a3710f0a-810d-44f4-ba76-179ce26aa874/scratch/agile_mock_bom1.xlsx"},
            {"bom_pn": "BOM_MOCK_2", "qty": 50, "file_path": "C:/Users/RICHARD/.gemini/antigravity-ide/brain/a3710f0a-810d-44f4-ba76-179ce26aa874/scratch/agile_mock_bom2.xlsx"}
        ]
        generate_excel_report(inputs, "C:/Users/RICHARD/.gemini/antigravity-ide/brain/a3710f0a-810d-44f4-ba76-179ce26aa874/scratch/test_report.xlsx")
        print("Excel 測試報表已成功產出至 scratch/test_report.xlsx")
