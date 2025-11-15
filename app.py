import gradio as gr
import pandas as pd
import numpy as np
import re
from difflib import SequenceMatcher
from openpyxl import load_workbook
import io
import tempfile
import os

def data_preprocessing(file_path: str, target_sheets=None, flag_column_name="Deletion_Flag", address_keywords=None):
    if address_keywords is None:
        address_keywords = ['Address', 'address']
    wb = load_workbook(file_path, data_only=True)
    if target_sheets is None:
        sheets_to_process = wb.sheetnames
    else:
        sheets_to_process = [name for name in target_sheets if name in wb.sheetnames]
    result_dfs = {}
    for sheet_name in sheets_to_process:
        ws = wb[sheet_name]
        max_row = ws.max_row
        max_col = ws.max_column
        deleted_rows = set()
        for row_idx in range(1, max_row + 1):
            for col_idx in range(1, max_col + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                if cell.font and getattr(cell.font, 'strike', False):
                    deleted_rows.add(row_idx)
                    break
        header_row_idx = None
        headers_raw = None
        for row_idx in range(1, max_row + 1):
            row_vals = []
            match_found = False
            for col_idx in range(1, max_col + 1):
                val = ws.cell(row=row_idx, column=col_idx).value
                row_vals.append(val)
                if isinstance(val, str) and any(kw in val for kw in address_keywords):
                    match_found = True
            if match_found:
                header_row_idx = row_idx
                headers_raw = row_vals
                break
        if header_row_idx is None:
            continue
        headers_clean = []
        for val in headers_raw:
            if isinstance(val, str) and any(kw in val for kw in address_keywords):
                headers_clean.append("Address")
            else:
                headers_clean.append("" if val is None else str(val))
        data_rows = []
        for row_idx in range(header_row_idx + 1, max_row + 1):
            row_vals = [ws.cell(row=row_idx, column=c).value for c in range(1, max_col + 1)]
            flag = "Deleted" if row_idx in deleted_rows else ""
            row_vals.append(flag)
            data_rows.append(row_vals)
        headers_clean.append(flag_column_name)
        df = pd.DataFrame(data_rows, columns=headers_clean)
        if "Address" in df.columns:
            df["Address"] = (
                df["Address"]
                .astype(str)
                .str.strip()
                .str.replace(r'\s+', ' ', regex=True)
                .str.lower()
                .replace('nan', pd.NA)
            )
            df["Address"] = df["Address"].replace('', pd.NA)
        if "LMS" in df.columns:
            df["LMS"] = pd.to_numeric(df["LMS"], errors='coerce')
        result_dfs[sheet_name] = df
    return result_dfs

# ========== 地址处理函数 ==========
def extract_postcode(s):
    if pd.isna(s) or not str(s).strip():
        return ""
    match_se = re.search(r'\b(\d{3})\s*(\d{2})\b', str(s))
    if match_se:
        return match_se.group(1) + match_se.group(2)
    parts = [p.strip() for p in str(s).split(',') if p.strip()]
    for part in reversed(parts):
        match = re.search(r'\b(\d{4,6})\b', part)
        if match:
            return match.group(1)
    return ""

def get_core_segment(addr):
    if pd.isna(addr) or not str(addr).strip():
        return ""
    parts = [p.strip() for p in str(addr).split(',') if p.strip()]
    if not parts:
        return str(addr).strip()
    for part in parts:
        if re.search(r'\d', part) and len(part) >= 3:
            return part
    return parts[-1]

def clean_street_name(core):
    street = re.sub(r'\b\d+[A-Za-z]?\b', '', core)
    street = re.sub(r'[-:–—_]+', ' ', street)
    return re.sub(r'\s+', ' ', street).strip()

def addresses_considered_same(a1: str, a2: str) -> bool:
    if pd.isna(a1) or pd.isna(a2):
        return False
    core1 = get_core_segment(a1)
    core2 = get_core_segment(a2)
    if not core1 or not core2:
        return False
    street1 = clean_street_name(core1)
    street2 = clean_street_name(core2)
    s1, s2 = street1.lower(), street2.lower()
    street_similar = False
    if s1 and s2:
        if s1.endswith(s2) or s2.endswith(s1):
            street_similar = True
        elif SequenceMatcher(None, s1, s2).ratio() >= 0.8:
            street_similar = True
    if street_similar:
        return True
    pc1 = extract_postcode(a1)
    pc2 = extract_postcode(a2)
    if pc1 and pc2 and pc1 == pc2:
        return True
    return False

# ========== Gradio 主函数 ==========
def compare_excel(old_file_path: str, new_file_path: str, old_sheet: str, new_sheet: str):
    try:
        # 直接使用 Gradio 提供的临时文件路径
        old_dfs = data_preprocessing(old_file_path, target_sheets=[old_sheet], flag_column_name="updated status")
        new_dfs = data_preprocessing(new_file_path, target_sheets=[new_sheet], flag_column_name="updated status")
        
        old_df = old_dfs[old_sheet]
        new_df = new_dfs[new_sheet]

        addr_counts_2024 = old_df['Address'].value_counts(dropna=False)
        duplicate_addresses_std = set(addr_counts_2024[addr_counts_2024 > 1].index)
        if 'LMS' in old_df.columns:
            multi_lms_std = (old_df.groupby('Address')['LMS'].nunique(dropna=True) > 1)
            duplicate_addresses_std |= set(multi_lms_std[multi_lms_std].index)

        safe_lms_df = old_df[
            (~old_df['Address'].isin(duplicate_addresses_std)) &
            (old_df['Address'].notna())
        ].drop_duplicates(subset=['Address'])

        if 'LMS' in safe_lms_df.columns:
            lms_mapping_exact = safe_lms_df.set_index('Address')['LMS']
        else:
            lms_mapping_exact = pd.Series(dtype=object)

        df_2025_merged = new_df.copy()
        df_2025_merged['LMS'] = df_2025_merged['Address'].map(lms_mapping_exact)
        df_2025_merged['Match_Type'] = np.where(df_2025_merged['LMS'].notna(), 'Exact Match', 'No Match')
        df_2025_merged['Manual_Review'] = df_2025_merged['Address'].isin(duplicate_addresses_std)
        df_2025_merged['Review_Reason'] = np.where(
            df_2025_merged['Manual_Review'],
            'Duplicate address in 2024 (可能对应不同 LMS)',
            ''
        )

        safe_addresses_list = safe_lms_df['Address'].tolist()
        safe_lms_list = safe_lms_df['LMS'].tolist()

        def fuzzy_match_lms(addr_2025):
            if pd.isna(addr_2025):
                return None, None
            matches = []
            for addr_2024, lms_val in zip(safe_addresses_list, safe_lms_list):
                if addresses_considered_same(addr_2025, addr_2024):
                    matches.append(lms_val)
            if len(matches) > 1:
                return None, 'Ambiguous'
            if len(matches) == 1:
                return matches[0], 'Fuzzy Match'
            return None, None

        mask_no_match = df_2025_merged['Match_Type'] == 'No Match'
        if mask_no_match.any():
            results = df_2025_merged.loc[mask_no_match, 'Address'].apply(fuzzy_match_lms)
            lms_vals = [r[0] for r in results]
            match_types = [r[1] for r in results]
            df_2025_merged.loc[mask_no_match, 'LMS'] = lms_vals
            df_2025_merged.loc[mask_no_match, 'Match_Type'] = [
                mt if mt else 'No Match' for mt in match_types
            ]

        if 'updated status' in df_2025_merged.columns:
            df_2025_merged.loc[df_2025_merged['updated status'] == 'Deleted', 'LMS'] = np.nan

        csv_str = df_2025_merged.to_csv(index=False, encoding='utf-8-sig')

        # 创建临时文件
        temp_dir = tempfile.gettempdir()
        output_path = os.path.join(temp_dir, "LMS_comparison_result.csv")
        with open(output_path, 'w', encoding='utf-8-sig') as f:
            f.write(csv_str)

        return output_path  # 返回文件路径，不是元组！

    except Exception as e:
        raise gr.Error(f"对比失败: {str(e)}")

# ========== 获取 sheets ==========
def get_sheets(old_file, new_file):
    # old_file 和 new_file 是字符串路径（不是文件对象！）
    try:
        old_wb = load_workbook(old_file, read_only=True)
        new_wb = load_workbook(new_file, read_only=True)
        old_sheets = old_wb.sheetnames
        new_sheets = new_wb.sheetnames
        return (
            gr.Dropdown(choices=old_sheets, value=old_sheets[0]),
            gr.Dropdown(choices=new_sheets, value=new_sheets[0])
        )
    except Exception as e:
        raise gr.Error(f"读取工作表失败: {str(e)}")

with gr.Blocks(title="LMS Excel 对比工具") as demo:
    gr.Markdown("## 📊 LMS Excel 对比工具（本地运行 · 不留痕）")
    with gr.Row():
        old_file = gr.File(label="📤 上传去年Excel（旧）", file_types=[".xlsx"])
        new_file = gr.File(label="📤 上传今年Excel（新）", file_types=[".xlsx"])
    load_btn = gr.Button("🔍 读取工作表")

    with gr.Row():
        old_sheet = gr.Dropdown(label="去年工作表", choices=[], interactive=True)
        new_sheet = gr.Dropdown(label="今年工作表", choices=[], interactive=True)

    compare_btn = gr.Button("✅ 开始对比并下载结果")
    output_file = gr.File(label="📥 下载对比结果")

    load_btn.click(get_sheets, [old_file, new_file], [old_sheet, new_sheet])
    compare_btn.click(compare_excel, [old_file, new_file, old_sheet, new_sheet], output_file)

if __name__ == "__main__":
    demo.launch(inbrowser=True)
