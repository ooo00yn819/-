import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from core.area_match import prev_match


# ============================================
# ============================================
# 特殊原因交费失败


# 筛选处理
def special_errors_torenew(df:pd.DataFrame,prev_errors_path:str) -> pd.DataFrame:
    """
    - 保单年度 = 2
    - 收费状态 = 未收
    - 收费失败原因 = 非空白,且不含'余额'
    """
    df = df.copy()


    # ---- 统一字段类型 ----
    if '保单年度' in df.columns:
        df['保单年度'] = pd.to_numeric(df['保单年度'], errors='coerce')

    if '收费状态' in df.columns:
        df['收费状态'] = df['收费状态'].astype(str).str.strip()

    if '收费失败原因' in df.columns:
        df['收费失败原因'] = df['收费失败原因'].astype(str).str.strip()

    # ---- 核心筛选 ----
    mask = (
        (df['保单年度'] == 2)&
        (df['收费状态'] =='未收')&
        (~df['收费失败原因'].str.contains('nan'))&
        (~df['收费失败原因'].str.contains('余额'))
    )
    df = df[mask]

    # 匹配上次的特殊原因
    df = prev_match(df,prev_errors_path)
    return df

# 标黄函数
def highlight_match(excel_path:str,df:pd.DataFrame):
    """
    将df中'收费失败原因_y'为NA的行标黄
    """
    target_col = "收费失败原因_y"

    if target_col not in df.columns:
        return

    no_match_rows = df.index[df[target_col].isna()].tolist()

    wb = load_workbook(excel_path)
    ws = wb.active

    yellow_fill = PatternFill(
        start_color="FFFF00",
        end_color="FFFF00",
        fill_type="solid"
    )

    for pandas_row in no_match_rows:
        excel_row = pandas_row + 2
        for col in range(1, ws.max_column + 1):
            ws.cell(row=excel_row, column=col).fill = yellow_fill

    # 删除匹配列 —— 放在 return 之前
    header_row = [cell.value for cell in ws[1]]
    if target_col in header_row:
        target_col_idx = header_row.index(target_col) + 1
        ws.delete_cols(target_col_idx)

    wb.save(excel_path)



    
    return df
