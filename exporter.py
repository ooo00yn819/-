import os
import re
import pandas as pd
from openpyxl import load_workbook
from openpyxl.workbook import Workbook
from openpyxl.styles import PatternFill, Border, Side, Alignment, Font
from datetime import datetime
from copy import copy





def safe_sheet_name(name: str) -> str:
    """生成安全的 sheet 名，长度 ≤31，去掉非法字符"""
    invalid_chars = ['\\', '/', '*', '[', ']', ':', '?']
    for ch in invalid_chars:
        name = name.replace(ch, '_')
    return str(name)[:31] if name else "Sheet1"


def export_to_excel(df: pd.DataFrame, output_path: str, sheet_name="Sheet1"):
    """
    将 DataFrame 输出为 Excel 文件
    """
    os.makedirs(os.path.dirname(output_path), exist_ok=True)

    if df.empty:
        # 生成只有表头的空表
        wb = Workbook()
        ws = wb.active
        ws.title = sheet_name
        for col_idx, col_name in enumerate(df.columns, start=1):
            ws.cell(row=1, column=col_idx, value=col_name)
        wb.save(output_path)
        print(f"[提示] 数据为空，但已生成表头空表: {output_path}")
        return

    # 正常写入
    df.to_excel(output_path, index=False, sheet_name=sheet_name)


def export_excel_by_city(df: pd.DataFrame, output_path: str):
    """
    将总表按地市列拆分到不同工作表
    - 每个工作表名就是地市名
    - 如果地市名长度超过 31，会自动截断
    - 即使某个地市没有行，也会生成表头
    """
    df = df.copy()
    os.makedirs(os.path.dirname(output_path), exist_ok=True)

    # 先检查是否有地市列
    if '地市' not in df.columns:
        raise ValueError("DataFrame 中没有 '地市' 列，无法按地市拆分")

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        # 遍历每个地市
        for city, city_df in df.groupby('地市'):
            # 避免 sheet 名过长或非法字符
            sheet_name = str(city)[:31]
            if city_df.empty:
                # 如果该地市没有行，也生成表头
                city_df = pd.DataFrame(columns=df.columns)
            city_df.to_excel(writer, index=False, sheet_name=sheet_name)


def export_by_city_and_county(df: pd.DataFrame, output_dir: str, start_date, end_date, beautify=True):
    """
    根据地市拆分 Excel 文件，每个文件按县市拆 sheet，并可进行美化

    参数：
        df: 已处理好的 DataFrame
        output_dir: 输出文件夹路径
        start_date, end_date: 用于文件命名
        beautify: 是否进行表格美化
    """

    os.makedirs(output_dir, exist_ok=True)

    # 遍历每个地市
    for city, city_df in df.groupby("地市"):
        filename = f"{city}{start_date.month}{'.'}{start_date.day}至{end_date.month}{'.'}{end_date.day}宽末应收未收清单.xlsx"
        filepath = os.path.join(output_dir, filename)

        # 写入 Excel，按县市拆 sheet
        with pd.ExcelWriter(filepath, engine='openpyxl') as writer:
            for county, county_df in city_df.groupby("县市"):
                county_df.to_excel(writer, sheet_name=county, index=False)

        # 美化表格
        if beautify:
            wb = load_workbook(filepath)
            for sheet_name in wb.sheetnames:
                ws = wb[sheet_name]

                # 设置首行蓝色
                for cell in ws[1]:
                    cell.font = Font(color="000000", bold=True)
                    cell.fill = PatternFill("solid", fgColor="00B0F0")
                    cell.alignment = Alignment(horizontal="center", vertical="center")

                # 设置边框
                thin = Side(border_style="thin", color="000000")
                border = Border(top=thin, left=thin, right=thin, bottom=thin)
                for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
                    for cell in row:
                        cell.border = border
                        cell.alignment = Alignment(horizontal="center", vertical="center")

                # 年化利率颜色
                col_idx = None
                for idx, cell in enumerate(ws[1], start=1):
                    if cell.value == "年化利率":
                        col_idx = idx
                        break
                if col_idx:
                    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
                        cell = row[col_idx-1]
                        if cell.value == "5.00%":
                            for c in row:
                                c.fill = PatternFill("solid", fgColor="F6FC14")  # 黄色
                        elif cell.value == "4.75%":
                            for c in row:
                                c.fill = PatternFill("solid", fgColor="CEEC72")  # 绿色

            wb.save(filepath)


def split_by_city_and_county(excel_path:str,output_dir:str,today_str,city_col_name:str = "地市", county_col_name: str = "县市"):
    """
    按地市、县市拆分并保留标黄
    """
    os.makedirs(output_dir,exist_ok = True)

    # 1. 读取总表（保留样式）
    wb = load_workbook(excel_path)
    ws = wb.active

    # 2. 表头 & 列号定位
    header = [cell.value for cell in ws[1]]

    if city_col_name not in header or county_col_name not in header:
        raise ValueError("未在表头中找到 地市/县市列")

    city_col = header.index(city_col_name) + 1
    county_col = header.index(county_col_name) + 1

    # 3. 按 地市 -> 县市 分组行号
    groups = {}

    for row_idx in range(2, ws.max_row + 1):
        city = ws.cell(row=row_idx, column=city_col).value
        county = ws.cell(row=row_idx, column=county_col).value

        if not city:
            continue

        groups.setdefault(city, {})
        groups[city].setdefault(county or "未知县市", [])
        groups[city][county or "未知县市"].append(row_idx)

    # 4. 逐个地市生成文件
    for city, county_map in groups.items():
        new_wb = Workbook()
        # 删除默认 sheet
        default_ws = new_wb.active
        new_wb.remove(default_ws)

        for county, row_indices in county_map.items():
            new_ws = new_wb.create_sheet(title=str(county))

            # 4.1 写表头
            for col_idx in range(1, ws.max_column + 1):
                src = ws.cell(row=1, column=col_idx)
                tgt = new_ws.cell(row=1, column=col_idx)

                tgt.value = src.value
                tgt.font = copy(src.font)
                tgt.fill = copy(src.fill)
                tgt.border = copy(src.border)
                tgt.alignment = copy(src.alignment)

            # 4.2 写数据行
            for new_r, old_r in enumerate(row_indices, start=2):
                for col_idx in range(1, ws.max_column + 1):
                    src = ws.cell(row=old_r, column=col_idx)
                    tgt = new_ws.cell(row=new_r, column=col_idx)

                    tgt.value = src.value
                    tgt.font = copy(src.font)
                    tgt.fill = copy(src.fill)
                    tgt.border = copy(src.border)
                    tgt.alignment = copy(src.alignment)

        # 5. 保存文件
        safe_city = str(city).replace("/", "_")
        output_path = os.path.join(output_dir, f"{safe_city}截至{today_str}特殊原因交费失败.xlsx")
        new_wb.save(output_path)

    

def export_by_city_and_county2(df: pd.DataFrame, output_dir: str,today_str, beautify=True):
    """
    根据地市拆分 Excel 文件，每个文件按县市拆 sheet，并可进行美化
        df: 已处理好的 DataFrame
        beautify: 是否进行表格美化
    """
    os.makedirs(output_dir, exist_ok=True)

    # 遍历每个地市
    for city, city_df in df.groupby("地市"):
        filename = f"{city}{today_str}工单处理清单.xlsx"
        filepath = os.path.join(output_dir, filename)

        # 写入 Excel，按县市拆 sheet
        with pd.ExcelWriter(filepath, engine='openpyxl') as writer:
            for county, county_df in city_df.groupby("县市"):
                county_df.to_excel(writer, sheet_name=county, index=False)

        # 美化表格
        if beautify:
            wb = load_workbook(filepath)
            for sheet_name in wb.sheetnames:
                ws = wb[sheet_name]

                # 设置首行蓝色
                for cell in ws[1]:
                    cell.font = Font(color="000000", bold=True)
                    cell.fill = PatternFill("solid", fgColor="00CCFF")
                    cell.alignment = Alignment(horizontal="center", vertical="center")

                # 设置边框
                thin = Side(border_style="thin", color="000000")
                border = Border(top=thin, left=thin, right=thin, bottom=thin)
                for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
                    for cell in row:
                        cell.border = border
                        cell.alignment = Alignment(horizontal="center", vertical="center")

            wb.save(filepath)








   
