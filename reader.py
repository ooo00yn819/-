#自动识别CSV文件编码并读取为DataFrame

import pandas as pd
import chardet
import os

def read_csv_auto_encoding(csv_path: str) -> pd.DataFrame:
    """
    读取文件，自动检测编码。

    """

    # 1. 尝试自动检测文件编码
    try:
        with open(csv_path, 'rb') as f:
            rawdata = f.read(100000)  # 读取前 100KB
        result = chardet.detect(rawdata)
        encoding = result['encoding']
    except Exception:
        # 检测失败时，默认用 UTF-8
        encoding = 'utf-8'

    # 2. 读取 CSV，全部列当作字符串，防止混类型
    try:
        df = pd.read_csv(csv_path, encoding=encoding, dtype=str, low_memory=False)
    except Exception as e:
        # 如果第一步读取失败，再尝试 GBK
        try:
            df = pd.read_csv(csv_path, encoding='gbk', dtype=str, low_memory=False)
        except Exception as e2:
            raise Exception(f"读取 CSV 文件失败，尝试编码 {encoding} 和 GBK 均失败: {e2}") from e

    # 3. 返回 DataFrame
    
    return df


def read_file_auto(file_path:str) ->pd.DataFrame:
    """
    自动根据文件类型选择读取CSV或Excel
    所有列统一成字符串类型
    """

    ext = os.path.splitext(file_path)[1].lower()

    if ext ==".csv":
        return read_csv_auto_encoding(file_path)

    elif ext in [".xlsx",".xls"]:
        try:
            df = pd.read_excel(file_path,dtype = str)
            return df
        except Exception as e:
            raise Exception(f"读取Excel文件失败:{e}")

        else:
            raise ValueError("仅支持.csv/.xlsx/xls文件")
