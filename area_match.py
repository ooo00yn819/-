import pandas as pd

def area_match(df: pd.DataFrame, area_map_path: str) -> pd.DataFrame:
    """
    根据“管理机构”匹配地市、县市，不改变原始 df
    """
    df = df.copy()

    # 读取 area_map.xlsx
    area_df = pd.read_excel(area_map_path)

    # 取前三列，安全赋列名
    area_df = area_df.iloc[:, :3].copy()
    area_df.columns = ["管理机构", "地市", "县市"]

    # merge
    df = df.merge(area_df, on="管理机构", how="left")

    return df


def prev_match(df: pd.DataFrame, prev_errors_path: str) -> pd.DataFrame:
    """
    根据“保险单号码”，
    从上一日表中匹配“收费失败原因”，
    生成列：收费失败原因_y
    """
    df = df.copy()

    match_col = "保险单号码"
    reason_col = "收费失败原因"
    new_col_name ="收费失败原因_y"

    # 读取上一日表
    prev_df = pd.read_excel(prev_errors_path)

    # 类型统一
    df[match_col] = df[match_col].astype(str).str.replace(r'\t||','',regex = True)

    #只提取两列
    prev_match_df = prev_df[[match_col,reason_col]].copy()
    prev_match_df.rename(columns = {reason_col:new_col_name},inplace = True)

    #类型统一
    prev_match_df[match_col] = prev_match_df[match_col].astype(str).str.replace(r'\t||','',regex = True)
    
    # merge，生成收费失败原因_y
    df = df.merge(
        prev_match_df,
        on=match_col,
        how="left"
    )

    return df



def manager_match(df: pd.DataFrame, manager_map_path: str) -> pd.DataFrame:
    """
    根据保单号码匹配理财经理
    """
    df = df.copy()
    df['保险单号码'] = df['保险单号码'].astype(str).str.replace(r'[\t\s　]', '', regex=True)

    # 读取 manager_map.xlsx
    manager_df = pd.read_excel(manager_map_path)
    manager_df['保险单号码'] = manager_df['保险单号码'].astype(str).str.replace(r'[\t\s　]', '', regex=True)    

    # 读前两列，安全赋列名
    manager_df = manager_df.iloc[:, :3].copy()
    manager_df.columns = ["保险单号码", "理财经理"]


    # merge
    df = df.merge(manager_df, on="保险单号码", how="left")

    return df


def merge_total_table(df:pd.DataFrame,df_total:pd.DataFrame) -> pd.DataFrame:
    """
    根据保单号匹配：
    管理机构、账号、手机号码
    """
    df = df.merge(
        df_total[[
            "保险单号码",
            "管理机构",
            "账号",
            "手机号码"
        ]],
        left_on = "保单号",
        right_on = "保险单号码",
        how = "left"
    )

    df.drop(columns = ["保险单号码"],inplace = True)

    # 账号保留后六位
    df['账号'] = df["账号"].astype(str).str[-6:]

    return df

def match_area(df: pd.DataFrame,
               df_area: pd.DataFrame) -> pd.DataFrame:
    """
    管理机构匹配地市县市
    """

    df_area.columns = df_area.columns.str.strip()

    df = df.merge(
        df_area[["管理机构", "地市", "县市"]],
        on="管理机构",
        how="left"
    )

    df.drop(columns=["管理机构"], inplace=True)

    df = df.dropna(subset=["县市"])

    return df
