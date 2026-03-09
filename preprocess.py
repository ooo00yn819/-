import yaml
import pandas as pd
from core.area_match import match_area, area_match


def load_drop_uselesscolumns(yaml_path:str):
    """读取无用列uselesscolumns.yaml，返回要删除的列列表"""
    with open(yaml_path, 'r', encoding='utf-8') as f:
        data = yaml.safe_load(f) or {}
    return [c.strip() for c in data.get("drop_columns", [])]

def load_drop_privatecolumns(yaml_path:str):
    """读取隐私列privatecolumns.yaml，返回要删除的列列表"""
    with open(yaml_path, 'r', encoding = 'utf-8') as f:
        data = yaml.safe_load(f) or {}
    return [c.strip() for c in data.get("drop_columns", [])]

def load_drop_uselesscolumns2(yaml_path:str):
    """读取隐私列privatecolumns.yaml，返回要删除的列列表"""
    with open(yaml_path, 'r', encoding = 'utf-8') as f:
        data = yaml.safe_load(f) or {}
    return [c.strip() for c in data.get("drop_columns", [])]

def preprocess_base1(df: pd.DataFrame, columns_path: str, area_map_path: str) -> pd.DataFrame:
    """
    公共清洗步骤
    """
    df = df.copy()
    df.columns = df.columns.str.strip()
    
    # 交费对应日升序排序
    if "交费对应日" in df.columns:
        df["交费对应日"] = pd.to_datetime(df["交费对应日"], errors="coerce")
        df = df.sort_values(by="交费对应日")

    # 删除无用列
    drop_cols = load_drop_uselesscolumns(columns_path)
    drop_cols = [c for c in drop_cols if c in df.columns]
    df = df.drop(columns=drop_cols, errors='ignore')
    # 地市/县市匹配
    df = area_match(df.copy(), area_map_path)

    # 简化网点名称

    df["网点名称"] = (
        df["网点名称"]
        .str.replace("中国邮政储蓄银行","",regex = False)
        .str.replace("股份有限公司","",regex = False)
        .str.strip()
    )

    return df


def preprocess_base2(df:pd.DataFrame,columns_path:str) -> pd.DataFrame:
    """
    其他可能需要删除的列：隐私列、特殊原因交费失败列
    """
    df = df.copy()

    df.columns = df.columns.str.strip()
    # 删除隐私列
    drop_cols = load_drop_privatecolumns(columns_path)
    drop_cols = [c for c in drop_cols if c in df.columns]
    df = df.drop(columns = drop_cols,errors = 'ignore')

    #删除特殊原因收费失败列
    if '收费失败原因' in df.columns:
        df = df.drop(columns=['收费失败原因'],errors='ignore')

    return df

def preprocess_base3(df: pd.DataFrame, columns_path: str, area_map_path: str) -> pd.DataFrame:
    """区间宽末清洗"""
    df = df.copy()
    df.columns = df.columns.str.strip()

    # 交费对应日升序排序
    if "交费对应日" in df.columns:
        df["交费对应日"] = pd.to_datetime(df["交费对应日"], errors="coerce")
        df = df.sort_values(by="交费对应日")

    # 删除无用列
    drop_cols = load_drop_uselesscolumns2(columns_path)
    drop_cols = [c for c in drop_cols if c in df.columns]
    df = df.drop(columns=drop_cols, errors='ignore')

    # 地市/县市匹配
    df = area_match(df.copy(), area_map_path)

    # 简化网点名称和账号

    if '账号' in df.columns:
        df['账号'] = df['账号'].astype(str).str.strip().str[-6:]  # 保留后6位
        
    if '网点名称' in df.columns:
        df['网点名称'] = df['网点名称'].str.replace("中国邮政储蓄银行","",regex=False)\
                                         .str.replace("股份有限公司","",regex=False)\
                                         .str.strip()

    df.rename(columns={"账号":"账号后六位"},
              inplace = True)

    return df


def preprocess_base4(df: pd.DataFrame,area_map_path: str) -> pd.DataFrame:
    """
    只做地市匹配
    """
    df = df.copy()
    df = area_match(df.copy(),area_map_path)

    return df


def preprocess_base5(df: pd.DataFrame) -> pd.DataFrame:

    df = df.copy()
    df.columns = df.columns.str.strip()

    required_cols = [
        "保单号",
        "处理层级"
    ]

    missing = [c for c in required_cols if c not in df.columns]
    if missing:
        raise ValueError(f"缺少必要字段: {missing}")

    df["处理层级"] = df["处理层级"].astype(str).str.strip()

    grouped = (
        df.groupby("保单号")["处理层级"]
        .agg(list)
        .reset_index()
    )

    def judge(level_list):
        has_low = any(x in ["市县", "网点"] for x in level_list)
        return not has_low

    grouped["符合条件"] = grouped["处理层级"].apply(judge)

    valid_policy = grouped.loc[grouped["符合条件"], "保单号"]

    # 只保留符合条件的保单号
    df_valid = df[df["保单号"].isin(valid_policy)]

    # 每个保单只保留一行
    df_valid = df_valid.drop_duplicates(subset="保单号")

    return df_valid


def merge_policy_master(df_policy: pd.DataFrame,
                        df_master: pd.DataFrame) -> pd.DataFrame:

    df_policy = df_policy.copy()
    df_master = df_master.copy()

    df_policy.columns = df_policy.columns.str.strip()
    df_master.columns = df_master.columns.str.strip()

    # 只保留真正需要补充的字段
    needed_cols = [
        "保险单号码",
        "管理机构",
        "账号",
        "手机号码"
    ]

    df_master = df_master[needed_cols]

    df_policy["保单号"] = df_policy["保单号"].astype(str).str.strip()
    df_master["保险单号码"] = df_master["保险单号码"].astype(str).str.strip()

    df_merged = pd.merge(
        df_policy,
        df_master,
        left_on="保单号",
        right_on="保险单号码",
        how="left"
    )

    return df_merged

def build_unhandled_list(df_original,
                         df_total,
                         df_area) -> pd.DataFrame:
    """
    核心数据入口函数
    """

    df1 = preprocess_base5(df_original)
    
    df2 = merge_policy_master(df1, df_total)

    if "保单年度_x" in df2.columns:
        df2.rename(columns = {"保单年度_x":"保单年度"},inplace = True)
    if "网点名称_x" in df2.columns:
        df2.rename(columns = {"网点名称_x":"网点名称"},inplace = True)

    drop_cols = [c for c in df2.columns if c.endswith("_y")]
    df2.drop(columns = drop_cols, inplace = True)
    
    df3 = match_area(df2, df_area)

    if "网点名称" in df3.columns:
        df3["网点名称"] = (
            df3["网点名称"]
            .astype(str)
            .str.replace("中国邮政储蓄银行股份有限公司","",regex = False)
            .str.strip()
        )

    if "账号" in df3.columns:
        df3["账号后6位"] = df3["账号"].astype(str).str[-6:]
        df3 = df3.drop(columns = ["账号"])

    if "管理机构" in df3.columns:
        df3 = df3.drop(columns=["管理机构"])

    final_cols = [
        "保单号",
        "缴费对应日",
        "保单年度",
        "客户姓名",
        "险种",
        "总金额",
        "网点名称",
        "处理层级",
        "手机号码",
        "账号后6位",
        "地市",
        "县市"
    ]
    
    missing = [c for c in final_cols if c not in df3.columns]
    if missing:
        raise ValueError(f"最终结果缺少字段：{missing}")

    df_final = df3[final_cols]
        

    return df_final
    
    
