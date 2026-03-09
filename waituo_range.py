# 外拓渠道应收未收清单
import pandas as pd
from core.area_match import manager_match


def waituo_range(df:pd.DataFrame, manager_map_path) ->pd.DataFrame:
    """
    1.删除无用列
    2.简化网点名称
    3.匹配理财经理
    4.新增空白列
    """
    df = df.copy()
    
    # 1.删除无用列
    df = df.drop(
        columns = [
            '续期收费日期',
            '收费状态',
            '保障年期',
            '转账暂停标识',
            '转账暂停起期',
            '转账暂停止期',
            '是否保单挂起',
            '挂起原因',
            '挂起时间',
            '是否减额交清',
            '开户行',
            '账号',
            '通讯地址',
            '邮编',
            '联系电话',
            '手机号码',
            '管理机构',
            '银行类型',
            '银保专管员',
            '渠道'
        ],
        errors = 'ignore'
    )

    # 2.简化网点名称
    if '网点名称' in df.columns:
        df['网点名称'] = df['网点名称'].str.replace("中国邮政储蓄银行","",regex=False)\
                                         .str.replace("股份有限公司","",regex=False)\
                                         .str.strip()
        
    # 3.匹配理财经理
    df = manager_match(df,manager_map_path)

    # 4.新增空白列
    df['客户经理'] = ''
    df['联络时间'] = ''
    df['宽末能否交费'] = ''
    df['未交原因'] = ''
    df['预计交费时间'] = ''

    return df
