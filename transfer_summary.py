import pandas as pd
import numpy as np
from datetime import date, datetime, timedelta

def transfer_summary(
    df_source: pd.DataFrame,
    start_date,
    end_date
) -> pd.DataFrame:
    """
    转账成功率汇总（按日期区间）
    """

    df = df_source.copy()
    df.columns = df.columns.str.strip()

    # ======================
    # 基础字段处理
    # ======================
    df['交费对应日'] = pd.to_datetime(df['交费对应日'], errors='coerce').dt.date
    df['保单年度'] = pd.to_numeric(df['保单年度'], errors='coerce')
    df['应收保费'] = pd.to_numeric(df['应收保费'], errors='coerce').fillna(0)

    # ======================
    # 条件筛选
    # ======================
    yesterday = date.today() - timedelta(days = 1)
    if end_date is None or end_date > yesterday:
        end_date = yesterday
    df = df[
        (df['保单年度'] == 2) &
        (df['交费对应日'] >= start_date) &
        (df['交费对应日'] <= end_date)
    ]

    # 已收金额
    df['已收金额'] = np.where(df['收费状态'] == '已收', df['应收保费'], 0)

    # 银行类型简化
    df['银行类型简化'] = df['银行类型'].replace({
        '中国邮政': '邮政',
        '中国邮政储蓄银行': '银行'
    })

    # ======================
    # 按地市 + 银行类型汇总
    # ======================
    grouped = (
        df
        .groupby(['地市', '银行类型简化'])
        .agg(
            应收=('应收保费', 'sum'),
            已收=('已收金额', 'sum')
        )
        .reset_index()
    )

    grouped['成功率'] = np.where(
        grouped['应收'] == 0,
        0,
        grouped['已收'] / grouped['应收']
    )

    # ======================
    # 透视成模板结构
    # ======================
    pivot = grouped.pivot(
        index='地市',
        columns='银行类型简化',
        values=['应收', '已收', '成功率']
    ).fillna(0)

    for measure in ['应收', '已收', '成功率']:
        for bank_type in ['邮政', '银行']:
            if (measure, bank_type) not in pivot.columns:
                pivot[(measure, bank_type)] = 0

    result = pd.DataFrame({
        '地市': pivot.index,
        '邮政应收': pivot[('应收', '邮政')],
        '邮政已收': pivot[('已收', '邮政')],
        '邮政转账成功率': pivot[('成功率', '邮政')],
        '银行应收': pivot[('应收', '银行')],
        '银行已收': pivot[('已收', '银行')],
        '银行转账成功率': pivot[('成功率', '银行')],
    }).reset_index(drop=True)

    # ======================
    # 格式处理
    # ======================
    money_cols = ['邮政应收', '邮政已收', '银行应收', '银行已收']
    rate_cols = ['邮政转账成功率', '银行转账成功率']

    # 金额保留两位小数（单位万元）
    result[money_cols] = (result[money_cols] / 10000).round(2)

    # 成功率乘以100并加百分号
    for col in rate_cols:
        result[col] = result[col].map(lambda x: f"{x*100:.2f}%")

    # ======================
    # 排名（不含合计行）
    # ======================
    # 对邮政转账成功率排名
    result['邮政排名'] = result['邮政转账成功率'].rank(ascending=False, method='min').astype(int)
    # 对银行转账成功率排名
    result['银行排名'] = result['银行转账成功率'].rank(ascending=False, method='min').astype(int)

    # 调整列顺序
    cols_order = [
        '地市',
        '邮政应收','邮政已收','邮政转账成功率','邮政排名',
        '银行应收','银行已收','银行转账成功率','银行排名'
    ]

    result = result[cols_order]
 

    # ======================
    # 合计行
    # ======================
    # 计算合计
    total_post_should = result['邮政应收'].sum()
    total_post_paid = result['邮政已收'].sum()
    total_bank_should = result['银行应收'].sum()
    total_bank_paid = result['银行已收'].sum()

    # 计算合计成功率
    total_post_rate = total_post_paid / total_post_should if total_post_should != 0 else 0
    total_bank_rate = total_bank_paid / total_bank_should if total_bank_should != 0 else 0

    # 构造合计行
    total_row = pd.DataFrame({
        '地市': ['合计'],
        '邮政应收': [total_post_should],
        '邮政已收': [total_post_paid],
        '邮政转账成功率': [f"{total_post_rate*100:.2f}%"],
        '邮政排名':[""],
        '银行应收': [total_bank_should],
        '银行已收': [total_bank_paid],
        '银行转账成功率': [f"{total_bank_rate*100:.2f}%"],
        '银行排名':[""]
    })

    # 拼接到结果最后
    result = pd.concat([result, total_row], ignore_index=True)


    

    return result
