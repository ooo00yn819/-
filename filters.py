#条件判断和筛选
import pandas as pd
from datetime import datetime,timedelta
from pypinyin import lazy_pinyin

# =====================================================
# =====================================================
#今日宽末
def filter_today_kuanmo(df:pd.DataFrame) -> pd.DataFrame:

    """
    宽末提醒单：
    - 保单年度 = 2
    - 宽限期截止日 = 今天
    - 收费状态 = 未收
    - 增加提醒列
    - 删除无关列
    - 按投保人(拼音降序)、地市(拼音升序)排序
    """

    df = df.copy()

    today = datetime.today()
    today_str = f"{today.year}/{today.month}/{today.day}"

    # 生成交费对应日的筛选列表
    if today.weekday() == 4:  # 周五
        dates = [today + timedelta(days=i) for i in range(3)]  # 周五、周六、周日
    else:
        dates = [today]

    target_dates = [f"{d.year}/{d.month}/{d.day}" for d in dates]


    # --- 1. 统一字段类型，避免筛选为空 ---
    if '保单年度' in df.columns:
        df['保单年度'] = pd.to_numeric(df['保单年度'], errors='coerce')

    if '宽限期截止日' in df.columns:
        df['宽限期截止日'] = pd.to_datetime(df['宽限期截止日'], errors='coerce')
        df['宽限期截止日'] = df['宽限期截止日'].dt.strftime('%Y/%m/%d')
        # 去掉日期中的前导零
        df['宽限期截止日'] = df['宽限期截止日'].str.replace(r'/0', '/', regex=True)

    if '收费状态' in df.columns:
        df['收费状态'] = df['收费状态'].astype(str).str.strip()

    
    # --- 2. 核心筛选 ---
    mask =(
        (df['保单年度'] == 2) &
        (df['宽限期截止日'].isin(target_dates))&
        (df['收费状态'] == '未收')
    )
    df = df[mask]


    # --- 3. 删除业务中不再需要的列 ---
    df = df.drop(
        columns=[
            '保单年度',
            '交费对应日',
            '宽限期截止日',
            '收费状态',
            '管理机构'
        ],
        errors='ignore'
    )

    # --- 4. 增加提醒列 ---
    df['提醒'] = '今日宽末，请网点关注。'

    return df


# =====================================================
# =====================================================
#区间宽末

def filter_range_kuanmo(df: pd.DataFrame, start_date:str, end_date:str) -> pd.DataFrame:
    """
    筛选交费对应日位于[start_date, end_date]之间的数据
    """
    df = df.copy()
    df.columns = df.columns.str.strip()

    #先统一转datetime
    df['交费对应日_dt'] =pd.to_datetime(
        df['交费对应日'],
        errors='coerce'
    )

    start_date = pd.to_datetime(start_date)
    end_date = pd.to_datetime(end_date)


    # 筛选区间


    mask = (
        (df['交费对应日']>=start_date)&
        (df['交费对应日']<=end_date)&
        (df['收费状态'] == '未收')
    )

    df = df.loc[mask].copy()

    df.drop(columns=['交费对应日_dt'],inplace=True)


    # 新增列
    insert_idx = df.columns.get_loc('险种名称') + 1 if '险种名称' in df.columns else len(df.columns)
    df.insert(insert_idx, '年化利率', '')
    df.insert(insert_idx + 1, '复效是否收息', '')

    # 在最后增加两列
    df['客户未交原因'] = ''
    df['宽内能否交费'] = ''
  
    return df


def add_interest_columns(df: pd.DataFrame) -> pd.DataFrame:
    """
    - 新增[复效是否收息]、[年化利率]两列
    - 按保单年度=2、是否分红赋值
    """
    df = df.copy()

    # 确保列名无空格
    df.columns = df.columns.str.strip()

    # 如果列不存在，先创建
    if '复效是否收息' not in df.columns:
        df['复效是否收息'] = ''

    if '年化利率' not in df.columns:
        df['年化利率'] = ''

    # 保单年度转为数值，防止比较失败
    if '保单年度' in df.columns:
        df['保单年度'] = pd.to_numeric(df['保单年度'], errors='coerce')

    # ---- 规则 1：保单年度 = 2 → 复效是否收息 = 是 ----
    mask_year2 = df['保单年度'] == 2
    df.loc[mask_year2, '复效是否收息'] = '是'

    # ---- 规则 2：年化利率 ----
    # 判断是否“分红险”
    is_bonus = (
        df['险种名称']
        .astype(str)
        .str.contains('分红', na=False)
    )

    # 分红险
    df.loc[mask_year2 & is_bonus, '年化利率'] = '5.00%'

    # 非分红险
    df.loc[mask_year2 & (~is_bonus), '年化利率'] = '4.75%'

    return df

    

# =====================================================
# =====================================================
#大单交费


def filter_big_amount(df: pd.DataFrame) -> pd.DataFrame:
    """
    今日大单交费期提醒
    - 保单年度 =2
    - 收费状态 = 未收
    - 应收保费>=300000
    - 交费对应日=今天（若周五则今天、明天、后天）
    """
    df = df.copy()

    today = datetime.today()

    # 生成交费对应日的筛选列表
    if today.weekday() == 4:  # 周五
        dates = [today + timedelta(days=i) for i in range(3)]  # 周五、周六、周日
    else:
        dates = [today]
    target_dates = [f"{d.year}/{d.month}/{d.day}" for d in dates]

    # --- 统一字段类型，避免筛选为空 ---
    if '保单年度' in df.columns:
        df['保单年度'] = pd.to_numeric(df['保单年度'], errors='coerce')

    if '收费状态' in df.columns:
        df['收费状态'] = df['收费状态'].astype(str).str.strip()

    if '应收保费' in df.columns:
        df['应收保费'] = pd.to_numeric(df['应收保费'], errors='coerce')

    if '交费对应日' in df.columns:
        df['交费对应日'] = df['交费对应日'].astype(str).str.replace(r'-0?', '/', regex=True)
        df['交费对应日'] = df['交费对应日'].str.replace(r'-', '/', regex=True)

    # --- 核心筛选 ---
    mask =(
        (df['保单年度'] == 2) &
        (df['应收保费'] >=300000 )&
        (df['收费状态'] == '未收')&
        (df['交费对应日'].isin(target_dates))
    )
    df = df[mask]


    # --- 删除不再需要的列 ---
    df = df.drop(
        columns=[
            '保单年度',
            '交费对应日',
            '宽限期截止日',
            '收费状态',
            '管理机构'
        ],
        errors='ignore'
    )

    # --- 增加提醒列 ---
    df['提醒'] = '今日进入交费期，请网点关注。'

    return df

