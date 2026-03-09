#结果表增强
import pandas as pd


def add_reminder_column(df: pd.DataFrame, reminder_text: str) -> pd.DataFrame:
    """
    在 DataFrame 末尾增加一列 '提醒'，内容为 reminder_text
    """
    df = df.copy()
    df['提醒'] = reminder_text
    return df

