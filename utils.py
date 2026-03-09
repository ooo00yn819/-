from pypinyin import lazy_pinyin

def chinese_sort_key(series):
    """
    将中文列转换为拼音列表，用于排序 key
    """
    return series.fillna("").apply(lambda x: "".join(lazy_pinyin(str(x))))
