"""
工具函数模块 - 包含各种通用工具函数
"""

import re
import datetime
from functools import cmp_to_key
from pypinyin import pinyin, Style
from config import FACTORY_MAPPING, CLASSIFICATION_MAPPING, SYSTEM_PARAMS


def process_date():
    """
    处理当前日期，根据规则返回计划月份
    规则：>=15号返回下月，<15号返回当月
    返回格式：YYYY-MM
    """
    today = datetime.date.today()
    current_month = today.month
    current_year = today.year

    if today.day >= SYSTEM_PARAMS['plan_date_threshold']:
        if today.month == 12:
            next_month = 1
            next_year = current_year + 1
        else:
            next_month = current_month + 1
            next_year = current_year
        new_date = datetime.date(next_year, next_month, 1)
    else:
        new_date = datetime.date(current_year, current_month, 1)

    return f"{new_date.year}-{new_date.month:02d}"


def process_ddate():
    """
    处理当前日期，返回计划月份的中文格式
    返回格式：XX月计划
    """
    today = datetime.date.today()
    current_month = today.month
    current_year = today.year

    if today.day >= SYSTEM_PARAMS['plan_date_threshold']:
        if today.month == 12:
            next_month = 1
            next_year = current_year + 1
        else:
            next_month = current_month + 1
            next_year = current_year
        new_date = datetime.date(next_year, next_month, 1)
    else:
        new_date = datetime.date(current_year, current_month, 1)

    return f"{new_date.month:02d}月计划"


def search_in_dict(search_str):
    """
    将厂家名称标准化为标准名称

    参数:
        search_str: 输入的厂家名称

    返回:
        标准化的厂家名称，如果未找到则返回原字符串
    """
    for key, variants in FACTORY_MAPPING.items():
        if search_str in variants:
            return key
    return search_str


def is_half_match(str1, str2):
    """
    判断两个字符串是否有至少50%的相似度（最长公共子串算法）

    参数:
        str1: 第一个字符串
        str2: 第二个字符串

    返回:
        bool: 如果相似度>=50%返回True
    """
    def longest_common_substring(s1, s2):
        m, n = len(s1), len(s2)
        dp = [[0] * (n + 1) for _ in range(m + 1)]
        longest = 0
        for i in range(1, m + 1):
            for j in range(1, n + 1):
                if s1[i - 1] == s2[j - 1]:
                    dp[i][j] = dp[i - 1][j - 1] + 1
                    if dp[i][j] > longest:
                        longest = dp[i][j]
                else:
                    dp[i][j] = 0
        return longest

    longest_common_length = longest_common_substring(str1, str2)
    average_length = (len(str1) + len(str2)) / 2
    if average_length == 0:
        return False
    return longest_common_length / average_length >= 0.5


def is_numeric(s):
    """
    判断字符串是否为纯数字

    参数:
        s: 输入字符串

    返回:
        bool: 如果是纯数字返回True
    """
    pattern = r'^\d+$'
    return bool(re.match(pattern, str(s)))


def all_values_empty(d):
    """
    检查字典中所有值是否都为空列表

    参数:
        d: 字典对象

    返回:
        bool: 所有值都为空返回True
    """
    return all(not value for value in d.values())


def extract_and_format_month(text):
    """
    提取字符串中的月份（1-12月），并格式化为YYYY-MM格式

    参数:
        text: 要处理的字符串

    返回:
        str: 格式化后的年月，如果没有匹配则返回None
    """
    current_year = datetime.datetime.now().year
    pattern = r'^(.*?)(1[0-2]|[1-9])月'

    match = re.match(pattern, str(text))
    if match:
        prefix = match.group(1).strip()
        month = int(match.group(2))
        formatted_month = f"{current_year}-{month:02d}"
        return formatted_month

    return None


def number_to_letter(number):
    """
    将数字转换为对应的大写字母（1-26）

    参数:
        number: 数字（1-26）

    返回:
        str: 对应的大写字母，超出范围返回错误信息
    """
    letters = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'
    if 1 <= number <= 26:
        return letters[number - 1]
    return None


def compare_pinyin(x, y):
    """
    比较两个字符串的拼音顺序（用于排序）

    参数:
        x: 第一个字符串
        y: 第二个字符串

    返回:
        int: 正数x>y，负数x<y，0相等
    """
    px = pinyin(x, style=Style.NORMAL)
    py = pinyin(y, style=Style.NORMAL)
    if px > py:
        return 1
    elif px < py:
        return -1
    else:
        return 0


def sort_by_pinyin(data_list, key='name'):
    """
    根据拼音对数据列表进行排序

    参数:
        data_list: 数据列表
        key: 排序所依据的字段名

    返回:
        list: 排序后的列表
    """
    return sorted(data_list, key=cmp_to_key(lambda x, y: compare_pinyin(x.get(key, ''), y.get(key, ''))))


def clean_number(value):
    """
    清洗数值字符串，去除千分位逗号

    参数:
        value: 数值字符串

    返回:
        清洗后的数值或None
    """
    if value is None:
        return None
    try:
        cleaned = str(value).replace(',', '').strip()
        if cleaned == '' or cleaned == 'nan':
            return None
        return float(cleaned)
    except (ValueError, TypeError):
        return None


def convert_classification(value):
    """
    将分类名称转换为缩写代码

    参数:
        value: 分类名称

    返回:
        str: 缩写代码
    """
    return CLASSIFICATION_MAPPING.get(value, 'Q')


def normalize_factory_name(name):
    """
    标准化厂家名称

    参数:
        name: 原始厂家名称

    返回:
        str: 标准化的厂家名称
    """
    return search_in_dict(name)


def delete_unspecified_keys(original_dict, target_keys):
    """
    在原字典中删除非目标键，只保留指定键

    参数:
        original_dict: 原始字典（会被直接修改）
        target_keys: 需保留的键列表
    """
    keys_to_delete = [key for key in original_dict if key not in target_keys]
    for key in keys_to_delete:
        del original_dict[key]