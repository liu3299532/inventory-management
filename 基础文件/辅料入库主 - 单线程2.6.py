import xlwings as xw  # 导入xlwings库，用于操作Excel
import pandas as pd  # 导入pandas库，用于数据处理
import re  # 导入正则表达式库，用于字符串匹配
import datetime  # 导入datetime库，用于日期处理

# # 定义标准厂家的列表
# 标准厂家 = (
#     '丰南纵横热修', '安钢周口', '丰南纵横基准板连接板配套螺丝', '承德建龙', '川威老区挡渣', '中厚板挡渣', '凌钢挡渣', '冀南一期', '芜湖挡渣', '安阳周口', '太行钢铁', '联峰',
#     '涂布液', '中厚板', '通化挡渣', '乐钢一期挡渣', '大连特钢挡渣', '史明阳', '六安', '陈建强', '高温润滑油', '冀南2期', '中厚板热修冷修', '辛集奥森', '天钢联合', 
#     '大连特钢热修', '山西宏达', '测压仪', '川威大炉', '测压仪用（川威老区挡渣）', '川威老区', '中厚板冷热修', '乐钢二期热修', '敬业南区', '联峰二炼', '天柱钢铁', '辛集澳森', 
#     '乐钢一期热修', '冀南二期', '川威挡渣', '冀南钢铁1期', '机构库房', '铁沟', '邢钢', '太行', '秦宇', '备货', '邢钢大炉', '川威新区挡渣', '铁沟作业区', '凌源钢铁管夹用', 
#     '冀南1期', '川威小炉', '川威新区', '宣钢', '凌源钢铁', '通钢挡渣', '敬业北区', '承钢100T', '丰南纵横', '邢钢小炉', '晋钢', '凌源', '铁钩', '天柱', '丰南纵横小推车用',
#     '丰南纵横面压仪用'
# ) 
日志 = pd.DataFrame()
# 打开Excel工作簿
wb = xw.Book(r'H:\程序\编程\1.材料台账.xlsx')  # 打开名为'1.材料台账.xlsx'的Excel文件
wb2 = xw.Book(r'H:\程序\编程\辅料备货发货单新.xlsx')
wj = "H:\编程\采购订单1.XLSX"  # 定义文件路径
wj2 = "H:\程序\编程\辅料入库运行日志.xlsx" 


def extract_and_format_month(text):
    """
    提取字符串中的月份（1-12月），并格式化为YYYY-MM格式（年份使用当前年份）
    
    参数:
        text: 要处理的字符串
        
    返回:
        字典，包含'prefix'（月份前的内容）和'formatted_month'（格式化后的年月），如果没有匹配则返回None
    """
    # 获取当前年份
    current_year = datetime.datetime.now().year
    
    # 正则表达式模式：匹配月份前的内容和1-12月
    pattern = r'^(.*?)(1[0-2]|[1-9])月'
    
    match = re.match(pattern, text)
    if match:
        prefix = match.group(1).strip()
        month = int(match.group(2))  # 转换为整数以便格式化
        
        # 格式化为YYYY-MM格式（月份补零）
        formatted_month = f"{current_year}-{month:02d}"
        
        return formatted_month

    return None

def search_in_dict(search_str):
    # 内部字典，键是主名称，值是列表
    data_dict = {
        '天钢联合': ['天钢联合'], 
        '山西宏达挡渣': ['山西宏达挡渣', '宏达挡渣'], 
        '山西宏达热修':['山西宏达热修','宏达热修'],
        '冀南一期': ['冀南一期'], 
        '冀南二期': ['冀南二期', '冀南2期', '冀南钢铁2期', '冀南钢铁二期','冀南二期板坯', '冀南二期方坯'], 
        '太行钢铁': ['太行钢铁'], 
        '敬业北区': ['敬业北区'], 
        '敬业南区': ['敬业南区'], 
        '六安': ['六安'], 
        '联峰二炼': ['联峰二炼'], 
        '大连特钢热修': ['大连特钢热修'], 
        '大连特钢挡渣': ['大连特钢挡渣'], 
        '丰南纵横热修': ['丰南纵横热修'], 
        '丰南纵横': ['丰南纵横', '丰南纵横挡渣'], 
        '川威老区挡渣': ['川威老区挡渣'], 
        '川威新区挡渣': ['川威新区挡渣'], 
        '川威大炉': ['川威大炉'], 
        '川威小炉': ['川威小炉'], 
        '奥森': ['奥森'], 
        '天柱钢铁': ['天柱钢铁', '天柱'], 
        '中厚板冷热修': ['中厚板冷热修', '中厚板热修冷修', '中厚板热修', '中厚板冷修', '中厚板'],  
        '中厚板挡渣': ['中厚板挡渣'], 
        '华信': ['华信'], 
        '通化钢铁': ['通化钢铁'], 
        '承德建龙': ['承德建龙'], 
        '芜湖挡渣': ['芜湖挡渣','芜湖'], 
        '芜湖挡渣650型': ['芜湖挡渣650型'], 
        '凌钢挡渣': ['凌钢挡渣', '凌钢'], 
        '周口': ['周口'], 
        '邢钢': ['邢钢'], 
        '铁沟': ['铁沟'], 
        '乐钢一期热修': ['乐钢一期热修'], 
        '乐钢一期挡渣': ['乐钢一期挡渣'], 
        '乐钢二期热修': ['乐钢二期热修', '二期长材', '乐钢长材热修'], 
        '晋钢挡渣': ['晋钢挡渣'], 
        '宣钢金属': ['宣钢金属', '宣钢'], 
        '陕西汉中': ['陕西汉中','汉中挡渣'], 
        '首钢京唐': ['首钢京唐'], 
        '酒钢新炼轧热修': ['酒钢老炼轧热修', '酒钢热修','酒钢新炼轧热修'],  
        '酒钢新炼轧挡渣': ['酒钢新炼轧挡渣'], 
        '西城热修': ['西城热修'], 
        '首唐宝生': ['首唐宝生', '唐山宝生'], 
        '国堂挡渣': ['国堂挡渣'],
        '山东富伦挡渣': ['山东富伦挡渣', '山东富伦'],
        '山东富伦热修': ['山东富伦热修'],
        '山东鲁丽': ['山东鲁丽', '鲁丽'],
        '东方特钢': ['东方特钢'],
        '涟钢热修': ['涟钢热修'],
        '港陆': ['港陆', '唐山港陆'],
        '港陆三炼钢': ['港陆三炼钢', '唐山港陆三炼钢'],
    }
    
    # 遍历字典，在每个列表中搜索字符串
    for key, value_list in data_dict.items():
        if search_str in value_list:
            return key  # 找到后返回对应的键
    
    # 如果未找到，返回None或其他标识
    return search_str

def 搜索特定值(物料号):
    """
    在Excel文件'1.材料台账.xlsx'中搜索特定物料号，并返回包含该物料号的所有工作表及对应行数。

    参数:
    物料号 (str): 需要搜索的物料号。

    返回:
    dict: 一个字典，键为工作表名称，值为包含特定物料号的行数组成的列表。
    """
    位置 = {}  # 初始化位置字典
    for sheet in wb.sheets:  # 遍历所有工作表
        s = 1  # 初始化搜索起始行
        w = []  # 初始化行号列表
        sheett = wb.sheets[sheet.name]  # 获取当前工作表
        rows = sheett.used_range.rows.count  # 获取当前工作表的总行数
        search_value = 物料号  # 设置搜索值为物料号
        found_range = ()  # 初始化找到的范围
        while found_range is not None:  # 当找到的范围不为空时循环
            search_range = sheett.range(f'h{s}:h{rows}')  # 设置搜索范围为C列
            found_range = search_range.api.Find(search_value)  # 在搜索范围中查找搜索值
            if found_range is None:  # 如果未找到则跳出循环
                break   
            wz = found_range.Address  # 获取找到的单元格地址
            cleaned_string = re.search(r'\d+$', wz)  # 使用正则表达式提取行号
            ss = cleaned_string.group()  # 获取行号字符串
            w.append(int(ss))  # 将行号添加到行号列表中
            s = int(ss) + 1  # 更新搜索起始行
        位置[sheet.name] = w  # 将行号列表添加到位置字典中
    return 位置  # 返回位置字典

def is_half_match(str1, str2):
    """
    判断两个字符串的最长公共子串长度是否至少占两个字符串长度平均值的50%。

    参数:
    str1 (str): 第一个字符串。
    str2 (str): 第二个字符串。

    返回:
    bool: 如果两个字符串的最长公共子串长度至少占两个字符串长度平均值的50%，则返回True，否则返回False。
    """
    def longest_common_substring(s1, s2):  # 计算最长公共子串长度的函数
        m, n = len(s1), len(s2)  # 获取两个字符串的长度
        dp = [[0] * (n + 1) for _ in range(m + 1)]  # 初始化动态规划表
        longest, x_longest = 0, 0  # 初始化最长公共子串长度和位置
        for i in range(1, m + 1):  # 遍历第一个字符串
            for j in range(1, n + 1):  # 遍历第二个字符串
                if s1[i - 1] == s2[j - 1]:  # 如果字符匹配
                    dp[i][j] = dp[i - 1][j - 1] + 1  # 更新动态规划表
                    if dp[i][j] > longest:  # 如果当前公共子串长度大于最长公共子串长度
                        longest = dp[i][j]  # 更新最长公共子串长度
                        x_longest = i  # 更新最长公共子串位置
                else:
                    dp[i][j] = 0  # 如果字符不匹配，重置动态规划表
        return longest  # 返回最长公共子串长度
    longest_common_length = longest_common_substring(str1, str2)  # 获取最长公共子串长度
    average_length = (len(str1) + len(str2)) / 2  # 计算两个字符串长度的平均值
    return longest_common_length / average_length >= 0.5  # 返回是否匹配至少50%

def is_numeric(s):
    """
    判断字符串是否为纯数字。

    参数:
    s (str): 输入字符串。

    返回:
    bool: 如果字符串是纯数字，则返回True，否则返回False。
    """
    pattern = r'^\d+$'  # 定义正则表达式模式
    return bool(re.match(pattern, s))  # 返回字符串是否匹配正则表达式模式

def all_values_empty(d):
    # 检查字典d中的所有值是否都是空列表
    return all(not value for value in d.values())  # 返回字典中的所有值是否都是空列表

def 记录日志(日期, 物料号, 搜索文件名, 搜索工作簿名称, 搜索行号, 被搜索文件名, 被搜索工作簿名称, 被搜索行号, 入库厂家=None, 台账厂家=None, 入库名称=None, 台账名称=None, 入库数量=None, 台账数量=None, 未匹配项目=None):
    """
    记录日志数据。

    参数:
    日期 (datetime.date): 日志记录日期。
    物料号 (str): 物料编号。
    搜索文件名 (str): 搜索文件的名称。
    搜索工作簿名称 (str): 搜索工作簿的名称。
    搜索行号 (int): 搜索行号。
    被搜索文件名 (str): 被搜索文件的名称。
    被搜索工作簿名称 (str): 被搜索行号。
    比对数据 (dict, optional): 比对数据。
    未匹配项目 (dict, optional): 未匹配项目。
    """
    日志数据.append([日期, 物料号, 搜索文件名, 搜索工作簿名称, 搜索行号, 被搜索文件名, 被搜索工作簿名称, 被搜索行号, 入库厂家, 台账厂家, 入库名称, 台账名称, 入库数量, 台账数量, 未匹配项目])  # 将日志数据添加到日志数据列表中

def 问题标记(问题):
    """
    将问题行标记为黄色。

    参数:
    问题 (dict): 一个字典，键为工作表名称，值为包含问题行号的列表。
    """
    
    b = xw.Book(wj)  # 打开Excel文件
    fill_color = (255, 255, 0)  # 定义填充颜色为黄色
    for sheet in 问题.keys():  # 遍历问题字典中的所有工作表
        sheett = b.sheets[sheet]  # 获取当前工作表
        for ll in 问题[sheet]:  # 遍历当前工作表中的所有问题行号
            sheett.range(f'A{ll}:U{ll}').color = fill_color  # 将问题行标记为黄色
    b.save()  # 保存Excel文件
    b.close()  # 关闭Excel文件

def delete_unspecified_keys(original_dict, target_keys):
    """
    在原字典中删除「非目标键」，只保留指定键（直接修改原字典）
    
    参数:
        original_dict: 原始字典（会被直接修改）
        target_keys: 需保留的键列表
    """
    # 1. 先获取原字典中所有「不需要保留的键」（避免遍历中修改字典长度导致报错）
    keys_to_delete = [key for key in original_dict if key not in target_keys]
    
    # 2. 逐个删除不需要的键
    for key in keys_to_delete:
        del original_dict[key]

def sheet_exists(workbook, sheet_name):
    for sheet in workbook.sheets:  # 这里的变量只在该函数内有效
        if sheet.name == sheet_name:
            return True
    return False

问题 = {}  # 初始化问题字典
wj = "H:\程序\编程\采购订单1.XLSX"  # 定义文件路径
d = pd.read_excel(wj, dtype={"存货编码":'object', "数量": 'str'}, index_col=False, sheet_name=None)  # 读取Excel文件中的所有工作表
fill_color = (255, 255, 0)   # 定义填充颜色为黄色
日志数据 = []  # 初始化日志数据列表
for sheet in d.keys():  # 遍历所有工作表
    问题行号 = []  # 初始化问题行号列表
    df = d[sheet]  # 获取当前工作表的数据
    max_rows, max_cols = df.shape  # 获取当前工作表的最大行数和列数
    print(f"正在处理工作表: {sheet}, 最大行数: {max_rows}, 最大列数: {max_cols}")  # 打印当前处理的工作表和其最大行数、列数
    dd = 1  # 初始化行号
    d1 = 0  # 初始化数据行号
    for i in df['存货编码']:  # 遍历存货编码列
        dd += 1  # 增加行号
        break_flag = False  # 初始化跳出标志
        if max_rows < d1:  # 如果数据行号大于最大行数
            break  # 跳出循环
        备注1 = df.iloc[d1, df.columns.get_loc('备注')]  # 获取备注列的值
        备注2 = re.findall(r'^[\u4e00-\u9fa5]+', 备注1) # 使用正则表达式提取备注中的中文部分
        备注2 = ''.join(备注2)  # 将提取的中文部分拼接为字符串
        # 备注2 = [''.join(re.findall(r'[\u4e00-\u9fa5]+', item)) for item in 备注1]
        材料名称1 = df.iloc[d1, df.columns.get_loc('存货名称')]  # 获取存货名称列的值
        数量1 = df.iloc[d1, df.columns.get_loc('数量')]  # 获取数量列的值
        
        s1 = 搜索特定值(i)  # 搜索特定物料号
        target_key = extract_and_format_month(备注1)
        target_keys = []
        target_keys.append(target_key)
        delete_unspecified_keys(s1, target_keys)

        # 检测s1是否为空如果为空则说明物料号在1.材料台账.xlsx中未找到，记录日志并跳过
        if all_values_empty(s1):  # 如果搜索结果为空
            未匹配项目 = {'未找到物料号': i}  # 初始化未匹配项目字典
            记录日志(datetime.date.today(), i, wj, sheet, dd, '1.材料台账.xlsx', '未找到', 0, 未匹配项目=未匹配项目)  # 记录日志
            日志临时存储 = pd.DataFrame(日志数据, columns=['日期', '物料号', '搜索文件名', '搜索工作簿名称', '搜索行号', '被搜索文件名', '被搜索工作簿名称', '被搜索行号', '入库厂家', '台账厂家', '入库名称', '台账名称', '入库数量', '台账数量', '未匹配项目'])  # 将日志数据转换为DataFrame
            日志 = pd.concat([日志, 日志临时存储], ignore_index=True)  # 使用 pd.concat 代替 append
            日志数据 = []  # 初始化日志数据列表
            问题行号.append(dd)  # 将行号添加到问题行号列表中
            d1 += 1  # 增加数据行号
            continue  # 跳过当前循环
        
        for kk in s1.keys():  # 遍历搜索结果中的所有工作表
            sheett = wb.sheets[kk]  # 获取当前工作表
            for ll in s1[kk]:  # 遍历当前工作表中的所有行号
                到货时间 = f'I{ll}'  # 获取到货时间单元格地址
                入库数量 = f'J{ll}'  # 获取入库数量单元格地址
                数量 = f'E{ll}'  # 获取数量单元格地址
                规格型号 = f'G{ll}'  # 获取规格型号单元格地址
                材料名称 = f'C{ll}'  # 获取材料名称单元格地址
                使用现场 = f'B{ll}'  # 获取使用现场单元格地址
                a_column = sheett.range(使用现场).value  # 获取使用现场列的值
                a_column = re.findall(r'^[\u4e00-\u9fa5]+', a_column) # 使用正则表达式提取备注中的中文部分
                a_column = ''.join(a_column)  # 将提取的中文部分拼接为字符串
                b_column = str(int(sheett.range(数量).value))  # 获取数量列的值

                if sheett.range(到货时间).value is None or sheett.range(入库数量).value == None:  # 如果到货时间或入库数量为空
                    
                        
                    if a_column == 备注2 or is_half_match(a_column, 备注2):  # 如果使用现场列的值与是否有月份匹配
                        
                        if b_column == 数量1:  # 如果数量列的值与数量1匹配
                            日志数据 = []  # 初始化日志数据列表
                            break_flag = True  # 设置跳出标志
                            sheett.range(f'A{ll}:G{ll}').color = fill_color  # 将当前行标记为黄色
                            today = datetime.date.today()  # 获取当前日期
                            sheett.range(到货时间).api.NumberFormat = 'YYYY-mm-dd'  # 设置到货时间为当前日期
                            sheett.range(到货时间).value = today  # 设置到货时间为当前日期
                            sheett.range(入库数量).value = 数量1  # 设置入库数量为数量1
                            比对数据 = {
                                '厂家名称': (备注2, a_column),
                                '材料名称': (材料名称1, sheett.range(材料名称).value),
                                '数量': (数量1, b_column),
                                '规格型号': (df.iloc[d1, df.columns.get_loc('规格型号')], sheett.range(规格型号).value)
                            }  # 初始化比对数据字典
                            记录日志(today, i, wj, sheet, dd, '1.材料台账.xlsx', kk, ll, 备注2, a_column, 材料名称1, sheett.range(材料名称).value, 数量1, b_column)  # 记录日志
                            日志临时存储 = pd.DataFrame(日志数据, columns=['日期', '物料号', '搜索文件名', '搜索工作簿名称', '搜索行号', '被搜索文件名', '被搜索工作簿名称', '被搜索行号', '入库厂家', '台账厂家', '入库名称', '台账名称', '入库数量', '台账数量', '未匹配项目'])  # 将日志数据转换为DataFrame
                            日志 = pd.concat([日志, 日志临时存储], ignore_index=True)  # 使用 pd.concat 代替 append
                            日志数据 = []  # 初始化日志数据列表
                            a_column = search_in_dict(a_column)
                            # 问题行号 = [itemsssss for itemsssss in 问题行号 if itemsssss != dd]
                            while dd in 问题行号:
                               问题行号.remove(dd)
                            if not sheet_exists(wb2, a_column):
                                print(f"警告：工作表 '{a_column}' 不存在")
                                continue
                            # 找到辅料备货发货单中B{i}的工作表
                            sht2 = wb2.sheets[a_column]
                            # 找到B列的字符串是‘名称’的行
                            a_column = sht2.range('B:B').value
                            for i2, value in enumerate(a_column):
                                if value == '名称':
                                    break
                            # 从字符串'名称'的行开始，往下找到B列空的字符串插入一行空行
                            for j in range(i2,1000):
                                空 = sht2.range(f'B{j + 1}').value
                                if sht2.range(f'B{j + 1}').value is None or value == '':
                                    # 插入空行
                                    print(sheett.range(f'C{ll}').value)
                                    sht2.range(f'{j + 1}:{j + 1}').insert(shift='down')
                                    sht2.range(f'B{j + 1}').value = sheett.range(f'C{ll}').value
                                    sht2.range(f'C{j + 1}').value = sheett.range(f'D{ll}').value
                                    sht2.range(f'D{j + 1}').value = sheett.range(f'E{ll}').value
                                    sht2.range(f'E{j + 1}').value = sheett.range(f'F{ll}').value
                                    sht2.range(f'F{j + 1}').value = sheett.range(f'G{ll}').value
                                    sht2.range(f'G{j + 1}').value = sheett.range(f'H{ll}').value
                                    break
                            # 将找到的行号写入sht的J{i}单元格


                            break  # 跳出循环
                        else:  
                            未匹配项目 = {
                                '数量': (数量1, b_column),
                            }  # 初始化未匹配项目字典
                            记录日志(datetime.date.today(), i, wj, sheet, dd, '1.材料台账.xlsx', kk, ll, 备注2, a_column, 材料名称1, sheett.range(材料名称).value, 数量1, b_column, 未匹配项目=未匹配项目)  # 记录日志
                            问题行号.append(dd)  # 将行号添加到问题行号列表中

                    else:  
                        未匹配项目 = {
                            '厂家名称': (备注2, a_column),
                        }  # 初始化未匹配项目字典
                        记录日志(datetime.date.today(), i, wj, sheet, dd, '1.材料台账.xlsx', kk, ll, 备注2, a_column, 材料名称1, sheett.range(材料名称).value, 数量1, b_column, 未匹配项目=未匹配项目)  # 记录日志
                        问题行号.append(dd)  # 将行号添加到问题行号列表中

                else: 
                    未匹配项目 = '该记录已显示入库'
                    记录日志(datetime.date.today(), i, wj, sheet, dd, '1.材料台账.xlsx', kk, ll, 备注2, a_column, 材料名称1, sheett.range(材料名称).value, 数量1, b_column, 未匹配项目=未匹配项目)  # 记录日志
                    问题行号.append(dd)

            if break_flag:  # 如果跳出标志为True
                break  # 跳出循环
            elif kk == '模版':  # 如果当前工作表为模版
                问题行号.append(dd)  # 将行号添加到问题行号列表中
        d1 += 1  # 增加数据行号
        日志临时存储 = pd.DataFrame(日志数据, columns=['日期', '物料号', '搜索文件名', '搜索工作簿名称', '搜索行号', '被搜索文件名', '被搜索工作簿名称', '被搜索行号', '入库厂家', '台账厂家', '入库名称', '台账名称', '入库数量', '台账数量', '未匹配项目'])  # 将日志数据转换为DataFrame
        日志 = pd.concat([日志, 日志临时存储], ignore_index=True)  # 使用 pd.concat 代替 append

wb.save()  # 保存Excel文件
wb2.save()
wb.close()  # 关闭Excel文件
wb2.close()
if xw.apps:  # 检查是否存在Excel实例s
    xw.apps[0].quit()  # 退出Excel实例
日志.to_excel(wj2, index=False)  # 将日志数据保存为Excel文件
问题[sheet] = 问题行号  # 将问题行号添加到问题字典中
# 问题标记(问题)  # 标记问题行
