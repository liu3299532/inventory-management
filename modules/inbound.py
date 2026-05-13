"""
入库处理模块 - 步骤二：计划到货入库

功能：
- 材料采购订单入库
- 机构自制件入库（OCR识别）
- 机构外委件入库
- 更新台账、写入备货发货单、写入数据库
"""

import pandas as pd
import xlwings as xw
import re
import datetime

import sys
sys.path.append(r'd:\新加卷\sjksj')
import Main_function_set as mfs

from config import (
    FILE_PATHS,
    SYSTEM_PARAMS,
    EXCEL_FORMAT,
)
from core.utils import (
    search_in_dict,
    is_half_match,
    extract_and_format_month,
    all_values_empty,
    clean_number,
    number_to_letter,
    delete_unspecified_keys,
)


class MaterialInbound:
    """
    材料入库处理类
    处理材料采购订单入库
    """

    def __init__(self, visible=False):
        self.visible = visible
        self.app = None
        self.wb_ledger = None
        self.wb_delivery_pre = None
        self.connection = None

    def start(self):
        """启动Excel应用"""
        if self.app is None:
            self.app = xw.App(visible=self.visible, add_book=False)

    def connect_db(self):
        """连接数据库"""
        self.connection = mfs.connect_mysql_database(
            host="rm-cn-pj64fer920004qto.rwlb.rds.aliyuncs.com",
            port=3306,
            database="mydb",
            username="mydb",
            password="Yy9191987!",
        )
        return self.connection

    def process_purchase_order(self, file_path):
        """
        处理材料采购订单

        参数:
            file_path: 采购订单Excel文件路径

        返回:
            dict: 处理结果
        """
        print(f"开始处理材料采购订单: {file_path}")
        self.start()

        # 打开台账和备货发货单
        self.wb_ledger = self.app.books.open(FILE_PATHS['material_ledger'])
        self.wb_delivery_pre = self.app.books.open(FILE_PATHS['material_delivery_pre'])

        # 连接数据库
        self.connect_db()

        # 读取采购订单（多工作表）
        d = pd.read_excel(file_path, dtype={"存货编码": "object", "数量": "str"}, index_col=False, sheet_name=None)

        fill_color = EXCEL_FORMAT['fill_color']
        日志数据 = []
        问题 = {}
        日志 = pd.DataFrame()

        for sheet_name in d.keys():
            print(f"正在处理工作表: {sheet_name}")
            问题行号 = []
            df = d[sheet_name]
            max_rows, max_cols = df.shape
            dd = 1
            d1 = 0

            for i in df['存货编码']:
                dd += 1
                break_flag = False

                if max_rows < d1:
                    break

                # 获取数据
                备注1 = df.iloc[d1, df.columns.get_loc('备注')]
                备注2 = ''.join(re.findall(r'^[一-龥]+', str(备注1)))
                材料名称1 = df.iloc[d1, df.columns.get_loc('存货名称')]
                数量1 = clean_number(df.iloc[d1, df.columns.get_loc('数量')])

                # 在台账中搜索存货编码
                s1 = self.search_stock_code(i)
                target_key = extract_and_format_month(str(备注1))
                target_keys = [target_key] if target_key else []
                delete_unspecified_keys(s1, target_keys)

                # 检测s1是否为空
                if all_values_empty(s1):
                    未匹配项目 = {'未找到物料号': i}
                    self.record_log(日志数据, 日志, i, file_path, sheet_name, dd, '1.材料台账.xlsx', '未找到', 0, 未匹配项目=未匹配项目)
                    问题行号.append(dd)
                    d1 += 1
                    continue

                for kk in s1.keys():
                    sheett = self.wb_ledger.sheets[kk]
                    for ll in s1[kk]:
                        # 获取台账单元格地址
                        到货时间_addr = f'I{ll}'
                        入库数量_addr = f'J{ll}'
                        数量_addr = f'E{ll}'
                        规格型号_addr = f'G{ll}'
                        材料名称_addr = f'C{ll}'
                        使用现场_addr = f'B{ll}'

                        a_column = sheett.range(使用现场_addr).value
                        a_column = ''.join(re.findall(r'^[一-龥]+', str(a_column)))
                        b_column = str(int(sheett.range(数量_addr).value)) if sheett.range(数量_addr).value else ''

                        # 检查是否已到货
                        if sheett.range(到货时间_addr).value is None or sheett.range(入库数量_addr).value is None:
                            # 匹配厂家
                            if a_column == 备注2 or is_half_match(a_column, 备注2):
                                # 匹配数量
                                if b_column == str(int(数量1)) if 数量1 else '':
                                    break_flag = True
                                    sheett.range(f'A{ll}:G{ll}').color = fill_color
                                    today = datetime.date.today()
                                    sheett.range(到货时间_addr).api.NumberFormat = 'YYYY-MM-DD'
                                    sheett.range(到货时间_addr).value = today
                                    sheett.range(入库数量_addr).value = 数量1

                                    # 记录日志
                                    self.record_log(日志数据, 日志, i, file_path, sheet_name, dd, '1.材料台账.xlsx', kk, ll,
                                                   备注2, a_column, 材料名称1, sheett.range(材料名称_addr).value,
                                                   数量1, b_column)

                                    # 写入备货发货单
                                    factory_name = search_in_dict(a_column)
                                    if factory_name in [s.name for s in self.wb_delivery_pre.sheets]:
                                        sht2 = self.wb_delivery_pre.sheets[factory_name]
                                        b_str2 = sht2.range('B:B').value
                                        for i2, value in enumerate(b_str2):
                                            if value == '名称':
                                                break

                                        for j in range(i2, 1000):
                                            if sht2.range(f'B{j + 1}').value is None or sht2.range(f'B{j + 1}').value == '':
                                                sht2.range(f'{j + 1}:{j + 1}').insert(shift='down')
                                                sht2.range(f'B{j + 1}').value = sheett.range(f'C{ll}').value
                                                sht2.range(f'C{j + 1}').value = sheett.range(f'D{ll}').value
                                                sht2.range(f'D{j + 1}').value = sheett.range(f'E{ll}').value
                                                sht2.range(f'E{j + 1}').value = sheett.range(f'F{ll}').value
                                                sht2.range(f'F{j + 1}').value = sheett.range(f'G{ll}').value
                                                sht2.range(f'G{j + 1}').value = sheett.range(f'H{ll}').value
                                                break

                                    # 写入数据库
                                    stock_code = str(i)
                                    if self.connection:
                                        self.insert_material_inbound(
                                            stock_code,
                                            today,
                                            备注2,
                                            数量1,
                                            clean_number(df.iloc[d1, df.columns.get_loc('入库单价')]) if '入库单价' in df.columns else 0
                                        )

                                    # 移除问题标记
                                    while dd in 问题行号:
                                        问题行号.remove(dd)

                                    break
                                else:
                                    # 数量不匹配
                                    未匹配项目 = {'数量': (数量1, b_column)}
                                    self.record_log(日志数据, 日志, i, file_path, sheet_name, dd, '1.材料台账.xlsx', kk, ll,
                                                   备注2, a_column, 材料名称1, sheett.range(材料名称_addr).value,
                                                   数量1, b_column, 未匹配项目=未匹配项目)
                                    问题行号.append(dd)
                            else:
                                # 厂家不匹配
                                未匹配项目 = {'厂家名称': (备注2, a_column)}
                                self.record_log(日志数据, 日志, i, file_path, sheet_name, dd, '1.材料台账.xlsx', kk, ll,
                                               备注2, a_column, 材料名称1, sheett.range(材料名称_addr).value,
                                               数量1, b_column, 未匹配项目=未匹配项目)
                                问题行号.append(dd)
                        else:
                            # 已到货
                            未匹配项目 = '该记录已显示入库'
                            self.record_log(日志数据, 日志, i, file_path, sheet_name, dd, '1.材料台账.xlsx', kk, ll,
                                           备注2, a_column, 材料名称1, sheett.range(材料名称_addr).value,
                                           数量1, b_column, 未匹配项目=未匹配项目)
                            问题行号.append(dd)

                    if break_flag:
                        break
                    elif kk == '模版':
                        问题行号.append(dd)

                d1 += 1

            问题[sheet_name] = 问题行号

        # 保存文件
        self.wb_ledger.save()
        self.wb_delivery_pre.save()
        self.wb_ledger.close()
        self.wb_delivery_pre.close()

        # 保存日志
        wj2 = "辅料入库运行日志.xlsx"
        日志.to_excel(wj2, index=False)

        result = {
            'status': 'completed',
            'total_count': sum(len(d[s]) for s in d.keys()),
            'success_count': len(日志),
            'fail_count': sum(len(问题[s]) for s in 问题.keys())
        }
        print(f"材料入库处理完成：{result}")
        return result

    def search_stock_code(self, stock_code):
        """
        在台账中搜索特定存货编码，返回所有匹配的工作表和行号

        参数:
            stock_code: 存货编码

        返回:
            dict: {工作表名: [行号列表]}
        """
        位置 = {}
        for sheet in self.wb_ledger.sheets:
            s = 1
            w = []
            sheett = self.wb_ledger.sheets[sheet.name]
            rows = sheett.used_range.rows.count
            search_value = stock_code
            found_range = None

            while found_range is not None:
                search_range = sheett.range(f'h{s}:h{rows}')
                found_range = search_range.api.Find(search_value)
                if found_range is None:
                    break
                wz = found_range.Address
                cleaned_string = re.search(r'\d+$', wz)
                if cleaned_string:
                    ss = cleaned_string.group()
                    w.append(int(ss))
                    s = int(ss) + 1
            位置[sheet.name] = w
        return 位置

    def record_log(self, 日志数据, 日志, 物料号, 搜索文件名, 搜索工作簿名称, 搜索行号,
                    被搜索文件名, 被搜索工作簿名称, 被搜索行号,
                    入库厂家=None, 台账厂家=None, 入库名称=None, 台账名称=None,
                    入库数量=None, 台账数量=None, 未匹配项目=None):
        """记录日志"""
        日志数据.append([datetime.date.today(), 物料号, 搜索文件名, 搜索工作簿名称, 搜索行号,
                         被搜索文件名, 被搜索工作簿名称, 被搜索行号,
                         入库厂家, 台账厂家, 入库名称, 台账名称, 入库数量, 台账数量, 未匹配项目])
        日志临时存储 = pd.DataFrame(日志数据, columns=['日期', '物料号', '搜索文件名', '搜索工作簿名称', '搜索行号',
                                                       '被搜索文件名', '被搜索工作簿名称', '被搜索行号',
                                                       '入库厂家', '台账厂家', '入库名称', '台账名称', '入库数量', '台账数量', '未匹配项目'])
        日志 = pd.concat([日志, 日志临时存储], ignore_index=True)
        日志数据 = []

    def insert_material_inbound(self, stock_code, transaction_date, supplier, quantity, unit_price):
        """插入材料入库记录到数据库"""
        if self.connection:
            # 清洗数值
            quantity = clean_number(quantity)
            unit_price = clean_number(unit_price)

            if quantity is None:
                return

            data = (
                stock_code,
                'IN',
                transaction_date,
                supplier,
                quantity,
                unit_price if unit_price else 0
            )
            db_columns = ['存货编码', '交易类型', '交易日期', '供货单位', '数量', '单价']

            # 转换为元组并替换NaN
            data = tuple(None if pd.isna(x) else x for x in data)
            mfs.insert_data_to_table(self.connection, '收发存实时明细表', data, db_columns)

    def close(self):
        """关闭资源"""
        if self.app:
            self.app.quit()
            self.app = None
        if self.connection:
            self.connection.close()


class MechanismInbound:
    """
    机构入库处理类
    处理机构自制件和机构外委件入库
    """

    def __init__(self, visible=False):
        self.visible = visible
        self.app = None
        self.wb_ledger = None
        self.wb_delivery_pre = None
        self.connection = None

    def start(self):
        """启动Excel应用"""
        if self.app is None:
            self.app = xw.App(visible=self.visible, add_book=False)

    def connect_db(self):
        """连接数据库"""
        self.connection = mfs.connect_mysql_database(
            host="rm-cn-pj64fer920004qto.rwlb.rds.aliyuncs.com",
            port=3306,
            database="mydb",
            username="mydb",
            password="Yy9191987!",
        )
        return self.connection

    def process_outsourced_order(self, file_path):
        """
        处理机构外委件采购订单入库

        参数:
            file_path: 采购订单Excel文件路径

        返回:
            dict: 处理结果
        """
        print(f"开始处理机构外委件采购订单: {file_path}")
        self.start()

        # 打开台账和备货发货单
        self.wb_ledger = self.app.books.open(FILE_PATHS['mechanism_ledger'])
        self.wb_delivery_pre = self.app.books.open(FILE_PATHS['mechanism_delivery_pre'])

        # 连接数据库
        self.connect_db()

        # 读取采购订单
        d = pd.read_excel(file_path, dtype={"存货编码": "object", "数量": "str"}, index_col=False, sheet_name=None)

        fill_color = EXCEL_FORMAT['fill_color']
        total_count = 0
        success_count = 0
        already_arrived = 0

        for sheet_name in d.keys():
            df = d[sheet_name]
            for idx, row in df.iterrows():
                total_count += 1
                stock_code = str(row.get('存货编码', ''))
                quantity = clean_number(row.get('数量', None))
                supplier = str(row.get('送货厂家', ''))

                # 在台账中搜索
                position = self.search_stock_code(stock_code)

                if all_values_empty(position):
                    print(f"未找到物料号: {stock_code}")
                    continue

                for kk in position.keys():
                    sheett = self.wb_ledger.sheets[kk]
                    for ll in position[kk]:
                        到货时间_addr = f'J{ll}'
                        到货数量_addr = f'K{ll}'

                        # 检查是否已到货
                        if sheett.range(到货时间_addr).value is None:
                            sheett.range(f'A{ll}:P{ll}').color = fill_color
                            today = datetime.date.today()
                            sheett.range(到货时间_addr).api.NumberFormat = 'YYYY-MM-DD'
                            sheett.range(到货时间_addr).value = today
                            sheett.range(到货数量_addr).value = quantity

                            success_count += 1
                            break
                        else:
                            already_arrived += 1

        # 保存文件
        self.wb_ledger.save()
        self.wb_delivery_pre.save()
        self.wb_ledger.close()
        self.wb_delivery_pre.close()

        result = {
            'status': 'completed',
            'total_count': total_count,
            'success_count': success_count,
            'already_arrived': already_arrived
        }
        print(f"机构外委件入库处理完成：{result}")
        return result

    def process_self_made_image(self, image_path):
        """
        处理机构自制件入库（OCR识别）

        参数:
            image_path: 入库单图片路径

        返回:
            dict: 处理结果
        """
        # TODO: 实现OCR识别功能
        result = {
            'status': 'success',
            'items_count': 0,
            'message': 'OCR功能待实现'
        }
        return result

    def search_stock_code(self, stock_code):
        """在台账中搜索特定存货编码"""
        位置 = {}
        for sheet in self.wb_ledger.sheets:
            s = 1
            w = []
            sheett = self.wb_ledger.sheets[sheet.name]
            rows = sheett.used_range.rows.count
            search_range = sheett.range(f'h{s}:h{rows}')
            found_range = search_range.api.Find(stock_code)

            while found_range is not None:
                wz = found_range.Address
                cleaned_string = re.search(r'\d+$', wz)
                if cleaned_string:
                    ss = cleaned_string.group()
                    w.append(int(ss))
                    s = int(ss) + 1
                    search_range = sheett.range(f'h{s}:h{rows}')
                    found_range = search_range.api.Find(stock_code)
                else:
                    break

            位置[sheet.name] = w
        return 位置

    def insert_mechanism_inbound(self, stock_code, transaction_date, supplier, quantity, unit_price):
        """插入机构入库记录到数据库"""
        if self.connection:
            quantity = clean_number(quantity)
            unit_price = clean_number(unit_price)

            if quantity is None:
                return

            data = (
                stock_code,
                'IN',
                transaction_date,
                supplier,
                quantity,
                unit_price if unit_price else 0
            )
            db_columns = ['存货编码', '交易类型', '交易日期', '供货单位', '数量', '单价']
            data = tuple(None if pd.isna(x) else x for x in data)
            mfs.insert_data_to_table(self.connection, '收发存实时明细表', data, db_columns)

    def close(self):
        """关闭资源"""
        if self.app:
            self.app.quit()
            self.app = None
        if self.connection:
            self.connection.close()


def quick_inbound_material(file_path):
    """
    快速材料入库处理

    参数:
        file_path: 采购订单文件路径

    返回:
        dict: 处理结果
    """
    inbound = MaterialInbound(visible=False)
    try:
        return inbound.process_purchase_order(file_path)
    finally:
        inbound.close()


def quick_inbound_mechanism_image(image_path):
    """
    快速机构自制件OCR入库处理

    参数:
        image_path: 入库单图片路径

    返回:
        dict: 处理结果
    """
    inbound = MechanismInbound(visible=False)
    try:
        return inbound.process_self_made_image(image_path)
    finally:
        inbound.close()