"""
发货处理模块 - 步骤三：计划发货

功能：
- 从备货发货单提取数据
- 生成正式发货单
- 创建发货明细表
- 清空备货发货单
- 更新台账
- 写入数据库
"""

import pandas as pd
import xlwings as xw
import datetime
import os

import sys
sys.path.append(r'd:\新加卷\sjksj')
import Main_function_set as mfs

from config import (
    FILE_PATHS,
    EXCEL_FORMAT,
)
from core.utils import (
    search_in_dict,
    clean_number,
)


class DeliveryProcessor:
    """
    发货处理类
    处理材料和机构发货
    """

    def __init__(self, visible=False):
        self.visible = visible
        self.app = None
        self.wb_material_pre = None
        self.wb_mechanism_pre = None
        self.wb_material_delivery = None
        self.wb_mechanism_delivery = None
        self.wb_material_ledger = None
        self.wb_mechanism_ledger = None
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

    def process_delivery(self, factory_name, delivery_type='mechanism'):
        """
        处理发货

        参数:
            factory_name: 厂家名称
            delivery_type: 发货类型 ('material' 或 'mechanism')

        返回:
            dict: 处理结果
        """
        print(f"开始处理发货: 厂家={factory_name}, 类型={delivery_type}")
        self.start()

        # 标准化厂家名称
        factory_name = search_in_dict(factory_name)

        # 打开文件
        if delivery_type == 'material':
            return self.process_material_delivery(factory_name)
        elif delivery_type == 'mechanism':
            return self.process_mechanism_delivery(factory_name)
        else:
            return {'status': 'fail', 'reason': f'未知的发货类型: {delivery_type}'}

    def process_material_delivery(self, factory_name):
        """处理材料发货"""
        # 打开备货发货单
        self.wb_material_pre = self.app.books.open(FILE_PATHS['material_delivery_pre'])

        # 检查工作表是否存在
        if factory_name not in [s.name for s in self.wb_material_pre.sheets]:
            self.wb_material_pre.close()
            return {'status': 'fail', 'reason': f'备货发货单中没有厂家[{factory_name}]的数据'}

        sht_pre = self.wb_material_pre.sheets[factory_name]

        # 提取数据
        rows = sht_pre.used_range.rows.count
        if rows <= 1:
            self.wb_material_pre.close()
            return {'status': 'fail', 'reason': '备货发货单中没有数据'}

        # 找到"名称"行后面的数据
        b_column = sht_pre.range('B:B').value
        start_row = None
        for i, value in enumerate(b_column):
            if value == '名称':
                start_row = i + 2  # 数据从"名称"行后面第二行开始
                break

        if start_row is None:
            self.wb_material_pre.close()
            return {'status': 'fail', 'reason': '备货发货单格式不正确'}

        # 读取数据
        delivery_data = []
        for row in range(start_row, rows + 1):
            b_val = sht_pre.range(f'B{row}').value
            if b_val is None or b_val == '':
                break
            row_data = {
                '名称': sht_pre.range(f'B{row}').value,
                '规格': sht_pre.range(f'C{row}').value,
                '单位': sht_pre.range(f'D{row}').value,
                '数量': sht_pre.range(f'E{row}').value,
                '单价': sht_pre.range(f'F{row}').value,
            }
            delivery_data.append(row_data)

        if not delivery_data:
            self.wb_material_pre.close()
            return {'status': 'fail', 'reason': '没有找到待发货数据'}

        # 打开正式发货单
        self.wb_material_delivery = self.app.books.open(FILE_PATHS['material_delivery'])

        # 创建或打开当月工作表
        process = f"{datetime.date.today().year}-{datetime.date.today().month:02d}"
        if process not in [s.name for s in self.wb_material_delivery.sheets]:
            self.wb_material_delivery.sheets.add(name=process)

        sht_delivery = self.wb_material_delivery.sheets[process]

        # 查找插入位置（找到最后一个非空行）
        delivery_rows = sht_delivery.used_range.rows.count
        insert_row = delivery_rows + 1

        # 写入发货数据
        today = datetime.date.today()
        for item in delivery_data:
            sht_delivery.range(f'A{insert_row}').value = factory_name
            sht_delivery.range(f'B{insert_row}').value = today
            sht_delivery.range(f'C{insert_row}').value = item.get('名称', '')
            sht_delivery.range(f'D{insert_row}').value = item.get('规格', '')
            sht_delivery.range(f'E{insert_row}').value = item.get('单位', '')
            sht_delivery.range(f'F{insert_row}').value = item.get('数量', '')
            sht_delivery.range(f'G{insert_row}').value = item.get('单价', '')
            insert_row += 1

        # 打开台账更新
        self.wb_material_ledger = self.app.books.open(FILE_PATHS['material_ledger'])

        # 清空备货发货单中的数据（保留表头）
        for row in range(start_row, rows + 1):
            b_val = sht_pre.range(f'B{row}').value
            if b_val is None or b_val == '':
                break
            sht_pre.range(f'B{row}:G{row}').clear()

        # 更新台账（填写发货日期和出库数量）
        self.update_material_ledger(factory_name, delivery_data, today)

        # 生成发货明细表
        output_dir = FILE_PATHS['output_dir']
        if not os.path.exists(output_dir):
            os.makedirs(output_dir)

        output_file = os.path.join(output_dir, f"{factory_name}{today.strftime('%Y-%m-%d')}.xlsx")

        # 创建发货明细文件
        wb_output = self.app.books.add()
        sht_output = wb_output.sheets[0]
        sht_output.name = factory_name

        # 写入表头
        sht_output.range('A1').value = f"发货厂家：{factory_name}"
        sht_output.range('A2').value = f"发货日期：{today.strftime('%Y-%m-%d')}"
        sht_output.range('A3').value = "名称"
        sht_output.range('B3').value = "规格"
        sht_output.range('C3').value = "单位"
        sht_output.range('D3').value = "数量"
        sht_output.range('E3').value = "单价"

        # 写入数据
        row = 4
        total_quantity = 0
        for item in delivery_data:
            sht_output.range(f'A{row}').value = item.get('名称', '')
            sht_output.range(f'B{row}').value = item.get('规格', '')
            sht_output.range(f'C{row}').value = item.get('单位', '')
            sht_output.range(f'D{row}').value = item.get('数量', '')
            sht_output.range(f'E{row}').value = item.get('单价', '')
            total_quantity += clean_number(item.get('数量', 0)) or 0
            row += 1

        # 写入合计
        row += 1
        sht_output.range(f'A{row}').value = "合计"
        sht_output.range(f'D{row}').value = total_quantity

        # 保存发货明细
        wb_output.save(output_file)
        wb_output.close()

        # 写入数据库
        self.connect_db()
        for item in delivery_data:
            stock_code = ''  # 需要根据名称查找存货编码
            self.insert_outbound_record(
                stock_code,
                today,
                factory_name,
                clean_number(item.get('数量', 0)),
                clean_number(item.get('单价', 0))
            )

        # 保存并关闭
        self.wb_material_pre.save()
        self.wb_material_delivery.save()
        self.wb_material_ledger.save()

        self.wb_material_pre.close()
        self.wb_material_delivery.close()
        self.wb_material_ledger.close()

        result = {
            'status': 'success',
            'factory': factory_name,
            'date': today.strftime('%Y-%m-%d'),
            'items_count': len(delivery_data),
            'success_items': len(delivery_data),
            'output_file': output_file
        }
        print(f"材料发货处理完成：{result}")
        return result

    def process_mechanism_delivery(self, factory_name):
        """处理机构发货"""
        # 打开备货发货单
        self.wb_mechanism_pre = self.app.books.open(FILE_PATHS['mechanism_delivery_pre'])

        # 检查工作表是否存在
        if factory_name not in [s.name for s in self.wb_mechanism_pre.sheets]:
            self.wb_mechanism_pre.close()
            return {'status': 'fail', 'reason': f'备货发货单中没有厂家[{factory_name}]的数据'}

        sht_pre = self.wb_mechanism_pre.sheets[factory_name]

        # 提取数据
        rows = sht_pre.used_range.rows.count
        if rows <= 1:
            self.wb_mechanism_pre.close()
            return {'status': 'fail', 'reason': '备货发货单中没有数据'}

        # 找到"名称"行后面的数据
        b_column = sht_pre.range('B:B').value
        start_row = None
        for i, value in enumerate(b_column):
            if value == '名称':
                start_row = i + 2
                break

        if start_row is None:
            self.wb_mechanism_pre.close()
            return {'status': 'fail', 'reason': '备货发货单格式不正确'}

        # 读取数据
        delivery_data = []
        for row in range(start_row, rows + 1):
            b_val = sht_pre.range(f'B{row}').value
            if b_val is None or b_val == '':
                break
            row_data = {
                '名称': sht_pre.range(f'B{row}').value,
                '规格': sht_pre.range(f'C{row}').value,
                '单位': sht_pre.range(f'D{row}').value,
                '数量': sht_pre.range(f'E{row}').value,
                '单价': sht_pre.range(f'F{row}').value,
            }
            delivery_data.append(row_data)

        if not delivery_data:
            self.wb_mechanism_pre.close()
            return {'status': 'fail', 'reason': '没有找到待发货数据'}

        # 打开正式发货单
        self.wb_mechanism_delivery = self.app.books.open(FILE_PATHS['mechanism_delivery'])

        # 创建或打开当月工作表
        process = f"{datetime.date.today().year}-{datetime.date.today().month:02d}"
        if process not in [s.name for s in self.wb_mechanism_delivery.sheets]:
            self.wb_mechanism_delivery.sheets.add(name=process)

        sht_delivery = self.wb_mechanism_delivery.sheets[process]

        # 查找插入位置
        delivery_rows = sht_delivery.used_range.rows.count
        insert_row = delivery_rows + 1

        # 写入发货数据
        today = datetime.date.today()
        for item in delivery_data:
            sht_delivery.range(f'A{insert_row}').value = factory_name
            sht_delivery.range(f'B{insert_row}').value = today
            sht_delivery.range(f'C{insert_row}').value = item.get('名称', '')
            sht_delivery.range(f'D{insert_row}').value = item.get('规格', '')
            sht_delivery.range(f'E{insert_row}').value = item.get('单位', '')
            sht_delivery.range(f'F{insert_row}').value = item.get('数量', '')
            sht_delivery.range(f'G{insert_row}').value = item.get('单价', '')
            insert_row += 1

        # 打开台账更新
        self.wb_mechanism_ledger = self.app.books.open(FILE_PATHS['mechanism_ledger'])

        # 清空备货发货单中的数据
        for row in range(start_row, rows + 1):
            b_val = sht_pre.range(f'B{row}').value
            if b_val is None or b_val == '':
                break
            sht_pre.range(f'B{row}:G{row}').clear()

        # 更新台账
        self.update_mechanism_ledger(factory_name, delivery_data, today)

        # 生成发货明细表
        output_dir = FILE_PATHS['output_dir']
        if not os.path.exists(output_dir):
            os.makedirs(output_dir)

        output_file = os.path.join(output_dir, f"{factory_name}{today.strftime('%Y-%m-%d')}.xlsx")

        wb_output = self.app.books.add()
        sht_output = wb_output.sheets[0]
        sht_output.name = factory_name

        sht_output.range('A1').value = f"发货厂家：{factory_name}"
        sht_output.range('A2').value = f"发货日期：{today.strftime('%Y-%m-%d')}"
        sht_output.range('A3').value = "名称"
        sht_output.range('B3').value = "规格"
        sht_output.range('C3').value = "单位"
        sht_output.range('D3').value = "数量"
        sht_output.range('E3').value = "单价"

        row = 4
        total_quantity = 0
        for item in delivery_data:
            sht_output.range(f'A{row}').value = item.get('名称', '')
            sht_output.range(f'B{row}').value = item.get('规格', '')
            sht_output.range(f'C{row}').value = item.get('单位', '')
            sht_output.range(f'D{row}').value = item.get('数量', '')
            sht_output.range(f'E{row}').value = item.get('单价', '')
            total_quantity += clean_number(item.get('数量', 0)) or 0
            row += 1

        row += 1
        sht_output.range(f'A{row}').value = "合计"
        sht_output.range(f'D{row}').value = total_quantity

        wb_output.save(output_file)
        wb_output.close()

        # 写入数据库
        self.connect_db()
        for item in delivery_data:
            stock_code = ''
            self.insert_outbound_record(
                stock_code,
                today,
                factory_name,
                clean_number(item.get('数量', 0)),
                clean_number(item.get('单价', 0))
            )

        # 保存并关闭
        self.wb_mechanism_pre.save()
        self.wb_mechanism_delivery.save()
        self.wb_mechanism_ledger.save()

        self.wb_mechanism_pre.close()
        self.wb_mechanism_delivery.close()
        self.wb_mechanism_ledger.close()

        result = {
            'status': 'success',
            'factory': factory_name,
            'date': today.strftime('%Y-%m-%d'),
            'items_count': len(delivery_data),
            'success_items': len(delivery_data),
            'output_file': output_file
        }
        print(f"机构发货处理完成：{result}")
        return result

    def update_material_ledger(self, factory_name, delivery_data, today):
        """更新材料台账的发货信息"""
        if not self.wb_material_ledger:
            return

        # 获取当月工作表
        process = f"{today.year}-{today.month:02d}"
        if process not in [s.name for s in self.wb_material_ledger.sheets]:
            return

        sht = self.wb_material_ledger.sheets[process]
        rows = sht.used_range.rows.count

        # 在台账中查找匹配的记录
        for item in delivery_data:
            name = item.get('名称', '')
            quantity = item.get('数量', '')

            # 搜索名称列
            for row in range(2, rows + 1):
                cell_name = sht.range(f'C{row}').value
                if cell_name == name:
                    # 找到匹配，填写发货日期和出库数量
                    sht.range(f'M{row}').value = today
                    sht.range(f'N{row}').value = quantity
                    break

    def update_mechanism_ledger(self, factory_name, delivery_data, today):
        """更新机构台账的发货信息"""
        if not self.wb_mechanism_ledger:
            return

        process = f"{today.year}-{today.month:02d}"
        if process not in [s.name for s in self.wb_mechanism_ledger.sheets]:
            return

        sht = self.wb_mechanism_ledger.sheets[process]
        rows = sht.used_range.rows.count

        for item in delivery_data:
            name = item.get('名称', '')
            quantity = item.get('数量', '')

            for row in range(2, rows + 1):
                cell_name = sht.range(f'C{row}').value
                if cell_name == name:
                    sht.range(f'N{row}').value = today
                    sht.range(f'O{row}').value = quantity
                    break

    def insert_outbound_record(self, stock_code, transaction_date, usage_unit, quantity, unit_price):
        """插入出库记录到数据库"""
        if self.connection:
            quantity = clean_number(quantity)
            unit_price = clean_number(unit_price)

            if quantity is None:
                return

            data = (
                stock_code,
                'OUT',
                transaction_date,
                usage_unit,
                quantity,
                unit_price if unit_price else 0
            )
            db_columns = ['存货编码', '交易类型', '交易日期', '使用单位', '数量', '单价']
            data = tuple(None if pd.isna(x) else x for x in data)
            mfs.insert_data_to_table(self.connection, '收发存实时明细表', data, db_columns)

    def close(self):
        """关闭资源"""
        if self.app:
            self.app.quit()
            self.app = None
        if self.connection:
            self.connection.close()


def quick_delivery(factory_name, delivery_type='mechanism'):
    """
    快速发货处理

    参数:
        factory_name: 厂家名称
        delivery_type: 发货类型 ('material' 或 'mechanism')

    返回:
        dict: 处理结果
    """
    processor = DeliveryProcessor(visible=False)
    try:
        return processor.process_delivery(factory_name, delivery_type)
    finally:
        processor.close()


class RequisitionProcessor:
    """
    领用单处理类（OCR识别）
    """

    def __init__(self, visible=False):
        self.visible = visible
        self.app = None

    def start(self):
        if self.app is None:
            self.app = xw.App(visible=self.visible, add_book=False)

    def process_requisition_image(self, image_path):
        """
        处理领用单图片（OCR识别）

        参数:
            image_path: 领用单图片路径

        返回:
            dict: 处理结果
        """
        # TODO: 实现OCR识别功能
        result = {
            'status': 'success',
            'items': []
        }
        return result

    def close(self):
        if self.app:
            self.app.quit()
            self.app = None