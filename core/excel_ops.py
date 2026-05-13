"""
Excel操作模块 - xlwings封装
用于处理Excel文件的读写、格式化等操作
"""

import xlwings as xw
import pandas as pd
from config import EXCEL_FORMAT


class ExcelOperator:
    """
    Excel操作器类
    封装常用的Excel操作
    """

    def __init__(self, visible=False):
        """
        初始化Excel操作器

        参数:
            visible: 是否显示Excel窗口
        """
        self.app = None
        self.visible = visible
        self.workbooks = {}

    def start(self):
        """启动Excel应用"""
        if self.app is None:
            self.app = xw.App(visible=self.visible, add_book=False)
        return self.app

    def quit(self):
        """关闭Excel应用"""
        if self.app:
            self.app.quit()
            self.app = None

    def open_workbook(self, file_path):
        """
        打开工作簿

        参数:
            file_path: Excel文件路径

        返回:
            Workbook: 工作簿对象
        """
        if file_path not in self.workbooks:
            self.start()
            wb = self.app.books.open(file_path)
            self.workbooks[file_path] = wb
        return self.workbooks[file_path]

    def close_workbook(self, file_path):
        """
        关闭工作簿

        参数:
            file_path: Excel文件路径
        """
        if file_path in self.workbooks:
            self.workbooks[file_path].close()
            del self.workbooks[file_path]

    def get_sheet(self, file_path, sheet_name):
        """
        获取指定工作表

        参数:
            file_path: Excel文件路径
            sheet_name: 工作表名称

        返回:
            Sheet: 工作表对象
        """
        wb = self.open_workbook(file_path)
        return wb.sheets[sheet_name]

    def sheet_exists(self, file_path, sheet_name):
        """
        检查工作表是否存在

        参数:
            file_path: Excel文件路径
            sheet_name: 工作表名称

        返回:
            bool: 存在返回True
        """
        wb = self.open_workbook(file_path)
        for sheet in wb.sheets:
            if sheet.name == sheet_name:
                return True
        return False

    def create_sheet(self, file_path, sheet_name, before=None):
        """
        创建新工作表

        参数:
            file_path: Excel文件路径
            sheet_name: 工作表名称
            before: 在哪个工作表之前创建

        返回:
            Sheet: 新创建的工作表
        """
        wb = self.open_workbook(file_path)
        if before:
            return wb.sheets.add(name=sheet_name, before=wb.sheets[before])
        return wb.sheets.add(name=sheet_name)

    def delete_sheet(self, file_path, sheet_name):
        """
        删除工作表

        参数:
            file_path: Excel文件路径
            sheet_name: 工作表名称
        """
        wb = self.open_workbook(file_path)
        if sheet_name in [s.name for s in wb.sheets]:
            wb.sheets[sheet_name].delete()

    def write_data_to_sheet(self, file_path, sheet_name, data, start_row=1, start_col='A'):
        """
        写入数据到工作表

        参数:
            file_path: Excel文件路径
            sheet_name: 工作表名称
            data: 数据（DataFrame或二维列表）
            start_row: 起始行
            start_col: 起始列
        """
        sheet = self.get_sheet(file_path, sheet_name)
        sheet.range(f'{start_col}{start_row}').options(index=False).value = data

    def read_sheet_data(self, file_path, sheet_name, header=True):
        """
        读取工作表数据

        参数:
            file_path: Excel文件路径
            sheet_name: 工作表名称
            header: 是否有表头

        返回:
            DataFrame: 数据框
        """
        sheet = self.get_sheet(file_path, sheet_name)
        return sheet.options(read_data=header).value

    def apply_formatting(self, file_path, sheet_name, range_str=None):
        """
        应用格式到工作表

        参数:
            file_path: Excel文件路径
            sheet_name: 工作表名称
            range_str: 范围（如'A1:Z100'），None表示全部
        """
        sheet = self.get_sheet(file_path, sheet_name)
        if range_str:
            rng = sheet.range(range_str)
        else:
            rng = sheet.used_range

        # 设置边框
        for border_type in range(7, 13):
            rng.api.Borders(border_type).LineStyle = EXCEL_FORMAT['border_style']

        # 设置字体居中
        rng.api.HorizontalAlignment = EXCEL_FORMAT['horizontal_alignment']
        rng.api.VerticalAlignment = EXCEL_FORMAT['vertical_alignment']

        # 自动调整列宽
        sheet.range("A:Z").autofit()

    def set_fill_color(self, file_path, sheet_name, range_str, color=None):
        """
        设置单元格背景色

        参数:
            file_path: Excel文件路径
            sheet_name: 工作表名称
            range_str: 范围
            color: RGB元组，如(255,255,0)表示黄色
        """
        if color is None:
            color = EXCEL_FORMAT['fill_color']
        sheet = self.get_sheet(file_path, sheet_name)
        sheet.range(range_str).color = color

    def freeze_panes(self, file_path, sheet_name, cell='A2'):
        """
        冻结窗格

        参数:
            file_path: Excel文件路径
            sheet_name: 工作表名称
            cell: 冻结位置
        """
        sheet = self.get_sheet(file_path, sheet_name)
        sheet.api.Activate()
        sheet.api.Range(cell).Select()
        sheet.api.Application.ActiveWindow.FreezePanes = True

    def save_workbook(self, file_path):
        """
        保存工作簿

        参数:
            file_path: Excel文件路径
        """
        if file_path in self.workbooks:
            self.workbooks[file_path].save()

    def close_all(self):
        """关闭所有工作簿"""
        for wb in self.workbooks.values():
            wb.close()
        self.workbooks.clear()

    def find_value_in_column(self, file_path, sheet_name, column, value, start_row=1):
        """
        在指定列中查找值，返回所有匹配的行号

        参数:
            file_path: Excel文件路径
            sheet_name: 工作表名称
            column: 列名或索引（如'A'或'B'）
            value: 要查找的值
            start_row: 起始行

        返回:
            list: 匹配的行号列表
        """
        sheet = self.get_sheet(file_path, sheet_name)
        rows = sheet.used_range.rows.count
        search_range = sheet.range(f'{column}{start_row}:{column}{rows}')
        found_range = search_range.api.Find(value)

        row_numbers = []
        while found_range is not None:
            row_numbers.append(found_range.row)
            search_range = sheet.range(f'{column}{found_range.row + 1}:{column}{rows}')
            found_range = search_range.api.Find(value)

        return row_numbers

    def insert_rows(self, file_path, sheet_name, row_number, count=1):
        """
        在指定位置插入行

        参数:
            file_path: Excel文件路径
            sheet_name: 工作表名称
            row_number: 插入位置行号
            count: 插入行数
        """
        sheet = self.get_sheet(file_path, sheet_name)
        for _ in range(count):
            sheet.range(f'{row_number}:{row_number}').insert(shift='down')

    def delete_rows(self, file_path, sheet_name, row_number, count=1):
        """
        删除指定行

        参数:
            file_path: Excel文件路径
            sheet_name: 工作表名称
            row_number: 删除起始行号
            count: 删除行数
        """
        sheet = self.get_sheet(file_path, sheet_name)
        for _ in range(count):
            sheet.range(f'{row_number}:{row_number}').delete()

    def set_column_width(self, file_path, sheet_name, column, width):
        """
        设置列宽

        参数:
            file_path: Excel文件路径
            sheet_name: 工作表名称
            column: 列标识（如'A'）
            width: 宽度
        """
        sheet = self.get_sheet(file_path, sheet_name)
        sheet.range(f'{column}:{column}').column_width = width

    def set_date_format(self, file_path, sheet_name, range_str, format_str='YYYY-MM-DD'):
        """
        设置日期格式

        参数:
            file_path: Excel文件路径
            sheet_name: 工作表名称
            range_str: 范围
            format_str: 日期格式
        """
        sheet = self.get_sheet(file_path, sheet_name)
        sheet.range(range_str).api.NumberFormat = format_str

    def get_used_range(self, file_path, sheet_name):
        """
        获取已使用的范围

        参数:
            file_path: Excel文件路径
            sheet_name: 工作表名称

        返回:
            tuple: (行数, 列数)
        """
        sheet = self.get_sheet(file_path, sheet_name)
        rows = sheet.used_range.rows.count
        cols = sheet.used_range.columns.count
        return rows, cols


def read_excel_files(folder_path):
    """
    读取指定文件夹下的所有Excel文件

    参数:
        folder_path: 文件夹路径

    返回:
        dict: 键为文件名，值为DataFrame
    """
    import os
    excel_files = {}

    if not os.path.exists(folder_path):
        print(f"文件夹 {folder_path} 不存在")
        return excel_files

    for filename in os.listdir(folder_path):
        if filename.endswith((".xlsx", ".xls", ".XLSX", ".XLS")):
            file_path = os.path.join(folder_path, filename)
            _, ext = os.path.splitext(filename)
            ext = ext.lower()
            engine = "xlrd" if ext == ".xls" else "openpyxl"

            try:
                df = pd.read_excel(
                    file_path,
                    dtype={"存货编码": "object", "数量": "str"},
                    engine=engine,
                )
                excel_files[filename] = df
                print(f"成功读取文件: {filename}")
            except Exception as e:
                print(f"读取文件 {filename} 时发生错误: {e}")

    return excel_files