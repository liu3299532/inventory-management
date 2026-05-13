"""
计划导入模块 - 步骤一：月计划入台账

功能：
- 将月度采购计划导入台账系统
- 支持材料计划和机构计划两种类型
- 自动处理特殊材料标记
"""

import pandas as pd
import xlwings as xw
from datetime import datetime, date
from functools import cmp_to_key
from pypinyin import pinyin, Style

import sys
sys.path.append(r'd:\新加卷\sjksj')
import Main_function_set as mfs

from config import (
    FILE_PATHS,
    SYSTEM_PARAMS,
    SPECIAL_MATERIALS,
    EXCEL_FORMAT,
)
from core.utils import (
    process_date,
    process_ddate,
    search_in_dict,
    compare_pinyin,
    number_to_letter,
    clean_number,
    convert_classification,
)


class PlanImporter:
    """
    计划导入器类
    用于将月度计划导入到台账系统中
    """

    def __init__(self, visible=False):
        """
        初始化计划导入器

        参数:
            visible: 是否显示Excel窗口
        """
        self.visible = visible
        self.app = None
        self.wb_material = None
        self.wb_mechanism = None
        self.wb_material_pre = None
        self.wb_mechanism_pre = None

    def start(self):
        """启动Excel应用"""
        if self.app is None:
            self.app = xw.App(visible=self.visible, add_book=False)

    def connect_db(self):
        """连接数据库"""
        return mfs.connect_mysql_database(
            host="rm-cn-pj64fer920004qto.rwlb.rds.aliyuncs.com",
            port=3306,
            database="mydb",
            username="mydb",
            password="Yy9191987!",
        )

    def import_material_plan(self, file_path):
        """
        导入材料计划到台账

        参数:
            file_path: 材料计划Excel文件路径

        返回:
            dict: 导入结果信息
        """
        print(f"开始导入材料计划: {file_path}")
        self.start()

        # 读取计划文件
        bt = SYSTEM_PARAMS['material_plan_usecols']
        df = pd.read_excel(
            file_path,
            skiprows=SYSTEM_PARAMS['material_plan_skiprows'],
            usecols=bt,
            skipfooter=SYSTEM_PARAMS['material_plan_skipfooter'],
            dtype={"存货编码": "object"},
            index_col=False
        )

        # 添加计划月份列
        df['计划月份'] = process_ddate()

        # 重新排序列
        btt = ['使用现场', '存货编码', '材料名称', '单位', '数量', '计划月份', '规格型号', '技术要求']
        df = df[btt]

        # 数据清洗：处理使用现场（提取中文前缀）
        df['使用现场'] = df['使用现场'].astype(str).str.extract(r'([^\d]+)')
        df['使用现场'] = df['使用现场'].apply(search_in_dict)

        # 处理存货编码（补齐为12位）
        df['存货编码'] = df['存货编码'].astype(str).str.replace(r'^(7)', r'0\1', regex=True)

        # 添加空列
        new_row = pd.Series([])
        f2 = []

        # 按拼音排序分组
        cj = ['安钢', '澳森', '奥森', '承钢', '川威', '大连', '宏达', '冀南', '建龙', '晋钢', '敬业',
              '乐钢', '联峰', '凌源', '六安', '太行', '天钢联合', '天柱', '铁钩', '铁沟', '通化',
              '通钢', '芜湖', '邢钢', '首唐', '首钢', '国堂', '宣钢', '西城', '中厚板', '周口', '纵横']

        ff = []
        for i in df['使用现场']:
            if ff.count(i) == 0:
                ff.append(i)

        # 按厂家分组排序
        for g in cj:
            for f in ff:
                if g in str(f):
                    f1 = 0
                    for f3 in df['使用现场']:
                        if f3 == f:
                            df1 = df.loc[f1, ['使用现场', '材料名称', '单位', '数量', '计划月份', '规格型号', '存货编码']]
                            f2.append(df1)
                        f1 += 1
                    f2.append(new_row)
                    ff.remove(f)

        for f in ff:
            f1 = 0
            for f3 in df['使用现场']:
                if f3 == f:
                    df1 = df.loc[f1, ['使用现场', '材料名称', '单位', '数量', '计划月份', '规格型号', '存货编码']]
                    f2.append(df1)
                f1 += 1
            f2.append(new_row)

        df2 = pd.DataFrame(f2)

        # 添加台账需要的空列
        df2['到货时间'] = None
        df2['入库数量'] = None
        df2['与计划对比数'] = None
        df2['发货日期'] = None
        df2['出库数量'] = None
        df2['期末'] = None
        df2['备注'] = df['技术要求']

        # 重置索引
        df2 = df2.reset_index(drop=True)
        process = process_date()
        df2.index = range(1, len(df2) + 1)

        # 打开台账文件
        self.wb_material = self.app.books.open(FILE_PATHS['material_ledger'])
        self.wb_material_pre = self.app.books.open(FILE_PATHS['material_delivery_pre'])

        # 创建新月度工作表
        if process in [s.name for s in self.wb_material.sheets]:
            print(f"警告：工作表 '{process}' 已存在，将被覆盖")
            self.wb_material.sheets[process].delete()

        sht = self.wb_material.sheets.add(name=process, before=self.wb_material.sheets['模版'])
        sht.range('H:H').api.NumberFormat = '@'

        # 写入数据
        sht.range('A1').options(index=True).value = df2

        # 设置格式
        rows = sht.used_range.rows.count
        cols = number_to_letter(sht.used_range.columns.count)
        last_cell = f"{cols}{rows}"
        rng = sht.range(f'A1:{last_cell}')

        # 设置边框
        for l in range(7, 13):
            rng.api.Borders(l).LineStyle = 1

        # 设置字体居中
        rng.api.HorizontalAlignment = -4108
        rng.api.VerticalAlignment = -4108

        # 设置列宽
        sht.range("A:N").autofit()
        sht.range("C:C").column_width = 20
        sht.range("G:G").column_width = 30
        sht.range("N:N").column_width = 20
        rng.api.WrapText = True

        # 冻结首行
        sht.api.Activate()
        sht.api.Range("A2").Select()
        sht.api.Application.ActiveWindow.FreezePanes = True

        # 标记空行
        colss = 'B1:B'
        BB = f"{colss}{rows}"
        b_column = sht.range(BB).value
        fill_color = (0, 0, 0)
        for i, value in enumerate(b_column):
            if value is None or value == '':
                sht.range(f'A{i + 1}:N{i + 1}').color = fill_color

        # 处理特殊材料（自动标记到货）
        special_materials = SPECIAL_MATERIALS['材料']
        colss = 'C1:C'
        BB = f"{colss}{rows}"
        b_column = sht.range(BB).value
        fill_color1 = EXCEL_FORMAT['fill_color']

        for i, value in enumerate(b_column):
            if str(value).strip() in special_materials:
                b_str = sht.range(f'B{i + 1}').value
                b_str = search_in_dict(str(b_str)) if b_str else ''

                if b_str and b_str not in [s.name for s in self.wb_material_pre.sheets]:
                    print(f"警告：工作表 '{b_str}' 不存在，跳过第 {i + 1} 行数据")
                    continue

                if b_str:
                    sht2 = self.wb_material_pre.sheets[b_str]
                    b_str2 = sht2.range('B:B').value
                    for i2, value2 in enumerate(b_str2):
                        if value2 == '名称':
                            break

                    for j in range(i2, 1000):
                        if sht2.range(f'B{j + 1}').value is None or sht2.range(f'B{j + 1}').value == '':
                            sht2.range(f'{j + 1}:{j + 1}').insert(shift='down')
                            sht2.range(f'B{j + 1}').value = sht.range(f'C{i + 1}').value
                            sht2.range(f'C{j + 1}').value = sht.range(f'D{i + 1}').value
                            sht2.range(f'D{j + 1}').value = sht.range(f'E{i + 1}').value
                            sht2.range(f'E{j + 1}').value = sht.range(f'F{i + 1}').value
                            sht2.range(f'F{j + 1}').value = sht.range(f'G{i + 1}').value
                            sht2.range(f'G{j + 1}').value = sht.range(f'H{i + 1}').value
                            break

                sht.range(f'A{i + 1}:H{i + 1}').color = fill_color1
                today = date.today()
                sht.range(f'I{i + 1}').value = today
                sht.range(f'J{i + 1}').value = sht.range(f'E{i + 1}').value

        # 保存并关闭
        self.wb_material.save()
        self.wb_material_pre.save()
        self.wb_material.close()
        self.wb_material_pre.close()

        result = {
            'status': 'success',
            'records_count': len(df2),
            'plan_month': process,
            'output_file': '1.材料台账.xlsx',
            'special_materials_processed': len([x for x in b_column if str(x).strip() in special_materials])
        }
        print(f"材料计划导入完成：{result}")
        return result

    def import_mechanism_plan(self, file_path):
        """
        导入机构计划到台账

        参数:
            file_path: 机构计划Excel文件路径

        返回:
            dict: 导入结果信息
        """
        print(f"开始导入机构计划: {file_path}")
        self.start()

        # 读取计划文件
        btt = SYSTEM_PARAMS['mechanism_plan_usecols']
        df = pd.read_excel(
            file_path,
            skiprows=SYSTEM_PARAMS['mechanism_plan_skiprows'],
            skipfooter=SYSTEM_PARAMS['mechanism_plan_skipfooter'],
            dtype={"存货编码": "object", "数量": "object"},
            index_col=False
        )

        # 添加计划月份列
        df['计划月份'] = process_ddate()

        # 处理分类列（转换为缩写代码）
        df['Unnamed: 10'] = df['Unnamed: 10'].apply(lambda x: convert_classification(str(x)))
        df['分类'] = df['Unnamed: 10']
        df['备注'] = df['Unnamed: 11']
        df = df[btt]

        # 处理用户列（填充空白单元格）
        lix = []
        for i in df['用户']:
            if not pd.isnull(i):
                lix.append(i)

        ss = 0
        s = -1
        for i in df['用户']:
            if pd.isnull(i):
                df.loc[ss, '用户'] = lix[s]
            else:
                s += 1
            ss += 1

        lix = list(set(lix))

        # 按拼音排序分组
        new_row = pd.Series([])
        f2 = []
        cj = ['安钢', '澳森', '奥森', '承钢', '川威', '大连', '宏达', '冀南', '建龙', '晋钢', '敬业',
              '乐钢', '联峰', '凌源', '六安', '太行', '天钢联合', '天柱', '铁钩', '铁沟', '通化',
              '通钢', '芜湖', '邢钢', '首唐', '首钢', '国堂', '宣钢', '西城', '中厚板', '周口', '纵横']

        for g in cj:
            for f in lix:
                if g in str(f):
                    f1 = 0
                    for f3 in df['用户']:
                        if f3 == f:
                            df1 = df.loc[f1, ['用户', '序号', '名称', '单位', '数量', '计划月份', '分类', '存货编码', '图号', '材质技术要求', '备注']]
                            f2.append(df1)
                        f1 += 1
                    f2.append(new_row)
                    lix.remove(f)

            for f in lix:
                if g in str(f):
                    f1 = 0
                    for f3 in df['用户']:
                        if f3 == f:
                            df1 = df.loc[f1, ['用户', '序号', '名称', '单位', '数量', '计划月份', '分类', '存货编码', '图号', '材质技术要求', '备注']]
                            f2.append(df1)
                        f1 += 1
                    f2.append(new_row)
                    lix.remove(f)

        for i in lix:
            f1 = 0
            for f3 in df['用户']:
                if f3 == i:
                    df1 = df.loc[f1, ['用户', '序号', '名称', '单位', '数量', '计划月份', '分类', '存货编码', '图号', '材质技术要求', '备注']]
                    f2.append(df1)
                f1 += 1
            f2.append(new_row)

        df2 = pd.DataFrame(f2)
        df2.replace('合计', '', inplace=True)
        df2.replace('赵爱国', '本厂自制', inplace=True)

        process = process_date()
        df2['到货时间'] = None
        df2['到货数量'] = None
        df2['与计划对比数'] = None
        df2['发货日期'] = None
        df2['发货数量'] = None

        bttt = ['用户', '序号', '名称', '单位', '数量', '计划月份', '分类', '存货编码', '备注', '到货时间', '到货数量', '与计划对比数', '发货日期', '发货数量', '图号', '材质技术要求']
        df2 = df2[bttt]

        # 打开台账文件
        self.wb_mechanism = self.app.books.open(FILE_PATHS['mechanism_ledger'])
        self.wb_mechanism_pre = self.app.books.open(FILE_PATHS['mechanism_delivery_pre'])

        # 创建新月度工作表
        if process in [s.name for s in self.wb_mechanism.sheets]:
            print(f"警告：工作表 '{process}' 已存在，将被覆盖")
            self.wb_mechanism.sheets[process].delete()

        sheet = self.wb_mechanism.sheets.add(name=process, before=self.wb_mechanism.sheets['模板'])
        sheet.range('A1').options(index=False).value = df2

        # 设置格式
        rows = sheet.used_range.rows.count
        cols = number_to_letter(sheet.used_range.columns.count)
        last_cell = f"{cols}{rows}"
        rng = sheet.range(f'A1:{last_cell}')

        for l in range(7, 13):
            rng.api.Borders(l).LineStyle = 1

        rng.api.HorizontalAlignment = -4108
        rng.api.VerticalAlignment = -4108

        sheet.range("A:P").autofit()
        rng.api.WrapText = True
        sheet.api.Activate()
        sheet.api.Range("A2").Select()
        sheet.api.Application.ActiveWindow.FreezePanes = True

        # 标记空行
        colss = 'A1:A'
        BB = f"{colss}{rows}"
        b_column = sheet.range(BB).value
        fill_color = (0, 0, 0)
        for i, value in enumerate(b_column):
            if value is None or value == '':
                sheet.range(f'A{i + 1}:P{i + 1}').color = fill_color

        # 处理分类为"库存"的记录（自动标记到货）
        colss = 'G1:G'
        BB = f"{colss}{rows}"
        b_column = sheet.range(BB).value
        fill_color = EXCEL_FORMAT['fill_color']
        for i, value in enumerate(b_column):
            if value == '库存':
                sheet.range(f'A{i + 1}:P{i + 1}').color = fill_color
                today = date.today()
                sheet.range(f'J{i + 1}').value = today
                sheet.range(f'K{i + 1}').value = sheet.range(f'E{i + 1}').value

        # 保存并关闭
        self.wb_mechanism.save()
        self.wb_mechanism.close()
        self.wb_mechanism_pre.close()

        result = {
            'status': 'success',
            'records_count': len(df2),
            'plan_month': process,
            'output_file': '4.机构台账.xlsx',
            'special_materials_processed': len([x for x in b_column if x == '库存'])
        }
        print(f"机构计划导入完成：{result}")
        return result

    def close(self):
        """关闭Excel应用"""
        if self.app:
            self.app.quit()
            self.app = None


def quick_import_plan(file_path, plan_type='material'):
    """
    快速导入计划

    参数:
        file_path: 计划文件路径
        plan_type: 计划类型 ('material' 或 'mechanism')

    返回:
        dict: 导入结果
    """
    importer = PlanImporter(visible=False)
    try:
        if plan_type == 'material':
            return importer.import_material_plan(file_path)
        elif plan_type == 'mechanism':
            return importer.import_mechanism_plan(file_path)
        else:
            return {'status': 'fail', 'reason': f'未知的计划类型: {plan_type}'}
    finally:
        importer.close()


def batch_import_plans(material_file, mechanism_file):
    """
    同时导入材料和机构计划

    参数:
        material_file: 材料计划文件路径
        mechanism_file: 机构计划文件路径

    返回:
        dict: 导入结果
    """
    importer = PlanImporter(visible=False)
    try:
        material_result = importer.import_material_plan(material_file)
        mechanism_result = importer.import_mechanism_plan(mechanism_file)
        return {
            'status': 'success',
            'material': material_result,
            'mechanism': mechanism_result
        }
    finally:
        importer.close()