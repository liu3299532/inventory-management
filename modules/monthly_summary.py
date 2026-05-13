"""
月度汇总模块 - 步骤四：当月发货统计及报告

功能：
- 生成机构月度汇总
- 生成材料月度汇总
- 生成到货发货情况汇总
- 提供报表分析功能
"""

import pandas as pd
import xlwings as xw
import datetime
import os

import sys
sys.path.append(r'd:\新加卷\sjksj')
import Main_function_set as mfs

from config import FILE_PATHS
from core.utils import number_to_letter


class MonthlySummaryGenerator:
    """
    月度汇总生成器类
    生成各类月度汇总报表
    """

    def __init__(self, visible=False):
        self.visible = visible
        self.app = None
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

    def generate_summary(self, year=None, month=None):
        """
        生成月度汇总报表

        参数:
            year: 年份，默认当前年份
            month: 月份，默认按日期规则计算

        返回:
            dict: 生成结果
        """
        today = datetime.date.today()
        if year is None:
            year = today.year
        if month is None:
            # 按日期规则：>=15号取下月，<15号取当月
            if today.day >= 15:
                month = today.month + 1 if today.month < 12 else 1
            else:
                month = today.month

        print(f"开始生成 {year}年{month}月 月度汇总报表")
        self.start()

        # 确保输出目录存在
        output_dir = FILE_PATHS['output_dir']
        if not os.path.exists(output_dir):
            os.makedirs(output_dir)

        # 生成机构月度汇总
        mechanism_file = self.generate_mechanism_summary(year, month, output_dir)

        # 生成材料月度汇总
        material_file = self.generate_material_summary(year, month, output_dir)

        # 生成到货发货情况汇总
        summary_file = self.generate_delivery_summary(year, month, output_dir)

        result = {
            'status': 'success',
            'year': year,
            'month': month,
            'files': [mechanism_file, material_file, summary_file],
            'statistics': self.get_statistics(year, month)
        }
        print(f"月度汇总报表生成完成：{result}")
        return result

    def generate_mechanism_summary(self, year, month, output_dir):
        """生成机构月度汇总"""
        print("生成机构月度汇总...")

        # 打开机构台账
        self.start()
        wb = self.app.books.open(FILE_PATHS['mechanism_ledger'])

        # 获取当月工作表
        sheet_name = f"{year}-{month:02d}"
        if sheet_name not in [s.name for s in wb.sheets]:
            wb.close()
            return None

        sht = wb.sheets[sheet_name]
        rows = sht.used_range.rows.count

        # 读取数据
        data = sht.range(f'A1:P{rows}').options(index=False).value
        df = pd.DataFrame(data)

        # 按使用现场（用户）分组汇总
        if '用户' in df.columns:
            grouped = df.groupby('用户').agg({
                '数量': 'sum' if '数量' in df.columns else 'count',
            }).reset_index()

            # 计算各项汇总
            summary_data = []
            for _, row in grouped.iterrows():
                factory = row['用户']
                inbound_qty = row.get('到货数量', 0) or 0
                outbound_qty = row.get('发货数量', 0) or 0
                stock_qty = inbound_qty - outbound_qty

                summary_data.append({
                    '使用现场': factory,
                    '入库数量': inbound_qty,
                    '出库数量': outbound_qty,
                    '库存数量': stock_qty,
                })

            # 创建汇总文件
            output_file = os.path.join(output_dir, f"机构月度汇总_{year}{month:02d}.xlsx")

            wb_out = self.app.books.add()
            sht_out = wb_out.sheets[0]
            sht_out.name = "汇总"

            # 写入表头
            sht_out.range('A1').value = "使用现场"
            sht_out.range('B1').value = "入库数量"
            sht_out.range('C1').value = "出库数量"
            sht_out.range('D1').value = "库存数量"

            # 写入数据
            row = 2
            for item in summary_data:
                sht_out.range(f'A{row}').value = item['使用现场']
                sht_out.range(f'B{row}').value = item['入库数量']
                sht_out.range(f'C{row}').value = item['出库数量']
                sht_out.range(f'D{row}').value = item['库存数量']
                row += 1

            # 写入合计行
            row += 1
            sht_out.range(f'A{row}').value = "合计"
            sht_out.range(f'B{row}').value = sum(x['入库数量'] for x in summary_data)
            sht_out.range(f'C{row}').value = sum(x['出库数量'] for x in summary_data)
            sht_out.range(f'D{row}').value = sum(x['库存数量'] for x in summary_data)

            wb_out.save(output_file)
            wb_out.close()

            wb.close()
            return output_file

        wb.close()
        return None

    def generate_material_summary(self, year, month, output_dir):
        """生成材料月度汇总"""
        print("生成材料月度汇总...")

        self.start()
        wb = self.app.books.open(FILE_PATHS['material_ledger'])

        sheet_name = f"{year}-{month:02d}"
        if sheet_name not in [s.name for s in wb.sheets]:
            wb.close()
            return None

        sht = wb.sheets[sheet_name]
        rows = sht.used_range.rows.count

        data = sht.range(f'A1:N{rows}').options(index=False).value
        df = pd.DataFrame(data)

        if '使用现场' in df.columns:
            grouped = df.groupby('使用现场').agg({
                '数量': 'sum' if '数量' in df.columns else 'count',
            }).reset_index()

            summary_data = []
            for _, row in grouped.iterrows():
                factory = row['使用现场']
                inbound_qty = row.get('入库数量', 0) or 0
                outbound_qty = row.get('出库数量', 0) or 0
                stock_qty = inbound_qty - outbound_qty

                summary_data.append({
                    '使用现场': factory,
                    '入库数量': inbound_qty,
                    '出库数量': outbound_qty,
                    '库存数量': stock_qty,
                })

            output_file = os.path.join(output_dir, f"材料月度汇总_{year}{month:02d}.xlsx")

            wb_out = self.app.books.add()
            sht_out = wb_out.sheets[0]
            sht_out.name = "汇总"

            sht_out.range('A1').value = "使用现场"
            sht_out.range('B1').value = "入库数量"
            sht_out.range('C1').value = "出库数量"
            sht_out.range('D1').value = "库存数量"

            row = 2
            for item in summary_data:
                sht_out.range(f'A{row}').value = item['使用现场']
                sht_out.range(f'B{row}').value = item['入库数量']
                sht_out.range(f'C{row}').value = item['出库数量']
                sht_out.range(f'D{row}').value = item['库存数量']
                row += 1

            row += 1
            sht_out.range(f'A{row}').value = "合计"
            sht_out.range(f'B{row}').value = sum(x['入库数量'] for x in summary_data)
            sht_out.range(f'C{row}').value = sum(x['出库数量'] for x in summary_data)
            sht_out.range(f'D{row}').value = sum(x['库存数量'] for x in summary_data)

            wb_out.save(output_file)
            wb_out.close()

            wb.close()
            return output_file

        wb.close()
        return None

    def generate_delivery_summary(self, year, month, output_dir):
        """生成到货发货情况汇总"""
        print("生成到货发货情况汇总...")

        output_file = os.path.join(output_dir, f"到货发货情况汇总_{year}{month:02d}.xlsx")

        self.start()
        wb = self.app.books.add()
        sht = wb.sheets[0]
        sht.name = "汇总"

        # 写入表头
        sht.range('A1').value = "统计项"
        sht.range('B1').value = "机构"
        sht.range('C1').value = "材料"
        sht.range('D1').value = "合计"

        # 读取台账数据
        wb_mechanism = self.app.books.open(FILE_PATHS['mechanism_ledger'])
        wb_material = self.app.books.open(FILE_PATHS['material_ledger'])

        sheet_name = f"{year}-{month:02d}"

        mechanism_inbound = 0
        mechanism_outbound = 0
        material_inbound = 0
        material_outbound = 0

        if sheet_name in [s.name for s in wb_mechanism.sheets]:
            sht_mech = wb_mechanism.sheets[sheet_name]
            rows = sht_mech.used_range.rows.count
            data = sht_mech.range(f'A1:P{rows}').options(index=False).value
            df = pd.DataFrame(data)
            mechanism_inbound = df['到货数量'].sum() if '到货数量' in df.columns else 0
            mechanism_outbound = df['发货数量'].sum() if '发货数量' in df.columns else 0

        if sheet_name in [s.name for s in wb_material.sheets]:
            sht_mat = wb_material.sheets[sheet_name]
            rows = sht_mat.used_range.rows.count
            data = sht_mat.range(f'A1:N{rows}').options(index=False).value
            df = pd.DataFrame(data)
            material_inbound = df['入库数量'].sum() if '入库数量' in df.columns else 0
            material_outbound = df['出库数量'].sum() if '出库数量' in df.columns else 0

        wb_mechanism.close()
        wb_material.close()

        # 写入数据
        sht.range('A2').value = "本月到货数量"
        sht.range('B2').value = mechanism_inbound
        sht.range('C2').value = material_inbound
        sht.range('D2').value = mechanism_inbound + material_inbound

        sht.range('A3').value = "本月发货数量"
        sht.range('B3').value = mechanism_outbound
        sht.range('C3').value = material_outbound
        sht.range('D3').value = mechanism_outbound + material_outbound

        sht.range('A4').value = "完成比例"
        total_inbound = mechanism_inbound + material_inbound
        total_outbound = mechanism_outbound + material_outbound
        completion_rate = (total_outbound / total_inbound * 100) if total_inbound > 0 else 0
        sht.range('D4').value = f"{completion_rate:.1f}%"

        wb.save(output_file)
        wb.close()

        return output_file

    def get_statistics(self, year, month):
        """获取统计数据"""
        stats = {
            'mechanism_inbound_amount': 0,
            'material_inbound_amount': 0,
            'total_inbound_amount': 0,
            'plan_completion_rate': 0
        }

        # 从数据库获取统计数据
        if self.connection:
            try:
                cursor = self.connection.cursor()

                # 查询机构入库金额
                query1 = """
                    SELECT SUM(数量 * 单价) FROM 收发存实时明细表
                    WHERE YEAR(交易日期) = %s AND MONTH(交易日期) = %s AND 交易类型 = 'IN'
                """
                cursor.execute(query1, (year, month))
                result = cursor.fetchone()
                stats['mechanism_inbound_amount'] = result[0] if result and result[0] else 0

                # 查询材料入库金额
                query2 = """
                    SELECT SUM(数量 * 单价) FROM 收发存实时明细表
                    WHERE YEAR(交易日期) = %s AND MONTH(交易日期) = %s AND 交易类型 = 'IN'
                """
                cursor.execute(query2, (year, month))
                result = cursor.fetchone()
                stats['material_inbound_amount'] = result[0] if result and result[0] else 0

                stats['total_inbound_amount'] = stats['mechanism_inbound_amount'] + stats['material_inbound_amount']

                cursor.close()
            except Exception as e:
                print(f"获取统计数据时发生错误: {e}")

        return stats

    def close(self):
        """关闭资源"""
        if self.app:
            self.app.quit()
            self.app = None
        if self.connection:
            self.connection.close()


class ReportAnalyzer:
    """
    报表分析器类
    分析报表数据，生成告警和建议
    """

    def __init__(self):
        pass

    def analyze(self, report_file):
        """
        分析报表文件

        参数:
            report_file: 报表文件路径

        返回:
            dict: 分析结果
        """
        result = {
            'alerts': [],
            'suggestions': []
        }

        if not os.path.exists(report_file):
            return result

        try:
            df = pd.read_excel(report_file)

            # 分析完成比例
            if '完成比例' in df.columns:
                for _, row in df.iterrows():
                    completion_rate = row.get('完成比例', 0)
                    if isinstance(completion_rate, str) and '%' in completion_rate:
                        completion_rate = float(completion_rate.replace('%', ''))

                    if completion_rate < 70:
                        result['alerts'].append(f"完成率低于70%: {row.get('使用现场', '未知')}")
                        result['suggestions'].append(f"建议催促供应商按时交货: {row.get('使用现场', '未知')}")

            # 分析库存积压
            if '库存数量' in df.columns:
                total_stock = df['库存数量'].sum()
                # 简单规则：库存过多
                if total_stock > 1000:
                    result['alerts'].append(f"库存总量较高: {total_stock}")
                    result['suggestions'].append("建议检查是否有积压物料")

        except Exception as e:
            print(f"分析报表时发生错误: {e}")

        return result


def quick_generate_summary(year=None, month=None):
    """
    快速生成月度汇总

    参数:
        year: 年份
        month: 月份

    返回:
        dict: 生成结果
    """
    generator = MonthlySummaryGenerator(visible=False)
    try:
        return generator.generate_summary(year, month)
    finally:
        generator.close()