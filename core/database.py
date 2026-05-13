"""
数据库操作模块 - MySQL数据库操作封装
"""

import mysql.connector
from mysql.connector import Error
from config import DB_CONFIG


class DatabaseManager:
    """
    数据库管理器类
    封装常用的数据库操作
    """

    def __init__(self, host=None, port=None, database=None, username=None, password=None):
        """
        初始化数据库连接

        参数:
            host: MySQL服务器地址
            port: MySQL服务器端口
            database: 数据库名称
            username: 用户名
            password: 密码
        """
        self.config = {
            'host': host or DB_CONFIG['host'],
            'port': port or DB_CONFIG['port'],
            'database': database or DB_CONFIG['database'],
            'user': username or DB_CONFIG['username'],
            'password': password or DB_CONFIG['password'],
            'charset': 'utf8mb4',
            'autocommit': True,
            'use_unicode': True,
        }
        self.connection = None
        self.cursor = None

    def connect(self):
        """
        建立数据库连接

        返回:
            MySQLConnection: 连接对象，失败返回None
        """
        try:
            self.connection = mysql.connector.connect(**self.config)
            if self.connection.is_connected():
                print(f"成功连接到MySQL数据库服务器: {self.config['host']}:{self.config['port']}")
                return self.connection
        except Error as e:
            print(f"连接MySQL数据库时发生错误: {e}")
            return None

    def close(self):
        """关闭数据库连接"""
        if self.connection and self.connection.is_connected():
            if self.cursor:
                self.cursor.close()
            self.connection.close()
            print("数据库连接已关闭")

    def check_table_exists(self, table_name):
        """
        检查数据库中是否存在指定的表

        参数:
            table_name: 表名

        返回:
            bool: 表存在返回True
        """
        try:
            cursor = self.connection.cursor()
            cursor.execute("SELECT DATABASE()")
            database_name = cursor.fetchone()[0]

            query = """
                SELECT COUNT(*)
                FROM information_schema.tables
                WHERE table_schema = %s AND table_name = %s
            """
            cursor.execute(query, (database_name, table_name))
            result = cursor.fetchone()[0]
            cursor.close()
            return bool(result)
        except Error as e:
            print(f"检查表格时发生错误: {e}")
            return False

    def find_stock_code(self, table_name, search_string):
        """
        查找指定表中是否存在指定的存货编码

        参数:
            table_name: 表名
            search_string: 存货编码

        返回:
            bool: 找到返回True
        """
        try:
            cursor = self.connection.cursor()
            query = f"SELECT COUNT(*) FROM `{table_name}` WHERE `存货编码` = %s"
            cursor.execute(query, (search_string,))
            result = cursor.fetchone()
            cursor.close()
            return result and result[0] > 0
        except Error as e:
            print(f"查询表格时发生错误: {e}")
            return False

    def insert_data(self, table_name, data, db_columns):
        """
        将数据插入到指定表中

        参数:
            table_name: 表名
            data: 数据元组
            db_columns: 列名列表

        返回:
            bool: 成功返回True
        """
        try:
            cursor = self.connection.cursor()
            placeholders = ", ".join(["%s"] * len(db_columns))
            columns = ", ".join(f"`{col}`" for col in db_columns)
            sql = f"INSERT INTO `{table_name}` ({columns}) VALUES ({placeholders})"
            cursor.execute(sql, data)
            self.connection.commit()
            print(f"成功插入数据到表: {table_name}")
            cursor.close()
            return True
        except Error as e:
            print(f"插入数据时发生错误: {e}")
            return False

    def execute_query(self, query, params=None):
        """
        执行查询语句

        参数:
            query: SQL查询语句
            params: 查询参数

        返回:
            list: 查询结果列表
        """
        try:
            cursor = self.connection.cursor()
            cursor.execute(query, params or ())
            results = cursor.fetchall()
            cursor.close()
            return results
        except Error as e:
            print(f"执行查询时发生错误: {e}")
            return []

    def execute_non_query(self, query, params=None):
        """
        执行非查询语句（INSERT/UPDATE/DELETE）

        参数:
            query: SQL语句
            params: 参数

        返回:
            bool: 成功返回True
        """
        try:
            cursor = self.connection.cursor()
            cursor.execute(query, params or ())
            self.connection.commit()
            cursor.close()
            return True
        except Error as e:
            print(f"执行语句时发生错误: {e}")
            return False

    def get_inbound_records(self, year, month):
        """
        获取指定月份的入库记录

        参数:
            year: 年份
            month: 月份

        返回:
            list: 入库记录列表
        """
        query = """
            SELECT * FROM 收发存实时明细表
            WHERE YEAR(交易日期) = %s AND MONTH(交易日期) = %s AND 交易类型 = 'IN'
        """
        return self.execute_query(query, (year, month))

    def get_outbound_records(self, year, month):
        """
        获取指定月份的出库记录

        参数:
            year: 年份
            month: 月份

        返回:
            list: 出库记录列表
        """
        query = """
            SELECT * FROM 收发存实时明细表
            WHERE YEAR(交易日期) = %s AND MONTH(交易日期) = %s AND 交易类型 = 'OUT'
        """
        return self.execute_query(query, (year, month))

    def insert_inbound_record(self, stock_code, transaction_date, supplier, quantity, unit_price):
        """
        插入入库记录到收发存实时明细表

        参数:
            stock_code: 存货编码
            transaction_date: 交易日期
            supplier: 供货单位
            quantity: 数量
            unit_price: 单价

        返回:
            bool: 成功返回True
        """
        query = """
            INSERT INTO 收发存实时明细表
            (存货编码, 交易类型, 交易日期, 供货单位, 数量, 单价)
            VALUES (%s, 'IN', %s, %s, %s, %s)
        """
        return self.execute_non_query(query, (stock_code, transaction_date, supplier, quantity, unit_price))

    def insert_outbound_record(self, stock_code, transaction_date, usage_unit, quantity, unit_price):
        """
        插入出库记录到收发存实时明细表

        参数:
            stock_code: 存货编码
            transaction_date: 交易日期
            usage_unit: 使用单位
            quantity: 数量
            unit_price: 单价

        返回:
            bool: 成功返回True
        """
        query = """
            INSERT INTO 收发存实时明细表
            (存货编码, 交易类型, 交易日期, 使用单位, 数量, 单价)
            VALUES (%s, 'OUT', %s, %s, %s, %s)
        """
        return self.execute_non_query(query, (stock_code, transaction_date, usage_unit, quantity, unit_price))


def connect_mysql_database(host=None, port=3306, database=None, username=None, password=None):
    """
    独立的数据库连接函数

    参数:
        host: MySQL服务器地址
        port: 端口
        database: 数据库名
        username: 用户名
        password: 密码

    返回:
        MySQLConnection: 连接对象
    """
    config = {
        'host': host or DB_CONFIG['host'],
        'port': port or DB_CONFIG['port'],
        'user': username or DB_CONFIG['username'],
        'password': password or DB_CONFIG['password'],
        'charset': 'utf8mb4',
        'autocommit': True,
        'use_unicode': True,
    }
    if database:
        config['database'] = database

    try:
        connection = mysql.connector.connect(**config)
        if connection.is_connected():
            return connection
    except Error as e:
        print(f"连接MySQL数据库时发生错误: {e}")
        return None