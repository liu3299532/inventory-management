import os
import pandas as pd
from typing import Optional
import mysql.connector
from mysql.connector import Error
import re  


def read_excel_files(folder_path):
    """
    # 读取指定文件夹下的所有Excel文件(.xlsx和.xls)
    # 参数:
    #   folder_path: 文件夹路径
    # 返回:
    #   excel_files: 包含所有Excel文件数据的字典，键为文件名，值为DataFrame
    """
    excel_files = {}

    # 检查文件夹是否存在
    if not os.path.exists(folder_path):
        print(f"文件夹 {folder_path} 不存在")
        return excel_files

    # 遍历文件夹中的所有文件
    for filename in os.listdir(folder_path):
        if filename.endswith((".xlsx", ".xls", ".XLSX", ".XLS")):
            file_path = os.path.join(folder_path, filename)
            # 根据扩展名选择解析引擎：.xls -> xlrd，.xlsx -> openpyxl
            _, ext = os.path.splitext(filename)
            ext = ext.lower()
            engine = "xlrd" if ext == ".xls" else "openpyxl"

            try:
                # 首选对应引擎读取
                df = pd.read_excel(
                    file_path,
                    dtype={"存货编码": "object", "数量": "str"},
                    engine=engine,
                )
                excel_files[filename] = df
                print(f"成功读取文件: {filename}")
            except ImportError as e:
                # 依赖未安装
                print(
                    f"读取文件 {filename} 时发生错误（缺少依赖）: {e}. "
                    f"请安装：.xls 需 xlrd，.xlsx 需 openpyxl"
                )
            except Exception as e:
                # 针对“伪 .xls”尝试用 openpyxl 兜底再读一次
                if ext == ".xls":
                    try:
                        df = pd.read_excel(file_path, engine="openpyxl")
                        excel_files[filename] = df
                        print(f"成功读取文件(备用引擎): {filename}")
                    except Exception as e2:
                        print(f"读取文件 {filename} 时发生错误: {str(e2)}")
                else:
                    print(f"读取文件 {filename} 时发生错误: {str(e)}")
    return excel_files


def connect_mysql_database(
    host: str,
    port: int = 3306,
    database: str = None,
    username: str = None,
    password: str = None,
) -> Optional[mysql.connector.MySQLConnection]:
    """
    简单的MySQL数据库连接函数

    这是一个独立的函数，不需要创建类的实例就能使用
    就像是一个便携工具，随时可以用

    参数：
        host (str): MySQL服务器地址
        port (int): MySQL服务器端口，默认3306
        database (str): 数据库名称
        username (str): 用户名
        password (str): 密码

    返回：
        mysql.connector.MySQLConnection: 数据库连接对象，连接失败返回None

    使用示例：
        # 连接到远程MySQL数据库
        conn = connect_mysql_database(
            host='192.168.1.100',      # 数据库服务器地址
            port=3306,                 # 端口号
            database='my_database',    # 数据库名
            username='my_user',        # 用户名
            password='my_password'     # 密码
        )

        if conn:
            print("数据库连接成功！")
            # 使用连接执行操作...
            conn.close()  # 记得关闭连接
        else:
            print("数据库连接失败！")
    """
    try:
        # 构建连接配置
        config = {
            "host": host,  # 服务器地址
            "port": port,  # 端口号
            "user": username,  # 用户名
            "password": password,  # 密码
            "charset": "utf8mb4",  # 字符编码
            "autocommit": True,  # 自动提交
            "use_unicode": True,  # 使用Unicode
        }

        # 如果指定了数据库名称，添加到配置中
        if database:
            config["database"] = database

        # 建立连接
        connection = mysql.connector.connect(**config)

        # 检查连接是否成功
        if connection.is_connected():
            print(f"成功连接到MySQL数据库服务器: {host}:{port}")
            return connection  # 返回连接对象

    except Error as e:
        # 捕获MySQL错误
        print(f"连接MySQL数据库时发生错误: {e}")
        return None  # 返回None表示连接失败
    except Exception as e:
        # 捕获其他错误
        print(f"意外错误: {e}")
        return None  # 返回None表示连接失败


def process_and_insert_data(
    folder_path: str,
    target_columns: list,
    table_name: str,
    db_columns: list,
    host: str,
    port: int = 3306,
    database: str = None,
    username: str = None,
    password: str = None,
):
    """
    读取Excel文件指定列数据并插入到MySQL数据库

    参数:
        folder_path: Excel文件所在文件夹路径
        target_columns: 需要读取的Excel列名列表
        table_name: 要插入的数据库表名
        db_columns: 对应的数据库列名列表
        host: 数据库主机地址
        port: 数据库端口
        database: 数据库名
        username: 数据库用户名
        password: 数据库密码
    """
    # 读取Excel文件
    excel_files = read_excel_files(folder_path)

    # 连接数据库
    connection = connect_mysql_database(
        host=host, port=port, database=database, username=username, password=password
    )

    if not connection:
        print("数据库连接失败，无法继续操作")
        return

    try:
        cursor = connection.cursor()

        # 遍历每个Excel文件
        for filename, df in excel_files.items():
            # 检查目标列是否都存在
            if not all(col in df.columns for col in target_columns):
                print(f"文件 {filename} 中缺少必要的列，跳过处理")
                continue

            # 只选择需要的列
            selected_data = df[target_columns]

            # 构建INSERT语句
            placeholders = ", ".join(["%s"] * len(db_columns))
            columns = ", ".join(db_columns)
            insert_query = (
                f"INSERT INTO {table_name} ({columns}) VALUES ({placeholders})"
            )

            # 将DataFrame数据转换为元组列表
            # values = [tuple(row) for row in selected_data.values]
            # 将DataFrame数据转换为元组列表,并将nan替换为None
            values = []
            for row in selected_data.values:
                # 将每一行的nan值替换为None
                processed_row = tuple(
                    None if pd.isna(value) else value for value in row
                )
                values.append(processed_row)
            # 批量插入数据
            cursor.executemany(insert_query, values)
            connection.commit()

            print(f"成功将文件 {filename} 的数据插入到数据库表 {table_name} 中")

    except Error as e:
        print(f"操作数据库时发生错误: {e}")
    finally:
        if connection.is_connected():
            cursor.close()
            connection.close()
            print("数据库连接已关闭")


def check_table_exists(
    connection: mysql.connector.MySQLConnection, table_name: str
) -> bool:
    """
    检查数据库中是否存在指定的表格

    参数:
        connection: MySQL数据库连接对象
        table_name: 要检查的表格名称

    返回:
        bool: 表格存在返回True，不存在返回False
    """
    try:
        # 获取游标
        cursor = connection.cursor()

        # 获取当前数据库名称
        cursor.execute("SELECT DATABASE()")
        database_name = cursor.fetchone()[0]

        if not database_name:
            return False

        # 查询information_schema.tables检查表是否存在
        query = """
            SELECT COUNT(*)
            FROM information_schema.tables 
            WHERE table_schema = %s 
            AND table_name = %s
        """
        cursor.execute(query, (database_name, table_name))

        # 获取结果
        result = cursor.fetchone()[0]

        exists = bool(result)

        return exists

    except Error as e:
        print(f"检查表格时发生错误: {e}")
        return False
    finally:
        if "cursor" in locals():
            cursor.close()


def create_table_sql(table_name: str) -> str:
    """
    生成辅料创建表的SQL语句

    参数:
        table_name: 表名
    返回:
        str: 创建表的SQL语句
    """
    sql = f"""
    CREATE TABLE `{table_name}` (
        `id` INT AUTO_INCREMENT PRIMARY KEY COMMENT '自增主键ID',
        `现场辅料库存表_存货编码` VARCHAR(50) NOT NULL COMMENT '存货编码',
        `单位` VARCHAR(2) NOT NULL COMMENT '单位', 
        `数量` DECIMAL(10,2) NOT NULL COMMENT '数量',
        `计划月份` VARCHAR(20) COMMENT '计划月份',
        `使用厂家` VARCHAR(30) COMMENT '使用厂家',
        `送货厂家` VARCHAR(20) COMMENT '送货厂家',
        `入库单价` DECIMAL(12,4) DEFAULT 0.0000 COMMENT '入库单价',
        `入库金额` DECIMAL(15,4) 
            GENERATED ALWAYS AS (`数量` * `入库单价`) STORED 
            COMMENT '入库金额 = 数量 × 入库单价',
        `出库单价` DECIMAL(12,4) DEFAULT 0.0000 COMMENT '出库单价',
        `出库金额` DECIMAL(15,4) 
            GENERATED ALWAYS AS (`数量` * `出库单价`) STORED 
            COMMENT '出库金额 = 数量 × 出库单价',
        
        `库存数量` DECIMAL(15,4) DEFAULT 0.0000 COMMENT '实时库存数量',
        `库存单价` DECIMAL(12,4) DEFAULT 0.0000 COMMENT '加权平均库存单价',
        `库存金额` DECIMAL(15,4) DEFAULT 0.0000 COMMENT '实时库存金额',
        `备注` VARCHAR(1000) COMMENT '备注',
        `更新时间` TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP COMMENT '更新时间',
        FOREIGN KEY (`现场辅料库存表_存货编码`) REFERENCES 现场辅料库存表 (`存货编码`),
        
        INDEX `idx_存货编码` (`现场辅料库存表_存货编码`),
        INDEX `idx_更新时间` (`更新时间`),
        INDEX `idx_存货编码_时间` (`现场辅料库存表_存货编码`, `更新时间`)
    ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci COMMENT='存货实时库存表';
    """
    return sql


def jgcreate_table_sql(table_name: str) -> str:
    """
    生成机构创建表的SQL语句

    参数:
        table_name: 表名
    返回:
        str: 创建表的SQL语句
    """
    sql = f"""
    CREATE TABLE `{table_name}` (
        `id` INT AUTO_INCREMENT PRIMARY KEY COMMENT '自增主键ID',
        `机构库存表_存货编码` VARCHAR(50) NOT NULL COMMENT '存货编码',
        `单位` VARCHAR(2) NOT NULL COMMENT '单位', 
        `数量` DECIMAL(10,2) NOT NULL COMMENT '数量',
        `计划月份` VARCHAR(20) COMMENT '计划月份',
        `使用厂家` VARCHAR(30) COMMENT '使用厂家',
        `送货厂家` VARCHAR(20) COMMENT '送货厂家',
        `入库单价` DECIMAL(12,4) DEFAULT 0.0000 COMMENT '入库单价',
        `入库金额` DECIMAL(15,4) 
            GENERATED ALWAYS AS (`数量` * `入库单价`) STORED 
            COMMENT '入库金额 = 数量 × 入库单价',
        `出库单价` DECIMAL(12,4) DEFAULT 0.0000 COMMENT '出库单价',
        `出库金额` DECIMAL(15,4) 
            GENERATED ALWAYS AS (`数量` * `出库单价`) STORED 
            COMMENT '出库金额 = 数量 × 出库单价',
        
        `库存数量` DECIMAL(15,4) DEFAULT 0.0000 COMMENT '实时库存数量',
        `库存单价` DECIMAL(12,4) DEFAULT 0.0000 COMMENT '加权平均库存单价',
        `库存金额` DECIMAL(15,4) DEFAULT 0.0000 COMMENT '实时库存金额',
        `备注` VARCHAR(1000) COMMENT '备注',
        `更新时间` TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP COMMENT '更新时间',
        FOREIGN KEY (`机构库存表_存货编码`) REFERENCES 机构库存表 (`存货编码`),
        
        INDEX `idx_存货编码` (`机构库存表_存货编码`),
        INDEX `idx_更新时间` (`更新时间`),
        INDEX `idx_存货编码_时间` (`机构库存表_存货编码`, `更新时间`)
    ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci COMMENT='存货实时库存表';
    """
    return sql


def create_trigger_sql(table_name: str) -> str:
    """
    生成辅料创建触发器的SQL语句

    参数:
        table_name: 表名
    返回:
        str: 创建触发器的SQL语句
    """
    sql = f"""
    CREATE TRIGGER before_{table_name}_insert
    BEFORE INSERT ON `{table_name}`
    FOR EACH ROW
    BEGIN
        DECLARE 当前库存数量 DECIMAL(15,4) DEFAULT 0;
        DECLARE 当前库存单价 DECIMAL(15,4) DEFAULT 0;
        DECLARE 当前库存金额 DECIMAL(15,4) DEFAULT 0;
        
        SELECT `库存数量`, `库存单价`, `库存金额` 
        INTO 当前库存数量, 当前库存单价, 当前库存金额
        FROM `{table_name}`
        WHERE `现场辅料库存表_存货编码` = NEW.`现场辅料库存表_存货编码`
        ORDER BY id DESC
        LIMIT 1;
        
        SET NEW.`库存数量` = COALESCE(当前库存数量, 0) + 
            (NEW.`数量` * CASE WHEN NEW.`入库单价` > 0 THEN 1 ELSE -1 END);
        
        SET NEW.`库存金额` = COALESCE(当前库存金额, 0) + 
            (NEW.`数量` * CASE 
                WHEN NEW.`入库单价` > 0 THEN NEW.`入库单价`
                ELSE -NEW.`出库单价`
            END);
        
        IF NEW.`入库单价` > 0 THEN
            IF COALESCE(当前库存数量, 0) > 0 THEN
                SET NEW.`库存单价` = (当前库存金额 + (NEW.`数量` * NEW.`入库单价`)) / 
                                     (当前库存数量 + NEW.`数量`);
            ELSE
                SET NEW.`库存单价` = NEW.`入库单价`;
            END IF;
        ELSE
            SET NEW.`库存单价` = COALESCE(当前库存单价, 0);
        END IF;
    END;
    """
    return sql


def jgcreate_trigger_sql(table_name: str) -> str:
    """
    生成机构创建触发器的SQL语句

    参数:
        table_name: 表名
    返回:
        str: 创建触发器的SQL语句
    """
    sql = f"""
    CREATE TRIGGER before_{table_name}_insert
    BEFORE INSERT ON `{table_name}`
    FOR EACH ROW
    BEGIN
        DECLARE 当前库存数量 DECIMAL(15,4) DEFAULT 0;
        DECLARE 当前库存单价 DECIMAL(15,4) DEFAULT 0;
        DECLARE 当前库存金额 DECIMAL(15,4) DEFAULT 0;
        
        SELECT `库存数量`, `库存单价`, `库存金额` 
        INTO 当前库存数量, 当前库存单价, 当前库存金额
        FROM `{table_name}`
        WHERE `机构库存表_存货编码` = NEW.`机构库存表_存货编码`
        ORDER BY id DESC
        LIMIT 1;
        
        SET NEW.`库存数量` = COALESCE(当前库存数量, 0) + 
            (NEW.`数量` * CASE WHEN NEW.`入库单价` > 0 THEN 1 ELSE -1 END);
        
        SET NEW.`库存金额` = COALESCE(当前库存金额, 0) + 
            (NEW.`数量` * CASE 
                WHEN NEW.`入库单价` > 0 THEN NEW.`入库单价`
                ELSE -NEW.`出库单价`
            END);
        
        IF NEW.`入库单价` > 0 THEN
            IF COALESCE(当前库存数量, 0) > 0 THEN
                SET NEW.`库存单价` = (当前库存金额 + (NEW.`数量` * NEW.`入库单价`)) / 
                                     (当前库存数量 + NEW.`数量`);
            ELSE
                SET NEW.`库存单价` = NEW.`入库单价`;
            END IF;
        ELSE
            SET NEW.`库存单价` = COALESCE(当前库存单价, 0);
        END IF;
    END;
    """
    return sql


def jgcreate_table_and_trigger(
    connection: mysql.connector.MySQLConnection, table_name: str
) -> bool:
    """
    创建表和对应的触发器

    参数:
        connection: 数据库连接
        table_name: 表名
    返回:
        bool: 创建成功返回True，失败返回False
    """
    try:
        cursor = connection.cursor()

        # 创建表
        create_table = jgcreate_table_sql(table_name)
        cursor.execute(create_table)

        # 创建触发器
        create_trigger = jgcreate_trigger_sql(table_name)
        cursor.execute(create_trigger)

        connection.commit()
        print(f"成功创建表和触发器: {table_name}")
        return True

    except Error as e:
        print(f"创建表和触发器时发生错误: {e}")
        return False
    finally:
        if "cursor" in locals():
            cursor.close()


def create_table_and_trigger(
    connection: mysql.connector.MySQLConnection, table_name: str
) -> bool:
    """
    创建表和对应的触发器

    参数:
        connection: 数据库连接
        table_name: 表名
    返回:
        bool: 创建成功返回True，失败返回False
    """
    try:
        cursor = connection.cursor()

        # 创建表
        create_table = create_table_sql(table_name)
        cursor.execute(create_table)

        # 创建触发器
        create_trigger = create_trigger_sql(table_name)
        cursor.execute(create_trigger)

        connection.commit()
        print(f"成功创建表和触发器: {table_name}")
        return True

    except Error as e:
        print(f"创建表和触发器时发生错误: {e}")
        return False
    finally:
        if "cursor" in locals():
            cursor.close()


def replace_nan_with_none(tup):
    """
    使用 pandas.isna() 检测 NaN，替换为 None
    最通用，支持各种 NaN 表示方式
    """
    result = []
    for item in tup:
        if pd.isna(item):
            result.append(None)
        else:
            result.append(item)
    return tuple(result)


def column_contains_string(
    connection: mysql.connector.MySQLConnection,
    table_name: str,
    column_name: str,
    substring: str,
    case_sensitive: bool = False,
    use_like: bool = True,
) -> bool:
    """
    检查指定表的指定列中是否存在包含给定子串的行。

    参数:
        connection: 已打开的 mysql.connector 连接对象
        table_name: 表名（仅允许字母、数字、下划线，防止注入）
        column_name: 列名（仅允许字母、数字、下划线）
        substring: 要查找的子串
        case_sensitive: 是否区分大小写（默认不区分）
        use_like: 使用 LIKE (支持通配符) 或 INSTR (更直观且可参数化)

    返回:
        bool: 如果存在至少一行匹配则返回 True，否则返回 False

    注意:
        1) 本函数对表名/列名做简单校验以降低注入风险，但仍应保证传入值来自可信来源或白名单。
        2) 使用参数化占位符传递子串，避免注入。
    """
    # 基本校验：只允许字母数字和下划线的表名与列名
    import re

    # if not re.match(r"^[0-9A-Za-z_]+$", table_name):
    #     raise ValueError("不合法的表名")
    # if not re.match(r"^[0-9A-Za-z_]+$", column_name):
    #     raise ValueError("不合法的列名")

    cursor = connection.cursor()
    try:
        # 选择使用 LIKE 还是 INSTR
        if use_like:
            # 构造 LIKE 模式
            pattern = f"%{substring}%"
            if case_sensitive:
                # 使用 BINARY 强制大小写敏感比较
                query = f"SELECT 1 FROM `{table_name}` WHERE BINARY `{column_name}` LIKE %s LIMIT 1"
            else:
                query = f"SELECT 1 FROM `{table_name}` WHERE `{column_name}` LIKE %s LIMIT 1"
            cursor.execute(query, (pattern,))
        else:
            # INSTR 返回 >0 表示包含，使用参数化
            if case_sensitive:
                query = f"SELECT 1 FROM `{table_name}` WHERE INSTR(BINARY `{column_name}`, %s) > 0 LIMIT 1"
            else:
                query = f"SELECT 1 FROM `{table_name}` WHERE INSTR(`{column_name}`, %s) > 0 LIMIT 1"
            cursor.execute(query, (substring,))

        return cursor.fetchone() is not None
    finally:
        cursor.close()


def insert_data_to_table(
    connection: mysql.connector.MySQLConnection, table_name: str, data: dict, db_columns
) -> bool:
    """
    将数据插入到指定表中

    参数:
        connection: 数据库连接
        table_name: 表名
        data: 要插入的数据字典
        db_columns: 对应的数据库列名列表
    返回:
        bool: 插入成功返回True，失败返回False
    """
    try:
        cursor = connection.cursor()

        placeholders = ", ".join(["%s"] * len(db_columns))
        columns = ", ".join(f"`{col}`" for col in db_columns)

        sql = f"""
        INSERT INTO `{table_name}` 
        ({columns}) VALUES ({placeholders})
        """
        cursor.execute(sql, data)
        connection.commit()
        print(f"成功插入数据到表: {table_name}")
        return True

    except Error as e:
        print(f"插入数据时发生错误: {e}")
        return False
    finally:
        if "cursor" in locals():
            cursor.close()


def process_excel_data(folder_path: str, connection: mysql.connector.MySQLConnection):
    """
    入库处理Excel数据并创建相应的表

    参数:
        folder_path: Excel文件所在文件夹路径
        connection: 数据库连接
    """
    # 读取Excel文件
    excel_files = read_excel_files(folder_path)

    db_columns = [
        "现场辅料库存表_存货编码",
        "单位",
        "数量",
        "入库单价",
    ]

    # 遍历每个Excel文件
    for filename, df in excel_files.items():
        # 遍历每行数据
        # 删除结存单价中的"，"字符
        df["结存单价"] = df["结存单价"].astype(str).str.replace(",", "")
        df["结存数量"] = df["结存数量"].astype(str).str.replace(",", "")
        # 遍历每行数据
        for _, row in df.iterrows():
            # 获取存货编码
            stock_code = str(row["存货编码"])
            if stock_code == '合计':
                continue
            # 检查表是否存在
            if not check_table_exists(connection, stock_code):
                # 创建表和触发器
                if create_table_and_trigger(connection, stock_code):
                    # 插入数据
                    data = (
                        row["存货编码"],
                        row["存货单位"],
                        row["结存数量"],
                        row["结存单价"],
                    )
                    insert_data_to_table(connection, stock_code, data, db_columns)
            else:
                # 表已存在，直接插入数据
                data = (
                    row["存货编码"],
                    row["存货单位"],
                    row["结存数量"],
                    row["结存单价"],
                )
                insert_data_to_table(connection, stock_code, data, db_columns)


def find_stock_code(connection: mysql.connector.MySQLConnection, table_name: str, search_string: str) -> bool:
    """
    查找指定表格中的存货编码列是否包含指定字符串。

    参数：
        connection: MySQL数据库连接对象
        table_name: 要查询的表格名称
        search_string: 要查找的字符串

    返回：
        bool: 如果找到匹配的存货编码返回True，否则返回False。
    """
    try:
        cursor = connection.cursor()

        # 构建查询语句
        query = f"SELECT COUNT(*) FROM `{table_name}` WHERE `存货编码` = %s"
        cursor.execute(query, (search_string,))

        # 获取查询结果
        result = cursor.fetchone()
        if result and result[0] > 0:
            return True
        return False

    except Error as e:
        print(f"查询表格时发生错误: {e}")
        return False

    finally:
        if 'cursor' in locals():
            cursor.close()


def mand1(folder_path: str, connection: mysql.connector.MySQLConnection):

    """
    处理Excel数据并创建相应的表(导入初始化数据)

    参数:
        folder_path: Excel文件所在文件夹路径
        connection: 数据库连接
    """
    # 读取Excel文件
    excel_files = read_excel_files(folder_path)
    db_columns1 = [
        "现场辅料库存表_存货编码",
        "单位",
        "数量",
        "入库单价"
    ]
    db_columns2 = [
        "存货编码",
        "存货名称",
        "存货规格"
    ]
    for filename, df in excel_files.items():
        df["结存单价"] = df["结存单价"].astype(str).str.replace(",", "")
        df["结存数量"] = df["结存数量"].astype(str).str.replace(",", "")
        # 遍历每行数据
        for _, row in df.iterrows():
            # 获取存货编码
            stock_code = str(row["存货编码"])
            # 检查存货编码是否为'合计'，是则跳过
            if stock_code == '合计':
                continue
            if not find_stock_code(connection, '现场辅料库存表', stock_code):
                data2 = (
                    row["存货编码"],
                    row["存货名称"],
                    row["存货规格"]
                )
                data2 = replace_nan_with_none(data2)
                insert_data_to_table(connection, '现场辅料库存表', data2, db_columns2)
                print(f'已加入新现场辅料编码数据{stock_code}')

            # 检查表是否存在
            if not check_table_exists(connection, stock_code):
                # 创建表和触发器
                if create_table_and_trigger(connection, stock_code):
                    # 插入数据
                    data1 = (
                        row["存货编码"],
                        row["存货单位"],
                        row["结存数量"],
                        row["结存单价"]
                    )
                    insert_data_to_table(connection, stock_code, data1, db_columns1)
            else:
                # 表已存在，直接插入数据
                data = (
                    row["存货编码"],
                    row["存货单位"],
                    row["结存数量"],
                    row["结存单价"],
                )
                insert_data_to_table(connection, stock_code, data, db_columns1)


def extract_and_format_month(text):
    """
    提取字符串中的月份（1-12月），并格式化为YYYY-MM格式（年份使用当前年份）
    
    参数:
        text: 要处理的字符串
        
    返回:
        字典，包含'prefix'（月份前的内容）和'formatted_month'（格式化后的年月），如果没有匹配则返回None
    """

    # 正则表达式模式：捕获前缀、月份、以及月份后的剩余内容（后缀）
    # 例："库存在8月有变动备注" -> prefix='', month=8, suffix='有变动备注'
    pattern = r'^(?P<prefix>.*?)(?P<month>1[0-2]|[1-9])月(?P<suffix>.*)$'

    match = re.match(pattern, text)
    if match:
        prefix = match.group('prefix').strip()
        month = int(match.group('month'))  # 转换为整数以便返回
        if month == "":
            month = None
        else:
            formatted_month = f"{month:02d}月计划"
        suffix = match.group('suffix').strip()
        if suffix == "":
            suffix = None



        return {
            'prefix': prefix,
            'formatted_month': formatted_month,
            'suffix': suffix
        }

    return text