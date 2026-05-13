import Main_function_set as mfs

folder_path = r".\1"  # Excel文件夹路径

connection = mfs.connect_mysql_database(
    host="rm-cn-pj64fer920004qto.rwlb.rds.aliyuncs.com",
    port=3306,
    database="mydb",
    username="mydb",
    password="Yy9191987!",
)
# connection = mfs.connect_mysql_database(
#     host="127.0.0.1",
#     port=3306,
#     database="mydb",
#     username="root",
#     password="Yy9191987!",
# )

excel_files = mfs.read_excel_files(folder_path)
for filename, df in excel_files.items():
    # 去除千分位逗号，并将数值列安全转换为数值（无法转换的设为 NaN）
    df["入库数量"] = df["入库数量"].astype(str).str.replace(",", "")
    df["出库数量"] = df["出库数量"].astype(str).str.replace(",", "")
    df["入库单价"] = df["入库单价"].astype(str).str.replace(",", "")
    df["出库单价"] = df["出库单价"].astype(str).str.replace(",", "")

    # 尝试将清洗后的字符串转换为数值，失败则为 NaN
    import pandas as pd
    for col in ["入库数量", "出库数量", "入库单价", "出库单价"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")

    # 判断入库数量是否为空
    for _, row in df.iterrows():
        # 获取存货编码
        stock_code = str(row["存货编码"])
        # 如果主档不存在则插入
        if not mfs.find_stock_code(connection, "现场辅料库存表", stock_code):
            data2 = (
                row["存货编码"],
                row["存货名称"],
                row["规格型号"]
            )
            db_columns3 = [
                "存货编码",
                "存货名称",
                "存货规格"
            ]
            data2 = mfs.replace_nan_with_none(data2)
            mfs.insert_data_to_table(connection, "现场辅料库存表", data2, db_columns3)


        
        # 判断入库数量是否为空
        # 入库数量为空（或 NaN）视为出库记录路径
        if pd.isna(row["入库数量"]):
            # 检查表是否存在
            if not mfs.check_table_exists(connection, stock_code):
                # 创建表和触发器
                if mfs.create_table_and_trigger(connection, stock_code):
                    # 插入数据
                    data = (
                        row["存货编码"],
                        row["主计量单位"],
                        row["部门"],
                        row["出库数量"],
                        row["出库单价"],
                    )
                    db_columns = [
                        "现场辅料库存表_存货编码",
                        "单位",
                        "使用厂家",
                        "数量",
                        "出库单价"
                    ]
                    data = mfs.replace_nan_with_none(data)
                    mfs.insert_data_to_table(connection, stock_code, data, db_columns)
            else:
            # 表已存在，直接插入数据
                data = (
                    row["存货编码"],
                    row["主计量单位"],
                    row["部门"],
                    row["出库数量"],
                    row["出库单价"],
                )
                db_columns = [
                    "现场辅料库存表_存货编码",
                    "单位",
                    "使用厂家",
                    "数量",
                    "出库单价"
                ]
                data = mfs.replace_nan_with_none(data)
                mfs.insert_data_to_table(connection, stock_code, data, db_columns)
                
        else:
            # stock_code = str(row["存货编码"])
            # 检查表是否存在
            if not mfs.check_table_exists(connection, stock_code):
                # 创建表和触发器
                if mfs.create_table_and_trigger(connection, stock_code):
                    # 插入数据
                    data = (
                        row["存货编码"],
                        row["主计量单位"],
                        row["供货单位"],
                        row["入库数量"],
                        row["入库单价"],
                    )
                    db_columns = [
                        "现场辅料库存表_存货编码",
                        "单位",
                        "送货厂家",
                        "数量",
                        "入库单价"
                    ]
                    data = mfs.replace_nan_with_none(data)
                    mfs.insert_data_to_table(connection, stock_code, data, db_columns)
            else:
            # 表已存在，直接插入数据
                data = (
                    row["存货编码"],
                    row["主计量单位"],
                    row["供货单位"],
                    row["入库数量"],
                    row["入库单价"],
                )
                db_columns = [
                    "现场辅料库存表_存货编码",
                    "单位",
                    "送货厂家",
                    "数量",
                    "入库单价"
                ]
                data = mfs.replace_nan_with_none(data)
                mfs.insert_data_to_table(connection, stock_code, data, db_columns)