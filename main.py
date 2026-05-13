"""
库存管理系统 - 主入口

提供交互式菜单，可选择不同的功能模块进行操作
"""

import sys
import os

# 添加 Main_function_set 模块路径
sys.path.append(r'd:\新加卷\sjksj')

from config import FILE_PATHS
from modules import (
    PlanImporter,
    MaterialInbound,
    MechanismInbound,
    DeliveryProcessor,
    MonthlySummaryGenerator,
    ReportAnalyzer,
    quick_import_plan,
    batch_import_plans,
    quick_inbound_material,
    quick_delivery,
    quick_generate_summary,
)


def print_header():
    """打印系统标题"""
    print("=" * 60)
    print("          库存管理系统 - 主菜单")
    print("=" * 60)


def print_menu():
    """打印功能菜单"""
    print("\n请选择操作：")
    print("-" * 40)
    print("  步骤一：月计划入台账")
    print("    1. 材料计划导入")
    print("    2. 机构计划导入")
    print("    3. 同时导入两者")
    print()
    print("  步骤二：到货入库")
    print("    4. 材料采购订单入库")
    print("    5. 机构自制件入库（OCR）")
    print("    6. 机构外委件入库")
    print()
    print("  步骤三：发货")
    print("    7. 机构发货")
    print("    8. 材料发货")
    print("    9. 领用单处理（OCR）")
    print()
    print("  步骤四：月度报告")
    print("    10. 生成月度汇总报表")
    print()
    print("  其他")
    print("    11. 数据库查询")
    print("    12. 系统信息")
    print("    0. 退出系统")
    print("-" * 40)


def get_input(prompt, default=None):
    """获取用户输入"""
    if default:
        user_input = input(f"{prompt} (默认: {default}): ").strip()
        return user_input if user_input else default
    else:
        return input(f"{prompt}: ").strip()


def option_material_plan_import():
    """材料计划导入"""
    print("\n=== 材料计划导入 ===")
    file_path = get_input("请输入材料计划文件路径")
    if not file_path:
        print("文件路径不能为空")
        return

    if not os.path.exists(file_path):
        print(f"文件不存在: {file_path}")
        return

    result = quick_import_plan(file_path, 'material')
    print(f"\n导入结果: {result}")


def option_mechanism_plan_import():
    """机构计划导入"""
    print("\n=== 机构计划导入 ===")
    file_path = get_input("请输入机构计划文件路径")
    if not file_path:
        print("文件路径不能为空")
        return

    if not os.path.exists(file_path):
        print(f"文件不存在: {file_path}")
        return

    result = quick_import_plan(file_path, 'mechanism')
    print(f"\n导入结果: {result}")


def option_both_plan_import():
    """同时导入材料和机构计划"""
    print("\n=== 同时导入计划和机构 ===")
    material_file = get_input("请输入材料计划文件路径")
    if not material_file or not os.path.exists(material_file):
        print(f"材料计划文件不存在: {material_file}")
        return

    mechanism_file = get_input("请输入机构计划文件路径")
    if not mechanism_file or not os.path.exists(mechanism_file):
        print(f"机构计划文件不存在: {mechanism_file}")
        return

    result = batch_import_plans(material_file, mechanism_file)
    print(f"\n导入结果: {result}")


def option_material_inbound():
    """材料采购订单入库"""
    print("\n=== 材料采购订单入库 ===")
    file_path = get_input("请输入采购订单文件路径")
    if not file_path:
        print("文件路径不能为空")
        return

    if not os.path.exists(file_path):
        print(f"文件不存在: {file_path}")
        return

    result = quick_inbound_material(file_path)
    print(f"\n处理结果: {result}")


def option_mechanism_self_made():
    """机构自制件入库（OCR）"""
    print("\n=== 机构自制件入库（OCR） ===")
    print("注意：OCR功能待实现")
    image_path = get_input("请输入入库单图片路径")
    if not image_path:
        print("图片路径不能为空")
        return

    if not os.path.exists(image_path):
        print(f"文件不存在: {image_path}")
        return

    from modules.inbound import quick_inbound_mechanism_image
    result = quick_inbound_mechanism_image(image_path)
    print(f"\n处理结果: {result}")


def option_mechanism_outsourced():
    """机构外委件入库"""
    print("\n=== 机构外委件入库 ===")
    file_path = get_input("请输入外委采购订单文件路径")
    if not file_path:
        print("文件路径不能为空")
        return

    if not os.path.exists(file_path):
        print(f"文件不存在: {file_path}")
        return

    inbound = MechanismInbound(visible=False)
    try:
        result = inbound.process_outsourced_order(file_path)
        print(f"\n处理结果: {result}")
    finally:
        inbound.close()


def option_mechanism_delivery():
    """机构发货"""
    print("\n=== 机构发货 ===")
    factory_name = get_input("请输入发货厂家名称")
    if not factory_name:
        print("厂家名称不能为空")
        return

    result = quick_delivery(factory_name, 'mechanism')
    print(f"\n发货结果: {result}")


def option_material_delivery():
    """材料发货"""
    print("\n=== 材料发货 ===")
    factory_name = get_input("请输入发货厂家名称")
    if not factory_name:
        print("厂家名称不能为空")
        return

    result = quick_delivery(factory_name, 'material')
    print(f"\n发货结果: {result}")


def option_requisition():
    """领用单处理（OCR）"""
    print("\n=== 领用单处理（OCR） ===")
    print("注意：OCR功能待实现")
    image_path = get_input("请输入领用单图片路径")
    if not image_path:
        print("图片路径不能为空")
        return

    if not os.path.exists(image_path):
        print(f"文件不存在: {image_path}")
        return

    from modules.outbound import RequisitionProcessor
    processor = RequisitionProcessor()
    try:
        result = processor.process_requisition_image(image_path)
        print(f"\n处理结果: {result}")
    finally:
        processor.close()


def option_monthly_summary():
    """生成月度汇总报表"""
    print("\n=== 生成月度汇总报表 ===")

    import datetime
    today = datetime.date.today()

    year = get_input("请输入年份", str(today.year))
    month = get_input("请输入月份", str(today.month))

    try:
        year = int(year)
        month = int(month)
    except ValueError:
        print("年份或月份格式错误")
        return

    result = quick_generate_summary(year, month)
    print(f"\n生成结果: {result}")


def option_database_query():
    """数据库查询"""
    print("\n=== 数据库查询 ===")
    print("查询功能待实现...")
    # TODO: 实现数据库查询功能


def option_system_info():
    """系统信息"""
    print("\n=== 系统信息 ===")
    print(f"当前目录: {os.getcwd()}")
    print(f"配置文件路径: {os.path.abspath('config.py')}")
    print("\n涉及的文件:")
    for key, value in FILE_PATHS.items():
        print(f"  {key}: {value}")


def main():
    """主函数"""
    while True:
        print_header()
        print_menu()

        choice = get_input("请选择操作")

        if choice == '0':
            print("\n感谢使用，再见！")
            break
        elif choice == '1':
            option_material_plan_import()
        elif choice == '2':
            option_mechanism_plan_import()
        elif choice == '3':
            option_both_plan_import()
        elif choice == '4':
            option_material_inbound()
        elif choice == '5':
            option_mechanism_self_made()
        elif choice == '6':
            option_mechanism_outsourced()
        elif choice == '7':
            option_mechanism_delivery()
        elif choice == '8':
            option_material_delivery()
        elif choice == '9':
            option_requisition()
        elif choice == '10':
            option_monthly_summary()
        elif choice == '11':
            option_database_query()
        elif choice == '12':
            option_system_info()
        else:
            print("\n无效的选择，请重新输入")


if __name__ == "__main__":
    main()