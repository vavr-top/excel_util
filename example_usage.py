# example_usage.py
from excel_to_mysql import ExcelToMySQLImporter
import glob

def example_single_file():
    """单文件导入示例"""
    # MySQL配置
    mysql_config = {
        'host': 'localhost',
        'user': 'root',
        'password': 'zhaoyk',
        'database': '25zhucanbuzhu',
        'port': 3306
    }
    
    # 创建导入器
    importer = ExcelToMySQLImporter(**mysql_config)
    
    # 导入单个Excel文件
    excel_file = "员工数据.xlsx"
    results = importer.import_excel(excel_file)
    
    print("导入完成！")

def example_batch_import():
    """批量导入示例"""
    mysql_config = {
        "host": "172.23.226.192",    # MySQL地址（本地填localhost）
        "user": "root",         # MySQL用户名
        "password": "qwer1234",   # MySQL密码
        'database': '25zhucanbuzhu'
    }
    
    importer = ExcelToMySQLImporter(**mysql_config)
    
    # 查找所有Excel文件
    excel_files = glob.glob("data/*.xlsx") + glob.glob("data/*.xls")
    
    for excel_file in excel_files:
        print(f"\n导入文件: {excel_file}")
        results = importer.import_excel(excel_file)
        
        # 打印每个表的导入结果
        for table_name, success in results.items():
            status = "成功" if success else "失败"
            print(f"  {table_name}: {status}")

def example_with_custom_table_names():
    """自定义表名示例"""
    mysql_config = {
        "host": "172.23.226.192",    # MySQL地址（本地填localhost）
        "user": "root",         # MySQL用户名
        "password": "qwer1234",   # MySQL密码
        'database': 'custom_db'
    }
    
    importer = ExcelToMySQLImporter(**mysql_config)
    
    # 手动指定表名映射
    excel_file = "销售数据.xlsx"
    
    # 读取所有sheet
    sheets = importer.read_excel_sheets(excel_file)
    
    # 自定义表名
    table_name_mapping = {
        'Sheet1': 'sales_2024_q1',
        'Sheet2': 'sales_2024_q2',
        '月度汇总': 'monthly_summary'
    }
    
    base_name = os.path.splitext(os.path.basename(excel_file))[0]
    
    for sheet_name, df in sheets.items():
        # 使用映射表名，如果没有映射则使用默认规则
        if sheet_name in table_name_mapping:
            table_name = table_name_mapping[sheet_name]
        else:
            table_name = importer.sanitize_table_name(base_name, sheet_name)
        
        print(f"导入 {sheet_name} -> {table_name}")
        
        # 创建表并插入数据
        importer.connect()
        importer.create_table(table_name, df)
        importer.insert_data(table_name, df)
        importer.disconnect()

if __name__ == "__main__":
    # 运行示例
    example_single_file()
    # example_batch_import()
    # example_with_custom_table_names()