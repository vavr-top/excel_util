import os
import pandas as pd
import pymysql
from sqlalchemy import create_engine
from datetime import datetime

def excel_to_mysql(excel_path, mysql_config, db_name):
    """
    将Excel导入MySQL，表名格式：Excel文件名-Sheet名
    :param excel_path: Excel文件路径（如：/data/test.xlsx）
    :param mysql_config: MySQL配置（字典：host/user/password/port）
    :param db_name: 目标数据库名
    """
    # 1. 初始化MySQL连接
    host = mysql_config['host']
    user = mysql_config['user']
    password = mysql_config['password']
    port = mysql_config.get('port', 3306)
    
    # 创建SQLAlchemy引擎（支持批量插入）
    engine = create_engine(
        f'mysql+pymysql://{user}:{password}@{host}:{port}/{db_name}?charset=utf8mb4'
    )
    
    # 2. 获取Excel文件名（不含后缀）
    excel_filename = os.path.basename(excel_path).split('.')[0]
    
    # 3. 读取Excel所有Sheet
    excel_file = pd.ExcelFile(excel_path)
    sheet_names = excel_file.sheet_names
    print(f"发现Sheet列表：{sheet_names}")
    
    for sheet in sheet_names:
        try:
            # 4. 生成表名：文件名-Sheet名（替换特殊字符，避免MySQL报错）
            table_name = f"{excel_filename}-{sheet}".replace(' ', '_').replace('-', '_').replace('/', '_')
            print(f"\n开始处理Sheet [{sheet}] → 表名 [{table_name}]")
            
            # 5. 读取Sheet数据（跳过空行，处理表头）
            df = pd.read_excel(
                excel_path,
                sheet_name=sheet,
                header=0,  # 第一行作为表头
                skip_blank_lines=True,
                na_filter=True  # 将空值转为NaN
            )
            
            # 处理空表头（避免字段名为空）
            df.columns = [f"col_{i}" if pd.isna(col) else str(col).replace(' ', '_') for i, col in enumerate(df.columns)]
            
            # 处理空值（MySQL不支持NaN，转为空字符串）
            df = df.fillna('')
            
            # 6. 数据类型适配（避免插入失败）
            for col in df.columns:
                # 日期类型转换
                if df[col].dtype == 'datetime64[ns]':
                    df[col] = df[col].dt.strftime('%Y-%m-%d %H:%M:%S')
                # 数值类型转字符串（避免科学计数法）
                elif df[col].dtype in ['int64', 'float64']:
                    df[col] = df[col].astype(str).replace('nan', '')
            
            # 7. 导入MySQL（if_exists='replace'覆盖表，'append'追加，'fail'存在则报错）
            df.to_sql(
                name=table_name,
                con=engine,
                if_exists='replace',
                index=False,  # 不导入DataFrame的索引列
                chunksize=1000  # 分批插入，避免大数据量超时
            )
            
            print(f"✅ Sheet [{sheet}] 导入成功，共 {len(df)} 行数据")
            
        except Exception as e:
            print(f"❌ Sheet [{sheet}] 导入失败：{str(e)}")
            continue

# -------------------------- 配置参数 --------------------------
if __name__ == '__main__':
    # 1. Excel文件路径（绝对路径/相对路径）
    EXCEL_PATH = "D:\\黄岛民政\\2025助餐补贴"  # 替换为你的Excel文件路径
    
    # 2. MySQL连接配置
    MYSQL_CONFIG = {
        "host": "172.23.226.192",    # MySQL地址（本地填localhost）
        "user": "root",         # MySQL用户名
        "password": "qwer1234",   # MySQL密码
        "port": 3306            # MySQL端口（默认3306）
    }
    
    # 3. 目标数据库名（需提前创建）
    DB_NAME = "25zhucanbuzhu"  # 替换为你的数据库名
    
    # 执行导入
    excel_to_mysql(EXCEL_PATH, MYSQL_CONFIG, DB_NAME)