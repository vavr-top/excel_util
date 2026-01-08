# excel_to_mysql_enhanced.py
import logging
import traceback
from datetime import datetime

class EnhancedExcelToMySQLImporter(ExcelToMySQLImporter):
    """增强版Excel导入工具（带日志和错误处理）"""
    
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.setup_logging()
        self.stats = {
            'files_processed': 0,
            'tables_created': 0,
            'rows_inserted': 0,
            'errors': 0
        }
    
    def setup_logging(self):
        """设置日志"""
        log_dir = 'logs'
        os.makedirs(log_dir, exist_ok=True)
        
        log_file = os.path.join(log_dir, f'import_{datetime.now().strftime("%Y%m%d_%H%M%S")}.log')
        
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s',
            handlers=[
                logging.FileHandler(log_file, encoding='utf-8'),
                logging.StreamHandler()
            ]
        )
        self.logger = logging.getLogger(__name__)
    
    def import_excel(self, excel_path: str, create_tables: bool = True) -> Dict[str, bool]:
        """
        导入Excel文件到MySQL（增强版）
        """
        self.logger.info(f"开始导入文件: {excel_path}")
        
        try:
            # 建立连接
            self.connect()
            
            # 获取Excel文件名
            base_name = os.path.splitext(os.path.basename(excel_path))[0]
            base_name = re.sub(r'[^\w_]', '_', base_name)
            
            # 读取Excel文件
            sheets = self.read_excel_sheets(excel_path)
            if not sheets:
                self.logger.warning(f"文件 {excel_path} 未读取到有效数据")
                return {}
            
            results = {}
            self.stats['files_processed'] += 1
            
            # 处理每个sheet
            for sheet_name, df in sheets.items():
                table_name = self.sanitize_table_name(base_name, sheet_name)
                
                try:
                    self.logger.info(f"处理表: {table_name} (原始sheet: {sheet_name})")
                    
                    # 创建表
                    if create_tables:
                        if self.create_table(table_name, df):
                            self.stats['tables_created'] += 1
                    
                    # 插入数据
                    if self.insert_data(table_name, df):
                        self.stats['rows_inserted'] += len(df)
                        results[table_name] = True
                        self.logger.info(f"表 {table_name} 导入成功，{len(df)} 行")
                    else:
                        results[table_name] = False
                        self.stats['errors'] += 1
                        
                except Exception as e:
                    self.logger.error(f"导入表 {table_name} 失败: {str(e)}")
                    self.logger.error(traceback.format_exc())
                    results[table_name] = False
                    self.stats['errors'] += 1
            
            return results
            
        except Exception as e:
            self.logger.error(f"导入文件 {excel_path} 失败: {str(e)}")
            self.logger.error(traceback.format_exc())
            return {}
            
        finally:
            self.disconnect()
    
    def print_statistics(self):
        """打印统计信息"""
        print("\n" + "="*60)
        print("导入统计信息")
        print("="*60)
        print(f"📁 处理的文件数: {self.stats['files_processed']}")
        print(f"📋 创建的表数: {self.stats['tables_created']}")
        print(f"📊 插入的行数: {self.stats['rows_inserted']}")
        print(f"❌ 错误数: {self.stats['errors']}")
        print("="*60)