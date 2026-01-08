# config.py - 配置文件
import json
import os

class Config:
    """配置类"""
    
    def __init__(self, config_file='config.json'):
        self.config_file = config_file
        self.config = self.load_config()
    
    def load_config(self):
        """加载配置文件"""
        default_config = {
            'mysql': {
        "host": "172.23.226.192",    # MySQL地址（本地填localhost）
                'port': 3306,
        "user": "root",         # MySQL用户名
        "password": "qwer1234",   # MySQL密码
                'database': '25zhucanbuzhu',
                'charset': 'utf8mb4'
            },
            'import': {
                'batch_size': 1000,
                'create_tables': True,
                'auto_create_db': True,
                'skip_empty_sheets': True,
                'truncate_existing': False
            },
            'paths': {
                'input_dir': 'K:\Resources\weixin\xwechat_files\wxid_xmby9sspih8e22_1f8b\msg\file\2025-12\2025助餐补贴发放明细',
                'log_dir': './logs',
                'archive_dir': './archive'
            }
        }
        
        if os.path.exists(self.config_file):
            with open(self.config_file, 'r', encoding='utf-8') as f:
                user_config = json.load(f)
                # 合并配置
                self.merge_configs(default_config, user_config)
        
        return default_config
    
    def merge_configs(self, default, user):
        """合并配置"""
        for key in user:
            if key in default and isinstance(default[key], dict) and isinstance(user[key], dict):
                self.merge_configs(default[key], user[key])
            else:
                default[key] = user[key]
    
    def save_config(self):
        """保存配置到文件"""
        with open(self.config_file, 'w', encoding='utf-8') as f:
            json.dump(self.config, f, indent=2, ensure_ascii=False)
    
    @property
    def mysql_config(self):
        return self.config['mysql']
    
    @property
    def import_config(self):
        return self.config['import']
    
    @property
    def paths_config(self):
        return self.config['paths']

# config.json 示例
"""
{
  "mysql": {
    "host": "127.0.0.1",
    "port": 3306,
    "user": "data_import",
    "password": "SecurePass123",
    "database": "business_data",
    "charset": "utf8mb4"
  },
  "import": {
    "batch_size": 500,
    "create_tables": true,
    "auto_create_db": false,
    "skip_empty_sheets": true
  },
  "paths": {
    "input_dir": "/data/excel_files",
    "log_dir": "/data/logs",
    "archive_dir": "/data/archive"
  }
}
"""