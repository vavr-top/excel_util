import pandas as pd
import mysql.connector
from mysql.connector import Error
import os
import sys
from typing import List, Dict, Any
import re
from datetime import datetime
import warnings
import numpy as np
warnings.filterwarnings('ignore')

class ExcelToMySQLImporter:
    """Excel数据导入MySQL工具类"""
    
    def __init__(self, host: str, user: str, password: str, database: str, 
                 port: int = 3306, charset: str = 'utf8mb4'):
        """
        初始化MySQL连接参数
        
        Args:
            host: MySQL主机地址
            user: 用户名
            password: 密码
            database: 数据库名
            port: 端口号，默认3306
            charset: 字符集，默认utf8mb4
        """
        self.host = host
        self.user = user
        self.password = password
        self.database = database
        self.port = port
        self.charset = charset
        self.connection = None
        self.cursor = None
        
    def connect(self):
        """建立MySQL连接（若数据库不存在则自动创建）"""
        try:
            # 先尝试连接到 MySQL 实例（不指定数据库），以便可以创建数据库
            self.connection = mysql.connector.connect(
                host=self.host,
                user=self.user,
                password=self.password,
                port=self.port,
                charset=self.charset
            )
            self.cursor = self.connection.cursor()

            # 创建数据库（如果不存在）并切换到该数据库
            try:
                self.cursor.execute(f"CREATE DATABASE IF NOT EXISTS `{self.database}` DEFAULT CHARACTER SET {self.charset} COLLATE {self.charset}_unicode_ci;")
                self.cursor.execute(f"USE `{self.database}`;")
                self.connection.commit()
                print(f"✅ 成功连接到MySQL，并确保数据库存在: {self.database}")
            except Error as e:
                print(f"❌ 创建或使用数据库 {self.database} 失败: {e}")
                self.disconnect()
                sys.exit(1)

        except Error as e:
            print(f"❌ 连接MySQL失败: {e}")
            sys.exit(1)
    
    def disconnect(self):
        """关闭MySQL连接"""
        if self.cursor:
            self.cursor.close()
        if self.connection:
            self.connection.close()
            print("✅ MySQL连接已关闭")
    
    def read_excel_sheets(self, excel_path: str) -> Dict[str, pd.DataFrame]:
        """
        读取Excel或CSV文件的所有sheet（CSV按单一sheet处理）
        
        Args:
            excel_path: 文件路径（支持 .xlsx/.xls/.xlsm/.csv）
            
        Returns:
            字典 {sheet_name: DataFrame}
        """
        if not os.path.exists(excel_path):
            print(f"❌ 文件不存在: {excel_path}")
            return {}

        ext = os.path.splitext(excel_path)[1].lower()
        if ext == '.csv':
            try:
                df = pd.read_csv(excel_path)
                # 移除完全空白的行和列
                df = df.dropna(how='all').reset_index(drop=True)
                unnamed_mask = df.columns.astype(str).str.contains('^Unnamed')
                df = df.loc[:, ~unnamed_mask]
                if df.empty:
                    print("⚠️  CSV 数据为空，跳过")
                    return {}
                print(f"📊 读取CSV: {os.path.basename(excel_path)}, 数据形状: {df.shape}")
                return {"csv": df}
            except Exception as e:
                print(f"❌ 读取CSV文件失败: {e}")
                return {}

        try:
            # 读取所有sheet（Excel）
            excel_file = pd.ExcelFile(excel_path)
            sheets = {}

            for sheet_name in excel_file.sheet_names:
                df = pd.read_excel(excel_path, sheet_name=sheet_name)
                # 移除完全空白的行和列
                df = df.dropna(how='all').reset_index(drop=True)
                # 有些Excel文件列名可能包含非字符串类型（如 float），先转换为字符串再匹配
                unnamed_mask = df.columns.astype(str).str.contains('^Unnamed')
                df = df.loc[:, ~unnamed_mask]

                if not df.empty:
                    sheets[sheet_name] = df
                    print(f"📊 读取sheet: {sheet_name}, 数据形状: {df.shape}")
                else:
                    print(f"⚠️  sheet {sheet_name} 为空，跳过")

            return sheets

        except Exception as e:
            print(f"❌ 读取Excel文件失败: {e}")
            return {}
    
    def sanitize_table_name(self, base_name: str, sheet_name: str) -> str:
        """
        清理表名，生成符合MySQL规范的"表格名称-sheet名称"格式
        
        Args:
            base_name: Excel文件名（不含扩展名）
            sheet_name: sheet名称
            
        Returns:
            清理后的表名
        """
        # 清理非法字符
        table_name = f"{base_name}-{sheet_name}"
        
        # 替换非法字符
        table_name = re.sub(r'[^\w_]', '_', table_name)
        
        # 确保以字母或下划线开头
        if not table_name[0].isalpha() and table_name[0] != '_':
            table_name = f"t_{table_name}"
        
        # 限制长度（MySQL表名最大64字符）
        table_name = table_name[:64]
        
        # 转换为小写（可选，根据MySQL配置）
        table_name = table_name.lower()
        
        return table_name
    
    def pandas_type_to_mysql(self, dtype) -> str:
        """
        将pandas数据类型转换为MySQL数据类型
        
        Args:
            dtype: pandas数据类型
            
        Returns:
            MySQL数据类型字符串
        """
        if pd.api.types.is_integer_dtype(dtype):
            return 'BIGINT'
        elif pd.api.types.is_float_dtype(dtype):
            return 'DOUBLE'
        elif pd.api.types.is_datetime64_any_dtype(dtype):
            return 'DATETIME'
        elif pd.api.types.is_bool_dtype(dtype):
            return 'TINYINT(1)'
        else:
            # 字符串类型，根据长度判断
            return 'VARCHAR(500)'

    def format_phone_columns(self, df: pd.DataFrame, ignore_columns: List[str] = None) -> pd.DataFrame:
        """检测可能的手机号码列并把其格式化为纯数字字符串（去掉 .0 和非数字字符），保留空值为 None。
        忽略在 ignore_columns 列表中的列（按原始列名匹配）。
        额外检查并报告异常值（长度不在 7-15 范围的值）。"""
        phone_keywords = ['电话', '手机号', '手机', '老人电话号码', '联系电话']
        new_df = df.copy()
        ignore_set = set([str(c) for c in (ignore_columns or [])])
        candidates = []
        # 根据列名先判断
        for col in new_df.columns:
            if str(col) in ignore_set:
                print(f"ℹ️ 跳过手机格式化（已忽略）: {col}")
                continue
            lower = str(col).lower()
            if any(kw in lower for kw in phone_keywords):
                candidates.append(col)
        # 如果没有基于列名的候选，也尝试基于样本值检测（但忽略聚合/汇总类列以减少误报）
        if not candidates:
            exclusion_keywords = ['求和', '求和项', '合计', '总计', '计数', 'sum', 'total', '平均']
            for col in new_df.columns:
                if str(col) in ignore_set:
                    continue
                lower_col = str(col).lower()
                # 忽略明显是聚合或汇总的列名，避免误判
                if any(kw in lower_col for kw in exclusion_keywords):
                    continue

                sample = new_df[col].dropna().astype(str).head(50).tolist()
                digit_like = 0
                long_like = 0
                lengths = []
                total = 0
                for v in sample:
                    total += 1
                    s = re.sub(r"\D", "", str(v))
                    if s != "":
                        lengths.append(len(s))
                    if 7 <= len(s) <= 15:
                        digit_like += 1
                    if 10 <= len(s) <= 13:
                        long_like += 1

                if total == 0:
                    continue

                digit_ratio = digit_like / total
                long_ratio = long_like / total
                median_len = sorted(lengths)[len(lengths)//2] if lengths else 0

                # 条件：样本中 >=90% 是数字串且至少50%为 10-13 长度（倾向手机号），并且中位长度 >=10
                if digit_ratio >= 0.9 and long_ratio >= 0.5 and median_len >= 10:
                    candidates.append(col)
                    print(f"ℹ️ 基于样本检测到可能手机号列: {col} (digit_ratio={digit_ratio:.2f}, long_ratio={long_ratio:.2f}, median_len={median_len})")
        # 格式化候选列并收集统计
        for col in candidates:
            if str(col) in ignore_set:
                print(f"ℹ️ 跳过手机格式化（已忽略）: {col}")
                continue
            orig_sample = new_df[col].astype(str).head(5).tolist()
            def _fmt(v):
                # pandas NA
                if pd.isna(v):
                    return None
                # 如果是数字且为整数（如 13792483023.0），把它转换为整数形式
                if isinstance(v, float):
                    if pd.isna(v):
                        return None
                    if v.is_integer():
                        s = str(int(v))
                    else:
                        # 可能是科学计数法，保留原字符串形式
                        s = format(v, 'f').rstrip('0').rstrip('.') if '.' in format(v, 'f') else str(v)
                else:
                    s = str(v)
                s = s.strip()
                # 去掉所有非数字
                s2 = re.sub(r"\D", "", s)
                if s2 == "":
                    return None
                return s2
            try:
                formatted = new_df[col].apply(_fmt)
                # 统计
                total = len(formatted)
                non_null = formatted.dropna().shape[0]
                length_counts = formatted.dropna().astype(str).str.len().value_counts().to_dict()
                invalid_mask = formatted.dropna().astype(str).str.len().apply(lambda x: x < 7 or x > 15)
                invalid_count = int(invalid_mask.sum()) if not invalid_mask.empty else 0
                invalid_examples = formatted.dropna().astype(str)[invalid_mask].unique().tolist()[:5] if invalid_count > 0 else []

                new_df[col] = formatted
                print(f"ℹ️ 已格式化手机列: {col} (非空 {non_null}/{total}) 长度分布: {dict(list(length_counts.items())[:5])})")
                if invalid_count > 0:
                    print(f"⚠️ 列 {col} 存在 {invalid_count} 个异常手机号长度（示例: {invalid_examples}），请人工核验。")
            except Exception as e:
                print(f"⚠️ 无法格式化列 {col}: {e}")
        return new_df    

    def collect_phone_issues(self, excel_path: str) -> List[Dict[str, Any]]:
        """扫描Excel并收集关于被识别为手机列的异常样本和统计信息，返回问题列表。

        返回的每项包含: file, sheet, column, total, non_null, invalid_count, invalid_examples, sample_values, length_counts
        """
        issues = []
        sheets = self.read_excel_sheets(excel_path)
        if not sheets:
            return issues

        phone_keywords = ['电话', '手机号', '手机', '老人电话号码', '联系电话']
        exclusion_keywords = ['求和', '求和项', '合计', '总计', '计数', 'sum', 'total', '平均']

        for sheet_name, df in sheets.items():
            for col in df.columns:
                lower_col = str(col).lower()
                candidate = False
                if any(kw in lower_col for kw in phone_keywords):
                    candidate = True
                else:
                    # 基于样本启发式检测（与 format_phone_columns 保持一致）
                    if any(kw in lower_col for kw in exclusion_keywords):
                        continue
                    sample = df[col].dropna().astype(str).head(50).tolist()
                    if not sample:
                        continue
                    digit_like = 0
                    long_like = 0
                    lengths = []
                    total = 0
                    for v in sample:
                        total += 1
                        s = re.sub(r"\D", "", str(v))
                        if s != "":
                            lengths.append(len(s))
                        if 7 <= len(s) <= 15:
                            digit_like += 1
                        if 10 <= len(s) <= 13:
                            long_like += 1
                    if total == 0:
                        continue
                    digit_ratio = digit_like / total
                    long_ratio = long_like / total
                    median_len = sorted(lengths)[len(lengths)//2] if lengths else 0
                    if digit_ratio >= 0.9 and long_ratio >= 0.5 and median_len >= 10:
                        candidate = True
                if not candidate:
                    continue

                # 统计并收集异常样本
                col_series = df[col]
                formatted = col_series.apply(lambda v: None if pd.isna(v) else re.sub(r"\D", "", str(int(v)) if isinstance(v, float) and float(v).is_integer() else str(v)))
                total = len(formatted)
                non_null = formatted.dropna().shape[0]
                lengths = formatted.dropna().astype(str).str.len()
                length_counts = lengths.value_counts().to_dict() if not lengths.empty else {}
                invalid_mask = lengths.apply(lambda x: x < 7 or x > 15) if not lengths.empty else pd.Series([], dtype=bool)
                invalid_count = int(invalid_mask.sum()) if not invalid_mask.empty else 0
                invalid_examples = formatted.dropna().astype(str)[invalid_mask].unique().tolist()[:10] if invalid_count > 0 else []
                sample_values = formatted.dropna().astype(str).unique().tolist()[:10]

                issues.append({
                    'file': excel_path,
                    'sheet': sheet_name,
                    'column': str(col),
                    'total': int(total),
                    'non_null': int(non_null),
                    'invalid_count': int(invalid_count),
                    'invalid_examples': ';'.join(map(str, invalid_examples)),
                    'sample_values': ';'.join(map(str, sample_values)),
                    'length_counts': str(length_counts)
                })
        return issues

    def normalize_columns(self, columns: List[str]) -> (List[str], Dict[str, str]):
        """
        规范化列名并保证唯一性，返回 (normalized_list, mapping_original_to_normalized)
        规则：替换非法字符为下划线；若首字符非字母或下划线则加前缀 col_；转换为小写；截断到64字符；对重复名字后缀 _1, _2...
        """
        normalized = []
        mapping = {}
        seen = {}
        for col in columns:
            s = str(col)
            name = re.sub(r'[^\w_]', '_', s)
            if not name or (not name[0].isalpha() and name[0] != '_'):
                name = f'col_{name}'
            name = name[:64].lower()
            # 处理重复
            if name in seen:
                seen[name] += 1
                name_unique = f"{name}_{seen[name]}"
            else:
                seen[name] = 0
                name_unique = name
            normalized.append(name_unique)
            mapping[s] = name_unique
        return normalized, mapping

    def create_table_sql(self, table_name: str, df: pd.DataFrame) -> str:
        """
        生成创建表的SQL语句
        
        Args:
            table_name: 表名
            df: DataFrame数据
            
        Returns:
            CREATE TABLE SQL语句
        """
        columns_sql = []
        # 规范化列名并获取映射
        orig_cols = list(df.columns)
        norm_cols, mapping = self.normalize_columns(orig_cols)

        for orig_col, clean_column in zip(orig_cols, norm_cols):
            # 获取数据类型
            orig_col_str = str(orig_col).lower()

            # 特殊列处理：身份证号和手机号/电话类使用较大的VARCHAR，避免被识别为数值类型导致截断
            if '身份证' in orig_col_str:
                dtype = 'VARCHAR(32)'
            elif any(kw in orig_col_str for kw in ['电话', '手机号', '手机', '联系电话']):
                dtype = 'VARCHAR(64)'
            else:
                dtype = self.pandas_type_to_mysql(df[orig_col].dtype)

            # 如果是字符串类型，根据最大长度调整
            if dtype == 'VARCHAR(500)':
                # 先尝试检测样本中是否多数为数值字符串，若是则使用 DOUBLE 类型以避免后续插入数值时溢出
                sample_vals = df[orig_col].dropna().astype(str).head(200).tolist()
                num_convertible = 0
                for v in sample_vals:
                    try:
                        float(v)
                        num_convertible += 1
                    except Exception:
                        # 去掉千分位和非数字字符再尝试
                        s = re.sub(r"[,\s]", "", v)
                        try:
                            float(s)
                            num_convertible += 1
                        except Exception:
                            pass
                if len(sample_vals) > 0 and (num_convertible / len(sample_vals)) >= 0.9:
                    # 大多数样本可解析为数值，使用 DOUBLE
                    dtype = 'DOUBLE'
                else:
                    max_len = df[orig_col].dropna().astype(str).str.len().max()
                    if pd.isna(max_len):
                        max_len = 50
                    else:
                        max_len = int(max_len)
                    # 如果是身份证之类的长度低于18，确保至少18
                    if '身份证' in orig_col_str and max_len < 18:
                        max_len = 18
                    # 限制最大长度
                    max_len = min(max_len * 2, 5000)  # 预留空间，最大5000
                    dtype = f'VARCHAR({max_len})'
            columns_sql.append(f"`{clean_column}` {dtype}")

        # 添加自增ID列
        columns_sql.insert(0, "`id` INT AUTO_INCREMENT PRIMARY KEY")

        # 添加创建时间和更新时间
        columns_sql.append("`created_at` TIMESTAMP DEFAULT CURRENT_TIMESTAMP")
        columns_sql.append("`updated_at` TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP")

        sql = f"CREATE TABLE IF NOT EXISTS `{table_name}` (\n"
        sql += ",\n".join(columns_sql)
        sql += "\n) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;"

        return sql
    
    def create_table(self, table_name: str, df: pd.DataFrame, ignore_phone_cols: List[str] = None) -> bool:
        """
        在MySQL中创建表
        
        Args:
            table_name: 表名
            df: DataFrame数据
            ignore_phone_cols: 若指定，列表中的列将在创建/插入时跳过手机号格式化
        
        Returns:
            是否成功
        """
        try:
            # 检查表是否已存在
            self.cursor.execute(f"SHOW TABLES LIKE '{table_name}'")
            if self.cursor.fetchone():
                print(f"⚠️  表 {table_name} 已存在，跳过创建")
                return True

            # 在创建表之前尝试格式化手机号码列，确保其为字符串类型（可忽略部分列）
            try:
                df = self.format_phone_columns(df, ignore_columns=ignore_phone_cols)
            except Exception as e:
                print(f"⚠️ 格式化手机列时出错: {e}")

            # 生成并执行创建表SQL
            create_sql = self.create_table_sql(table_name, df)
            self.cursor.execute(create_sql)
            
            print(f"✅ 成功创建表: {table_name}")
            return True
            
        except Error as e:
            print(f"❌ 创建表 {table_name} 失败: {e}")
            return False
    
    def insert_data(self, table_name: str, df: pd.DataFrame, batch_size: int = 1000, ignore_phone_cols: List[str] = None) -> bool:
        """
        插入数据到MySQL表
        
        Args:
            table_name: 表名
            df: DataFrame数据
            batch_size: 批量插入大小
            ignore_phone_cols: 若指定，列表中的列将在插入时跳过手机号格式化
            
        Returns:
            是否成功
        """
        try:
            # 在插入前再次格式化手机列，确保其为字符串且不含 .0（可忽略部分列）
            try:
                df = self.format_phone_columns(df, ignore_columns=ignore_phone_cols)
            except Exception as e:
                print(f"⚠️ 格式化手机列时出错: {e}")

            # 清理列名并保证与创建表时一致
            df_clean = df.copy()
            # 清理误把列名写入单元格的情况，例如某些行包含字符串 '应消费金额' 等占位，替换为 None
            for c in df_clean.columns:
                try:
                    df_clean[c] = df_clean[c].apply(lambda v: None if (not pd.isna(v) and str(v).strip() == str(c).strip()) else v)
                except Exception:
                    pass

            orig_cols = list(df_clean.columns)
            norm_cols, mapping = self.normalize_columns(orig_cols)
            df_clean.columns = norm_cols

            # 打印映射信息，便于排查
            for orig, clean in mapping.items():
                if orig != clean:
                    print(f"ℹ️ 列名映射: '{orig}' -> '{clean}'")

            # 处理NaN值为None
            df_clean = df_clean.where(pd.notnull(df_clean), None)

            # 获取列名
            columns = df_clean.columns.tolist()
            placeholders = ', '.join(['%s'] * len(columns))

            insert_sql = f"INSERT INTO `{table_name}` ({', '.join([f'`{col}`' for col in columns])}) VALUES ({placeholders})"

            # 批量插入数据
            total_rows = len(df_clean)
            for i in range(0, total_rows, batch_size):
                batch = df_clean.iloc[i:i + batch_size]

                # 清理单元格值：将 float NaN 或字符串 'nan' 转为 None，避免在 SQL 中被误解析
                values = []
                for row in batch.values:
                    clean_row = []
                    for v in row:
                        # 处理 NaN / 空值
                        if isinstance(v, float) and pd.isna(v):
                            clean_row.append(None)
                            continue
                        if isinstance(v, str) and v.strip().lower() == 'nan':
                            clean_row.append(None)
                            continue

                        # 将 numpy 标量转换为原生 Python 类型（避免 mysql 驱动无法处理 numpy.* 类型）
                        try:
                            if isinstance(v, (np.integer,)):
                                clean_row.append(int(v))
                                continue
                            if isinstance(v, (np.floating,)):
                                clean_row.append(float(v))
                                continue
                            if isinstance(v, (np.bool_,)):
                                clean_row.append(bool(v))
                                continue
                            if isinstance(v, (np.ndarray,)):
                                clean_row.append(v.tolist())
                                continue
                        except Exception:
                            # 若 numpy 不可用或检查失败，继续后续处理
                            pass

                        # pandas 时间戳转换为 Python datetime
                        if isinstance(v, pd.Timestamp):
                            try:
                                clean_row.append(v.to_pydatetime())
                                continue
                            except Exception:
                                pass

                        clean_row.append(v)
                    values.append(tuple(clean_row))

                # 执行批量插入
                try:
                    self.cursor.executemany(insert_sql, values)
                    self.connection.commit()
                except Error as e:
                    print(f"❌ 插入时发生错误，待插入 SQL: {insert_sql}")
                    print(f"示例值(第一行): {values[0]!r}")

                    # 如果是 'Data too long' 类型的错误，尝试自动将出错列改为 DOUBLE 并多次重试
                    err_str = str(e)
                    attempted = set()
                    if 'Data too long' in err_str or getattr(e, 'errno', None) == 1406:
                        # 尝试最多 N 次，防止无限循环
                        for _ in range(len(columns)):
                            m = re.search(r"Data too long for column '([^']+)'", err_str)
                            if not m:
                                break
                            bad_col = m.group(1)
                            if bad_col in attempted:
                                break
                            attempted.add(bad_col)

                            print(f"⚠️ 检测到列 {bad_col} 长度不足，优先尝试修改为 VARCHAR(500) 并重试插入")

                            # 优先将出错列修改为 VARCHAR(500) 并重试
                            try_varchar = False
                            try:
                                self.cursor.execute(f"ALTER TABLE `{table_name}` MODIFY `{bad_col}` VARCHAR(500);")
                                self.connection.commit()
                                try_varchar = True
                                print(f"✅ 已将列 {bad_col} 修改为 VARCHAR(500)，准备重试插入")
                            except Exception as e2:
                                print(f"❌ 自动修改为 VARCHAR(500) 失败: {e2}")

                            if try_varchar:
                                try:
                                    self.cursor.executemany(insert_sql, values)
                                    self.connection.commit()
                                    print(f"✅ 列 {bad_col} 修改为 VARCHAR(500) 并重新插入成功")
                                    break
                                except Error as e_retry:
                                    err_str = str(e_retry)
                                    # 继续尝试其他修复策略
                                    pass

                            # 如果 VARCHAR(500) 无效，回退到先前的智能修复：身份证/电话优先扩大 VARCHAR，否则尝试 DOUBLE
                            bad_col_lower = bad_col.lower()
                            try_altered = False

                            if '身份证' in bad_col_lower or any(kw in bad_col_lower for kw in ['电话', '手机号', '手机', '联系电话']):
                                # 根据 df_clean 尝试计算合适长度
                                if bad_col in df_clean.columns:
                                    max_len = df_clean[bad_col].dropna().astype(str).str.len().max()
                                    max_len = int(max_len) if not pd.isna(max_len) else (32 if '身份证' in bad_col_lower else 64)
                                else:
                                    max_len = 32 if '身份证' in bad_col_lower else 64

                                min_len = 18 if '身份证' in bad_col_lower else 32
                                varchar_len = max(max_len * 2, min_len)
                                varchar_len = min(varchar_len, 5000)

                                try:
                                    self.cursor.execute(f"ALTER TABLE `{table_name}` MODIFY `{bad_col}` VARCHAR({varchar_len});")
                                    self.connection.commit()
                                    try_altered = True
                                    print(f"✅ 已将列 {bad_col} 修改为 VARCHAR({varchar_len}) 并重试插入")
                                except Exception as e2:
                                    print(f"❌ 自动修改为 VARCHAR({varchar_len}) 失败: {e2}")

                                if try_altered:
                                    try:
                                        self.cursor.executemany(insert_sql, values)
                                        self.connection.commit()
                                        print(f"✅ 列 {bad_col} 修改后，重新插入成功")
                                        break
                                    except Error as e_retry:
                                        err_str = str(e_retry)
                                        continue

                            # 最后尝试改为 DOUBLE
                            try:
                                self.cursor.execute(f"ALTER TABLE `{table_name}` MODIFY `{bad_col}` DOUBLE;")
                                self.connection.commit()
                                try:
                                    self.cursor.executemany(insert_sql, values)
                                    self.connection.commit()
                                    print(f"✅ 已将列 {bad_col} 修改为 DOUBLE，并重新插入成功")
                                    break
                                except Error as e_retry:
                                    err_str = str(e_retry)
                                    continue
                            except Exception as e2:
                                print(f"❌ 自动修复失败: {e2}")
                                break
                        else:
                            # 超过尝试次数仍未成功
                            print("❌ 多次尝试自动修复均失败")

                    # 如果仍未修复，抛出原错误
                    raise

                progress = min(i + batch_size, total_rows)
                print(f"📥 插入数据: {progress}/{total_rows} 行 ({progress/total_rows*100:.1f}%)")

            print(f"✅ 成功插入 {total_rows} 行数据到表 {table_name}")
            return True

        except Error as e:
            print(f"❌ 插入数据到表 {table_name} 失败: {e}")
            self.connection.rollback()
            return False
    
    def import_excel(self, excel_path: str, create_tables: bool = True, base_override: str = None, ignore_phone_cols: List[str] = None) -> Dict[str, bool]:
        """
        导入Excel文件到MySQL
        
        Args:
            excel_path: Excel文件路径
            create_tables: 是否自动创建表
            base_override: 可选，覆盖作为表名前缀的基础名称（例如包含上级目录）
            ignore_phone_cols: 若指定，列表中的列将在导入时跳过手机号格式化（按原始列名匹配）
            
        Returns:
            字典 {表名: 是否成功}
        """
        # 建立连接
        self.connect()
        
        # 读取Excel文件
        sheets = self.read_excel_sheets(excel_path)
        if not sheets:
            print("❌ 未读取到有效数据")
            self.disconnect()
            return {}

        # 如果提供了 base_override，使用它；否则使用文件名（将由 sanitize_table_name 清洗）
        if base_override:
            base_name = base_override
        else:
            base_name = os.path.splitext(os.path.basename(excel_path))[0]
        base_name = re.sub(r'[^\w_]', '_', base_name)
        
        results = {}
        
        # 处理每个sheet
        for sheet_name, df in sheets.items():
            print(f"\n{'='*60}")
            print(f"处理sheet: {sheet_name}")
            print(f"{'='*60}")
            
            # 生成表名
            table_name = self.sanitize_table_name(base_name, sheet_name)
            print(f"📋 表名: {table_name}")
            print(f"📊 数据形状: {df.shape}")
            col_preview = ', '.join([str(c) for c in df.columns.tolist()[:10]])
            print(f"📝 列名: {col_preview}" + ("..." if len(df.columns) > 10 else ""))
            
            try:
                # 创建表
                if create_tables:
                    if not self.create_table(table_name, df, ignore_phone_cols=ignore_phone_cols):
                        results[table_name] = False
                        continue
                
                # 插入数据
                if not self.insert_data(table_name, df, ignore_phone_cols=ignore_phone_cols):
                    results[table_name] = False
                    continue
                
                results[table_name] = True
                
            except Exception as e:
                print(f"❌ 处理sheet {sheet_name} 时发生错误: {e}")
                results[table_name] = False
        
        # 关闭连接
        self.disconnect()
        
        return results

def main():
    """主函数"""
    print("📊 Excel数据导入MySQL工具")
    print("=" * 50)
    
    # 配置MySQL连接信息
    mysql_config = {
        "host": "172.23.226.192",    # MySQL地址（本地填localhost）
        "user": "root",         # MySQL用户名
        "password": "qwer1234",   # MySQL密码
        'database': '25zhucanbuzhu', # 数据库名
        'port': 3306,             # 端口
        'charset': 'utf8mb4'      # 字符集
    }
    
    # Excel文件路径
    excel_files = [
        r"/mnt/d/黄岛民政/2025助餐补贴",
        # 添加更多文件路径...
    ]
    
    # 创建导入器实例
    importer = ExcelToMySQLImporter(**mysql_config)
    
    # 导入每个Excel文件
    for excel_path in excel_files:
        print(f"\n{'#'*60}")
        print(f"处理文件: {excel_path}")
        print(f"{'#'*60}")
        
        if not os.path.exists(excel_path):
            print(f"❌ 文件不存在: {excel_path}")
            continue
        
        # 导入Excel文件
        results = importer.import_excel(excel_path)
        
        # 打印结果摘要
        print(f"\n{'='*60}")
        print(f"导入结果摘要")
        print(f"{'='*60}")
        
        success_count = sum(1 for result in results.values() if result)
        total_count = len(results)
        
        print(f"✅ 成功导入: {success_count}/{total_count} 个表")
        
        for table_name, success in results.items():
            status = "✅ 成功" if success else "❌ 失败"
            print(f"  {status}: {table_name}")
    
    print("\n🎉 导入完成！")

if __name__ == "__main__":
    main()