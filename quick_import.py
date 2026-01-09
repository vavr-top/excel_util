# quick_import.py
import sys
import os
import glob
import re
import pandas as pd
from excel_to_mysql import ExcelToMySQLImporter
from typing import Dict


def quick_import() -> None:
    """快速导入脚本，支持 --dry-run（仅解析并打印将要导入的信息）和 --confirm（真正执行导入）。"""
    import argparse
    parser = argparse.ArgumentParser(description="快速导入 Excel 到 MySQL")
    parser.add_argument("path", help="Excel 文件或目录路径")
    parser.add_argument("-d", "--database", default="excel_import", help="目标数据库名，默认 excel_import")
    parser.add_argument("--dry-run", action="store_true", help="仅解析文件并打印导入计划，不连接数据库")
    parser.add_argument("--start", type=int, default=0, help="起始文件索引（0-based），默认为0")
    parser.add_argument("--export-phone-samples", help="导出手机号异常样本到指定 CSV 文件路径（优先）")
    parser.add_argument("--skip-phone-file", help="路径到 phone_issues_flagged.csv，用于在导入时跳过被标记的手机号列（可选）")
    parser.add_argument("--limit", type=int, default=0, help="处理文件数量，0 表示从 start 到末尾")
    parser.add_argument("--log", default="quick_import.log", help="日志文件路径")
    parser.add_argument("--confirm", action="store_true", help="确认执行实际导入（非 dry-run）")

    args = parser.parse_args()
    excel_path = args.path
    database = args.database
    dry_run = args.dry_run
    limit = args.limit
    log_file = args.log
    do_confirm = args.confirm

    # 配置（根据实际情况修改）
    config = {
        "host": "172.23.226.192",    # MySQL地址（本地填localhost）
        "user": "root",         # MySQL用户名
        "password": "qwer1234",   # MySQL密码
        'database': database
    }

    importer = ExcelToMySQLImporter(**config)

    # 简单日志到文件
    def log(msg: str) -> None:
        print(msg)
        try:
            with open(log_file, 'a', encoding='utf-8') as f:
                f.write(msg + '\n')
        except Exception:
            pass

    log(f"开始导入: {excel_path}")
    log(f"目标数据库: {database}")
    log(f"模式: {'DRY-RUN' if dry_run else 'ACTUAL' + (' (CONFIRMED)' if do_confirm else ' (will require --confirm)')}")
    log('-' * 60)

    def _print_summary(results: dict):
        log("\n导入完成！")
        if not results:
            log("没有生成任何表格或导入失败。")
            return
        log("生成的表:")
        for table_name, success in results.items():
            status = "✅" if success else "❌"
            log(f"  {status} {table_name}")

    def _dry_run_file(fpath: str):
        log(f"解析文件: {fpath}")
        sheets = importer.read_excel_sheets(fpath)
        if not sheets:
            log("  ❌ 无有效 sheet 或读取失败")
            return
        # 计算相对于根路径的相对路径前缀
        root_dir = args.path if os.path.isdir(args.path) else os.path.dirname(args.path)
        rel = os.path.relpath(fpath, root_dir)
        rel_noext = os.path.splitext(rel)[0]
        base_override = rel_noext.replace(os.sep, '_')
        for sheet_name, df in sheets.items():
            table_name = importer.sanitize_table_name(base_override, sheet_name)
            log(f"  sheet: {sheet_name} -> 将导入表: {table_name}")
            log(f"    行列: {df.shape}")
            # 显示前3行样本
            try:
                sample = df.head(3).to_dict(orient='records')
                log(f"    样本行: {sample}")
            except Exception as e:
                log(f"    无法读取样本: {e}")
            # 检查可能的问题：列名长度、含特殊字符、最大字符串长度
            for col in df.columns:
                clean_col = re.sub(r"[^\w_]", '_', str(col))
                if len(clean_col) > 64:
                    log(f"    ⚠️ 列名过长: '{col}' -> '{clean_col}'")
            for col in df.columns:
                if df[col].dtype == object:
                    max_len = df[col].astype(str).str.len().max()
                    if pd.notna(max_len) and int(max_len) > 5000:
                        log(f"    ⚠️ 列 '{col}' 最大长度 {int(max_len)} 超过建议上限(5000)")

    # 收集文件列表
    if os.path.isdir(excel_path):
        patterns = ["**/*.xlsx", "**/*.xls", "**/*.xlsm", "**/*.csv"]
        files = []
        for p in patterns:
            files.extend(glob.glob(os.path.join(excel_path, p), recursive=True))
        files = sorted(list(dict.fromkeys(files)))  # 去重并保持顺序

        if not files:
            log(f"❌ 目录中未找到 Excel 文件: {excel_path}")
            sys.exit(1)
    else:
        files = [excel_path]

    # 根据 start 和 limit 进行切片
    start = max(0, args.start)
    if limit > 0:
        files = files[start:start + limit]
    else:
        files = files[start:]

    # 如果用户请求导出手机号异常样本，优先执行并退出
    if getattr(args, 'export_phone_samples', None):
        out_path = args.export_phone_samples
        log(f"ℹ️ 将扫描并导出手机号异常样本到: {out_path}")
        all_issues = []
        for fpath in files:
            log('\n' + '#' * 60)
            log(f"扫描文件: {fpath}")
            try:
                issues = importer.collect_phone_issues(fpath)
                all_issues.extend(issues)
            except Exception as e:
                log(f"  ❌ 扫描失败: {e}")
                continue

        if all_issues:
            try:
                df_out = pd.DataFrame(all_issues)
                df_out.to_csv(out_path, index=False, encoding='utf-8-sig')
                log(f"✅ 已导出手机号异常样本到 {out_path}（{len(all_issues)} 条记录）")
            except Exception as e:
                log(f"❌ 写出文件失败: {e}")
        else:
            log("ℹ️ 未发现需要人工核验的手机号异常。")
        return

    # dry-run 模式只解析并打印，不执行插入
    if dry_run:
        for fpath in files:
            log('\n' + '#' * 60)
            _dry_run_file(fpath)
        log('\nDRY-RUN 完成。请检查上面的警告，修复后使用 --confirm 执行导入。')
        return

    # 非 dry-run 模式，需要 --confirm 才会执行实际导入
    if not do_confirm:
        log('⚠️ 未使用 --confirm，脚本不会执行实际导入。若要执行，请再次运行并添加 --confirm 参数。')
        return

    # 如果提供了跳过手机号标记文件，加载并构建映射
    skip_map = {}
    skip_file_arg = getattr(args, 'skip_phone_file', None)
    if not skip_file_arg and os.path.exists('phone_issues_flagged.csv'):
        skip_file_arg = 'phone_issues_flagged.csv'

    if skip_file_arg:
        try:
            df_skip = pd.read_csv(skip_file_arg, encoding='utf-8-sig')
            for _, row in df_skip.iterrows():
                f = str(row.get('file', ''))
                col = str(row.get('column', ''))
                if not f or not col:
                    continue
                skip_map.setdefault(f, set()).add(col)
            log(f"ℹ️ 已加载跳过手机号标记文件: {skip_file_arg}（{sum(len(v) for v in skip_map.values())} 条列）")
        except Exception as e:
            log(f"⚠️ 无法读取跳过手机号文件 {skip_file_arg}: {e}")

    # 执行实际导入
    for fpath in files:
        log('\n' + '#' * 60)
        log(f"处理文件: {fpath}")
        if not os.path.exists(fpath):
            log(f"  ❌ 文件不存在: {fpath}")
            continue
        # 计算相对于根路径的相对路径前缀
        root_dir = args.path if os.path.isdir(args.path) else os.path.dirname(args.path)
        rel = os.path.relpath(fpath, root_dir)
        rel_noext = os.path.splitext(rel)[0]
        base_override = rel_noext.replace(os.sep, '_')

        # 根据 skip_map 决定本文件要跳过的列（匹配绝对路径或文件名）
        ignore_cols = None
        if skip_map:
            cols = set()
            basename = os.path.basename(fpath)
            for k, v in skip_map.items():
                if k == fpath or os.path.basename(k) == basename or os.path.normpath(k) == os.path.normpath(fpath):
                    cols |= set(v)
            if cols:
                ignore_cols = list(cols)
                log(f"ℹ️ 对文件 {fpath} 将跳过手机号列: {ignore_cols}")

        try:
            results = importer.import_excel(fpath, base_override=base_override, ignore_phone_cols=ignore_cols)
            _print_summary(results)
        except Exception as e:
            log(f"  ❌ 导入失败: {e}")
            continue

    # 单个文件导入（如果用户传入的是单个文件）
    # （已兼容上面的循环，这里仅在单文件模式下也处理）
    # Note: 如果 files 列表只包含一个条目，上面已经处理过，所以无需重复。

if __name__ == "__main__":
    quick_import()