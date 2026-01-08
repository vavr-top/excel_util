# 最终导入报告（2025助餐补贴 → MySQL 25zhucanbuzhu）

## 概览
- 路径：/mnt/d/黄岛民政/2025助餐补贴
- 目标库：25zhucanbuzhu（MySQL）
- 工具：excel_to_mysql.py + quick_import.py（启用手机号格式化、自动类型修复、批处理）
- 手机号跳过文件：phone_issues_flagged.csv（10 列）
- 执行批次：0–89 完成；从 90 起无更多文件，95–99、100–104 为空批次。

## 批次覆盖与结果摘要
- 50–54, 55–59, 60–64, 65–69, 70–74, 75–79, 80–84, 85–89 批次已执行。
- 90–94, 95–99, 100–104：目录无更多文件，快速扫描后无新增导入。
- 85–89 批次的关键表与行数（来自控制台输出）：
  - 黄岛街道_黄岛街道2025年第二季度助餐记录_sheet0 — 66,603 行
  - t_2024年第四季度__已核对_sheet1 — 221,938 行
  - t_2024年第四季度__已核对_校对 — 222,296 行
  - t_2025年第一季度_已核对_sheet2 — 163,934 行
  - 长江路街道助餐记录导出2024年第四季度_最终_sheet0 — 57,137 行
  - 长江路街道助餐记录导出2025年第一季度_最终_sheet0 — 53,580 行

> 注：更早批次（0–84）的表与行数请以数据库查询为准，可用下方 SQL 获取。

## 自动修复与注意事项
- 已修复的列类型问题：
  - t_2024年第四季度__已核对_校对.总差 → VARCHAR(512)
  - t_2025年第一季度_已核对_sheet2.订单号 → VARCHAR(512)
  - 消费时年龄（部分表）→ VARCHAR(64) 以接受非数字内容
- 手机号格式化：已对非跳过列执行；跳过列表来源 phone_issues_flagged.csv。
- 可能的重复插入风险：
  - 部分表在存在的情况下再次运行导入会跳过建表但仍执行插入，可能产生重复行（例如黄岛街道2025年第二季度等在 85–89 批次被重复运行）。建议按下方去重建议处理。

## 推荐校验与去重
- 按表查看行数：
  ```sql
  SELECT table_name, table_rows
  FROM information_schema.tables
  WHERE table_schema = '25zhucanbuzhu'
  ORDER BY table_name;
  ```
- 典型去重示例（按身份证号+消费时间作为业务唯一键，自行调整字段）：
  ```sql
  DELETE t
  FROM 长江路街道助餐记录导出2025年第一季度_最终_sheet0 t
  JOIN (
    SELECT id, ROW_NUMBER() OVER (PARTITION BY 老人身份证号, 消费时间 ORDER BY id) AS rn
    FROM 长江路街道助餐记录导出2025年第一季度_最终_sheet0
  ) d ON d.id = t.id
  WHERE d.rn > 1;
  ```
- 如需批量检查重复：
  ```sql
  SELECT '长江路街道助餐记录导出2025年第一季度_最终_sheet0' AS tbl,
         COUNT(*) AS cnt,
         COUNT(DISTINCT CONCAT_WS('#', IFNULL(老人身份证号,''), IFNULL(消费时间,''))) AS uniq_cnt
  FROM 长江路街道助餐记录导出2025年第一季度_最终_sheet0;
  ```
  若 cnt > uniq_cnt 则存在重复。

## 后续行动
- 若需生成更详尽的全库导入统计（表名+行数）：运行上面的 information_schema 查询或使用 quick_import 再次扫描目录生成汇总（注意避免重复插入）。
- 若需导出 phone_issues_flagged.csv 相关列样例，可按原脚本的导出功能执行。
- 建议对怀疑重复的表先做 COUNT 对比，再按业务键去重。

## 文件参考
- 批次日志：batch_50_54.log ... batch_85_89.log（90+ 空批次仅有头部信息）
- 最终报告：final_import_report.md（本文件）
