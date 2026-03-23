#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
国家社会科学基金立项名单数据提取与整合脚本
Extract and consolidate NSSFC grant project data

注意：本脚本用于从原始数据源提取数据，源路径已脱敏处理
使用者需要将 SOURCE_DIR 修改为本地实际的源数据路径
"""

import pandas as pd
import pdfplumber
import os
import re
from pathlib import Path

# 源文件目录（使用者需修改为本地实际路径）
# 示例格式：Path("/path/to/国家社会科学基金立项名单")
SOURCE_DIR = Path("./data/source")  # 脱敏处理，使用时请修改

# 输出目录
OUTPUT_DIR = Path("./data/output")  # 可修改为实际输出路径

# 文件列表与年份、类别映射
FILE_CONFIG = [
    # 2021年 - Excel格式
    ("2021年国家社科基金年度项目立项名单.xlsx", 2021, "年度项目"),
    ("2021年国家社科基金青年项目立项名单.xlsx", 2021, "青年项目"),
    ("2021年度国家社科基金重大项目立项名单.xls", 2021, "重大项目"),
    # 2022年
    ("2022年国家社科基金年度项目立项名单.xls", 2022, "年度项目"),
    ("2022年国家社科基金青年项目立项名单.xls", 2022, "青年项目"),
    ("2022年度国家社科基金重大项目立项名单.pdf", 2022, "重大项目"),
    # 2023年 - PDF格式
    ("2023年国家社科基金年度项目立项名单.pdf", 2023, "年度项目"),
    ("2023年国家社科基金重大项目立项名单.pdf", 2023, "重大项目"),
    ("2023年国家社科基金青年项目立项名单.pdf", 2023, "青年项目"),
    # 2024年 - PDF格式（官网公示简化版）
    ("2024年国家社会科学基金一般项目立项名单.pdf", 2024, "一般项目"),
    ("2024年国家社会科学基金西部项目立项名单.pdf", 2024, "西部项目"),
    ("2024年国家社会科学基金重点项目立项名单.pdf", 2024, "重点项目"),
    ("2024年国家社会科学基金青年项目立项名单.pdf", 2024, "青年项目"),
    ("2024年国家社科基金重大项目立项名单.pdf", 2024, "重大项目"),
    # 2025年 - PDF格式（官网公示简化版）
    ("2025年国家社科基金一般项目立项名单.pdf", 2025, "一般项目"),
    ("2025年国家社科基金西部项目立项名单.pdf", 2025, "西部项目"),
    ("2025年国家社科基金重大项目立项名单.pdf", 2025, "重大项目"),
    ("2025年国家社科基金重点项目立项名单.pdf", 2025, "重点项目"),
    ("2025年国家社科基金青年项目立项名单.pdf", 2025, "青年项目"),
]


def extract_excel_data(filepath, year, category):
    """从Excel文件中提取数据"""
    # 检测文件是否需要特殊处理（如2021重大项目）
    df_test = pd.read_excel(filepath, header=None, nrows=3)

    # 检查第一行是否是标题（包含特定关键词）
    first_row = str(df_test.iloc[0, 0]) if pd.notna(df_test.iloc[0, 0]) else ''
    if '重大项目' in first_row and '立项' in first_row:
        # 重大项目的特殊格式：第一行是标题，第二行是列名
        df = pd.read_excel(filepath, header=1)
    else:
        df = pd.read_excel(filepath)

    records = []

    for _, row in df.iterrows():
        # 跳过标题行和空行
        if pd.isna(row.iloc[0]) or str(row.iloc[0]).strip() in ['序号', '']:
            continue

        # 获取列名
        cols = df.columns.tolist()

        # 初始化字段
        record = {
            '立项年份': year,
            '课题类别': category,
            '批准号': None,
            '首席专家': None,
            '责任单位': None,
            '课题名称': None,
            '所属学科': None,
        }

        # 根据列名映射字段
        for col in cols:
            col_str = str(col).strip()
            if '批准号' in col_str or '项目编号' in col_str:
                record['批准号'] = row[col] if pd.notna(row[col]) else None
            elif '姓名' in col_str or '负责人' in col_str or '首席专家' in col_str:
                record['首席专家'] = row[col] if pd.notna(row[col]) else None
            elif '单位' in col_str:
                record['责任单位'] = row[col] if pd.notna(row[col]) else None
            elif '名称' in col_str or '题目' in col_str or '项目名称' in col_str:
                record['课题名称'] = row[col] if pd.notna(row[col]) else None
            elif '学科' in col_str:
                record['所属学科'] = row[col] if pd.notna(row[col]) else None

        # 如果没匹配到，按位置推断
        if record['批准号'] is None and len(cols) > 9:
            val = row.iloc[-1]  # 最后列通常是批准号
            if pd.notna(val) and str(val).strip():
                record['批准号'] = str(val).strip()

        if record['首席专家'] is None:
            # 查找包含人名的列
            for i, col in enumerate(cols):
                val = row.iloc[i]
                if pd.notna(val) and len(str(val).strip()) <= 10:
                    if not any(x in str(val) for x in ['项目', '研究', '分析', '理论', '建设', '发展']):
                        record['首席专家'] = str(val).strip()
                        break

        if record['课题名称'] is None:
            # 查找最长的文本列，通常是课题名称
            max_len = 0
            max_val = None
            for i, col in enumerate(cols):
                val = row.iloc[i]
                if pd.notna(val):
                    val_str = str(val).strip()
                    if len(val_str) > max_len and not val_str.isdigit():
                        max_len = len(val_str)
                        max_val = val_str
            if max_val and len(max_val) > 10:
                record['课题名称'] = max_val

        records.append(record)

    return records


def extract_pdf_data(filepath, year, category):
    """从PDF文件中提取表格数据"""
    records = []

    with pdfplumber.open(filepath) as pdf:
        for page in pdf.pages:
            tables = page.extract_tables()
            if not tables:
                continue

            for table in tables:
                if not table or len(table) < 2:
                    continue

                # 查找表头行
                header_row = None
                data_start_idx = 0

                for i, row in enumerate(table):
                    if not row:
                        continue
                    row_text = [str(c).strip() if c else '' for c in row]
                    if any(k in row_text for k in ['批准号', '首席专家', '责任单位', '项目', '负责人', '学科']):
                        header_row = row_text
                        data_start_idx = i + 1
                        break

                if header_row is None:
                    # 使用第一行作为表头
                    header_row = [str(c).strip() if c else '' for c in table[0]]
                    data_start_idx = 1

                # 映射列索引
                col_map = {}
                for idx, h in enumerate(header_row):
                    if '序号' in h or '序号' == h:
                        col_map['序号'] = idx
                    elif '批准号' in h:
                        col_map['批准号'] = idx
                    elif '首席专家' in h or '负责人' in h or '负责人姓名' in h:
                        col_map['首席专家'] = idx
                    elif '责任单位' in h:
                        col_map['责任单位'] = idx
                    elif '项目名称' in h or '课题名称' in h or '题目' in h:
                        col_map['课题名称'] = idx
                    elif '学科' in h:
                        col_map['所属学科'] = idx

                # 提取数据行
                for row in table[data_start_idx:]:
                    if not row or all(not c or str(c).strip() == '' for c in row):
                        continue

                    # 跳过标题行
                    if row[0] and str(row[0]).strip() in ['序号', '批准号']:
                        continue

                    record = {
                        '立项年份': year,
                        '课题类别': category,
                        '批准号': None,
                        '首席专家': None,
                        '责任单位': None,
                        '课题名称': None,
                        '所属学科': None,
                    }

                    if '批准号' in col_map and col_map['批准号'] < len(row):
                        val = row[col_map['批准号']]
                        if val and str(val).strip():
                            record['批准号'] = str(val).strip()

                    if '首席专家' in col_map and col_map['首席专家'] < len(row):
                        val = row[col_map['首席专家']]
                        if val and str(val).strip():
                            record['首席专家'] = str(val).strip()

                    if '责任单位' in col_map and col_map['责任单位'] < len(row):
                        val = row[col_map['责任单位']]
                        if val and str(val).strip():
                            record['责任单位'] = str(val).strip()

                    if '课题名称' in col_map and col_map['课题名称'] < len(row):
                        val = row[col_map['课题名称']]
                        if val and str(val).strip():
                            record['课题名称'] = str(val).strip()

                    if '所属学科' in col_map and col_map['所属学科'] < len(row):
                        val = row[col_map['所属学科']]
                        if val and str(val).strip():
                            record['所属学科'] = str(val).strip()

                    # 特殊处理：重大项目格式不同
                    if record['课题名称'] is None and '课题名称' not in col_map:
                        # 尝试找到项目名称列
                        for i, cell in enumerate(row):
                            if cell and len(str(cell).strip()) > 10:
                                text = str(cell).strip().replace('\n', ' ')
                                if not text.isdigit():
                                    record['课题名称'] = text
                                    break

                    # 如果还没有批准号，但有其他关键信息，也保留
                    if record['批准号'] or record['课题名称']:
                        records.append(record)

    return records


def main():
    all_records = []

    print("开始提取数据...")

    for filename, year, category in FILE_CONFIG:
        filepath = SOURCE_DIR / filename
        if not filepath.exists():
            print(f"警告：文件不存在 - {filename}")
            continue

        print(f"处理: {filename}")

        if filename.endswith('.xlsx') or filename.endswith('.xls'):
            records = extract_excel_data(filepath, year, category)
        elif filename.endswith('.pdf'):
            records = extract_pdf_data(filepath, year, category)
        else:
            print(f"跳过未知格式: {filename}")
            continue

        print(f"  提取 {len(records)} 条记录")
        all_records.extend(records)

    print(f"\n总计提取: {len(all_records)} 条记录")

    # 创建DataFrame
    df = pd.DataFrame(all_records)

    # 调整列顺序
    df = df[['立项年份', '课题类别', '批准号', '首席专家', '责任单位', '课题名称', '所属学科']]

    # 清理数据
    for col in df.columns:
        if df[col].dtype == 'object':
            df[col] = df[col].apply(lambda x: str(x).strip() if pd.notna(x) and str(x).strip() not in ['nan', 'None'] else None)

    # 按年份和类别排序
    category_order = {'重大项目': 0, '重点项目': 1, '年度项目': 2, '一般项目': 2, '青年项目': 3, '西部项目': 4}
    df['category_sort'] = df['课题类别'].map(category_order).fillna(99)
    df = df.sort_values(['立项年份', 'category_sort']).drop('category_sort', axis=1)
    df = df.reset_index(drop=True)

    # 保存
    output_file = OUTPUT_DIR / "NSFC_Grants_Consolidated.xlsx"
    df.to_excel(output_file, index=False, sheet_name='Grants')

    print(f"\n数据已保存至: {output_file}")
    print(f"记录数: {len(df)}")

    # 输出统计
    print("\n按年份统计:")
    print(df['立项年份'].value_counts().sort_index())

    print("\n按类别统计:")
    print(df['课题类别'].value_counts())


if __name__ == '__main__':
    main()
