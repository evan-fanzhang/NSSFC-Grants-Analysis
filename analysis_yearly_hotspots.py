#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
国家社会科学基金立项名单 - 逐年热点分析
基于项目名称的词频分析
"""

import pandas as pd
import jieba
import jieba.analyse
from collections import Counter
import re
from datetime import datetime

# 设置pandas显示选项
pd.set_option('display.max_colwidth', None)

# 停用词列表（扩展版）
STOPWORDS = set([
    '的', '了', '和', '是', '在', '有', '我', '都', '个', '与', '也', '对', '为', '能',
    '很', '可以', '就', '不', '会', '要', '没有', '到', '更', '让', '但', '给', '上',
    '这', '能够', '他', '而', '及', '与', '或', '但是', '以及', '研究', '基于', '视角',
    '背景', '下', '及其', '以', '为', '导向', '为中心', '视域', '语境', '框架', '路径',
    '机制', '模式', '体系', '对策', '建议', '思考', '探讨', '分析', '探究', '探索',
    '考察', '实证', '理论', '实践', '应用', '发展', '建设', '创新', '视角下', '视域下',
    '背景下', '框架下', '基础', '问题', '影响', '关系', '特征', '趋势', '比较',
    '中国', '我国', '新时代', '新', '背景', '下', '中', '与', '及', '对', '向',
    '从', '在', '的', '了', '和', '是', '我', '都', '个', '也', '到', '说', '要',
    '去', '你', '会', '着', '没有', '看', '好', '自己', '这', '那', '这些', '那些',
    '之', '于', '而', '或', '但', '如果', '因为', '所以', '因此', '因而', '由于',
    '从而', '虽然', '尽管', '即使', '就算', '不管', '无论', '只要', '只有', '除非',
    '不论', '以便', '以免', '除了', '除', '关于', '对于', '由', '把', '被', '将',
    '让', '给', '为', '为了', '为着', '作为', '按照', '根据', '依照', '通过', '经过',
    '随着', '随着', '趁', '当着', '沿着', '顺着', '由', '于', '在', '当', '从',
    '自', '自从', '打从', '到', '往', '向', '朝', '朝着', '沿', '沿着', '顺', '顺着',
    '对', '对于', '关于', '至于', '把', '将', '被', '叫', '让', '给', '使', '令',
    '叫', '被', '给', '让', '把', '将', '管', '被', '给', '为', '为了', '为着',
    '除了', '除', '除去', '除非', '除了', '除开', '除去', '除却', '除去', '除了',
    '有关', '关于', '至于', '针对', '对着', '表示', '表明', '指出', '显示', '反映',
    '体现', '呈现', '展现', '揭示', '阐明', '阐释', '论述', '论证', '说明', '证明',
    '证实', '验证', '检验', '检测', '测试', '测量', '评估', '评价', '评定', '判定',
    '判断', '断定', '确定', '认定', '确认', '明确', '界定', '定义', '规定', '规范'
])

def load_data():
    """加载数据"""
    df = pd.read_excel('NSSFC_Grants_Consolidated.xlsx')
    return df

def preprocess_text(text):
    """文本预处理"""
    if pd.isna(text):
        return ""
    # 去除特殊字符和数字
    text = re.sub(r'[^\u4e00-\u9fa5a-zA-Z]', ' ', str(text))
    # 去除多余空格
    text = re.sub(r'\s+', ' ', text).strip()
    return text

def extract_keywords(text, top_k=50):
    """提取关键词"""
    if not text:
        return []
    # 使用jieba的TF-IDF提取关键词
    keywords = jieba.analyse.extract_tags(text, topK=top_k, withWeight=True)
    # 过滤停用词
    filtered = [(word, weight) for word, weight in keywords if word not in STOPWORDS and len(word) >= 2]
    return filtered

def segment_words(text):
    """分词并统计"""
    if not text:
        return []
    words = jieba.lcut(text)
    # 过滤停用词和单字词
    filtered = [w for w in words if w not in STOPWORDS and len(w) >= 2 and not w.isdigit()]
    return filtered

def analyze_year(df, year):
    """分析某一年的热点词"""
    year_df = df[df['立项年份'] == year]
    titles = year_df['课题名称'].dropna().tolist()

    # 合并所有标题
    all_text = ' '.join([preprocess_text(t) for t in titles])

    # 分词统计
    words = segment_words(all_text)
    word_freq = Counter(words).most_common(100)

    # TF-IDF提取关键词
    keywords = extract_keywords(all_text, top_k=50)

    return {
        'year': year,
        'count': len(year_df),
        'word_freq': word_freq,
        'keywords': keywords
    }

def generate_yearly_report(results):
    """生成逐年分析报告"""
    report = f"""# 国家社会科学基金立项名单 - 逐年热点分析

> 生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}
> 数据来源：NSSFC_Grants_Consolidated.xlsx
> 分析范围：2021-2025年

---

## 一、总体概况

| 年份 | 立项数量 | 主要分析方法 |
|------|----------|--------------|
"""

    for r in results:
        report += f"| {r['year']} | {r['count']:,} | 词频统计 + TF-IDF关键词提取 |\n"

    report += """
---

## 二、各年度研究热点分析

"""

    for r in results:
        year = r['year']
        count = r['count']
        word_freq = r['word_freq'][:30]  # 前30个高频词
        keywords = r['keywords'][:20]   # 前20个TF-IDF关键词

        report += f"""### {year}年 研究热点

**立项数量**：{count:,} 项

#### 2.1 高频词 Top 20

| 排名 | 关键词 | 出现频次 | 排名 | 关键词 | 出现频次 |
|------|--------|----------|------|--------|----------|
"""
        # 两列显示
        for i in range(0, 20, 2):
            if i < len(word_freq):
                w1, f1 = word_freq[i]
                row = f"| {i+1} | {w1} | {f1} |"
                if i+1 < len(word_freq):
                    w2, f2 = word_freq[i+1]
                    row += f" {i+2} | {w2} | {f2} |\n"
                else:
                    row += " - | - |\n"
                report += row

        report += f"""
#### 2.2 TF-IDF 关键词 Top 15

| 排名 | 关键词 | TF-IDF权重 | 排名 | 关键词 | TF-IDF权重 |
|------|--------|------------|------|--------|------------|
"""
        # 两列显示
        for i in range(0, 15, 2):
            if i < len(keywords):
                w1, wgt1 = keywords[i]
                row = f"| {i+1} | {w1} | {wgt1:.4f} |"
                if i+1 < len(keywords):
                    w2, wgt2 = keywords[i+1]
                    row += f" {i+2} | {w2} | {wgt2:.4f} |\n"
                else:
                    row += " - | - |\n"
                report += row

        report += "\n---\n\n"

    return report

def main():
    print("正在加载数据...")
    df = load_data()
    print(f"共加载 {len(df)} 条记录")

    results = []
    for year in sorted(df['立项年份'].unique()):
        print(f"正在分析 {year} 年...")
        result = analyze_year(df, year)
        results.append(result)

    print("正在生成报告...")
    report = generate_yearly_report(results)

    # 保存报告
    output_file = 'analysis_yearly_hotspots.md'
    with open(output_file, 'w', encoding='utf-8') as f:
        f.write(report)

    print(f"报告已保存: {output_file}")

    # 同时保存详细数据为CSV
    print("正在保存详细词频数据...")
    all_freq_data = []
    for r in results:
        year = r['year']
        for word, freq in r['word_freq']:
            all_freq_data.append({'年份': year, '关键词': word, '频次': freq, '类型': '词频'})
        for word, weight in r['keywords']:
            all_freq_data.append({'年份': year, '关键词': word, 'TF-IDF权重': weight, '类型': 'TF-IDF'})

    freq_df = pd.DataFrame(all_freq_data)
    freq_df.to_csv('yearly_keywords_data.csv', index=False, encoding='utf-8-sig')
    print("详细数据已保存: yearly_keywords_data.csv")

if __name__ == '__main__':
    main()
