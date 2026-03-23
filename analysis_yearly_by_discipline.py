#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
国家社会科学基金立项名单 - 分学科逐年热点分析
基于项目名称+学科分类的分析
"""

import pandas as pd
import jieba
import jieba.analyse
from collections import Counter
import re
from datetime import datetime

# 停用词列表
STOPWORDS = set([
    '的', '了', '和', '是', '在', '有', '我', '都', '个', '与', '也', '对', '为', '能',
    '很', '可以', '就', '不', '会', '要', '没有', '到', '更', '让', '但', '给', '上',
    '这', '能够', '他', '而', '及', '或', '但是', '以及', '研究', '基于', '视角',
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
    '随着', '趁', '当着', '沿着', '顺着', '由', '于', '在', '当', '从',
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
    text = re.sub(r'[^\u4e00-\u9fa5a-zA-Z]', ' ', str(text))
    text = re.sub(r'\s+', ' ', text).strip()
    return text

def extract_keywords(text, top_k=30):
    """提取关键词"""
    if not text:
        return []
    keywords = jieba.analyse.extract_tags(text, topK=top_k, withWeight=True)
    filtered = [(word, weight) for word, weight in keywords
                if word not in STOPWORDS and len(word) >= 2]
    return filtered

def segment_words(text):
    """分词并统计"""
    if not text:
        return []
    words = jieba.lcut(text)
    filtered = [w for w in words if w not in STOPWORDS and len(w) >= 2 and not w.isdigit()]
    return filtered

def analyze_discipline_year(df, discipline, year):
    """分析某一学科某一年的热点词"""
    # 筛选该学科该年份的数据
    disc_df = df[(df['所属学科'] == discipline) & (df['立项年份'] == year)]

    if len(disc_df) == 0:
        return None

    titles = disc_df['课题名称'].dropna().tolist()
    all_text = ' '.join([preprocess_text(t) for t in titles])

    words = segment_words(all_text)
    word_freq = Counter(words).most_common(30)
    keywords = extract_keywords(all_text, top_k=20)

    return {
        'discipline': discipline,
        'year': year,
        'count': len(disc_df),
        'word_freq': word_freq,
        'keywords': keywords
    }

def get_top_disciplines(df, top_n=10):
    """获取立项数量最多的学科"""
    disc_counts = df['所属学科'].value_counts().head(top_n)
    return disc_counts.index.tolist()

def generate_discipline_report(results_by_year, top_disciplines, discipline_counts):
    """生成学科分析报告"""

    report = f"""# 国家社会科学基金立项名单 - 分学科逐年热点分析

> 生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}
> 数据来源：NSSFC_Grants_Consolidated.xlsx
> 分析范围：2021-2025年，Top 10 学科

---

## 一、学科立项数量排名（Top 10）

| 排名 | 学科名称 | 2021年 | 2022年 | 2023年 | 2024年 | 2025年 | 总计 |
|------|----------|--------|--------|--------|--------|--------|------|
"""

    # 生成学科统计表
    for idx, disc in enumerate(top_disciplines, 1):
        row = f"| {idx} | {disc} |"
        total = 0
        for year in [2021, 2022, 2023, 2024, 2025]:
            count = results_by_year.get(year, {}).get(disc, {}).get('count', 0)
            row += f" {count} |"
            total += count
        row += f" {total} |\n"
        report += row

    report += """
---

## 二、各学科逐年研究热点

"""

    # 按学科组织内容
    for disc in top_disciplines:
        report += f"""### {disc}

"""
        # 该学科各年份的数据
        for year in [2021, 2022, 2023, 2024, 2025]:
            result = results_by_year.get(year, {}).get(disc)
            if result and result['count'] > 0:
                report += f"""#### {year}年（{result['count']}项）

**高频词 Top 10**：
"""
                # 高频词
                top_words = result['word_freq'][:10]
                words_str = '、'.join([f"{w}({c})" for w, c in top_words])
                report += words_str + "\n\n"

                # TF-IDF关键词
                report += "**关键词 Top 5**："
                top_keywords = result['keywords'][:5]
                kw_str = '、'.join([f"{w}" for w, _ in top_keywords])
                report += kw_str + "\n\n"

        report += "---\n\n"

    return report

def generate_trend_analysis(results_by_year, top_disciplines):
    """生成各学科热点趋势分析"""

    report = """## 三、学科热点趋势分析

### 3.1 持续热点（5年均出现的高频词）

| 学科 | 持续热点词 |
|------|-----------|
"""

    for disc in top_disciplines:
        # 获取该学科5年的高频词集合
        year_words = {}
        for year in [2021, 2022, 2023, 2024, 2025]:
            result = results_by_year.get(year, {}).get(disc)
            if result:
                year_words[year] = set([w for w, _ in result['word_freq'][:20]])

        # 找交集
        if len(year_words) == 5:
            common_words = year_words[2021]
            for year in [2022, 2023, 2024, 2025]:
                common_words = common_words & year_words[year]

            if common_words:
                report += f"| {disc} | {', '.join(list(common_words)[:10])} |\n"

    report += """
### 3.2 新兴热点（2024-2025年新出现）

| 学科 | 新兴热点词 |
|------|-----------|
"""

    for disc in top_disciplines:
        # 获取早期和近期的高频词
        early_words = set()
        recent_words = set()

        for year in [2021, 2022, 2023]:
            result = results_by_year.get(year, {}).get(disc)
            if result:
                early_words.update([w for w, _ in result['word_freq'][:30]])

        for year in [2024, 2025]:
            result = results_by_year.get(year, {}).get(disc)
            if result:
                recent_words.update([w for w, _ in result['word_freq'][:30]])

        # 找新增的
        new_words = recent_words - early_words
        if new_words:
            report += f"| {disc} | {', '.join(list(new_words)[:10])} |\n"

    report += """
### 3.3 热点变化轨迹

"""

    # 追踪每个学科的热词变化
    for disc in top_disciplines:
        report += f"""**{disc}**：

"""
        for year in [2021, 2022, 2023, 2024, 2025]:
            result = results_by_year.get(year, {}).get(disc)
            if result and result['count'] > 0:
                top5 = [w for w, _ in result['word_freq'][:5]]
                report += f"- {year}年：{' > '.join(top5)}\n"
        report += "\n"

    return report

def main():
    print("正在加载数据...")
    df = load_data()
    print(f"共加载 {len(df)} 条记录")

    # 获取Top 10学科
    top_disciplines = get_top_disciplines(df, 10)
    print(f"\nTop 10学科: {top_disciplines}")

    # 统计学科数量
    discipline_counts = df['所属学科'].value_counts()

    # 分析各年份各学科的热点
    results_by_year = {}
    for year in [2021, 2022, 2023, 2024, 2025]:
        print(f"\n正在分析 {year} 年...")
        results_by_year[year] = {}
        for disc in top_disciplines:
            result = analyze_discipline_year(df, disc, year)
            if result:
                results_by_year[year][disc] = result
                print(f"  {disc}: {result['count']}项")

    print("\n正在生成学科分析报告...")
    report = generate_discipline_report(results_by_year, top_disciplines, discipline_counts)

    print("正在生成趋势分析...")
    trend_report = generate_trend_analysis(results_by_year, top_disciplines)

    # 合并报告
    full_report = report + trend_report

    # 保存报告
    output_file = 'analysis_yearly_by_discipline.md'
    with open(output_file, 'w', encoding='utf-8') as f:
        f.write(full_report)

    print(f"报告已保存: {output_file}")

    # 保存详细数据
    print("正在保存详细数据...")
    all_data = []
    for year, disc_results in results_by_year.items():
        for disc, result in disc_results.items():
            if result:
                for word, freq in result['word_freq']:
                    all_data.append({
                        '年份': year,
                        '学科': disc,
                        '关键词': word,
                        '频次': freq,
                        '类型': '词频'
                    })
                for word, weight in result['keywords']:
                    all_data.append({
                        '年份': year,
                        '学科': disc,
                        '关键词': word,
                        'TF-IDF权重': weight,
                        '类型': 'TF-IDF'
                    })

    if all_data:
        detail_df = pd.DataFrame(all_data)
        detail_df.to_csv('yearly_discipline_keywords_data.csv', index=False, encoding='utf-8-sig')
        print("详细数据已保存: yearly_discipline_keywords_data.csv")

if __name__ == '__main__':
    main()
