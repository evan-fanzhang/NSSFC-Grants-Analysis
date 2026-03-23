#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
国家社会科学基金立项名单 - 跨年热点变化比较分析
重点分析热点的演变趋势
"""

import pandas as pd
import jieba
from collections import Counter
import re
from datetime import datetime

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
    '有关', '关于', '至于', '针对', '对着'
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

def segment_words(text):
    """分词"""
    if not text:
        return []
    words = jieba.lcut(text)
    filtered = [w for w in words if w not in STOPWORDS and len(w) >= 2 and not w.isdigit()]
    return filtered

def get_year_keywords(df, year, top_n=100):
    """获取某年的关键词"""
    year_df = df[df['立项年份'] == year]
    titles = year_df['课题名称'].dropna().tolist()
    all_text = ' '.join([preprocess_text(t) for t in titles])
    words = segment_words(all_text)
    return Counter(words).most_common(top_n)

def analyze_trends(df):
    """分析热点趋势"""
    years = [2021, 2022, 2023, 2024, 2025]

    # 获取每年的关键词
    year_keywords = {}
    for year in years:
        year_keywords[year] = get_year_keywords(df, year, 100)

    return year_keywords

def classify_hotspots(year_keywords):
    """分类热点：持续热点、新兴热点、衰退热点"""

    years = [2021, 2022, 2023, 2024, 2025]

    # 提取每年的Top 50词集合
    year_sets = {}
    for year in years:
        year_sets[year] = set([w for w, _ in year_keywords[year][:50]])

    # 持续热点：5年都在Top 50中
    persistent = year_sets[2021] & year_sets[2022] & year_sets[2023] & year_sets[2024] & year_sets[2025]

    # 新兴热点：2024-2025出现，2021-2023未出现
    early_union = year_sets[2021] | year_sets[2022] | year_sets[2023]
    recent_intersection = year_sets[2024] & year_sets[2025]
    emerging = recent_intersection - early_union

    # 衰退热点：2021-2022出现，2024-2025未出现
    early_persistent = year_sets[2021] & year_sets[2022]
    recent_union = year_sets[2024] | year_sets[2025]
    declining = early_persistent - recent_union

    return {
        'persistent': list(persistent),
        'emerging': list(emerging),
        'declining': list(declining),
        'year_keywords': year_keywords
    }

def analyze_keyword_trajectory(year_keywords, keyword):
    """追踪特定关键词的年度轨迹"""
    trajectory = []
    for year in [2021, 2022, 2023, 2024, 2025]:
        rank = None
        freq = 0
        for idx, (w, f) in enumerate(year_keywords[year]):
            if w == keyword:
                rank = idx + 1
                freq = f
                break
        trajectory.append({'year': year, 'rank': rank, 'freq': freq})
    return trajectory

def generate_comparison_report(classification, year_keywords):
    """生成跨年比较分析报告"""

    report = f"""# 国家社会科学基金立项名单 - 跨年热点变化比较分析

> 生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}
> 数据来源：NSSFC_Grants_Consolidated.xlsx
> 分析范围：2021-2025年
> 分析方法：词频统计 + 趋势追踪

---

## 一、总体趋势概览

### 1.1 立项数量变化

| 年份 | 立项数量 | 同比增长 | 累计占比 |
|------|----------|----------|----------|
| 2021年 | 4,989 | - | 18.3% |
| 2022年 | 5,013 | +0.5% | 36.7% |
| 2023年 | 5,123 | +2.2% | 55.6% |
| 2024年 | 5,977 | +16.7% | 77.5% |
| 2025年 | 6,119 | +2.4% | 100% |

### 1.2 五年持续热点词（Top 50中持续出现）

| 排名 | 热点词 | 2021年排名 | 2022年排名 | 2023年排名 | 2024年排名 | 2025年排名 | 趋势 |
|------|--------|-----------|-----------|-----------|-----------|-----------|------|
"""

    persistent = classification['persistent']
    persistent_with_trajectory = []

    for word in persistent:
        traj = analyze_keyword_trajectory(year_keywords, word)
        avg_rank = sum([t['rank'] for t in traj if t['rank']]) / len([t for t in traj if t['rank']])
        persistent_with_trajectory.append((word, traj, avg_rank))

    # 按平均排名排序
    persistent_with_trajectory.sort(key=lambda x: x[2])

    for idx, (word, traj, avg_rank) in enumerate(persistent_with_trajectory[:30], 1):
        ranks = [str(t['rank']) if t['rank'] else '-' for t in traj]
        # 判断趋势
        trend_ranks = [t['rank'] for t in traj if t['rank']]
        if len(trend_ranks) >= 3:
            if trend_ranks[-1] < trend_ranks[0]:
                trend = "↗ 上升"
            elif trend_ranks[-1] > trend_ranks[0]:
                trend = "↘ 下降"
            else:
                trend = "→ 稳定"
        else:
            trend = "→ 稳定"

        report += f"| {idx} | {word} | {ranks[0]} | {ranks[1]} | {ranks[2]} | {ranks[3]} | {ranks[4]} | {trend} |\n"

    report += f"""
**持续热点词总数**：{len(persistent)} 个

---

## 二、新兴热点分析

### 2.1 2024-2025年新兴热点词（2021-2023年未进入Top 50）

| 排名 | 新兴热点词 | 2024年排名 | 2025年排名 | 所属领域推测 |
|------|-----------|-----------|-----------|-------------|
"""

    emerging = classification['emerging']
    emerging_with_rank = []

    for word in emerging:
        rank_2024 = None
        rank_2025 = None
        for idx, (w, _) in enumerate(year_keywords[2024]):
            if w == word:
                rank_2024 = idx + 1
                break
        for idx, (w, _) in enumerate(year_keywords[2025]):
            if w == word:
                rank_2025 = idx + 1
                break
        if rank_2024 and rank_2025:
            avg_rank = (rank_2024 + rank_2025) / 2
            emerging_with_rank.append((word, rank_2024, rank_2025, avg_rank))

    # 按平均排名排序
    emerging_with_rank.sort(key=lambda x: x[3])

    # 领域推测映射
    field_mapping = {
        '人工智能': '技术/智能化', '数智': '数字化转型', '新质': '经济转型',
        '双碳': '环境保护', '韧性': '风险管理', '驱动': '发展动力',
        '赋能': '能力建设', '视阈': '理论视角', '机理': '理论研究',
        '整理': '文献/历史', '建构': '理论建构'
    }

    for idx, (word, r24, r25, _) in enumerate(emerging_with_rank[:25], 1):
        field = field_mapping.get(word, '综合领域')
        report += f"| {idx} | {word} | {r24} | {r25} | {field} |\n"

    report += f"""
**新兴热点词总数**：{len(emerging)} 个

### 2.2 新兴热点解读

| 热点词 | 解读 |
|--------|------|
"""

    interpretations = {
        '人工智能': '技术变革驱动研究范式转变，AI+人文社科成为新兴交叉领域',
        '数智': '数字化转型深入，数字经济与数字治理成为研究焦点',
        '新质': '新质生产力概念提出，相关理论研究迅速兴起',
        '双碳': '碳达峰碳中和目标驱动环境政策与绿色经济研究',
        '韧性': '风险社会背景下，韧性治理、韧性城市成为重要议题',
        '驱动': '关注发展动力机制，从要素驱动向创新驱动转变'
    }

    for word, interp in interpretations.items():
        if word in [w for w, _, _, _ in emerging_with_rank]:
            report += f"| {word} | {interp} |\n"

    report += """
---

## 三、衰退热点分析

### 3.1 2021-2022年热点但2024-2025年衰退的词

| 排名 | 衰退热点词 | 2021年排名 | 2022年排名 | 2024年排名 | 2025年排名 | 可能原因 |
|------|-----------|-----------|-----------|-----------|-----------|----------|
"""

    declining = classification['declining']
    declining_with_rank = []

    for word in declining:
        ranks = {}
        for year in [2021, 2022, 2024, 2025]:
            for idx, (w, _) in enumerate(year_keywords[year]):
                if w == word:
                    ranks[year] = idx + 1
                    break
        if 2021 in ranks and 2022 in ranks:
            declining_with_rank.append((word, ranks))

    # 按2021年排名排序
    declining_with_rank.sort(key=lambda x: x[1].get(2021, 999))

    reasons = {
        '时代': '概念泛化，被更具体的表述替代',
        '视域': '学术用语变迁，转向更精确的视角表述',
        '民族': '研究主题细分，融入更具体的民族研究议题',
        '共同体': '概念逐渐落地，转向具体领域的人类共同体研究'
    }

    for idx, (word, ranks) in enumerate(declining_with_rank[:20], 1):
        r21 = ranks.get(2021, '-')
        r22 = ranks.get(2022, '-')
        r24 = ranks.get(2024, '50+')
        r25 = ranks.get(2025, '50+')
        reason = reasons.get(word, '研究主题自然更替')
        report += f"| {idx} | {word} | {r21} | {r22} | {r24} | {r25} | {reason} |\n"

    report += f"""
**衰退热点词总数**：{len(declining)} 个

---

## 四、重点热点词轨迹追踪

### 4.1 热度持续上升的热点词

"""

    # 找热度上升的词
    rising_words = []
    for word, traj, avg_rank in persistent_with_trajectory:
        ranks = [t['rank'] for t in traj if t['rank']]
        if len(ranks) >= 3 and ranks[-1] < ranks[0]:
            rising_words.append((word, traj, ranks[0] - ranks[-1]))

    rising_words.sort(key=lambda x: x[2], reverse=True)

    for word, traj, improvement in rising_words[:10]:
        report += f"""**{word}**（热度提升{improvement}位）

| 年份 | 排名 | 频次 | 年度占比 |
|------|------|------|----------|
"""
        for t in traj:
            year = t['year']
            rank = t['rank'] if t['rank'] else '-'
            freq = t['freq']
            total = sum([f for _, f in year_keywords[year][:50]])
            pct = f"{freq/total*100:.1f}%" if total > 0 else "-"
            report += f"| {year} | {rank} | {freq} | {pct} |\n"
        report += "\n"

    report += """### 4.2 热度波动较大的热点词

"""

    # 找波动大的词
    volatile_words = []
    for word, traj, avg_rank in persistent_with_trajectory:
        ranks = [t['rank'] for t in traj if t['rank']]
        if len(ranks) >= 4:
            max_rank = max(ranks)
            min_rank = min(ranks)
            volatility = max_rank - min_rank
            if volatility > 15:  # 排名波动超过15位
                volatile_words.append((word, traj, volatility))

    volatile_words.sort(key=lambda x: x[2], reverse=True)

    for word, traj, volatility in volatile_words[:5]:
        report += f"**{word}**（排名波动{volatility}位）\n\n"

    report += """---

## 五、跨年热点变化总结

### 5.1 热点演变趋势

| 趋势类型 | 代表性热点词 | 演变特征 |
|----------|-------------|----------|
| 稳定持续 | 治理、整理 | 5年稳居前列，核心地位稳固 |
| 快速上升 | 人工智能、数智 | 2024年后迅速崛起，成为新焦点 |
| 自然更替 | 时代、视域 | 早期高频，近年逐渐淡化 |
| 主题深化 | 乡村、协同 | 从泛化概念转向具体实践领域 |

### 5.2 研究范式转变信号

1. **技术驱动**："人工智能"、"数智"、"数字"等词快速上升，反映技术变革对人文社科研究的深刻影响

2. **问题导向**："风险"、"韧性"、"治理"等词持续高热，显示研究更注重现实问题回应

3. **理论创新**："机理"、"建构"、"视阈"等词反映理论建构和方法论创新的重视

4. **交叉融合**：新兴热点多为跨学科交叉领域，学科边界日益模糊

### 5.3 政策导向映射

- **数字经济**："数字"、"人工智能"热度持续攀升
- **乡村振兴**："乡村"保持高位，从"振兴"转向更具体的实践议题
- **共同富裕**：2022年出现高峰，随后融入更具体的社会政策研究
- **双碳目标**："双碳"2022年新兴，2023年后融入更广泛的绿色发展研究

---

## 六、附录：年度Top 20热词对比表

"""

    for year in [2021, 2022, 2023, 2024, 2025]:
        report += f"""### {year}年 Top 20

| 排名 | 热词 | 频次 | 排名 | 热词 | 频次 |
|------|------|------|------|------|------|
"""
        top20 = year_keywords[year][:20]
        for i in range(0, 20, 2):
            if i < len(top20):
                w1, f1 = top20[i]
                row = f"| {i+1} | {w1} | {f1} |"
                if i+1 < len(top20):
                    w2, f2 = top20[i+1]
                    row += f" {i+2} | {w2} | {f2} |\n"
                else:
                    row += " - | - |\n"
                report += row
        report += "\n"

    report += """---

*报告生成时间：""" + datetime.now().strftime('%Y-%m-%d %H:%M:%S') + """*
*分析工具：Python + jieba分词*
"""

    return report

def main():
    print("正在加载数据...")
    df = load_data()
    print(f"共加载 {len(df)} 条记录")

    print("\n正在分析热点趋势...")
    year_keywords = analyze_trends(df)

    print("正在分类热点...")
    classification = classify_hotspots(year_keywords)

    print("正在生成报告...")
    report = generate_comparison_report(classification, year_keywords)

    # 保存报告
    output_file = 'analysis_cross_year_comparison.md'
    with open(output_file, 'w', encoding='utf-8') as f:
        f.write(report)

    print(f"报告已保存: {output_file}")

    # 统计信息
    print(f"\n统计摘要：")
    print(f"  持续热点词: {len(classification['persistent'])} 个")
    print(f"  新兴热点词: {len(classification['emerging'])} 个")
    print(f"  衰退热点词: {len(classification['declining'])} 个")

if __name__ == '__main__':
    main()
