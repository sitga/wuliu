# -*- coding: utf-8 -*-
"""
物流配送效率分析脚本
功能：数据清洗、多维度分析、可视化图表生成、分析报告输出
作者：物流数据分析团队
"""

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from matplotlib import font_manager
from datetime import datetime
import os
import warnings

warnings.filterwarnings('ignore')

plt.rcParams['font.sans-serif'] = ['SimHei', 'Microsoft YaHei', 'Arial Unicode MS']
plt.rcParams['axes.unicode_minus'] = False

COLORS = {
    'primary': '#2E86AB',
    'secondary': '#A23B72',
    'success': '#28A745',
    'warning': '#FFC107',
    'danger': '#DC3545',
    'info': '#17A2B8',
    'dark': '#343A40',
    'light': '#F8F9FA',
    'purple': '#6F42C1',
    'orange': '#FD7E14'
}
COLOR_LIST = [COLORS['primary'], COLORS['secondary'], COLORS['success'], 
              COLORS['warning'], COLORS['danger'], COLORS['info'], 
              COLORS['purple'], COLORS['orange']]

OUTPUT_DIR = 'output'
if not os.path.exists(OUTPUT_DIR):
    os.makedirs(OUTPUT_DIR)


# ============================================================
# 模块一：数据读取
# ============================================================

def read_delivery_data(file_path):
    """
    读取配送数据，支持Excel和CSV格式
    
    参数:
        file_path: 数据文件路径
    
    返回:
        DataFrame: 原始数据
    """
    print("=" * 60)
    print("【数据读取】开始读取数据...")
    
    if file_path.endswith('.xlsx') or file_path.endswith('.xls'):
        df = pd.read_excel(file_path, engine='openpyxl')
    elif file_path.endswith('.csv'):
        df = pd.read_csv(file_path, encoding='utf-8-sig')
    else:
        raise ValueError("不支持的文件格式，请使用Excel或CSV文件")
    
    print(f"✓ 成功读取 {len(df)} 条记录")
    print(f"✓ 数据字段: {list(df.columns)}")
    print(f"✓ 数据形状: {df.shape}")
    
    return df


# ============================================================
# 模块二：数据清洗
# ============================================================

def clean_delivery_data(df):
    """
    数据清洗：
    1. 字段完整性校验
    2. 异常值修正（配送距离≤0置1km、超时标记格式统一）
    3. 缺失值处理（客户评分缺失填充均值）
    4. 去重（按运单号）
    
    参数:
        df: 原始数据
    
    返回:
        DataFrame: 清洗后的数据
    """
    print("\n" + "=" * 60)
    print("【数据清洗】开始清洗数据...")
    
    df_clean = df.copy()
    original_count = len(df_clean)
    
    print("\n--- 字段完整性校验 ---")
    required_columns = ['运单号', '配送员ID', '出发网点', '目的区域', '下单时间', 
                        '取件时间', '配送完成时间', '配送距离(km)', '配送费用(元)', 
                        '是否超时', '客户评分']
    
    missing_columns = [col for col in required_columns if col not in df_clean.columns]
    if missing_columns:
        print(f"⚠ 缺少字段: {missing_columns}")
        for col in missing_columns:
            df_clean[col] = None
        print(f"✓ 已补充缺失字段")
    else:
        print(f"✓ 所有必填字段完整")
    
    null_counts = df_clean.isnull().sum()
    null_summary = null_counts[null_counts > 0]
    if len(null_summary) > 0:
        print(f"✓ 缺失值统计:")
        for col, count in null_summary.items():
            print(f"    {col}: {count}条 ({count/len(df_clean)*100:.2f}%)")
    else:
        print(f"✓ 无缺失值")
    
    print("\n--- 异常值修正 ---")
    distance_invalid = (df_clean['配送距离(km)'] <= 0).sum()
    if distance_invalid > 0:
        df_clean.loc[df_clean['配送距离(km)'] <= 0, '配送距离(km)'] = 1
        print(f"✓ 修正配送距离≤0的记录: {distance_invalid}条")
    else:
        print(f"✓ 配送距离无异常值")
    
    overtime_mapping = {
        '是': '是', 'Y': '是', '1': '是', 'True': '是', 'true': '是',
        '否': '否', 'N': '否', '0': '否', 'False': '否', 'false': '否'
    }
    df_clean['是否超时'] = df_clean['是否超时'].astype(str).str.strip().map(
        lambda x: overtime_mapping.get(x, '否')
    )
    print(f"✓ 超时标记格式已统一")
    
    print("\n--- 缺失值处理 ---")
    if df_clean['客户评分'].isnull().sum() > 0:
        mean_rating = df_clean['客户评分'].mean()
        if pd.isna(mean_rating):
            mean_rating = 4.0
        df_clean['客户评分'].fillna(round(mean_rating, 1), inplace=True)
        print(f"✓ 客户评分缺失值已用均值 {mean_rating:.2f} 填充")
    else:
        print(f"✓ 客户评分无缺失值")
    
    print("\n--- 去重处理 ---")
    before_dedup = len(df_clean)
    df_clean = df_clean.drop_duplicates(subset=['运单号'], keep='first')
    after_dedup = len(df_clean)
    duplicates_removed = before_dedup - after_dedup
    print(f"✓ 去除重复运单: {duplicates_removed}条")
    
    df_clean = df_clean.reset_index(drop=True)
    
    print(f"\n--- 清洗结果汇总 ---")
    print(f"✓ 原始记录数: {original_count}")
    print(f"✓ 清洗后记录数: {len(df_clean)}")
    print(f"✓ 有效记录数: {len(df_clean)}")
    
    return df_clean


# ============================================================
# 模块三：维度分析
# ============================================================

def calculate_time_features(df):
    """
    计算时间相关特征
    
    参数:
        df: 清洗后的数据
    
    返回:
        DataFrame: 添加时间特征后的数据
    """
    df = df.copy()
    
    df['下单时间_dt'] = pd.to_datetime(df['下单时间'], errors='coerce')
    df['取件时间_dt'] = pd.to_datetime(df['取件时间'], errors='coerce')
    df['配送完成时间_dt'] = pd.to_datetime(df['配送完成时间'], errors='coerce')
    
    df['下单到取件时长(分钟)'] = (df['取件时间_dt'] - df['下单时间_dt']).dt.total_seconds() / 60
    df['配送时长(小时)'] = (df['配送完成时间_dt'] - df['取件时间_dt']).dt.total_seconds() / 3600
    
    df['是否超时_bool'] = df['是否超时'] == '是'
    
    df.loc[df['配送时长(小时)'] > 24, '是否超时_bool'] = True
    df.loc[df['配送时长(小时)'] > 24, '是否超时'] = '是'
    
    return df


def analyze_efficiency(df):
    """
    效率指标分析：
    1. 各区域配送时长均值/中位数
    2. 区域超时率（超24小时）
    3. 配送员人均配送量
    
    参数:
        df: 添加时间特征后的数据
    
    返回:
        dict: 效率分析结果
    """
    print("\n" + "=" * 60)
    print("【维度分析】效率指标分析...")
    
    results = {}
    
    print("\n--- 各区域配送时长统计 ---")
    region_stats = df.groupby('目的区域').agg({
        '配送时长(小时)': ['mean', 'median', 'std', 'min', 'max'],
        '运单号': 'count'
    }).round(2)
    region_stats.columns = ['平均时长(h)', '中位时长(h)', '标准差', '最短时长(h)', 
                            '最长时长(h)', '订单数']
    region_stats = region_stats.sort_values('平均时长(h)', ascending=False)
    print(region_stats)
    results['region_stats'] = region_stats
    
    print("\n--- 各区域超时率统计 ---")
    region_overtime = df.groupby('目的区域').agg({
        '是否超时_bool': ['sum', 'count']
    })
    region_overtime.columns = ['超时数', '总数']
    region_overtime['超时率'] = (region_overtime['超时数'] / region_overtime['总数'] * 100).round(2)
    region_overtime = region_overtime.sort_values('超时率', ascending=False)
    print(region_overtime)
    results['region_overtime'] = region_overtime
    
    print("\n--- 配送员人均配送量 ---")
    courier_stats = df.groupby('配送员ID').agg({
        '运单号': 'count',
        '配送时长(小时)': 'mean',
        '是否超时_bool': 'sum'
    }).round(2)
    courier_stats.columns = ['配送量', '平均时长(h)', '超时数']
    courier_stats['超时率(%)'] = (courier_stats['超时数'] / courier_stats['配送量'] * 100).round(2)
    courier_stats = courier_stats.sort_values('配送量', ascending=False)
    print(f"配送员总数: {len(courier_stats)}")
    print(f"人均配送量: {courier_stats['配送量'].mean():.1f}单")
    print(f"最高配送量: {courier_stats['配送量'].max()}单")
    print(f"最低配送量: {courier_stats['配送量'].min()}单")
    results['courier_stats'] = courier_stats
    
    return results


def analyze_cost(df):
    """
    成本分析：
    1. 配送费用与距离的相关性
    2. 配送费用与时长的相关性
    3. 筛选高成本低效率订单（费用高且超时）
    
    参数:
        df: 添加时间特征后的数据
    
    返回:
        dict: 成本分析结果
    """
    print("\n" + "=" * 60)
    print("【维度分析】成本分析...")
    
    results = {}
    
    print("\n--- 配送费用与各因素相关性分析 ---")
    corr_distance = df['配送费用(元)'].corr(df['配送距离(km)'])
    corr_time = df['配送费用(元)'].corr(df['配送时长(小时)'])
    corr_rating = df['配送费用(元)'].corr(df['客户评分'])
    
    print(f"✓ 配送费用与配送距离相关系数: {corr_distance:.4f}")
    print(f"✓ 配送费用与配送时长相关系数: {corr_time:.4f}")
    print(f"✓ 配送费用与客户评分相关系数: {corr_rating:.4f}")
    
    results['corr_distance'] = corr_distance
    results['corr_time'] = corr_time
    results['corr_rating'] = corr_rating
    
    print("\n--- 高成本低效率订单筛选 ---")
    fee_threshold = df['配送费用(元)'].quantile(0.75)
    high_cost_orders = df[df['配送费用(元)'] > fee_threshold]
    high_cost_low_efficiency = high_cost_orders[high_cost_orders['是否超时_bool'] == True]
    
    print(f"费用阈值(75分位): {fee_threshold:.2f}元")
    print(f"高费用订单数: {len(high_cost_orders)}条")
    print(f"高费用且超时订单数: {len(high_cost_low_efficiency)}条")
    print(f"占比: {len(high_cost_low_efficiency)/len(high_cost_orders)*100:.2f}%")
    
    results['high_cost_low_efficiency'] = high_cost_low_efficiency
    results['fee_threshold'] = fee_threshold
    
    cost_by_region = df.groupby('目的区域')['配送费用(元)'].agg(['mean', 'median']).round(2)
    cost_by_region.columns = ['平均费用', '中位费用']
    cost_by_region = cost_by_region.sort_values('平均费用', ascending=False)
    print("\n--- 各区域配送费用统计 ---")
    print(cost_by_region)
    results['cost_by_region'] = cost_by_region
    
    return results


def analyze_service(df):
    """
    服务分析：
    1. 各配送员客户评分均值排行
    2. 评分与超时率的关联分析
    
    参数:
        df: 添加时间特征后的数据
    
    返回:
        dict: 服务分析结果
    """
    print("\n" + "=" * 60)
    print("【维度分析】服务分析...")
    
    results = {}
    
    print("\n--- 配送员客户评分排行 ---")
    courier_rating = df.groupby('配送员ID').agg({
        '客户评分': ['mean', 'std', 'count']
    }).round(2)
    courier_rating.columns = ['平均评分', '评分标准差', '评分数']
    courier_rating = courier_rating.sort_values('平均评分', ascending=False)
    courier_rating = courier_rating.dropna(subset=['平均评分'])
    
    print("评分TOP5配送员:")
    print(courier_rating.head(5))
    print("\n评分最低5位配送员:")
    print(courier_rating.tail(5))
    
    results['courier_rating'] = courier_rating
    
    print("\n--- 评分与超时率关联分析 ---")
    rating_bins = [0, 3, 3.5, 4, 4.5, 5]
    rating_labels = ['1-3分', '3-3.5分', '3.5-4分', '4-4.5分', '4.5-5分']
    df['评分区间'] = pd.cut(df['客户评分'], bins=rating_bins, labels=rating_labels)
    
    rating_overtime = df.groupby('评分区间').agg({
        '是否超时_bool': ['sum', 'count', 'mean']
    })
    rating_overtime.columns = ['超时数', '总数', '超时率']
    rating_overtime['超时率'] = (rating_overtime['超时率'] * 100).round(2)
    print(rating_overtime)
    
    corr_rating_overtime = df['客户评分'].corr(df['是否超时_bool'].astype(int))
    print(f"\n评分与超时相关性系数: {corr_rating_overtime:.4f}")
    
    results['rating_overtime'] = rating_overtime
    results['corr_rating_overtime'] = corr_rating_overtime
    
    return results


# ============================================================
# 模块四：可视化
# ============================================================

def plot_region_overtime(df, region_overtime):
    """
    区域超时率对比柱状图（带数值标注）
    
    参数:
        df: 数据
        region_overtime: 区域超时率数据
    """
    print("\n--- 生成区域超时率对比柱状图 ---")
    
    fig, ax = plt.subplots(figsize=(12, 6))
    
    regions = region_overtime.index.tolist()
    overtime_rates = region_overtime['超时率'].tolist()
    
    bars = ax.bar(regions, overtime_rates, color=COLOR_LIST[:len(regions)], 
                  edgecolor='white', linewidth=1.5)
    
    for bar, rate in zip(bars, overtime_rates):
        height = bar.get_height()
        ax.annotate(f'{rate:.1f}%',
                    xy=(bar.get_x() + bar.get_width() / 2, height),
                    xytext=(0, 3),
                    textcoords="offset points",
                    ha='center', va='bottom',
                    fontsize=11, fontweight='bold')
    
    ax.set_xlabel('目的区域', fontsize=12, fontweight='bold')
    ax.set_ylabel('超时率 (%)', fontsize=12, fontweight='bold')
    ax.set_title('各区域配送超时率对比', fontsize=14, fontweight='bold', pad=15)
    
    ax.set_ylim(0, max(overtime_rates) * 1.2)
    ax.grid(axis='y', alpha=0.3, linestyle='--')
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    
    plt.tight_layout()
    plt.savefig(f'{OUTPUT_DIR}/region_overtime.png', dpi=150, bbox_inches='tight')
    plt.close()
    print(f"✓ 已保存: {OUTPUT_DIR}/region_overtime.png")


def plot_delivery_time_distribution(df):
    """
    配送时长分布直方图+箱线图（按区域分组）
    
    参数:
        df: 数据
    """
    print("\n--- 生成配送时长分布图 ---")
    
    fig, axes = plt.subplots(2, 1, figsize=(14, 10))
    
    regions = df['目的区域'].unique()
    
    ax1 = axes[0]
    for i, region in enumerate(regions):
        region_data = df[df['目的区域'] == region]['配送时长(小时)']
        ax1.hist(region_data, bins=30, alpha=0.6, label=region, color=COLOR_LIST[i % len(COLOR_LIST)])
    
    ax1.set_xlabel('配送时长 (小时)', fontsize=12)
    ax1.set_ylabel('订单数量', fontsize=12)
    ax1.set_title('配送时长分布直方图（按区域）', fontsize=14, fontweight='bold')
    ax1.legend(loc='upper right')
    ax1.grid(alpha=0.3, linestyle='--')
    ax1.spines['top'].set_visible(False)
    ax1.spines['right'].set_visible(False)
    
    ax2 = axes[1]
    box_data = [df[df['目的区域'] == region]['配送时长(小时)'].dropna() for region in regions]
    bp = ax2.boxplot(box_data, labels=regions, patch_artist=True)
    
    for patch, color in zip(bp['boxes'], COLOR_LIST[:len(regions)]):
        patch.set_facecolor(color)
        patch.set_alpha(0.7)
    
    ax2.set_xlabel('目的区域', fontsize=12)
    ax2.set_ylabel('配送时长 (小时)', fontsize=12)
    ax2.set_title('配送时长箱线图（按区域）', fontsize=14, fontweight='bold')
    ax2.grid(axis='y', alpha=0.3, linestyle='--')
    ax2.spines['top'].set_visible(False)
    ax2.spines['right'].set_visible(False)
    
    plt.tight_layout()
    plt.savefig(f'{OUTPUT_DIR}/delivery_time_distribution.png', dpi=150, bbox_inches='tight')
    plt.close()
    print(f"✓ 已保存: {OUTPUT_DIR}/delivery_time_distribution.png")


def plot_courier_radar(df, courier_stats):
    """
    配送员效率雷达图（维度：配送量、准时率、评分）
    
    参数:
        df: 数据
        courier_stats: 配送员统计数据
    """
    print("\n--- 生成配送员效率雷达图 ---")
    
    courier_rating = df.groupby('配送员ID').agg({
        '客户评分': 'mean',
        '是否超时_bool': 'mean'
    }).round(3)
    courier_rating.columns = ['平均评分', '准时率']
    courier_rating['准时率'] = (1 - courier_rating['准时率']) * 100
    
    courier_combined = courier_stats[['配送量']].join(courier_rating)
    courier_combined = courier_combined.dropna()
    
    courier_combined['配送量_norm'] = (courier_combined['配送量'] - courier_combined['配送量'].min()) / \
                                       (courier_combined['配送量'].max() - courier_combined['配送量'].min()) * 100
    courier_combined['评分_norm'] = (courier_combined['平均评分'] - courier_combined['平均评分'].min()) / \
                                     (courier_combined['平均评分'].max() - courier_combined['平均评分'].min()) * 100
    
    top_couriers = courier_combined.nlargest(6, '配送量')
    
    fig, ax = plt.subplots(figsize=(10, 10), subplot_kw=dict(projection='polar'))
    
    categories = ['配送量', '准时率', '评分']
    num_vars = len(categories)
    angles = [n / float(num_vars) * 2 * np.pi for n in range(num_vars)]
    angles += angles[:1]
    
    colors = COLOR_LIST[:len(top_couriers)]
    
    for idx, (courier_id, row) in enumerate(top_couriers.iterrows()):
        values = [row['配送量_norm'], row['准时率'], row['评分_norm']]
        values += values[:1]
        
        ax.plot(angles, values, 'o-', linewidth=2, label=courier_id, color=colors[idx])
        ax.fill(angles, values, alpha=0.15, color=colors[idx])
    
    ax.set_xticks(angles[:-1])
    ax.set_xticklabels(categories, fontsize=12, fontweight='bold')
    ax.set_ylim(0, 100)
    ax.set_title('配送员效率雷达图（TOP6配送量）', fontsize=14, fontweight='bold', pad=20)
    ax.legend(loc='upper right', bbox_to_anchor=(1.3, 1.0))
    
    plt.tight_layout()
    plt.savefig(f'{OUTPUT_DIR}/courier_efficiency_radar.png', dpi=150, bbox_inches='tight')
    plt.close()
    print(f"✓ 已保存: {OUTPUT_DIR}/courier_efficiency_radar.png")


def plot_cost_distance_scatter(df, corr_distance):
    """
    配送费用-距离散点图（标注相关性系数）
    
    参数:
        df: 数据
        corr_distance: 相关系数
    """
    print("\n--- 生成配送费用-距离散点图 ---")
    
    fig, ax = plt.subplots(figsize=(12, 8))
    
    regions = df['目的区域'].unique()
    
    for i, region in enumerate(regions):
        region_data = df[df['目的区域'] == region]
        ax.scatter(region_data['配送距离(km)'], region_data['配送费用(元)'],
                   alpha=0.6, label=region, color=COLOR_LIST[i % len(COLOR_LIST)], s=50)
    
    z = np.polyfit(df['配送距离(km)'], df['配送费用(元)'], 1)
    p = np.poly1d(z)
    x_line = np.linspace(df['配送距离(km)'].min(), df['配送距离(km)'].max(), 100)
    ax.plot(x_line, p(x_line), "r--", linewidth=2, label='趋势线')
    
    textstr = f'相关系数: r = {corr_distance:.4f}'
    props = dict(boxstyle='round', facecolor='wheat', alpha=0.8)
    ax.text(0.05, 0.95, textstr, transform=ax.transAxes, fontsize=12,
            verticalalignment='top', bbox=props)
    
    ax.set_xlabel('配送距离 (km)', fontsize=12, fontweight='bold')
    ax.set_ylabel('配送费用 (元)', fontsize=12, fontweight='bold')
    ax.set_title('配送费用与配送距离关系散点图', fontsize=14, fontweight='bold')
    ax.legend(loc='lower right', fontsize=10)
    ax.grid(alpha=0.3, linestyle='--')
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    
    plt.tight_layout()
    plt.savefig(f'{OUTPUT_DIR}/cost_distance_scatter.png', dpi=150, bbox_inches='tight')
    plt.close()
    print(f"✓ 已保存: {OUTPUT_DIR}/cost_distance_scatter.png")


# ============================================================
# 模块五：报告生成
# ============================================================

def generate_analysis_report(df, efficiency_results, cost_results, service_results):
    """
    生成文字版分析报告
    
    参数:
        df: 清洗后的数据
        efficiency_results: 效率分析结果
        cost_results: 成本分析结果
        service_results: 服务分析结果
    
    返回:
        str: 分析报告内容
    """
    print("\n" + "=" * 60)
    print("【报告生成】正在生成分析报告...")
    
    report_lines = []
    report_lines.append("=" * 70)
    report_lines.append("                物流配送效率分析报告")
    report_lines.append("=" * 70)
    report_lines.append(f"生成时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    report_lines.append("")
    
    report_lines.append("【一、数据概览】")
    report_lines.append(f"  - 总订单数: {len(df)} 笔")
    report_lines.append(f"  - 配送员数量: {df['配送员ID'].nunique()} 人")
    report_lines.append(f"  - 覆盖区域: {df['目的区域'].nunique()} 个")
    report_lines.append(f"  - 覆盖网点: {df['出发网点'].nunique()} 个")
    report_lines.append("")
    
    report_lines.append("【二、效率指标分析】")
    
    region_stats = efficiency_results['region_stats']
    report_lines.append(f"  1. 各区域配送时长:")
    for idx, row in region_stats.head(3).iterrows():
        report_lines.append(f"     - {idx}: 平均 {row['平均时长(h)']}h, 中位 {row['中位时长(h)']}h")
    
    region_overtime = efficiency_results['region_overtime']
    avg_overtime_rate = region_overtime['超时率'].mean()
    report_lines.append(f"  2. 整体超时率: {avg_overtime_rate:.2f}%")
    worst_region = region_overtime.index[0]
    worst_rate = region_overtime.iloc[0]['超时率']
    report_lines.append(f"     - 超时率最高区域: {worst_region} ({worst_rate:.2f}%)")
    
    courier_stats = efficiency_results['courier_stats']
    report_lines.append(f"  3. 配送员效率:")
    report_lines.append(f"     - 人均配送量: {courier_stats['配送量'].mean():.1f} 单")
    top_courier = courier_stats['配送量'].idxmax()
    report_lines.append(f"     - 最高配送量: {top_courier} ({courier_stats.loc[top_courier, '配送量']} 单)")
    
    report_lines.append("")
    report_lines.append("【三、成本分析】")
    report_lines.append(f"  1. 配送费用与距离相关性: r = {cost_results['corr_distance']:.4f}")
    if cost_results['corr_distance'] > 0.5:
        report_lines.append("     结论: 费用与距离呈较强正相关")
    elif cost_results['corr_distance'] > 0.3:
        report_lines.append("     结论: 费用与距离呈中等正相关")
    else:
        report_lines.append("     结论: 费用与距离相关性较弱")
    
    report_lines.append(f"  2. 配送费用与时长相关性: r = {cost_results['corr_time']:.4f}")
    high_cost_count = len(cost_results['high_cost_low_efficiency'])
    report_lines.append(f"  3. 高成本低效率订单: {high_cost_count} 笔")
    
    report_lines.append("")
    report_lines.append("【四、服务质量分析】")
    courier_rating = service_results['courier_rating']
    top_rated = courier_rating.head(3)
    report_lines.append("  1. 评分TOP3配送员:")
    for courier_id, row in top_rated.iterrows():
        report_lines.append(f"     - {courier_id}: {row['平均评分']:.2f} 分 ({int(row['评分数'])}单)")
    
    corr = service_results['corr_rating_overtime']
    report_lines.append(f"  2. 评分与超时率相关性: r = {corr:.4f}")
    if corr < -0.3:
        report_lines.append("     结论: 超时会导致客户评分明显下降")
    else:
        report_lines.append("     结论: 超时对评分影响有限")
    
    report_lines.append("")
    report_lines.append("【五、优化建议】")
    
    report_lines.append("  基于以上分析，提出以下优化建议:")
    report_lines.append("")
    
    if avg_overtime_rate > 15:
        report_lines.append("  1. [时效优化] 整体超时率偏高，建议:")
        report_lines.append("     - 优化各区域配送路线规划")
        report_lines.append("     - 增加热门区域配送运力")
        report_lines.append("     - 建立超时预警机制")
    else:
        report_lines.append("  1. [时效优化] 时效表现良好，建议持续监控重点区域")
    
    if worst_rate > 20:
        report_lines.append(f"  2. [区域重点] {worst_region}超时率最高({worst_rate:.1f}%)，建议:")
        report_lines.append("     - 分析该区域配送难点")
        report_lines.append("     - 调整该区域配送资源配置")
    
    report_lines.append("  3. [成本控制] 高成本低效率订单需重点关注:")
    report_lines.append("     - 建立费用异常预警")
    report_lines.append("     - 优化长途订单定价策略")
    
    low_rated = courier_rating[courier_rating['平均评分'] < 3.5]
    if len(low_rated) > 0:
        report_lines.append(f"  4. [人员管理] {len(low_rated)}位配送员评分偏低，需加强培训")
    
    report_lines.append("")
    report_lines.append("=" * 70)
    report_lines.append("                        报告结束")
    report_lines.append("=" * 70)
    
    report_content = "\n".join(report_lines)
    
    report_file = f'{OUTPUT_DIR}/analysis_report.txt'
    with open(report_file, 'w', encoding='utf-8') as f:
        f.write(report_content)
    
    print(f"✓ 分析报告已保存至: {report_file}")
    
    return report_content


def save_cleaned_data(df, output_file):
    """
    保存清洗后的数据
    
    参数:
        df: 清洗后的数据
        output_file: 输出文件路径
    """
    columns_to_save = ['运单号', '配送员ID', '出发网点', '目的区域', 
                       '下单时间', '取件时间', '配送完成时间', 
                       '配送距离(km)', '配送费用(元)', '是否超时', '客户评分']
    
    available_columns = [col for col in columns_to_save if col in df.columns]
    df_output = df[available_columns]
    
    if output_file.endswith('.xlsx'):
        df_output.to_excel(output_file, index=False, engine='openpyxl')
    else:
        df_output.to_csv(output_file, index=False, encoding='utf-8-sig')
    
    print(f"✓ 清洗后数据已保存至: {output_file}")


# ============================================================
# 主函数
# ============================================================

def main():
    """
    主函数：执行完整的物流配送效率分析流程
    """
    print("\n" + "=" * 70)
    print("          物流配送效率分析系统 v1.0")
    print("=" * 70)
    
    input_file = 'sample_delivery_data.xlsx'
    
    if not os.path.exists(input_file):
        print(f"\n⚠ 数据文件不存在，正在生成示例数据...")
        from generate_sample_data import generate_sample_data
        generate_sample_data(num_records=500, output_format='excel')
        print()
    
    df = read_delivery_data(input_file)
    
    df_clean = clean_delivery_data(df)
    
    df_clean = calculate_time_features(df_clean)
    
    efficiency_results = analyze_efficiency(df_clean)
    cost_results = analyze_cost(df_clean)
    service_results = analyze_service(df_clean)
    
    print("\n" + "=" * 60)
    print("【可视化】生成分析图表...")
    
    region_overtime = efficiency_results['region_overtime']
    courier_stats = efficiency_results['courier_stats']
    corr_distance = cost_results['corr_distance']
    
    plot_region_overtime(df_clean, region_overtime)
    plot_delivery_time_distribution(df_clean)
    plot_courier_radar(df_clean, courier_stats)
    plot_cost_distance_scatter(df_clean, corr_distance)
    
    report = generate_analysis_report(
        df_clean, efficiency_results, cost_results, service_results
    )
    
    print("\n" + report)
    
    save_cleaned_data(df_clean, f'{OUTPUT_DIR}/cleaned_delivery_data.xlsx')
    
    print("\n" + "=" * 70)
    print("          分析完成！所有输出文件已保存至 output 目录")
    print("=" * 70)
    print(f"""
输出文件列表:
  - analysis_report.txt    : 分析报告（文字版）
  - cleaned_delivery_data.xlsx : 清洗后的数据
  - region_overtime.png   : 区域超时率对比图
  - delivery_time_distribution.png : 配送时长分布图
  - courier_efficiency_radar.png : 配送员效率雷达图
  - cost_distance_scatter.png : 费用-距离散点图
""")


if __name__ == '__main__':
    main()
