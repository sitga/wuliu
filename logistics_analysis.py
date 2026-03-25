#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
物流配送效率分析脚本
功能：数据清洗、多维度分析与可视化
作者：数据分析团队
日期：2026
"""

import os
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib
from matplotlib import rcParams
import seaborn as sns
from scipy.stats import pearsonr
import warnings
warnings.filterwarnings('ignore')

# 配置Matplotlib支持中文显示
rcParams['font.sans-serif'] = ['Microsoft YaHei', 'SimHei', 'Arial Unicode MS']
rcParams['font.size'] = 10
rcParams['axes.unicode_minus'] = False

# 定义统一配色方案
COLORS = ['#1f77b4', '#ff7f0e', '#2ca02c', '#d62728', '#9467bd', '#8c564b']


class LogisticsAnalyzer:
    """物流配送效率分析器"""
    
    def __init__(self, input_path, output_dir='output'):
        """
        初始化分析器
        :param input_path: 输入数据路径
        :param output_dir: 输出目录
        """
        self.input_path = input_path
        self.output_dir = output_dir
        self.df_raw = None
        self.df_clean = None
        self.analysis_results = {}
        
        # 创建输出目录
        os.makedirs(output_dir, exist_ok=True)
        os.makedirs(os.path.join(output_dir, 'charts'), exist_ok=True)
    
    def load_data(self):
        """读取Excel/CSV数据"""
        print("=" * 60)
        print("【1/5】开始读取数据...")
        
        file_ext = os.path.splitext(self.input_path)[1].lower()
        
        try:
            if file_ext in ['.xlsx', '.xls']:
                self.df_raw = pd.read_excel(self.input_path)
            elif file_ext == '.csv':
                self.df_raw = pd.read_csv(self.input_path)
            else:
                raise ValueError("不支持的文件格式，请使用Excel或CSV文件")
            
            print(f"成功读取数据，共 {self.df_raw.shape[0]} 条记录，{self.df_raw.shape[1]} 个字段")
            print(f"字段列表: {list(self.df_raw.columns.tolist())}")
            
        except Exception as e:
            print(f"读取数据失败: {str(e)}")
            raise
    
    def clean_data(self):
        """数据清洗：完整性校验、异常值修正、缺失值处理、去重"""
        print("\n【2/5】开始数据清洗...")
        
        if self.df_raw is None:
            raise ValueError("请先读取数据")
        
        df = self.df_raw.copy()
        
        # 1. 字段完整性校验
        required_columns = ['运单号', '配送员ID', '出发网点', '目的区域', 
                         '下单时间', '取件时间', '配送完成时间', 
                         '配送距离', '配送费用', '是否超时', '客户评分']
        
        missing_cols = [col for col in required_columns if col not in df.columns]
        if missing_cols:
            raise ValueError(f"缺失必要字段: {missing_cols}")
        
        # 2. 去重（按运单号）
        dup_count = df.duplicated(subset=['运单号']).sum()
        if dup_count > 0:
            df = df.drop_duplicates(subset=['运单号'], keep='first')
            print(f"移除重复记录: {dup_count} 条")
        
        # 3. 异常值修正 - 配送距离≤0置1km
        df['配送距离'] = df['配送距离'].apply(lambda x: 1.0 if pd.notna(x) and x <= 0 else x)
        distance_fixed = (self.df_raw['配送距离'] <= 0).sum()
        if distance_fixed > 0:
            print(f"修正配送距离异常值: {distance_fixed} 条")
        
        # 4. 超时标记格式统一
        df['是否超时'] = df['是否超时'].astype(str).str.strip()
        df['是否超时'] = df['是否超时'].replace({
            '是': '是', '1': '是', '超时': '是',
            '否': '否', '0': '否', '未超时': '否',
            'nan': '否'})
        
        # 5. 时间格式转换
        for col in ['下单时间', '取件时间', '配送完成时间']:
            df[col] = pd.to_datetime(df[col], errors='coerce')
        
        # 计算配送时长（小时）
        df['配送时长_小时'] = (df['配送完成时间'] - df['取件时间']).dt.total_seconds() / 3600
        
        # 6. 缺失值处理 - 客户评分缺失填充均值
        score_na_count = df['客户评分'].isna().sum()
        if score_na_count > 0:
            score_mean = df['客户评分'].mean()
            df['客户评分'] = df['客户评分'].fillna(score_mean)
            print(f"填充客户评分缺失值: {score_na_count} 条")
        
        # 7. 其他数值字段缺失值处理
        df['配送费用'] = df['配送费用'].fillna(df['配送费用'].mean())
        df['配送距离'] = df['配送距离'].fillna(df['配送距离'].mean())
        
        self.df_clean = df
        print(f"数据清洗完成，剩余 {len(df)} 条有效记录")
        print(f"日期范围: {df['下单时间'].min().date()} 至 {df['下单时间'].max().date()}")
    
    def analyze_efficiency(self):
        """效率指标分析"""
        print("\n【3/5】开始多维度分析...")
        
        df = self.df_clean
        results = {}
        
        # 1. 各区域配送时长统计
        region_delivery = df.groupby('目的区域')['配送时长_小时'].agg(['mean', 'median', 'count']).round(2)
        region_delivery.columns = ['平均配送时长(小时)', '中位配送时长(小时)', '订单量']
        results['区域配送时长'] = region_delivery
        
        # 2. 超时率分析（超24小时）
        df['是否超时24h'] = df['配送时长_小时'] > 24
        timeout_rates = df.groupby('目的区域').agg({
            '是否超时24h': ['mean', 'sum'],
            '运单号': 'count'
        }).round(4)
        timeout_rates.columns = ['超时率', '超时订单数', '总订单数']
        timeout_rates['超时率'] = timeout_rates['超时率'].apply(lambda x: f"{x*100:.2f}%")
        results['区域超时率'] = timeout_rates
        
        # 3. 配送员人均配送量
        courier_volume = df.groupby('配送员ID').agg({
            '运单号': 'count',
            '配送时长_小时': 'mean',
            '是否超时24h': 'mean',
            '客户评分': 'mean'
        }).round(2)
        courier_volume.columns = ['配送量', '平均配送时长', '超时率', '平均评分']
        courier_volume = courier_volume.sort_values('配送量', ascending=False)
        results['配送员统计'] = courier_volume
        
        # 4. 成本分析 - 相关性
        # 配送费用与距离/时长的相关性
        corr_dist, p_dist = pearsonr(df['配送距离'], df['配送费用'])
        corr_duration, p_duration = pearsonr(df['配送时长_小时'], df['配送费用'])
        results['相关性分析'] = {
            '费用-距离相关性': round(corr_dist, 4),
            '费用-时长相关性': round(corr_duration, 4)
        }
        
        # 5. 高成本低效率订单（费用高于75%分位数且超时）
        cost_threshold = df['配送费用'].quantile(0.75)
        high_cost_low_efficiency = df[(df['配送费用'] >= cost_threshold) & (df['是否超时24h'] == True)]
        results['高成本低效率订单'] = high_cost_low_efficiency
        
        # 6. 服务分析 - 各配送员客户评分均值排行
        courier_ranking = courier_volume.sort_values('平均评分', ascending=False)
        results['配送员评分排行'] = courier_ranking
        
        # 7. 评分与超时率的关联
        results['整体统计'] = {
            '总订单数': len(df),
            '总超时率': f"{df['是否超时24h'].mean() * 100:.2f}%",
            '平均配送时长': f"{df['配送时长_小时'].mean():.2f} 小时",
            '平均客户评分': f"{df['客户评分'].mean():.2f}"
        }
        
        self.analysis_results = results
        print("多维度分析完成")
        
        # 输出关键指标概览
        print(f"总订单数: {results['整体统计']['总订单数']}")
        print(f"整体超时率: {results['整体统计']['总超时率']}")
        print(f"平均客户评分: {results['整体统计']['平均客户评分']}")
    
    def visualize(self):
        """可视化图表生成"""
        print("\n【4/5】开始生成可视化图表...")
        
        df = self.df_clean
        results = self.analysis_results
        chart_dir = os.path.join(self.output_dir, 'charts')
        
        # 1. 区域超时率对比柱状图
        self._plot_region_timeout(chart_dir)
        
        # 2. 配送时长分布直方图+箱线图
        self._plot_duration_dist(chart_dir)
        
        # 3. 配送员效率雷达图
        self._plot_courier_radar(chart_dir)
        
        # 4. 配送费用-距离散点图
        self._plot_cost_distance(chart_dir)
        
        print("可视化图表生成完成，已保存至 output/charts/ 目录")
    
    def _plot_region_timeout(self, chart_dir):
        """区域超时率对比柱状图"""
        plt.figure(figsize=(10, 6))
        
        timeout_data = self.analysis_results['区域超时率'].copy()
        timeout_data['超时率数值'] = timeout_data['超时率'].str.replace('%', '').astype(float)
        timeout_data = timeout_data.sort_values('超时率数值')
        
        ax = sns.barplot(x=timeout_data.index, y='超时率数值', data=timeout_data, palette=COLORS)
        
        # 添加数值标注
        for p in ax.patches:
            height = p.get_height()
            ax.text(p.get_x() + p.get_width()/2., height + 0.5,
                    f'{height:.1f}%',
                    ha='center', va='bottom')
        
        plt.title('各区域超时率对比', fontsize=14, pad=20)
        plt.xlabel('目的区域', fontsize=12)
        plt.ylabel('超时率 (%)', fontsize=12)
        plt.xticks(rotation=45)
        plt.tight_layout()
        plt.savefig(os.path.join(chart_dir, '区域超时率对比.png'), dpi=300, bbox_inches='tight')
        plt.close()
    
    def _plot_duration_dist(self, chart_dir):
        """配送时长分布直方图+箱线图"""
        fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(16, 6))
        
        # 直方图
        sns.histplot(data=self.df_clean, x='配送时长_小时', bins=30, kde=True, color=COLORS[0], ax=ax1)
        ax1.set_title('配送时长分布直方图', fontsize=12, pad=15)
        ax1.set_xlabel('配送时长(小时)', fontsize=10)
        ax1.set_ylabel('订单数量', fontsize=10)
        
        # 箱线图（按区域分组）
        sns.boxplot(data=self.df_clean, y='目的区域', x='配送时长_小时', palette=COLORS, ax=ax2)
        ax2.set_title('各区域配送时长箱线图', fontsize=12, pad=15)
        ax2.set_xlabel('配送时长(小时)', fontsize=10)
        ax2.set_ylabel('目的区域', fontsize=10)
        
        plt.tight_layout()
        plt.savefig(os.path.join(chart_dir, '配送时长分布.png'), dpi=300, bbox_inches='tight')
        plt.close()
    
    def _plot_courier_radar(self, chart_dir):
        """配送员效率雷达图"""
        courier_data = self.analysis_results['配送员统计'].head(10).copy()
        
        # 归一化处理
        courier_data['准时率'] = 100 - courier_data['超时率'] * 100
        courier_data['配送量_norm'] = courier_data['配送量'] / courier_data['配送量'].max() * 100
        courier_data['准时率_norm'] = courier_data['准时率']
        courier_data['评分_norm'] = courier_data['平均评分'] / 5 * 100
        
        labels = ['配送量', '准时率', '平均评分']
        num_vars = len(labels)
        angles = [n / float(num_vars) * 2 * np.pi for n in range(num_vars)]
        angles += angles[:1]  # 闭合
        
        plt.figure(figsize=(10, 10))
        ax = plt.subplot(111, polar=True)
        
        for i, (courier_id, row) in enumerate(courier_data.head(5).iterrows()):
            values = [row['配送量_norm'], row['准时率_norm'], row['评分_norm']]
            values += values[:1]
            ax.plot(angles, values, linewidth=2, linestyle='solid', label=f'配送员{courier_id}', color=COLORS[i % len(COLORS)])
            ax.fill(angles, values, alpha=0.1)
        
        ax.set_xticks(angles[:-1])
        ax.set_xticklabels(labels, fontsize=12)
        ax.set_ylim(0, 100)
        plt.title('Top5配送员效率雷达图', fontsize=14, pad=20)
        plt.legend(loc='upper right', bbox_to_anchor=(1.3, 1.0))
        plt.tight_layout()
        plt.savefig(os.path.join(chart_dir, '配送员效率雷达图.png'), dpi=300, bbox_inches='tight')
        plt.close()
    
    def _plot_cost_distance(self, chart_dir):
        """配送费用-距离散点图"""
        plt.figure(figsize=(10, 6))
        
        corr = self.analysis_results['相关性分析']['费用-距离相关性']
        
        sns.scatterplot(data=self.df_clean, x='配送距离', y='配送费用', color=COLORS[0], alpha=0.6, s=50)
        
        # 添加趋势线
        sns.regplot(data=self.df_clean, x='配送距离', y='配送费用', scatter=False, color=COLORS[1], line_kws={"lw":2})
        
        # 标注相关性系数
        plt.text(0.05, 0.95, f'相关系数: {corr:.4f}', transform=plt.gca().transAxes,
                 bbox=dict(boxstyle='round', facecolor='wheat', alpha=0.8))
        
        plt.title('配送费用与配送距离关系', fontsize=14, pad=20)
        plt.xlabel('配送距离(km)', fontsize=12)
        plt.ylabel('配送费用(元)', fontsize=12)
        plt.tight_layout()
        plt.savefig(os.path.join(chart_dir, '配送费用距离散点图.png'), dpi=300, bbox_inches='tight')
        plt.close()
    
    def generate_report(self):
        """生成分析报告"""
        print("\n【5/5】开始生成分析报告...")
        
        df = self.df_clean
        results = self.analysis_results
        
        report_content = "=" * 60 + "\n"
        report_content += "物流配送效率分析报告\n"
        report_content += "=" * 60 + "\n\n"
        
        # 1. 数据概览
        report_content += "一、数据概览\n"
        report_content += "-" * 40 + "\n"
        report_content += f"分析周期: {df['下单时间'].min().date()} 至 {df['下单时间'].max().date()}\n"
        report_content += f"有效订单数: {results['整体统计']['总订单数']}\n"
        report_content += f"涉及区域数: {df['目的区域'].nunique()}\n"
        report_content += f"配送员人数: {df['配送员ID'].nunique()}\n\n"
        
        # 2. 效率分析
        report_content += "二、效率分析\n"
        report_content += "-" * 40 + "\n"
        report_content += f"整体超时率: {results['整体统计']['总超时率']}\n"
        report_content += f"平均配送时长: {results['整体统计']['平均配送时长']}\n\n"
        
        report_content += "各区域配送时长统计:\n"
        report_content += results['区域配送时长'].to_string() + "\n\n"
        
        report_content += "各区域超时率统计:\n"
        report_content += results['区域超时率'].to_string() + "\n\n"
        
        # 3. 成本分析\n"
        report_content += "三、成本分析\n"
        report_content += "-" * 40 + "\n"
        report_content += f"配送费用与配送距离相关性: {results['相关性分析']['费用-距离相关性']}\n"
        report_content += f"配送费用与配送时长相关性: {results['相关性分析']['费用-时长相关性']}\n"
        report_content += f"高成本低效率订单数: {len(results['高成本低效率订单'])} (占比: {len(results['高成本低效率订单']) / len(df) * 100:.2f}%)\n\n"
        
        # 4. 服务分析\n"
        report_content += "四、服务分析\n"
        report_content += "-" * 40 + "\n"
        report_content += f"整体平均客户评分: {results['整体统计']['平均客户评分']}\n\n"
        
        report_content += "配送员评分排行Top5:\n"
        report_content += results['配送员评分排行'].head().to_string() + "\n\n"
        
        # 5. 优化建议\n"
        report_content += "五、配送优化建议\n"
        report_content += "-" * 40 + "\n"
        
        # 根据分析结果生成建议\n"
        high_timeout_regions = results['区域超时率'][results['区域超时率']['超时率'].str.replace('%', '').astype(float) > 20].index.tolist()
        
        if high_timeout_regions:
            report_content += f"1. 重点关注高超时区域: {', '.join(high_timeout_regions)}\n"
        
        report_content += "2. 建议对这些区域增加配送资源配置\n"
        
        low_score_couriers = results['配送员评分排行'].tail(3).index.tolist()
        if low_score_couriers:
            report_content += f"3. 关注低评分配送员: {', '.join(map(str, low_score_couriers))}\n"
        
        report_content += "4. 建议进行针对性培训或辅导\n"
        
        if results['相关性分析']['费用-距离相关性'] > 0.5:
            report_content += "5. 配送费用与距离相关性较强，建议优化路线规划\n"
        
        report_content += "6. 针对高成本低效率订单，建议核查原因并优化定价策略\n"
        
        # 保存报告
        with open(os.path.join(self.output_dir, '物流配送效率分析报告.txt'), 'w', encoding='utf-8') as f:
            f.write(report_content)
        
        # 保存清洗后的数据
        self.df_clean.to_excel(os.path.join(self.output_dir, '清洗后配送数据.xlsx'), index=False)
        
        print("分析报告生成完成！")
        print("=" * 60)
        print("\n分析结果已保存至 output/ 目录")
        print("=" * 60)
        
        # 打印关键建议
        print("\n" + report_content.split("五、配送优化建议")[1])


def main():
    """主函数"""
    import sys
    
    if len(sys.argv) < 2:
        print("使用方法: python logistics_analysis.py <数据文件路径>")
        print("示例: python logistics_analysis.py sample_data.csv")
        sys.exit(1)
    
    input_path = sys.argv[1]
    
    try:
        analyzer = LogisticsAnalyzer(input_path)
        analyzer.load_data()
        analyzer.clean_data()
        analyzer.analyze_efficiency()
        analyzer.visualize()
        analyzer.generate_report()
        
    except Exception as e:
        print(f"\n程序执行出错: {str(e)}")
        raise


if __name__ == "__main__":
    main()