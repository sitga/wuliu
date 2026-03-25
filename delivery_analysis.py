# -*- coding: utf-8 -*-
"""
物流配送效率分析脚本
===================
面向物流运营人员的本地数据分析工具，支持配送数据的清洗、多维度分析与可视化

功能模块：
1. 数据读取：支持Excel/CSV格式
2. 数据清洗：字段校验、异常值修正、缺失值处理、去重
3. 维度分析：效率指标、成本分析、服务分析
4. 可视化：柱状图、直方图、雷达图、散点图
5. 报告生成：文字分析报告 + 优化建议

作者：物流数据分析系统
版本：1.0.0
"""

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib
from datetime import datetime, timedelta
import os
import warnings
from scipy import stats

# 设置中文字体支持 - 尝试多种字体方案
def setup_chinese_font():
    """配置中文字体，返回使用的字体名称"""
    import matplotlib.font_manager as fm
    
    # 定义可能的中文字体列表（按优先级）
    chinese_fonts = [
        'SimHei', 'Microsoft YaHei', 'SimSun', 'NSimSun', 'FangSong', 'KaiTi',
        'WenQuanYi Micro Hei', 'WenQuanYi Zen Hei', 'Noto Sans CJK SC',
        'Source Han Sans SC', 'Arial Unicode MS', 'Segoe UI'
    ]
    
    # 获取系统中可用的字体
    available_fonts = [f.name for f in fm.fontManager.ttflist]
    
    for font in chinese_fonts:
        if font in available_fonts:
            plt.rcParams['font.sans-serif'] = [font] + ['DejaVu Sans']
            plt.rcParams['axes.unicode_minus'] = False
            return font
    
    # 如果没有找到中文字体，使用默认配置
    plt.rcParams['font.family'] = 'sans-serif'
    plt.rcParams['axes.unicode_minus'] = False
    return None

# 初始化字体
_chinese_font = setup_chinese_font()

# 忽略警告
warnings.filterwarnings('ignore')


# ==================== 配置参数 ====================
class Config:
    """分析配置参数"""
    # 超时阈值（小时）
    OVERTIME_THRESHOLD = 24
    
    # 高成本低效率判定标准
    HIGH_COST_THRESHOLD = 70  # 费用高于此值为高成本
    
    # 图表配色方案
    COLORS = {
        'primary': '#2E86AB',      # 主色-蓝色
        'secondary': '#A23B72',    # 辅色-紫色
        'accent': '#F18F01',       # 强调色-橙色
        'success': '#C73E1D',      # 成功/警告-红色
        'neutral': '#6B7280',      # 中性灰
        'light': '#E5E7EB',        # 浅灰
        'regions': ['#2E86AB', '#A23B72', '#F18F01', '#C73E1D', '#3B1F2B']  # 区域配色
    }
    
    # 输出目录
    OUTPUT_DIR = 'output'
    
    # 图表DPI
    DPI = 150


# ==================== 数据读取模块 ====================
class DataLoader:
    """数据读取类，支持Excel和CSV格式"""
    
    # 必需的字段列表
    REQUIRED_COLUMNS = [
        '运单号', '配送员ID', '出发网点', '目的区域', 
        '下单时间', '取件时间', '配送完成时间',
        '配送距离', '配送费用', '是否超时', '客户评分'
    ]
    
    def __init__(self, file_path):
        """
        初始化数据加载器
        
        参数:
            file_path: 数据文件路径（.xlsx或.csv）
        """
        self.file_path = file_path
        self.df = None
        
    def load(self):
        """
        加载数据文件
        
        返回:
            DataFrame: 加载的数据
            
        异常:
            ValueError: 文件格式不支持或字段缺失
        """
        print(f"[数据读取] 正在加载文件: {self.file_path}")
        
        # 检查文件是否存在
        if not os.path.exists(self.file_path):
            raise FileNotFoundError(f"文件不存在: {self.file_path}")
        
        # 根据文件扩展名选择读取方式
        file_ext = os.path.splitext(self.file_path)[1].lower()
        
        try:
            if file_ext == '.csv':
                self.df = pd.read_csv(self.file_path, encoding='utf-8')
            elif file_ext in ['.xlsx', '.xls']:
                self.df = pd.read_excel(self.file_path)
            else:
                raise ValueError(f"不支持的文件格式: {file_ext}，请使用CSV或Excel文件")
                
        except UnicodeDecodeError:
            # 尝试使用GBK编码
            self.df = pd.read_csv(self.file_path, encoding='gbk')
        
        # 校验必需字段
        missing_cols = set(self.REQUIRED_COLUMNS) - set(self.df.columns)
        if missing_cols:
            raise ValueError(f"数据文件缺少必需字段: {missing_cols}")
        
        print(f"[数据读取] 成功加载 {len(self.df)} 条记录")
        return self.df


# ==================== 数据清洗模块 ====================
class DataCleaner:
    """数据清洗类，处理异常值、缺失值和重复数据"""
    
    def __init__(self, df):
        """
        初始化数据清洗器
        
        参数:
            df: 原始DataFrame
        """
        self.df = df.copy()
        self.clean_report = {}
        
    def clean(self):
        """
        执行完整的数据清洗流程
        
        返回:
            DataFrame: 清洗后的数据
        """
        print("\n[数据清洗] 开始数据清洗...")
        original_count = len(self.df)
        
        # 1. 数据类型转换
        self._convert_data_types()
        
        # 2. 处理配送距离异常值
        self._fix_distance_anomalies()
        
        # 3. 统一超时标记格式
        self._standardize_overtime_format()
        
        # 4. 处理缺失值
        self._handle_missing_values()
        
        # 5. 按运单号去重
        self._remove_duplicates()
        
        # 6. 计算配送时长
        self._calculate_delivery_duration()
        
        # 生成清洗报告
        final_count = len(self.df)
        self.clean_report = {
            '原始记录数': original_count,
            '清洗后记录数': final_count,
            '删除重复数': original_count - final_count,
            '清洗时间': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        }
        
        print(f"[数据清洗] 清洗完成，保留 {final_count} 条有效记录")
        return self.df
    
    def _convert_data_types(self):
        """转换数据类型"""
        # 时间字段转换
        time_columns = ['下单时间', '取件时间', '配送完成时间']
        for col in time_columns:
            self.df[col] = pd.to_datetime(self.df[col], errors='coerce')
        
        # 数值字段转换
        self.df['配送距离'] = pd.to_numeric(self.df['配送距离'], errors='coerce')
        self.df['配送费用'] = pd.to_numeric(self.df['配送费用'], errors='coerce')
        self.df['客户评分'] = pd.to_numeric(self.df['客户评分'], errors='coerce')
        
        print("  ✓ 数据类型转换完成")
    
    def _fix_distance_anomalies(self):
        """修正配送距离异常值（≤0的置为1km）"""
        invalid_distance = self.df['配送距离'] <= 0
        invalid_count = invalid_distance.sum()
        
        if invalid_count > 0:
            self.df.loc[invalid_distance, '配送距离'] = 1.0
            print(f"  ✓ 修正 {invalid_count} 条异常配送距离（≤0置为1km）")
        else:
            print("  ✓ 配送距离无异常值")
    
    def _standardize_overtime_format(self):
        """统一超时标记格式"""
        # 转换为字符串并标准化
        self.df['是否超时'] = self.df['是否超时'].astype(str).str.strip()
        
        # 映射各种格式到统一格式
        overtime_mapping = {
            '是': '是', 'yes': '是', 'true': '是', '1': '是', 'Y': '是', 'y': '是',
            '否': '否', 'no': '否', 'false': '否', '0': '否', 'N': '否', 'n': '否'
        }
        
        self.df['是否超时'] = self.df['是否超时'].str.lower().map(
            lambda x: overtime_mapping.get(x, '否')
        )
        
        print("  ✓ 超时标记格式统一完成")
    
    def _handle_missing_values(self):
        """处理缺失值"""
        # 客户评分缺失填充均值
        if self.df['客户评分'].isnull().any():
            mean_score = self.df['客户评分'].mean()
            missing_count = self.df['客户评分'].isnull().sum()
            self.df['客户评分'].fillna(mean_score, inplace=True)
            print(f"  ✓ 填充 {missing_count} 条缺失客户评分（均值: {mean_score:.2f}）")
        
        # 删除关键字段缺失的记录
        critical_cols = ['运单号', '配送员ID', '配送完成时间']
        before_count = len(self.df)
        self.df.dropna(subset=critical_cols, inplace=True)
        after_count = len(self.df)
        
        if before_count > after_count:
            print(f"  ✓ 删除 {before_count - after_count} 条关键字段缺失记录")
    
    def _remove_duplicates(self):
        """按运单号去重，保留最新记录"""
        before_count = len(self.df)
        
        # 按运单号排序（时间降序），保留第一条
        self.df = self.df.sort_values('配送完成时间', ascending=False)
        self.df = self.df.drop_duplicates(subset='运单号', keep='first')
        
        after_count = len(self.df)
        if before_count > after_count:
            print(f"  ✓ 删除 {before_count - after_count} 条重复运单记录")
        else:
            print("  ✓ 无重复运单记录")
    
    def _calculate_delivery_duration(self):
        """计算配送时长（小时）"""
        # 配送时长 = 配送完成时间 - 取件时间
        self.df['配送时长_小时'] = (
            self.df['配送完成时间'] - self.df['取件时间']
        ).dt.total_seconds() / 3600
        
        # 处理负值（异常情况）
        negative_duration = self.df['配送时长_小时'] < 0
        if negative_duration.any():
            self.df.loc[negative_duration, '配送时长_小时'] = np.nan
            print(f"  ✓ 标记 {negative_duration.sum()} 条异常配送时长")
        
        print("  ✓ 配送时长计算完成")
    
    def get_report(self):
        """获取清洗报告"""
        return self.clean_report


# ==================== 数据分析模块 ====================
class DataAnalyzer:
    """数据分析类，执行效率、成本、服务多维度分析"""
    
    def __init__(self, df):
        """
        初始化数据分析器
        
        参数:
            df: 清洗后的DataFrame
        """
        self.df = df.copy()
        self.analysis_results = {}
        
    def analyze(self):
        """
        执行完整的分析流程
        
        返回:
            dict: 分析结果字典
        """
        print("\n[数据分析] 开始多维度分析...")
        
        # 1. 效率指标分析
        self._analyze_efficiency()
        
        # 2. 成本分析
        self._analyze_cost()
        
        # 3. 服务分析
        self._analyze_service()
        
        print("[数据分析] 分析完成")
        return self.analysis_results
    
    def _analyze_efficiency(self):
        """效率指标分析"""
        print("  → 计算效率指标...")
        
        # 各区域配送时长统计
        region_duration = self.df.groupby('目的区域')['配送时长_小时'].agg([
            ('平均时长', 'mean'),
            ('中位数时长', 'median'),
            ('最大时长', 'max'),
            ('最小时长', 'min'),
            ('订单数', 'count')
        ]).round(2)
        
        # 各区域超时率（超24小时）
        overtime_by_region = self.df.groupby('目的区域').apply(
            lambda x: (x['配送时长_小时'] > Config.OVERTIME_THRESHOLD).sum() / len(x) * 100
        ).round(2)
        region_duration['超时率_%'] = overtime_by_region
        
        # 配送员人均配送量
        courier_volume = self.df.groupby('配送员ID').agg({
            '运单号': 'count',
            '配送时长_小时': 'mean',
            '客户评分': 'mean'
        }).round(2)
        courier_volume.columns = ['配送量', '平均时长', '平均评分']
        
        # 总体效率指标
        total_overtime_rate = (self.df['配送时长_小时'] > Config.OVERTIME_THRESHOLD).mean() * 100
        avg_delivery_time = self.df['配送时长_小时'].mean()
        
        self.analysis_results['efficiency'] = {
            'region_stats': region_duration,
            'courier_volume': courier_volume,
            'total_overtime_rate': round(total_overtime_rate, 2),
            'avg_delivery_time': round(avg_delivery_time, 2)
        }
        
        print(f"    ✓ 平均配送时长: {avg_delivery_time:.2f}小时")
        print(f"    ✓ 总体超时率: {total_overtime_rate:.2f}%")
    
    def _analyze_cost(self):
        """成本分析"""
        print("  → 计算成本指标...")
        
        # 配送费用与距离的相关性
        cost_distance_corr = self.df['配送费用'].corr(self.df['配送距离'])
        
        # 配送费用与时长的相关性
        cost_time_corr = self.df['配送费用'].corr(self.df['配送时长_小时'])
        
        # 距离与时长的相关性
        distance_time_corr = self.df['配送距离'].corr(self.df['配送时长_小时'])
        
        # 筛选高成本低效率订单（费用高且超时）
        high_cost_overtime = self.df[
            (self.df['配送费用'] > Config.HIGH_COST_THRESHOLD) & 
            (self.df['配送时长_小时'] > Config.OVERTIME_THRESHOLD)
        ]
        
        # 各区域平均费用
        region_cost = self.df.groupby('目的区域')['配送费用'].agg([
            ('平均费用', 'mean'),
            ('最高费用', 'max'),
            ('最低费用', 'min')
        ]).round(2)
        
        # 单位距离费用
        self.df['单位距离费用'] = self.df['配送费用'] / self.df['配送距离']
        unit_cost_by_region = self.df.groupby('目的区域')['单位距离费用'].mean().round(2)
        region_cost['单位距离费用'] = unit_cost_by_region
        
        self.analysis_results['cost'] = {
            'cost_distance_corr': round(cost_distance_corr, 4),
            'cost_time_corr': round(cost_time_corr, 4),
            'distance_time_corr': round(distance_time_corr, 4),
            'high_cost_overtime_count': len(high_cost_overtime),
            'high_cost_overtime_orders': high_cost_overtime,
            'region_cost': region_cost
        }
        
        print(f"    ✓ 费用-距离相关系数: {cost_distance_corr:.4f}")
        print(f"    ✓ 高成本低效率订单: {len(high_cost_overtime)}单")
    
    def _analyze_service(self):
        """服务分析"""
        print("  → 计算服务指标...")
        
        # 各配送员客户评分排行
        courier_rating = self.df.groupby('配送员ID').agg({
            '客户评分': ['mean', 'count'],
            '是否超时': lambda x: (x == '是').sum()
        }).round(2)
        courier_rating.columns = ['平均评分', '订单数', '超时次数']
        courier_rating['准时率_%'] = (
            (courier_rating['订单数'] - courier_rating['超时次数']) / 
            courier_rating['订单数'] * 100
        ).round(2)
        courier_rating = courier_rating.sort_values('平均评分', ascending=False)
        
        # 评分与超时率的关联分析
        # 按评分分组统计超时率
        self.df['评分区间'] = pd.cut(
            self.df['客户评分'], 
            bins=[0, 3, 4, 4.5, 5], 
            labels=['低(≤3)', '中(3-4)', '良(4-4.5)', '优(4.5-5)']
        )
        rating_overtime = self.df.groupby('评分区间').apply(
            lambda x: (x['配送时长_小时'] > Config.OVERTIME_THRESHOLD).mean() * 100
        ).round(2)
        
        # 各区域平均评分
        region_rating = self.df.groupby('目的区域')['客户评分'].mean().round(2)
        
        # 总体服务指标
        overall_rating = self.df['客户评分'].mean()
        
        self.analysis_results['service'] = {
            'courier_rating': courier_rating,
            'rating_overtime': rating_overtime,
            'region_rating': region_rating,
            'overall_rating': round(overall_rating, 2)
        }
        
        print(f"    ✓ 总体客户评分: {overall_rating:.2f}")
        print(f"    ✓ 最佳配送员: {courier_rating.index[0]} (评分: {courier_rating.iloc[0]['平均评分']})")


# ==================== 可视化模块 ====================
class Visualizer:
    """可视化类，生成各类分析图表"""
    
    def __init__(self, df, analysis_results, output_dir):
        """
        初始化可视化器
        
        参数:
            df: 清洗后的DataFrame
            analysis_results: 分析结果字典
            output_dir: 图表输出目录
        """
        self.df = df
        self.analysis_results = analysis_results
        self.output_dir = output_dir
        
        # 创建输出目录
        if not os.path.exists(output_dir):
            os.makedirs(output_dir)
        
        # 设置图表样式（保存当前字体设置）
        current_font = plt.rcParams['font.sans-serif']
        plt.style.use('seaborn-v0_8-whitegrid')
        plt.rcParams['font.sans-serif'] = current_font  # 恢复字体设置
        plt.rcParams['axes.unicode_minus'] = False
        self.colors = Config.COLORS
    
    def generate_all_charts(self):
        """生成所有可视化图表"""
        print("\n[可视化] 开始生成图表...")
        
        # 1. 区域超时率对比柱状图
        self._plot_region_overtime()
        
        # 2. 配送时长分布直方图+箱线图
        self._plot_delivery_duration_distribution()
        
        # 3. 配送员效率雷达图
        self._plot_courier_radar()
        
        # 4. 配送费用-距离散点图
        self._plot_cost_distance_scatter()
        
        print("[可视化] 图表生成完成")
    
    def _plot_region_overtime(self):
        """区域超时率对比柱状图（带数值标注）"""
        fig, ax = plt.subplots(figsize=(10, 6))
        
        region_stats = self.analysis_results['efficiency']['region_stats']
        regions = region_stats.index.tolist()
        overtime_rates = region_stats['超时率_%'].values
        
        # 绘制柱状图
        bars = ax.bar(regions, overtime_rates, color=self.colors['regions'][:len(regions)], 
                      edgecolor='white', linewidth=1.5)
        
        # 添加数值标注
        for bar, rate in zip(bars, overtime_rates):
            height = bar.get_height()
            ax.text(bar.get_x() + bar.get_width()/2., height,
                   f'{rate:.1f}%',
                   ha='center', va='bottom', fontsize=11, fontweight='bold')
        
        # 添加平均线
        avg_rate = self.analysis_results['efficiency']['total_overtime_rate']
        ax.axhline(y=avg_rate, color=self.colors['accent'], linestyle='--', 
                   linewidth=2, label=f'总体平均: {avg_rate:.1f}%')
        
        # 设置标题和标签
        ax.set_title('各区域配送超时率对比', fontsize=16, fontweight='bold', pad=20)
        ax.set_xlabel('目的区域', fontsize=12)
        ax.set_ylabel('超时率 (%)', fontsize=12)
        ax.legend(loc='upper right')
        ax.set_ylim(0, max(overtime_rates) * 1.2)
        
        plt.tight_layout()
        plt.savefig(f'{self.output_dir}/01_区域超时率对比.png', dpi=Config.DPI, 
                    bbox_inches='tight', facecolor='white')
        plt.close()
        print("  ✓ 生成: 01_区域超时率对比.png")
    
    def _plot_delivery_duration_distribution(self):
        """配送时长分布直方图+箱线图（按区域分组）"""
        fig, axes = plt.subplots(2, 1, figsize=(12, 10), gridspec_kw={'height_ratios': [2, 1]})
        
        # 过滤异常值用于可视化
        duration_data = self.df[self.df['配送时长_小时'] <= 72]['配送时长_小时']
        
        # 上部分：直方图
        ax1 = axes[0]
        n, bins, patches = ax1.hist(duration_data, bins=30, color=self.colors['primary'], 
                                     edgecolor='white', alpha=0.7)
        
        # 添加均值和中位数线
        mean_val = duration_data.mean()
        median_val = duration_data.median()
        ax1.axvline(mean_val, color=self.colors['accent'], linestyle='--', linewidth=2, 
                    label=f'均值: {mean_val:.1f}h')
        ax1.axvline(median_val, color=self.colors['secondary'], linestyle='--', linewidth=2, 
                    label=f'中位数: {median_val:.1f}h')
        ax1.axvline(Config.OVERTIME_THRESHOLD, color=self.colors['success'], linestyle='-', 
                    linewidth=2, label=f'超时阈值: {Config.OVERTIME_THRESHOLD}h')
        
        ax1.set_title('配送时长分布统计', fontsize=16, fontweight='bold', pad=20)
        ax1.set_xlabel('配送时长 (小时)', fontsize=12)
        ax1.set_ylabel('订单数量', fontsize=12)
        ax1.legend(loc='upper right')
        
        # 下部分：按区域分组的箱线图
        ax2 = axes[1]
        region_order = self.df.groupby('目的区域')['配送时长_小时'].median().sort_values().index
        box_data = [self.df[self.df['目的区域']==r]['配送时长_小时'].dropna().values 
                    for r in region_order]
        
        bp = ax2.boxplot(box_data, labels=region_order, patch_artist=True,
                         showmeans=True, meanline=True)
        
        # 设置箱线图颜色
        for patch, color in zip(bp['boxes'], self.colors['regions']):
            patch.set_facecolor(color)
            patch.set_alpha(0.6)
        
        ax2.set_title('各区域配送时长箱线图对比', fontsize=14, fontweight='bold', pad=15)
        ax2.set_xlabel('目的区域', fontsize=12)
        ax2.set_ylabel('配送时长 (小时)', fontsize=12)
        ax2.axhline(Config.OVERTIME_THRESHOLD, color=self.colors['success'], linestyle='--', 
                    linewidth=1.5, alpha=0.7)
        
        plt.tight_layout()
        plt.savefig(f'{self.output_dir}/02_配送时长分布.png', dpi=Config.DPI, 
                    bbox_inches='tight', facecolor='white')
        plt.close()
        print("  ✓ 生成: 02_配送时长分布.png")
    
    def _plot_courier_radar(self):
        """配送员效率雷达图（维度：配送量、准时率、评分）"""
        fig, ax = plt.subplots(figsize=(10, 10), subplot_kw=dict(projection='polar'))
        
        courier_data = self.analysis_results['service']['courier_rating']
        
        # 选择前5名配送员展示
        top_couriers = courier_data.head(5)
        
        # 准备雷达图数据
        categories = ['配送量', '准时率', '客户评分']
        num_vars = len(categories)
        
        # 计算角度
        angles = [n / float(num_vars) * 2 * np.pi for n in range(num_vars)]
        angles += angles[:1]  # 闭合
        
        # 数据标准化到0-100范围
        max_volume = top_couriers['订单数'].max()
        
        for idx, (courier_id, row) in enumerate(top_couriers.iterrows()):
            # 标准化数据
            volume_score = (row['订单数'] / max_volume) * 100
            ontime_score = row['准时率_%']
            rating_score = (row['平均评分'] / 5) * 100
            
            values = [volume_score, ontime_score, rating_score]
            values += values[:1]  # 闭合
            
            color = self.colors['regions'][idx % len(self.colors['regions'])]
            ax.plot(angles, values, 'o-', linewidth=2, label=courier_id, color=color)
            ax.fill(angles, values, alpha=0.15, color=color)
        
        # 设置标签
        ax.set_xticks(angles[:-1])
        ax.set_xticklabels(categories, fontsize=12)
        ax.set_ylim(0, 100)
        
        # 添加标题和图例
        plt.title('TOP5配送员效率雷达图\n(配送量/准时率/评分)', 
                  fontsize=16, fontweight='bold', pad=30)
        plt.legend(loc='upper right', bbox_to_anchor=(1.3, 1.1))
        
        plt.tight_layout()
        plt.savefig(f'{self.output_dir}/03_配送员效率雷达图.png', dpi=Config.DPI, 
                    bbox_inches='tight', facecolor='white')
        plt.close()
        print("  ✓ 生成: 03_配送员效率雷达图.png")
    
    def _plot_cost_distance_scatter(self):
        """配送费用-距离散点图（标注相关性系数）"""
        fig, ax = plt.subplots(figsize=(10, 8))
        
        # 过滤异常值
        plot_df = self.df[(self.df['配送距离'] <= 100) & (self.df['配送费用'] <= 200)]
        
        # 按区域分组绘制散点
        regions = plot_df['目的区域'].unique()
        for idx, region in enumerate(regions):
            region_data = plot_df[plot_df['目的区域'] == region]
            ax.scatter(region_data['配送距离'], region_data['配送费用'], 
                      alpha=0.6, s=80, label=region,
                      color=self.colors['regions'][idx % len(self.colors['regions'])],
                      edgecolors='white', linewidth=0.5)
        
        # 添加趋势线
        z = np.polyfit(plot_df['配送距离'], plot_df['配送费用'], 1)
        p = np.poly1d(z)
        x_line = np.linspace(plot_df['配送距离'].min(), plot_df['配送距离'].max(), 100)
        ax.plot(x_line, p(x_line), "r--", linewidth=2, alpha=0.8, label='趋势线')
        
        # 获取相关性系数
        corr = self.analysis_results['cost']['cost_distance_corr']
        
        # 添加相关性标注
        ax.text(0.05, 0.95, f'相关系数 r = {corr:.4f}', 
                transform=ax.transAxes, fontsize=14, fontweight='bold',
                verticalalignment='top',
                bbox=dict(boxstyle='round', facecolor='wheat', alpha=0.8))
        
        # 设置标题和标签
        ax.set_title('配送费用与距离关系分析', fontsize=16, fontweight='bold', pad=20)
        ax.set_xlabel('配送距离 (km)', fontsize=12)
        ax.set_ylabel('配送费用 (元)', fontsize=12)
        ax.legend(loc='upper left', title='目的区域')
        ax.grid(True, alpha=0.3)
        
        plt.tight_layout()
        plt.savefig(f'{self.output_dir}/04_费用距离散点图.png', dpi=Config.DPI, 
                    bbox_inches='tight', facecolor='white')
        plt.close()
        print("  ✓ 生成: 04_费用距离散点图.png")


# ==================== 报告生成模块 ====================
class ReportGenerator:
    """报告生成类，输出文字分析报告和优化建议"""
    
    def __init__(self, df, analysis_results, clean_report, output_dir):
        """
        初始化报告生成器
        
        参数:
            df: 清洗后的DataFrame
            analysis_results: 分析结果字典
            clean_report: 数据清洗报告
            output_dir: 报告输出目录
        """
        self.df = df
        self.analysis_results = analysis_results
        self.clean_report = clean_report
        self.output_dir = output_dir
    
    def generate_report(self):
        """生成完整分析报告"""
        print("\n[报告生成] 正在生成分析报告...")
        
        report_lines = []
        
        # 报告标题
        report_lines.append("=" * 70)
        report_lines.append(" " * 20 + "物流配送效率分析报告")
        report_lines.append("=" * 70)
        report_lines.append(f"\n报告生成时间: {datetime.now().strftime('%Y年%m月%d日 %H:%M:%S')}")
        report_lines.append("-" * 70)
        
        # 一、数据概览
        report_lines.extend(self._generate_data_overview())
        
        # 二、效率分析
        report_lines.extend(self._generate_efficiency_analysis())
        
        # 三、成本分析
        report_lines.extend(self._generate_cost_analysis())
        
        # 四、服务分析
        report_lines.extend(self._generate_service_analysis())
        
        # 五、优化建议
        report_lines.extend(self._generate_recommendations())
        
        # 保存报告
        report_text = '\n'.join(report_lines)
        report_path = f'{self.output_dir}/analysis_report.txt'
        
        with open(report_path, 'w', encoding='utf-8') as f:
            f.write(report_text)
        
        print(f"[报告生成] 报告已保存: {report_path}")
        return report_text
    
    def _generate_data_overview(self):
        """生成数据概览部分"""
        lines = []
        lines.append("\n【一、数据概览】")
        lines.append("-" * 50)
        lines.append(f"原始数据记录数: {self.clean_report['原始记录数']} 条")
        lines.append(f"清洗后有效记录: {self.clean_report['清洗后记录数']} 条")
        lines.append(f"删除重复记录: {self.clean_report['删除重复数']} 条")
        lines.append(f"数据时间范围: {self.df['下单时间'].min()} 至 {self.df['下单时间'].max()}")
        lines.append(f"覆盖配送员数: {self.df['配送员ID'].nunique()} 人")
        lines.append(f"覆盖目的区域: {self.df['目的区域'].nunique()} 个")
        lines.append(f"覆盖出发网点: {self.df['出发网点'].nunique()} 个")
        return lines
    
    def _generate_efficiency_analysis(self):
        """生成效率分析部分"""
        lines = []
        eff = self.analysis_results['efficiency']
        
        lines.append("\n【二、配送效率分析】")
        lines.append("-" * 50)
        
        lines.append(f"\n▶ 总体指标:")
        lines.append(f"  • 平均配送时长: {eff['avg_delivery_time']:.2f} 小时")
        lines.append(f"  • 总体超时率: {eff['total_overtime_rate']:.2f}%")
        
        lines.append(f"\n▶ 各区域配送效率:")
        region_stats = eff['region_stats']
        for region in region_stats.index:
            row = region_stats.loc[region]
            lines.append(f"  • {region}: 平均{row['平均时长']:.1f}h | "
                        f"超时率{row['超时率_%']:.1f}% | "
                        f"订单{int(row['订单数'])}单")
        
        lines.append(f"\n▶ 配送员人均配送量TOP3:")
        courier_top = eff['courier_volume'].sort_values('配送量', ascending=False).head(3)
        for idx, (courier_id, row) in enumerate(courier_top.iterrows(), 1):
            lines.append(f"  {idx}. {courier_id}: {int(row['配送量'])}单 | "
                        f"平均时长{row['平均时长']:.1f}h | "
                        f"评分{row['平均评分']:.2f}")
        
        return lines
    
    def _generate_cost_analysis(self):
        """生成成本分析部分"""
        lines = []
        cost = self.analysis_results['cost']
        
        lines.append("\n【三、成本分析】")
        lines.append("-" * 50)
        
        lines.append(f"\n▶ 相关性分析:")
        lines.append(f"  • 费用-距离相关系数: {cost['cost_distance_corr']:.4f} "
                    f"({'强相关' if abs(cost['cost_distance_corr']) > 0.7 else '中等相关' if abs(cost['cost_distance_corr']) > 0.4 else '弱相关'})")
        lines.append(f"  • 费用-时长相关系数: {cost['cost_time_corr']:.4f}")
        lines.append(f"  • 距离-时长相关系数: {cost['distance_time_corr']:.4f}")
        
        lines.append(f"\n▶ 高成本低效率订单:")
        lines.append(f"  • 费用>{Config.HIGH_COST_THRESHOLD}元且超时订单: {cost['high_cost_overtime_count']} 单")
        if cost['high_cost_overtime_count'] > 0:
            lines.append(f"  • 需重点关注此类订单的配送路径优化")
        
        lines.append(f"\n▶ 各区域成本情况:")
        region_cost = cost['region_cost']
        for region in region_cost.index:
            row = region_cost.loc[region]
            lines.append(f"  • {region}: 平均{row['平均费用']:.1f}元 | "
                        f"单位距离{row['单位距离费用']:.2f}元/km")
        
        return lines
    
    def _generate_service_analysis(self):
        """生成服务分析部分"""
        lines = []
        svc = self.analysis_results['service']
        
        lines.append("\n【四、服务质量分析】")
        lines.append("-" * 50)
        
        lines.append(f"\n▶ 总体服务指标:")
        lines.append(f"  • 平均客户评分: {svc['overall_rating']:.2f} / 5.0")
        
        lines.append(f"\n▶ 配送员评分排行TOP3:")
        courier_top = svc['courier_rating'].head(3)
        for idx, (courier_id, row) in enumerate(courier_top.iterrows(), 1):
            lines.append(f"  {idx}. {courier_id}: {row['平均评分']:.2f}分 | "
                        f"准时率{row['准时率_%']:.1f}% | "
                        f"{int(row['订单数'])}单")
        
        lines.append(f"\n▶ 评分与超时率关联:")
        for rating_range, overtime_rate in svc['rating_overtime'].items():
            lines.append(f"  • {rating_range}评分区间: 超时率 {overtime_rate:.1f}%")
        
        lines.append(f"\n▶ 各区域服务评分:")
        for region, rating in svc['region_rating'].items():
            lines.append(f"  • {region}: {rating:.2f}分")
        
        return lines
    
    def _generate_recommendations(self):
        """生成优化建议部分"""
        lines = []
        eff = self.analysis_results['efficiency']
        cost = self.analysis_results['cost']
        svc = self.analysis_results['service']
        
        lines.append("\n【五、配送优化建议】")
        lines.append("=" * 50)
        
        # 基于效率的建议
        lines.append(f"\n▶ 效率优化建议:")
        
        # 找出超时率最高的区域
        worst_region = eff['region_stats']['超时率_%'].idxmax()
        worst_rate = eff['region_stats']['超时率_%'].max()
        if worst_rate > 20:
            lines.append(f"  1. 【重点改进】{worst_region}区域超时率高达{worst_rate:.1f}%，建议:")
            lines.append(f"     - 增加该区域配送人员配置")
            lines.append(f"     - 优化配送路线规划，考虑增设中转点")
            lines.append(f"     - 分析超时订单特征，识别瓶颈环节")
        
        avg_time = eff['avg_delivery_time']
        if avg_time > 20:
            lines.append(f"  2. 整体平均配送时长{avg_time:.1f}小时偏长，建议优化取件-配送衔接流程")
        
        # 基于成本的建议
        lines.append(f"\n▶ 成本优化建议:")
        
        if cost['cost_distance_corr'] < 0.5:
            lines.append(f"  1. 费用与距离相关性较弱({cost['cost_distance_corr']:.2f})，建议:")
            lines.append(f"     - 审视当前计费规则，建立更科学的距离-费用模型")
            lines.append(f"     - 对异常低价/高价订单进行专项审核")
        
        if cost['high_cost_overtime_count'] > 0:
            lines.append(f"  2. 存在{cost['high_cost_overtime_count']}单高成本低效率订单，建议:")
            lines.append(f"     - 建立高价值订单优先配送机制")
            lines.append(f"     - 对此类订单进行一对一配送方案定制")
        
        # 基于服务的建议
        lines.append(f"\n▶ 服务优化建议:")
        
        low_rating_couriers = svc['courier_rating'][svc['courier_rating']['平均评分'] < 3.5]
        if len(low_rating_couriers) > 0:
            lines.append(f"  1. {len(low_rating_couriers)}名配送员评分低于3.5分，建议:")
            lines.append(f"     - 开展服务技能培训")
            lines.append(f"     - 建立配送员服务质量考核机制")
        
        # 评分与超时关联
        high_rating_overtime = svc['rating_overtime'].get('优(4.5-5)', 0)
        if high_rating_overtime > 10:
            lines.append(f"  2. 高评分订单仍存在{high_rating_overtime:.1f}%超时率，建议:")
            lines.append(f"     - 优化配送时效承诺，避免过度承诺")
            lines.append(f"     - 建立客户期望管理机制")
        
        # 综合建议
        lines.append(f"\n▶ 综合管理建议:")
        lines.append(f"  1. 建立配送数据日报机制，实时监控关键指标")
        lines.append(f"  2. 推行配送员绩效考核与激励制度")
        lines.append(f"  3. 定期复盘高成本/高超时订单，持续优化配送网络")
        lines.append(f"  4. 考虑引入智能调度系统，提升配送效率")
        
        lines.append("\n" + "=" * 70)
        lines.append(" " * 25 + "报告结束")
        lines.append("=" * 70)
        
        return lines
    
    def export_cleaned_data(self):
        """导出清洗后的数据"""
        output_path = f'{self.output_dir}/cleaned_delivery_data.xlsx'
        self.df.to_excel(output_path, index=False, engine='openpyxl')
        print(f"[数据导出] 清洗后数据已保存: {output_path}")


# ==================== 主程序 ====================
def main():
    """
    主程序入口
    
    使用方法:
        python delivery_analysis.py
        
    参数调整:
        修改 Config 类中的配置参数
    """
    # 配置参数
    INPUT_FILE = 'sample_delivery_data.csv'  # 输入数据文件
    OUTPUT_DIR = 'output'                     # 输出目录
    
    # 显示字体信息
    if _chinese_font:
        print(f"[系统信息] 使用中文字体: {_chinese_font}")
    else:
        print("[系统信息] 警告: 未找到中文字体，图表中文可能显示为方框")
        print("[系统信息] 建议安装中文字体，如 SimHei 或 Microsoft YaHei")
    
    print("=" * 70)
    print(" " * 15 + "物流配送效率分析系统")
    print("=" * 70)
    
    try:
        # 1. 数据读取
        loader = DataLoader(INPUT_FILE)
        raw_df = loader.load()
        
        # 2. 数据清洗
        cleaner = DataCleaner(raw_df)
        clean_df = cleaner.clean()
        clean_report = cleaner.get_report()
        
        # 3. 数据分析
        analyzer = DataAnalyzer(clean_df)
        analysis_results = analyzer.analyze()
        
        # 4. 可视化
        visualizer = Visualizer(clean_df, analysis_results, OUTPUT_DIR)
        visualizer.generate_all_charts()
        
        # 5. 报告生成
        report_gen = ReportGenerator(clean_df, analysis_results, clean_report, OUTPUT_DIR)
        report_text = report_gen.generate_report()
        report_gen.export_cleaned_data()
        
        # 输出报告到控制台
        print("\n" + "=" * 70)
        print(report_text)
        
        print(f"\n[完成] 所有分析任务已完成，结果保存在 '{OUTPUT_DIR}' 目录")
        
    except FileNotFoundError as e:
        print(f"\n[错误] {e}")
        print("请确保数据文件存在，或修改 INPUT_FILE 变量指向正确的文件路径")
    except ValueError as e:
        print(f"\n[错误] 数据验证失败: {e}")
    except Exception as e:
        print(f"\n[错误] 程序运行异常: {e}")
        import traceback
        traceback.print_exc()


if __name__ == '__main__':
    main()
