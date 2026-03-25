#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
生成物流配送示例测试数据
"""
import pandas as pd
import numpy as np
from datetime import datetime, timedelta
import random

def generate_sample_data(output_file='sample_data.csv', num_records=500):
    """生成示例配送数据"""
    
    # 设置随机种子保证可复现
    np.random.seed(42)
    random.seed(42)
    
    # 定义区域和网点
    regions = ['东城区', '西城区', '朝阳区', '海淀区', '丰台区', '通州区', '顺义区', '大兴区']
    branches = ['网点A', '网点B', '网点C', '网点D', '网点E']
    couriers = [1001, 1002, 1003, 1004, 1005, 1006, 1007, 1008, 1009, 1010]
    
    # 生成数据
    data = []
    
    base_time = datetime(2026, 3, 1, 8, 0, 0)
    
    for i in range(num_records):
        # 运单号
        waybill_no = f'WL{2026030000 + i + 1}'
        
        # 配送员ID
        courier_id = random.choice(couriers)
        
        # 出发网点
        start_branch = random.choice(branches)
        
        # 目的区域
        target_region = random.choice(regions)
        
        # 时间数据
        order_hour = np.random.randint(6, 22)
        order_minute = np.random.randint(0, 60)
        order_time = base_time + timedelta(days=np.random.randint(0, 14), hours=order_hour, minutes=order_minute)
        
        # 取件时间（下单后15-60分钟）
        pickup_delay = np.random.randint(15, 60)
        pickup_time = order_time + timedelta(minutes=pickup_delay)
        
        # 配送完成时间（取件后30分钟到48小时）
        delivery_duration_min = np.random.randint(30, 60 * 48)
        delivery_time = pickup_time + timedelta(minutes=delivery_duration_min)
        
        # 配送距离（1-50km，含异常值）
        distance = np.random.normal(loc=10, scale=8, size=1)[0]
        distance = max(0, round(distance, 2))
        if np.random.random() < 0.05:  # 5%异常值
            distance = 0
        
        # 配送费用（基础费用+距离相关）
        base_cost = 8
        cost_per_km = 1.5
        delivery_cost = round(base_cost + distance * cost_per_km + np.random.normal(0, 3), 2)
        delivery_cost = max(5, delivery_cost)
        
        # 是否超时（根据配送时长，超过24小时标记为超时）
        is_overtime = '是' if delivery_duration_min > 24 * 60 else '否'
        
        # 客户评分（1-5分，含缺失值）
        if np.random.random() < 0.1:  # 10%缺失值
            customer_score = np.nan
        else:
            if is_overtime == '是':
                # 超时订单评分较低
                customer_score = np.random.randint(1, 4)
            else:
                customer_score = np.random.randint(3, 6)
        
        data.append({
            '运单号': waybill_no,
            '配送员ID': courier_id,
            '出发网点': start_branch,
            '目的区域': target_region,
            '下单时间': order_time.strftime('%Y-%m-%d %H:%M:%S'),
            '取件时间': pickup_time.strftime('%Y-%m-%d %H:%M:%S'),
            '配送完成时间': delivery_time.strftime('%Y-%m-%d %H:%M:%S'),
            '配送距离': distance,
            '配送费用': delivery_cost,
            '是否超时': is_overtime,
            '客户评分': customer_score
        })
    
    # 转换为DataFrame
    df = pd.DataFrame(data)
    
    # 添加一些重复数据用于测试去重功能
    if num_records > 10:
        duplicates = df.sample(n=5)
        df = pd.concat([df, duplicates], ignore_index=True)
    
    # 保存到CSV
    df.to_csv(output_file, index=False, encoding='utf-8-sig')
    print(f"示例数据已生成: {output_file}")
    print(f"共 {len(df)} 条记录")
    print(f"字段: {list(df.columns.tolist())}")
    
    return df

if __name__ == '__main__':
    generate_sample_data('sample_data.csv', 500)
