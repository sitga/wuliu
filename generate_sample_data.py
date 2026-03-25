# -*- coding: utf-8 -*-
"""
生成物流配送示例测试数据
用于物流配送效率分析脚本的测试
"""

import pandas as pd
import numpy as np
from datetime import datetime, timedelta
import random

def generate_sample_data(num_records=500, output_format='excel'):
    """
    生成物流配送示例数据
    
    参数:
        num_records: 生成的记录数量
        output_format: 输出格式，'excel' 或 'csv'
    """
    np.random.seed(42)
    random.seed(42)
    
    base_date = datetime(2024, 1, 1)
    
    regions = ['朝阳区', '海淀区', '丰台区', '东城区', '西城区', '通州区', '大兴区']
    branches = ['A网点', 'B网点', 'C网点', 'D网点']
    
    courier_ids = [f'C{str(i).zfill(3)}' for i in range(1, 21)]
    
    data = []
    
    for i in range(num_records):
        order_time = base_date + timedelta(
            days=random.randint(0, 29),
            hours=random.randint(8, 20),
            minutes=random.randint(0, 59)
        )
        
        pickup_delay = random.randint(30, 180)
        pickup_time = order_time + timedelta(minutes=pickup_delay)
        
        delivery_hours = random.uniform(0.5, 48)
        if random.random() < 0.15:
            delivery_hours = random.uniform(24, 48)
        
        delivery_time = pickup_time + timedelta(hours=delivery_hours)
        
        distance = round(random.uniform(1, 50), 1)
        if random.random() < 0.02:
            distance = 0
        
        base_fee = 8
        distance_fee = max(0, (distance - 3)) * 1.5
        fee = round(base_fee + distance_fee + random.uniform(0, 5), 1)
        
        is_overtime = '是' if delivery_hours > 24 else '否'
        if random.random() < 0.03:
            is_overtime = random.choice(['是', '否', 'Y', 'N', '1', '0'])
        
        if random.random() < 0.08:
            rating = None
        else:
            if is_overtime in ['是', 'Y', '1']:
                rating = round(random.uniform(1, 4), 1)
            else:
                rating = round(random.uniform(3, 5), 1)
        
        record = {
            '运单号': f'WD{str(i+1).zfill(8)}',
            '配送员ID': random.choice(courier_ids),
            '出发网点': random.choice(branches),
            '目的区域': random.choice(regions),
            '下单时间': order_time.strftime('%Y-%m-%d %H:%M:%S'),
            '取件时间': pickup_time.strftime('%Y-%m-%d %H:%M:%S'),
            '配送完成时间': delivery_time.strftime('%Y-%m-%d %H:%M:%S'),
            '配送距离(km)': distance,
            '配送费用(元)': fee,
            '是否超时': is_overtime,
            '客户评分': rating
        }
        
        data.append(record)
    
    df = pd.DataFrame(data)
    
    duplicate_indices = random.sample(range(len(df)), min(5, len(df)//10))
    for idx in duplicate_indices:
        duplicate_row = df.iloc[idx].copy()
        duplicate_row['运单号'] = df.iloc[idx]['运单号']
        df = pd.concat([df, pd.DataFrame([duplicate_row])], ignore_index=True)
    
    df = df.sample(frac=1, random_state=42).reset_index(drop=True)
    
    if output_format == 'excel':
        output_file = 'sample_delivery_data.xlsx'
        df.to_excel(output_file, index=False, engine='openpyxl')
    else:
        output_file = 'sample_delivery_data.csv'
        df.to_csv(output_file, index=False, encoding='utf-8-sig')
    
    print(f"已生成 {len(df)} 条测试数据，保存至: {output_file}")
    print(f"字段列表: {list(df.columns)}")
    print(f"\n数据预览:")
    print(df.head(10))
    print(f"\n数据统计:")
    print(df.describe())
    
    return df

if __name__ == '__main__':
    generate_sample_data(num_records=500, output_format='excel')
