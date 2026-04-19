"""
Step 10: 合并业务结算单 - 工具函数
用途：计算利润指标、生成汇总报表、数据质量报告、完成标记
"""

import re
import pandas as pd
from datetime import datetime


def read_gsv_from_step05(conclusion_path):
    """
    从 Step05 收入计算结论文档中读取 GSV。
    返回 float，读取失败则抛出 ValueError。
    """
    with open(conclusion_path, encoding='utf-8') as f:
        content = f.read()
    # 匹配 "GSV**: ¥XXX,XXX.XX" 或 "GSV**: ¥XXXXXXX.XX" 等格式
    m = re.search(r'\*{0,2}GSV\*{0,2}[^¥\d]*[¥￥]?([\d,]+\.?\d*)', content)
    if not m:
        raise ValueError(f"无法从 Step05 结论文档中解析 GSV：{conclusion_path}")
    return float(m.group(1).replace(',', ''))


def assert_gsv_consistent(step10_gsv, step05_conclusion_path):
    """
    断言 Step10 计算的 GSV 与 Step05 结论文档一致（允许 ±0.02 误差）。
    不一致时抛出 AssertionError，阻止写入错误数字。
    """
    step05_gsv = read_gsv_from_step05(step05_conclusion_path)
    diff = abs(step10_gsv - step05_gsv)
    assert diff <= 0.02, (
        f"GSV 断言失败：Step10 计算值 ¥{step10_gsv:,.2f} ≠ Step05 结论文档 ¥{step05_gsv:,.2f}，"
        f"差额 ¥{diff:,.2f}。请检查 Step05 结论文档或 Step10 汇总逻辑，不允许静默写入错误数字。"
    )
    return step05_gsv


def read_promotion_from_step08(conclusion_path):
    """
    从 Step08 营销费用结论文档中读取广告推广费（万相台 + 品牌新享）。
    返回 dict: {'万相台': float, '品牌新享': float, 'A类平台费': float, '合计': float}
    读取失败则返回空值并打印警告。
    """
    result = {'万相台': 0.0, '品牌新享': 0.0, 'A类平台费': 0.0, '合计': 0.0}
    try:
        with open(conclusion_path, encoding='utf-8') as f:
            content = f.read()
    except FileNotFoundError:
        print(f"[Step10] ⚠️ 未找到 Step08 结论文档：{conclusion_path}，广告推广费将为0")
        return result

    def _parse_amount(label, text):
        m = re.search(label + r'[^¥\d]*[¥￥]?([\d,]+\.?\d*)', text)
        return float(m.group(1).replace(',', '')) if m else 0.0

    result['万相台'] = _parse_amount(r'万相台', content)
    result['品牌新享'] = _parse_amount(r'品牌新享', content)
    # A类平台费（基础软件+天猫佣金+先用后付+返点积分+淘特+集运）
    m_a = re.search(r'A类.*?小计.*?[¥￥]([\d,]+\.?\d*)', content, re.DOTALL)
    result['A类平台费'] = float(m_a.group(1).replace(',', '')) if m_a else 0.0
    result['合计'] = round(result['万相台'] + result['品牌新享'] + result['A类平台费'], 2)

    if result['万相台'] == 0.0:
        print(f"[Step10] ⚠️ 万相台广告费读取为0，请确认 Step08 结论文档中是否包含万相台数据")
    return result


def calculate_profit(order_df):
    """计算订单级毛利和净利"""
    for col in ['实收金额（确认）', '产品成本', '物流成本', '推广费用', '人工成本']:
        order_df[col] = pd.to_numeric(order_df.get(col, 0), errors='coerce').fillna(0)

    order_df['毛利'] = order_df['实收金额（确认）'] - order_df['产品成本']
    income_nz = order_df['实收金额（确认）'].replace(0, float('nan'))
    order_df['毛利率'] = (order_df['毛利'] / income_nz * 100).round(2)

    order_df['净利'] = (
        order_df['实收金额（确认）']
        - order_df['产品成本']
        - order_df['物流成本']
        - order_df['推广费用']
        - order_df['人工成本']
    )
    order_df['净利率'] = (order_df['净利'] / income_nz * 100).round(2)
    return order_df


def generate_summary(order_df):
    """生成汇总指标"""
    total_income = order_df['实收金额（确认）'].sum()
    total_product = order_df['产品成本'].sum()
    total_logistics = order_df['物流成本'].sum()
    total_promotion = order_df['推广费用'].sum()
    total_labor = order_df['人工成本'].sum()
    total_cost = total_product + total_logistics + total_promotion + total_labor
    gross_profit = total_income - total_product
    net_profit = total_income - total_cost

    return {
        '订单总数': len(order_df),
        '总收入（GSV）': round(total_income, 2),
        '产品成本': round(total_product, 2),
        '物流成本': round(total_logistics, 2),
        '推广费用': round(total_promotion, 2),
        '人工成本': round(total_labor, 2),
        '总成本': round(total_cost, 2),
        '毛利': round(gross_profit, 2),
        '净利': round(net_profit, 2),
        '毛利率': round(gross_profit / total_income * 100, 2) if total_income > 0 else 0,
        '净利率': round(net_profit / total_income * 100, 2) if total_income > 0 else 0,
    }


def generate_cost_analysis(order_df):
    """生成成本结构分析"""
    total_income = order_df['实收金额（确认）'].sum()
    items = ['产品成本', '物流成本', '推广费用', '人工成本']
    rows = []
    total_cost = sum(order_df[c].sum() for c in items)

    for item in items:
        amt = order_df[item].sum()
        rows.append({
            '成本项': item,
            '金额': round(amt, 2),
            '占收入比': round(amt / total_income * 100, 2) if total_income > 0 else 0,
            '占总成本比': round(amt / total_cost * 100, 2) if total_cost > 0 else 0,
        })
    return pd.DataFrame(rows)


def create_completion_marker(session_folder, summary):
    """创建核算完成标记文件"""
    import os
    marker_path = os.path.join(session_folder, "核算完成标记.txt")
    content = f"""核算完成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}
核算周期：{summary.get('核算周期', '未知')}
店铺：{summary.get('店铺', '未知')}
订单数：{summary.get('订单总数', 0)} 单
总收入：¥{summary.get('总收入（GSV）', 0):.2f}
总利润：¥{summary.get('净利', 0):.2f}
利润率：{summary.get('净利率', 0):.1f}%
"""
    with open(marker_path, 'w', encoding='utf-8') as f:
        f.write(content)
    return marker_path
