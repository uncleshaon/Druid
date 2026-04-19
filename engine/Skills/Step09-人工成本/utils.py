"""
Step 09: 计算人工成本 - 工具函数
用途：加载工资表、按多种方式分摊人工成本到订单
"""

import pandas as pd


def load_salary_table(file_path):
    """加载工资表，计算总人工成本"""
    df = pd.read_excel(file_path)
    total_cost = 0
    for col in ['工资', '社保', '公积金', '薪资', '实发工资']:
        if col in df.columns:
            total_cost += pd.to_numeric(df[col], errors='coerce').fillna(0).sum()
    return total_cost, df


def allocate_labor_by_count(total_labor_cost, order_count):
    """按订单数量平均分摊人工成本"""
    if order_count == 0:
        return 0
    return round(total_labor_cost / order_count, 2)


def allocate_labor_by_revenue(total_labor_cost, order_df, income_col='实收金额（确认）'):
    """按订单收入分摊人工成本"""
    incomes = pd.to_numeric(order_df[income_col], errors='coerce').fillna(0)
    total_revenue = incomes.sum()
    if total_revenue == 0:
        order_df['人工成本'] = 0
    else:
        order_df['人工成本'] = (incomes / total_revenue * total_labor_cost).round(2)
    return order_df


def allocate_labor_by_position(labor_costs, order_df):
    """
    按岗位分摊人工成本。
    labor_costs: dict, 如 {'客服': 12000, '打包': 15000, '运营': 3000}
    """
    n = len(order_df)
    if n == 0:
        order_df['人工成本'] = 0
        return order_df

    per_order = sum(labor_costs.values()) / n
    order_df['人工成本'] = round(per_order, 2)
    return order_df


def calculate_labor_cost_ratio(labor_cost, revenue):
    """计算人工成本占收入比"""
    if revenue == 0:
        return 0
    return round(labor_cost / revenue * 100, 2)


def get_default_labor_cost(monthly_revenue):
    """
    根据月营收规模返回默认人工成本（FD-5 v2.1 新增）。

    当用户未提供人工成本数据时使用此默认值。

    参数:
        monthly_revenue: 月营收规模（GSV），单位：元

    返回:
        dict: {
            '运营': 运营成本,
            '客服': 客服成本,
            '总计': 总人工成本,
            '规模': '小型'/'标准',
            'message': 说明文字
        }
    """
    if monthly_revenue < 500000:
        result = {
            '运营': 5000,
            '客服': 3000,
            '总计': 8000,
            '规模': '小型',
            'message': f'月营收¥{monthly_revenue:,.0f}（<50万），使用小型规模默认值：运营¥5,000 + 客服¥3,000 = ¥8,000'
        }
    else:
        result = {
            '运营': 10000,
            '客服': 5000,
            '总计': 15000,
            '规模': '标准',
            'message': f'月营收¥{monthly_revenue:,.0f}（≥50万），使用标准规模默认值：运营¥10,000 + 客服¥5,000 = ¥15,000'
        }
    return result
