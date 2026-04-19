"""
Step 08: 计算推广费用（广告推广） - 工具函数 v3.0
用途：万相台推广费分摊、品牌新享匹配、淘特匹配、B类费用展示
v3.0 变更：A类平台服务费（基础软件/佣金/返点积分/先用后付）已移至Step05收入计算，
          Step08仅处理推广广告费（万相台+品牌新享+淘特）。
          A类费用相关函数保留但不再由Step08调用（可能被Step05或其他步骤使用）。
基于：大和1月店铺A 天猫手工对账经验 + Inspector分析报告 + v3.0修复
"""

import re
import pandas as pd
import numpy as np


# ============================================================
# 费用类型常量与文件名模式映射
# ============================================================

# 万相台报表文件名关键词 → 报表维度名称
# 天猫万相台导出的文件名格式：{维度}报表_{日期}.csv 或 .zip
# 所有维度的报表都包含"花费"列，用于计算推广费
_WANXIANGTAI_REPORT_KEYWORDS = [
    '商品报表', '计划报表', '关键词报表', '单元报表',
    '创意报表', '人群报表', '地域报表', '内容报表',
    '营销场景报表', '权益报表',
]

# 文件名关键词 → (内部类型名, 中文名, 费用分类)
# 注意：匹配顺序很重要，长字符串必须在前（如 "淘金币合作费用-流水" 优先于 "淘金币合作费用"）
_FILE_PATTERNS = [
    ('淘金币合作费用-流水', 'gold_coin_flow', '淘金币流水', 'C'),
    ('淘金币合作费用', 'gold_coin', '淘金币合作费用', 'B'),
    ('基础软件服务费', 'basic_software', '基础软件服务费', 'A'),
    ('类目软件服务费', 'category_commission', '天猫佣金', 'A'),
    ('天猫佣金', 'category_commission', '天猫佣金', 'A'),
    ('先用后付', 'buy_now_pay_later', '先用后付技术服务费', 'A'),
    ('淘特', 'taote', '淘特营销推广服务费', 'P'),
    ('返点积分', 'rebate_points', '返点积分', 'A'),
    ('商家集运', 'consolidation_shipping', '商家集运物流服务费', 'A'),
    ('消费积分', 'consumer_points', '消费积分', 'B'),
    ('消费券', 'consumer_coupon', '消费券合作费用', 'B'),
    ('限时红包', 'limited_red_packet', '限时红包', 'B'),
]

# A类费用的理论费率（用于验证）
_FEE_RATES = {
    'basic_software': 0.006,        # 0.6% × 应付货款
    'category_commission': 0.025,   # 2.5% × 交易金额
    'buy_now_pay_later': 0.004,     # 0.4% × 交易金额
    'taote': 0.05,                  # 5.0% × 交易金额
    'rebate_points': 0.005,         # 0.5% × 应付货款
}

# 各费用类型CSV中的金额列名映射
_AMOUNT_COLUMNS = {
    'basic_software': '扣费金额',
    'category_commission': '扣费金额（元）',
    'buy_now_pay_later': '扣费金额(元)',
    'taote': '扣费金额(元)',
    'rebate_points': '积分类服务费金额',
    'consolidation_shipping': '账单金额',
    'consumer_points': '积分类服务费金额',
    'consumer_coupon': '积分类服务费金额',
    'gold_coin': '积分类服务费金额',
    'gold_coin_flow': '金额',
    'limited_red_packet': '积分类服务费金额',
}

# 各费用类型CSV中的订单号列名映射
_ORDER_COLUMNS = {
    'basic_software': ('交易子订单号', 'sub'),        # 子订单号匹配
    'category_commission': ('交易主订单号', 'main'),  # v2.2修复：用主订单号匹配，解决多SKU拆单遗漏¥36.66
    'buy_now_pay_later': ('交易子订单号', 'sub'),
    'taote': ('交易子订单号', 'sub'),
    'rebate_points': ('订单号', 'main'),              # 主订单号匹配
    'consolidation_shipping': ('交易主单号', 'main'),
    'consumer_points': ('订单号', 'main'),
    'consumer_coupon': ('订单号', 'main'),
    'gold_coin': ('订单号', 'main'),
    'gold_coin_flow': ('交易主单号', 'main'),
    'limited_red_packet': ('订单号', 'main'),
}


# ============================================================
# 函数1: load_marketing_csv — 加载天猫营销费用CSV文件
# ============================================================

def load_marketing_csv(file_path):
    """
    加载天猫营销费用CSV文件。

    处理要点：
    - 编码尝试顺序：GBK → GB2312 → UTF-8-sig → UTF-8
    - 所有字符串列自动 strip 尾部 tab 字符
    - 订单号列强制转为字符串（防止float64精度丢失）

    参数:
        file_path: CSV文件路径

    返回:
        清洗后的 DataFrame

    异常:
        ValueError: 所有编码均无法读取时抛出
    """
    import os

    # 订单号相关列，强制读取为字符串
    str_dtype = {}
    for col_name in ['订单号', '交易子订单号', '交易主订单号', '交易主单号',
                      '支付宝商户订单号', '支付宝商家订单号', '支付宝订单号',
                      '支付渠道商户订单号', '支付流水号', '计费运单号',
                      '一段运单号', '二段运单号', '报名id', '报名id(新增)']:
        str_dtype[col_name] = str

    df = None
    last_error = None
    for enc in ['gbk', 'gb2312', 'utf-8-sig', 'utf-8']:
        try:
            df = pd.read_csv(file_path, encoding=enc, dtype=str_dtype)
            break
        except (UnicodeDecodeError, UnicodeError) as e:
            last_error = e
            continue

    if df is None:
        raise ValueError(f"无法读取CSV文件 {os.path.basename(file_path)}，"
                         f"尝试了 GBK/GB2312/UTF-8-sig/UTF-8 均失败。最后错误: {last_error}")

    # 清洗：所有字符串列 strip 尾部 tab 和空格
    for col in df.columns:
        if df[col].dtype == object:
            df[col] = df[col].astype(str).str.strip().str.rstrip('\t')

    # 清洗列名本身的 tab
    df.columns = [c.strip().rstrip('\t') for c in df.columns]

    return df


# ============================================================
# 函数2: parse_money — 解析天猫金额字段
# ============================================================

def parse_money(value):
    """
    解析天猫金额字段，处理各种异常格式。

    支持格式：
    - 正常数字: "34.90" → 34.90
    - 带¥符号: "¥34.90" → 34.90
    - 复合值(多金额逗号分隔): "¥0.00,¥34.90" → 34.90（求和）
    - 负值: "-3.81" → -3.81
    - 空值/NaN → 0.0

    参数:
        value: 原始金额值（str/float/int/NaN）

    返回:
        float: 解析后的金额，保留2位小数
    """
    if pd.isna(value):
        return 0.0

    s = str(value).strip().rstrip('\t')
    if s == '' or s == 'nan' or s == 'None':
        return 0.0

    # 如果包含逗号，按逗号拆分后分别解析再求和
    if ',' in s or '，' in s:
        s = s.replace('，', ',')
        parts = s.split(',')
        total = 0.0
        for part in parts:
            total += parse_money(part)
        return round(total, 2)

    # 去掉¥符号
    s = s.replace('¥', '').strip()

    try:
        return round(float(s), 2)
    except ValueError:
        # 尝试提取所有数字（含负号和小数点）
        numbers = re.findall(r'-?\d+\.?\d*', s)
        if numbers:
            return round(sum(float(n) for n in numbers), 2)
        return 0.0


# ============================================================
# 函数3: classify_marketing_files — 自动分类营销费用文件
# ============================================================

def classify_marketing_files(file_list):
    """
    自动分类营销费用文件。

    根据文件名中的关键词识别费用类型，从文件名中提取月份。
    支持直接传入zip文件，自动解压后识别内部CSV。

    参数:
        file_list: 文件路径列表

    返回:
        dict: {
            费用类型英文名: {
                '202601': '文件路径',       # 普通费用类型
            },
            'wanxiangtai': {
                '202601': ['路径1', '路径2'],  # 万相台可能有多个维度报表
            }
        }
    """
    import os, zipfile, tempfile
    result = {}
    # 解压zip，将内部CSV追加到file_list
    expanded = []
    _tmp_dirs = []
    for fpath in file_list:
        if fpath.lower().endswith('.zip'):
            try:
                tmpdir = tempfile.mkdtemp()
                _tmp_dirs.append(tmpdir)
                with zipfile.ZipFile(fpath, 'r') as z:
                    z.extractall(tmpdir)
                for f in os.listdir(tmpdir):
                    if f.lower().endswith('.csv'):
                        expanded.append(os.path.join(tmpdir, f))
            except Exception:
                pass
        else:
            expanded.append(fpath)
    file_list = expanded

    for fpath in file_list:
        fname = os.path.basename(fpath)

        # 万相台报表：文件名含维度关键词（商品报表、计划报表等）
        if any(kw in fname for kw in _WANXIANGTAI_REPORT_KEYWORDS):
            if 'wanxiangtai' not in result:
                result['wanxiangtai'] = {}
            month_matches = re.findall(r'(20\d{4})', fname)
            month_key = month_matches[0] if month_matches else 'unknown'
            # 同一月份可能有多个维度报表，用列表收集
            if month_key not in result['wanxiangtai']:
                result['wanxiangtai'][month_key] = []
            result['wanxiangtai'][month_key].append(fpath)
            continue

        # 匹配费用类型（按 _FILE_PATTERNS 顺序，长字符串优先）
        matched_type = None
        for keyword, type_id, cn_name, category in _FILE_PATTERNS:
            if keyword in fname:
                matched_type = type_id
                break

        if matched_type is None:
            continue

        # 从文件名提取月份 YYYYMM
        month_matches = re.findall(r'(20\d{4})', fname)
        if month_matches:
            month_key = month_matches[0]  # 取第一个匹配的年月
        else:
            month_key = 'unknown'

        if matched_type not in result:
            result[matched_type] = {}
        result[matched_type][month_key] = fpath

    return result


# ============================================================
# 函数4: match_fee_by_sub_order — 按子订单号匹配A类费用
# ============================================================

def match_fee_by_sub_order(fee_df, order_df, fee_type,
                            sub_order_col='子订单号',
                            fee_order_col=None,
                            fee_amount_col=None):
    """
    按子订单号匹配A类费用（基础软件服务费、天猫佣金、先用后付、淘特）。

    处理逻辑：
    1. 从fee_df中按子订单号查找对应费用金额
    2. 匹配后验证费率是否在合理范围内（偏差>10%标记异常）
    3. 同一子订单号如有多条记录，求和（处理退款负值）

    参数:
        fee_df:        费用CSV的DataFrame（已经过load_marketing_csv清洗）
        order_df:      订单DataFrame
        fee_type:      费用类型英文名（如 'basic_software'）
        sub_order_col: 订单表中的子订单号列名
        fee_order_col: 费用表中的订单号列名（默认自动识别）
        fee_amount_col:费用表中的金额列名（默认自动识别）

    返回:
        order_df: 新增一列 '{fee_type}_金额'，未匹配到的为0
    """
    # 自动识别列名
    if fee_order_col is None:
        fee_order_col = _ORDER_COLUMNS.get(fee_type, ('交易子订单号', 'sub'))[0]
    if fee_amount_col is None:
        fee_amount_col = _AMOUNT_COLUMNS.get(fee_type, '扣费金额')

    # 确保列存在
    if fee_order_col not in fee_df.columns:
        # 尝试备选列名
        for alt in ['交易子订单号', '子订单号', '订单号']:
            if alt in fee_df.columns:
                fee_order_col = alt
                break

    if fee_amount_col not in fee_df.columns:
        # 尝试找任意金额列
        for alt in ['扣费金额', '扣费金额(元)', '扣费金额（元）', '支出金额（元）', '账单金额']:
            if alt in fee_df.columns:
                fee_amount_col = alt
                break

    # 清洗费用表的订单号和金额
    fee_clean = fee_df.copy()
    fee_clean['_order_id'] = fee_clean[fee_order_col].astype(str).str.strip().str.rstrip('\t')
    fee_clean['_amount'] = fee_clean[fee_amount_col].apply(parse_money)

    # 按订单号聚合（同一订单可能有正值扣费+负值退款）
    fee_agg = fee_clean.groupby('_order_id')['_amount'].sum().reset_index()
    fee_agg.columns = ['_order_id', '_fee_amount']

    # 构建映射字典
    fee_map = dict(zip(fee_agg['_order_id'], fee_agg['_fee_amount']))

    # 匹配
    col_name = f'{fee_type}_金额'
    order_df[col_name] = order_df[sub_order_col].astype(str).str.strip().map(fee_map).fillna(0.0)
    order_df[col_name] = order_df[col_name].apply(lambda x: round(float(x), 2))

    return order_df


# ============================================================
# 函数5: match_rebate_points — 按主订单号匹配返点积分
# ============================================================

def match_rebate_points(rebate_df, order_df,
                         sub_order_col='子订单号',
                         main_order_col=None,
                         payable_col='买家应付货款',
                         shipping_cost_col=None):
    """
    按主订单号匹配返点积分（A类中的特殊情况）。

    处理逻辑：
    1. 单子订单（子订单号=主订单号）：直接匹配，金额直接用
    2. 多子订单：先用主订单号查到总返点积分，再按各子订单应付货款占比分配
    3. 有售后(发货成本=0)的子订单：返点积分=0，全部归成交的子订单

    参数:
        rebate_df:         返点积分CSV的DataFrame
        order_df:          订单DataFrame
        sub_order_col:     子订单号列名
        main_order_col:    主订单号列名（默认自动生成）
        payable_col:       应付货款列名（用于按比例分配）
        shipping_cost_col: 发货成本列名（用于判断售后，可选）

    返回:
        order_df: 新增 '返点积分_金额' 列
    """
    # 清洗返点积分数据
    rebate_clean = rebate_df.copy()
    rebate_order_col = '订单号'
    rebate_amount_col = '积分类服务费金额'

    if rebate_order_col not in rebate_clean.columns:
        for alt in ['交易主订单号', '交易主单号']:
            if alt in rebate_clean.columns:
                rebate_order_col = alt
                break

    rebate_clean['_order_id'] = rebate_clean[rebate_order_col].astype(str).str.strip().str.rstrip('\t')
    rebate_clean['_amount'] = rebate_clean[rebate_amount_col].apply(parse_money)

    # 按主订单号聚合
    rebate_agg = rebate_clean.groupby('_order_id')['_amount'].sum().reset_index()
    rebate_map = dict(zip(rebate_agg['_order_id'], rebate_agg['_amount']))

    # 生成主订单号（如果不存在）
    if main_order_col is None or main_order_col not in order_df.columns:
        main_order_col = '_主订单号'
        order_df[main_order_col] = order_df[sub_order_col].astype(str).str.strip().apply(
            _extract_main_order_id
        )

    # 确保应付货款为数值
    order_df['_payable'] = pd.to_numeric(order_df[payable_col], errors='coerce').fillna(0)

    # 按主订单号分组处理
    result_amounts = pd.Series(0.0, index=order_df.index)

    for main_id, group in order_df.groupby(main_order_col):
        main_id_str = str(main_id).strip()
        total_rebate = rebate_map.get(main_id_str, 0.0)

        if total_rebate == 0:
            continue

        if len(group) == 1:
            # 单子订单：直接赋值
            result_amounts.iloc[group.index] = round(total_rebate, 2)
        else:
            # 多子订单：按应付货款占比分配
            # 先排除有售后的子订单（发货成本=0）
            if shipping_cost_col and shipping_cost_col in order_df.columns:
                ship_costs = pd.to_numeric(group[shipping_cost_col], errors='coerce').fillna(0)
                active_mask = ship_costs > 0
            else:
                active_mask = pd.Series(True, index=group.index)

            active_group = group[active_mask]
            if len(active_group) == 0:
                active_group = group  # 全部售后则平分

            payables = active_group['_payable']
            total_payable = payables.sum()

            if total_payable > 0:
                for idx in active_group.index:
                    ratio = order_df.at[idx, '_payable'] / total_payable
                    result_amounts.at[idx] = round(total_rebate * ratio, 2)
            else:
                # 应付货款全为0时平分
                per_order = round(total_rebate / len(active_group), 2)
                for idx in active_group.index:
                    result_amounts.at[idx] = per_order

    order_df['返点积分_金额'] = result_amounts

    # 清理临时列
    if '_payable' in order_df.columns:
        order_df.drop(columns=['_payable'], inplace=True)
    if main_order_col == '_主订单号' and '_主订单号' in order_df.columns:
        order_df.drop(columns=['_主订单号'], inplace=True)

    return order_df


def _extract_main_order_id(sub_order_id):
    """
    从天猫子订单号中提取主订单号。
    天猫多SKU订单：子订单号 = 主订单号 + 后7位。
    长度 ≤ 15 位视为本身就是主订单号。
    """
    s = str(sub_order_id).strip()
    if len(s) > 15:
        return s[:-7]
    return s


# ============================================================
# 函数6: match_consolidation_shipping — 匹配集运物流服务费
# ============================================================

def match_consolidation_shipping(shipping_df, order_df,
                                   sub_order_col='子订单号',
                                   main_order_col=None):
    """
    匹配商家集运物流服务费。

    处理逻辑：
    - 按交易主单号匹配
    - 固定1.5元/单
    - 仅新疆地区订单

    参数:
        shipping_df:    集运CSV的DataFrame
        order_df:       订单DataFrame
        sub_order_col:  子订单号列名
        main_order_col: 主订单号列名（默认自动生成）

    返回:
        order_df: 新增 '集运费_金额' 列
    """
    # 清洗集运数据
    ship_order_col = '交易主单号'
    ship_amount_col = '账单金额'

    if ship_order_col not in shipping_df.columns:
        for alt in ['订单号', '交易主订单号']:
            if alt in shipping_df.columns:
                ship_order_col = alt
                break

    ship_clean = shipping_df.copy()
    ship_clean['_order_id'] = ship_clean[ship_order_col].astype(str).str.strip().str.rstrip('\t')
    ship_clean['_amount'] = ship_clean[ship_amount_col].apply(parse_money)

    # 按主订单号聚合
    ship_agg = ship_clean.groupby('_order_id')['_amount'].sum().reset_index()
    ship_map = dict(zip(ship_agg['_order_id'], ship_agg['_amount']))

    # 生成主订单号
    if main_order_col is None or main_order_col not in order_df.columns:
        main_order_col = '_主订单号'
        order_df[main_order_col] = order_df[sub_order_col].astype(str).str.strip().apply(
            _extract_main_order_id
        )

    # 匹配 — 多子订单时按占比分配
    payable_col_candidates = ['买家应付货款', '应付货款']
    payable_col = None
    for c in payable_col_candidates:
        if c in order_df.columns:
            payable_col = c
            break

    result_amounts = pd.Series(0.0, index=order_df.index)

    for main_id, group in order_df.groupby(main_order_col):
        main_id_str = str(main_id).strip()
        total_fee = ship_map.get(main_id_str, 0.0)
        if total_fee == 0:
            continue

        if len(group) == 1:
            result_amounts.iloc[group.index] = round(total_fee, 2)
        elif payable_col:
            payables = pd.to_numeric(group[payable_col], errors='coerce').fillna(0)
            total_payable = payables.sum()
            if total_payable > 0:
                for idx in group.index:
                    ratio = payables.at[idx] / total_payable
                    result_amounts.at[idx] = round(total_fee * ratio, 2)
            else:
                per = round(total_fee / len(group), 2)
                for idx in group.index:
                    result_amounts.at[idx] = per
        else:
            per = round(total_fee / len(group), 2)
            for idx in group.index:
                result_amounts.at[idx] = per

    order_df['集运费_金额'] = result_amounts

    # 清理临时列
    if main_order_col == '_主订单号' and '_主订单号' in order_df.columns:
        order_df.drop(columns=['_主订单号'], inplace=True)

    return order_df


# ============================================================
# 函数7: match_fee_by_main_order — 按主订单号匹配B类费用
# ============================================================

def match_fee_by_main_order(fee_df, order_df, fee_type,
                              sub_order_col='子订单号',
                              main_order_col=None,
                              payable_col='买家应付货款',
                              fee_order_col=None,
                              fee_amount_col=None,
                              aggregate=False):
    """
    按主订单号匹配B类费用（消费积分、消费券、淘金币、限时红包）。

    处理逻辑：
    1. 如果aggregate=True，同一订单号的多条记录先聚合求和（消费积分需要）
    2. 正值=扣费，负值=冲回/退款
    3. 多子订单时按应付货款占比分配

    参数:
        fee_df:         费用CSV的DataFrame
        order_df:       订单DataFrame
        fee_type:       费用类型英文名
        sub_order_col:  子订单号列名
        main_order_col: 主订单号列名（默认自动生成）
        payable_col:    应付货款列名
        fee_order_col:  费用表中的订单号列名（默认自动识别）
        fee_amount_col: 费用表中的金额列名（默认自动识别）
        aggregate:      是否聚合同一订单号的多条记录（消费积分=True）

    返回:
        order_df: 新增 '{fee_type}_金额' 列
    """
    # 自动识别列名
    if fee_order_col is None:
        fee_order_col = _ORDER_COLUMNS.get(fee_type, ('订单号', 'main'))[0]
    if fee_amount_col is None:
        fee_amount_col = _AMOUNT_COLUMNS.get(fee_type, '积分类服务费金额')

    if fee_order_col not in fee_df.columns:
        for alt in ['订单号', '交易主订单号', '交易主单号']:
            if alt in fee_df.columns:
                fee_order_col = alt
                break

    if fee_amount_col not in fee_df.columns:
        for alt in ['积分类服务费金额', '金额', '扣费金额', '账单金额']:
            if alt in fee_df.columns:
                fee_amount_col = alt
                break

    # 清洗
    fee_clean = fee_df.copy()
    fee_clean['_order_id'] = fee_clean[fee_order_col].astype(str).str.strip().str.rstrip('\t')
    fee_clean['_amount'] = fee_clean[fee_amount_col].apply(parse_money)

    # 聚合（消费积分同一订单可能有多条正值+负值）
    if aggregate:
        fee_agg = fee_clean.groupby('_order_id')['_amount'].sum().reset_index()
    else:
        # 即使不聚合，也需要合并同一订单的记录
        fee_agg = fee_clean.groupby('_order_id')['_amount'].sum().reset_index()

    fee_map = dict(zip(fee_agg['_order_id'], fee_agg['_amount']))

    # 生成主订单号
    if main_order_col is None or main_order_col not in order_df.columns:
        main_order_col = '_主订单号'
        order_df[main_order_col] = order_df[sub_order_col].astype(str).str.strip().apply(
            _extract_main_order_id
        )

    # 确保应付货款为数值
    order_df['_payable'] = pd.to_numeric(order_df[payable_col], errors='coerce').fillna(0)

    # 按主订单号分组匹配
    col_name = f'{fee_type}_金额'
    result_amounts = pd.Series(0.0, index=order_df.index)

    for main_id, group in order_df.groupby(main_order_col):
        main_id_str = str(main_id).strip()
        total_fee = fee_map.get(main_id_str, 0.0)
        if total_fee == 0:
            continue

        if len(group) == 1:
            result_amounts.iloc[group.index] = round(total_fee, 2)
        else:
            # 多子订单按应付货款占比分配
            payables = group['_payable']
            total_payable = payables.sum()
            if total_payable > 0:
                for idx in group.index:
                    ratio = order_df.at[idx, '_payable'] / total_payable
                    result_amounts.at[idx] = round(total_fee * ratio, 2)
            else:
                per = round(total_fee / len(group), 2)
                for idx in group.index:
                    result_amounts.at[idx] = per

    order_df[col_name] = result_amounts

    # 清理临时列
    if '_payable' in order_df.columns:
        order_df.drop(columns=['_payable'], inplace=True)
    if main_order_col == '_主订单号' and '_主订单号' in order_df.columns:
        order_df.drop(columns=['_主订单号'], inplace=True)

    return order_df


# ============================================================
# 函数8: validate_gold_coin_ratio — 验证淘金币2.5倍关系
# ============================================================

def validate_gold_coin_ratio(gold_coin_df, flow_df):
    """
    验证淘金币合作费用与流水的2.5倍关系。

    对每个订单：合作费用 / 流水 应该 ≈ 2.5

    参数:
        gold_coin_df: 淘金币合作费用DataFrame
        flow_df:      淘金币合作费用-流水DataFrame

    返回:
        dict: {
            'total_orders':    匹配到的订单总数,
            'passed':          通过验证的订单数,
            'pass_rate':       通过率（%）,
            'anomalies':       异常订单列表 [{订单号, 合作费用, 流水, 比率}],
            'message':         验证结论
        }
    """
    # 清洗合作费用
    gc_order_col = '订单号'
    gc_amount_col = '积分类服务费金额'
    if gc_order_col not in gold_coin_df.columns:
        for alt in ['交易主订单号', '交易主单号']:
            if alt in gold_coin_df.columns:
                gc_order_col = alt
                break

    gc = gold_coin_df.copy()
    gc['_order_id'] = gc[gc_order_col].astype(str).str.strip().str.rstrip('\t')
    gc['_amount'] = gc[gc_amount_col].apply(parse_money)
    gc_agg = gc.groupby('_order_id')['_amount'].sum().reset_index()
    gc_map = dict(zip(gc_agg['_order_id'], gc_agg['_amount']))

    # 清洗流水
    fl_order_col = '交易主单号'
    fl_amount_col = '金额'
    if fl_order_col not in flow_df.columns:
        for alt in ['订单号', '交易主订单号']:
            if alt in flow_df.columns:
                fl_order_col = alt
                break

    fl = flow_df.copy()
    fl['_order_id'] = fl[fl_order_col].astype(str).str.strip().str.rstrip('\t')
    fl['_amount'] = fl[fl_amount_col].apply(parse_money)
    fl_agg = fl.groupby('_order_id')['_amount'].sum().reset_index()
    fl_map = dict(zip(fl_agg['_order_id'], fl_agg['_amount']))

    # 验证
    all_orders = set(gc_map.keys()) | set(fl_map.keys())
    anomalies = []
    passed = 0
    total = 0

    for order_id in all_orders:
        fee = gc_map.get(order_id, 0)
        flow = fl_map.get(order_id, 0)

        if flow == 0 and fee == 0:
            continue

        total += 1

        if flow == 0:
            anomalies.append({
                '订单号': order_id, '合作费用': fee, '流水': flow,
                '比率': float('inf'), '说明': '流水为0但有合作费用'
            })
            continue

        ratio = abs(fee / flow)
        if 2.3 <= ratio <= 2.7:  # 允许±8%偏差
            passed += 1
        else:
            anomalies.append({
                '订单号': order_id, '合作费用': fee, '流水': flow,
                '比率': round(ratio, 4), '说明': f'比率偏离2.5（实际{ratio:.4f}）'
            })

    pass_rate = (passed / total * 100) if total > 0 else 0

    if pass_rate >= 95:
        message = f'淘金币2.5倍验证通过：{passed}/{total}订单符合（{pass_rate:.1f}%）'
    elif pass_rate >= 80:
        message = f'淘金币2.5倍验证基本通过：{passed}/{total}订单符合（{pass_rate:.1f}%），{len(anomalies)}个异常'
    else:
        message = f'淘金币2.5倍验证异常：仅{passed}/{total}订单符合（{pass_rate:.1f}%），需人工检查'

    return {
        'total_orders': total,
        'passed': passed,
        'pass_rate': round(pass_rate, 1),
        'anomalies': anomalies[:50],  # 最多返回50条异常
        'message': message,
    }


# ============================================================
# 函数9: apply_aftersale_impact — 根据售后状态调整费用
# ============================================================

def apply_aftersale_impact(order_df, fee_columns,
                            status_col='订单状态',
                            payment_col='平台打款金额',
                            payable_col='买家应付货款',
                            refund_col='退款金额',
                            aftersale_type_col=None):
    """
    根据售后状态调整各类费用。

    决策逻辑：
    1. 交易关闭 + 无售后 → 所有fee_columns = 0
    2. 交易关闭 + 售中退款 → A类fee_columns = 0; 保留B类消费积分的负值
    3. 交易成功 + 全额退款(打款为空) → 所有fee_columns = 0
    4. 交易成功 + 正常/部分退款 → 保持原值不变

    参数:
        order_df:          订单DataFrame
        fee_columns:       需要调整的费用列名列表
        status_col:        订单状态列名
        payment_col:       平台打款金额列名
        payable_col:       买家应付货款列名
        refund_col:        退款金额列名
        aftersale_type_col:售后类型列名（可选，用于判断售中退款）

    返回:
        调整后的 order_df
    """
    # A类费用列（需要在交易关闭时清零的）
    a_type_keywords = ['basic_software', 'category_commission', 'buy_now_pay_later',
                       'taote', '返点积分', '集运费',
                       'rebate_points', 'consolidation_shipping']
    # B类费用列（消费积分等，交易关闭时保留负值冲回）
    b_type_keywords = ['consumer_points', 'consumer_coupon', 'gold_coin',
                       'limited_red_packet', '消费积分', '消费券', '淘金币', '限时红包']

    def classify_fee_col(col):
        for kw in a_type_keywords:
            if kw in col:
                return 'A'
        for kw in b_type_keywords:
            if kw in col:
                return 'B'
        return 'A'  # 默认当A类处理

    for idx, row in order_df.iterrows():
        status = str(row.get(status_col, ''))
        payment = pd.to_numeric(row.get(payment_col, None), errors='coerce')
        payable = pd.to_numeric(row.get(payable_col, 0), errors='coerce') or 0
        refund = pd.to_numeric(row.get(refund_col, 0), errors='coerce') or 0

        # 情况1&2: 交易关闭
        if '交易关闭' in status:
            has_aftersale = False
            if aftersale_type_col and aftersale_type_col in order_df.columns:
                at = str(row.get(aftersale_type_col, ''))
                has_aftersale = '售中退款' in at or '退款' in at

            for col in fee_columns:
                if col not in order_df.columns:
                    continue
                fee_cat = classify_fee_col(col)
                if fee_cat == 'A':
                    order_df.at[idx, col] = 0.0
                elif fee_cat == 'B':
                    # 保留负值（冲回），正值清零
                    current = float(order_df.at[idx, col] or 0)
                    if current > 0:
                        order_df.at[idx, col] = 0.0
                    # 负值保留原样
            continue

        # 情况3: 交易成功 + 全额退款（打款为空）
        if '交易成功' in status:
            is_full_refund = False
            if pd.isna(payment) or payment == 0:
                # 打款为空/0 且 应付货款>0 → 全额退款
                if payable > 0:
                    is_full_refund = True

            if is_full_refund:
                for col in fee_columns:
                    if col in order_df.columns:
                        order_df.at[idx, col] = 0.0
                continue

        # 情况4: 交易成功 + 正常/部分退款 → 保持不变

    return order_df


# ============================================================
# 函数10: summarize_marketing_fees — 汇总所有营销费用
# ============================================================

def summarize_marketing_fees(order_df, fee_columns):
    """
    汇总所有营销费用，按A/B/C三类统计。

    参数:
        order_df:    订单DataFrame（已匹配所有费用）
        fee_columns: 所有费用列名列表

    返回:
        dict: {
            '推广广告费': {费用名: {总金额, 覆盖订单数, 平均单价}},
            'A类': {费用名: {总金额, 覆盖订单数, 平均单价}},  # v3.0: 不再累加到合计
            'B类': {费用名: {总金额, 覆盖订单数, 平均单价}},
            'C类': {费用名: {总金额, 覆盖订单数, 平均单价}},
            '合计': {总金额(仅推广广告费), 确认数, 推断数, 缺失数, 数据确认度},
        }
    """
    # 分类映射
    # v3.0: 新增推广广告费分类，A类平台费保留但Step08不再调用
    promo_keywords = {
        '万相台': '万相台推广费',
        'wanxiangtai': '万相台推广费',
        '品牌新享': '品牌新享广告费',
        'brand_xinxiang': '品牌新享广告费',
        'taote': '淘特推广服务费',
        '淘特': '淘特推广服务费',
    }
    a_keywords = {
        'basic_software': '基础软件服务费',
        'category_commission': '天猫佣金',
        'buy_now_pay_later': '先用后付',
        '返点积分': '返点积分',
        '集运费': '集运物流服务费',
        'rebate_points': '返点积分',
        'consolidation_shipping': '集运物流服务费',
    }
    b_keywords = {
        'consumer_points': '消费积分',
        'consumer_coupon': '消费券',
        'gold_coin': '淘金币合作费用',
        'limited_red_packet': '限时红包',
        '消费积分': '消费积分',
        '消费券': '消费券',
        '淘金币': '淘金币合作费用',
        '限时红包': '限时红包',
    }
    c_keywords = {
        'gold_coin_flow': '淘金币流水',
        '淘金币流水': '淘金币流水',
    }

    def classify_col(col):
        # v3.0: 先检查推广广告费
        for kw in promo_keywords:
            if kw in col:
                return 'P', promo_keywords[kw]  # P = Promotion (推广广告费)
        for kw in c_keywords:
            if kw in col:
                return 'C', c_keywords[kw]
        for kw in a_keywords:
            if kw in col:
                return 'A', a_keywords[kw]
        for kw in b_keywords:
            if kw in col:
                return 'B', b_keywords[kw]
        return 'A', col

    summary = {'推广广告费': {}, 'A类': {}, 'B类': {}, 'C类': {}}
    total_amount = 0
    confirmed_count = 0
    inferred_count = 0
    missing_count = 0

    for col in fee_columns:
        if col not in order_df.columns:
            missing_count += 1
            continue

        cat, name = classify_col(col)
        values = pd.to_numeric(order_df[col], errors='coerce').fillna(0)
        total = round(float(values.sum()), 2)
        covered = int((values != 0).sum())
        avg = round(total / covered, 2) if covered > 0 else 0

        # v3.0: P=推广广告费 归入 '推广广告费' 类别
        if cat == 'P':
            cat_key = '推广广告费'
        else:
            cat_key = f'{cat}类'
        summary[cat_key][name] = {
            '总金额': total,
            '覆盖订单数': covered,
            '平均单价': avg,
        }
        # v3.0: 只有推广广告费(P)计入推广费合计
        # A类平台费已在Step05处理，如果被传入也不计入合计
        # B类是平台补贴，不计入成本
        if cat == 'P':
            total_amount += total
        confirmed_count += covered

    total_orders = len(order_df)
    total_fee_slots = total_orders * len(fee_columns) if fee_columns else 1

    # B类费用单独统计（仅展示，不计入成本）
    b_total = sum(data['总金额'] for data in summary.get('B类', {}).values())

    summary['合计'] = {
        '总金额': round(total_amount, 2),
        'B类费用(不计入成本)': round(b_total, 2),
        '费用项数': len(fee_columns),
        '有数据的订单×费用项': confirmed_count,
        '数据确认度': f"{confirmed_count / total_fee_slots * 100:.1f}%" if total_fee_slots > 0 else "N/A",
    }

    return summary


# ============================================================
# 函数11: generate_marketing_conclusion — 生成营销费用结论
# ============================================================

def generate_marketing_conclusion(order_df, fee_columns, summary):
    """
    生成营销费用结论文档的内容字符串。

    格式参考Step05/Step07的结论文档，分A/B/C三类展示，
    包含数据确认度、异常订单清单、需要用户补充的数据。

    参数:
        order_df:    订单DataFrame
        fee_columns: 费用列名列表
        summary:     summarize_marketing_fees的返回值

    返回:
        str: Markdown格式的结论文档内容
    """
    lines = []
    lines.append("# Step08 推广费用计算结论")
    lines.append("")
    lines.append(f"- 订单总数: {len(order_df)}")
    lines.append(f"- 推广费用总金额: ¥{summary['合计']['总金额']:,.2f}")
    lines.append(f"- B类费用（平台补贴，不计入成本）: ¥{summary['合计'].get('B类费用(不计入成本)', 0):,.2f}")
    lines.append("")

    # 推广广告费（v3.0 核心输出）
    lines.append("## 推广广告费（Step08 核心输出）")
    lines.append("")
    if summary.get('推广广告费'):
        lines.append("| 费用项 | 总金额 | 覆盖订单数 |")
        lines.append("|--------|--------|-----------|")
        promo_total = 0
        for name, data in summary['推广广告费'].items():
            lines.append(f"| {name} | ¥{data['总金额']:,.2f} | {data['覆盖订单数']} |")
            promo_total += data['总金额']
        lines.append(f"| **推广费用合计** | **¥{promo_total:,.2f}** | |")
    else:
        lines.append("（无推广广告费数据）")
    lines.append("")

    # A类费用说明
    lines.append("## A类平台服务费")
    lines.append("")
    lines.append("⛔ A类平台服务费（基础软件服务费、天猫佣金、返点积分、先用后付）已在 Step05 收入计算中处理，Step08 不重复计入。")
    lines.append("")

    # B类费用
    lines.append("## B类费用（平台补贴 — 不计入商家成本，仅展示）")
    lines.append("")
    if summary.get('B类'):
        lines.append("| 费用项 | 总金额 | 覆盖订单数 | 平均单价 |")
        lines.append("|--------|--------|-----------|---------|")
        b_total = 0
        for name, data in summary['B类'].items():
            lines.append(f"| {name} | ¥{data['总金额']:,.2f} | {data['覆盖订单数']} | ¥{data['平均单价']:.2f} |")
            b_total += data['总金额']
        lines.append(f"| **小计** | **¥{b_total:,.2f}** | | |")
    else:
        lines.append("（无B类费用数据）")
    lines.append("")

    # C类费用
    lines.append("## C类费用（补贴结算 — 无需开票）")
    lines.append("")
    if summary.get('C类'):
        lines.append("| 费用项 | 总金额 | 覆盖订单数 | 平均单价 |")
        lines.append("|--------|--------|-----------|---------|")
        for name, data in summary['C类'].items():
            lines.append(f"| {name} | ¥{data['总金额']:,.2f} | {data['覆盖订单数']} | ¥{data['平均单价']:.2f} |")
    else:
        lines.append("（无C类费用数据）")
    lines.append("")

    # 注意提示
    lines.append("## 注意事项")
    lines.append("")
    lines.append("- ⛔ A类平台服务费（基础软件/佣金/返点积分/先用后付）已在 Step05 收入计算中处理，**不在本步骤重复计入**")
    lines.append("- B类费用（消费积分/消费券/淘金币/限时红包）是平台补贴，**不计入商家成本**")
    lines.append("- ⚠️ K16(v2.2): 收入口径用\"买家应付货款\"时，B类费用由平台承担")
    lines.append("")

    return '\n'.join(lines)


# ============================================================
# 便捷函数: 合并多月CSV
# ============================================================

def load_and_merge_monthly_csvs(file_dict):
    """
    加载并合并同一费用类型的多月CSV文件。

    参数:
        file_dict: {月份: 文件路径} 字典，如 {'202601': 'path1', '202602': 'path2'}

    返回:
        合并后的 DataFrame
    """
    dfs = []
    for month, fpath in sorted(file_dict.items()):
        try:
            df = load_marketing_csv(fpath)
            df['_来源月份'] = month
            dfs.append(df)
        except Exception as e:
            print(f"[Step08] 加载 {fpath} 失败: {e}")
            continue

    if not dfs:
        return pd.DataFrame()

    return pd.concat(dfs, ignore_index=True)


# ============================================================
# 便捷函数: 获取主订单号列
# ============================================================

def ensure_main_order_col(order_df, sub_order_col='子订单号', main_order_col='主订单号'):
    """
    确保订单表中有主订单号列。如果没有，则从子订单号自动生成。

    参数:
        order_df:       订单DataFrame
        sub_order_col:  子订单号列名
        main_order_col: 期望的主订单号列名

    返回:
        order_df（可能新增了主订单号列）
    """
    if main_order_col not in order_df.columns:
        order_df[main_order_col] = order_df[sub_order_col].astype(str).str.strip().apply(
            _extract_main_order_id
        )
    return order_df


# ============================================================
# 便捷函数: 费率验证
# ============================================================

# ============================================================
# 函数12: match_brand_xinxiang — 品牌新享系列费用匹配
# ============================================================

def match_brand_xinxiang(sub_report_dfs, order_df, base_report_df=None,
                          sub_order_col='子订单号',
                          main_order_col=None,
                          payable_col='买家应付货款'):
    """
    品牌新享系列费用匹配（首单拉新、老客加速等多个子报表）。

    处理逻辑：
    1. 每个子报表中的订单号可能有空格，必须strip
    2. 每个子报表对应一列费用，逐列匹配后求和
    3. 如果有基础报表（估算值），进行交叉验证

    参数:
        sub_report_dfs:  list of (报表名, DataFrame)，每个子报表
        order_df:        订单DataFrame
        base_report_df:  品牌新享基础报表DataFrame（估算值，可选）
        sub_order_col:   订单表中的子订单号列名
        main_order_col:  订单表中的主订单号列名（默认自动生成）
        payable_col:     应付货款列名

    返回:
        order_df:  新增 '品牌新享_金额' 列（各子报表求和）
        dict:      验证信息 {各子报表金额、总金额、基础报表估算值、差异率}
    """
    # 确保有主订单号列
    if main_order_col is None or main_order_col not in order_df.columns:
        main_order_col = '_主订单号'
        order_df[main_order_col] = order_df[sub_order_col].astype(str).str.strip().apply(
            _extract_main_order_id
        )

    sub_totals = {}
    sub_columns = []

    for report_name, report_df in sub_report_dfs:
        col_name = f'品牌新享_{report_name}_金额'
        sub_columns.append(col_name)

        # 品牌新享报表中订单号有空格，必须strip
        # 识别订单号列（可能叫"主订单号"或"子订单号"或"订单号"）
        order_col_in_report = None
        amount_col_in_report = None

        for candidate in ['子订单号', '子订单编号', '订单号', '主订单号', '交易子订单号']:
            if candidate in report_df.columns:
                order_col_in_report = candidate
                break

        for candidate in ['佣金', '佣金金额', '费用金额', '扣费金额', '金额', '实际扣费']:
            if candidate in report_df.columns:
                amount_col_in_report = candidate
                break

        if order_col_in_report is None or amount_col_in_report is None:
            order_df[col_name] = 0.0
            sub_totals[report_name] = 0.0
            continue

        # 清洗：strip所有空格（品牌新享的订单号前后和中间都可能有空格）
        report_clean = report_df.copy()
        report_clean['_order_id'] = (report_clean[order_col_in_report]
                                      .astype(str)
                                      .str.replace(' ', '', regex=False)
                                      .str.strip()
                                      .str.rstrip('\t'))
        report_clean['_amount'] = report_clean[amount_col_in_report].apply(parse_money)

        # 按订单号聚合
        report_agg = report_clean.groupby('_order_id')['_amount'].sum().reset_index()
        report_map = dict(zip(report_agg['_order_id'], report_agg['_amount']))

        # 匹配（尝试子订单号和主订单号）
        order_df['_sub_clean'] = order_df[sub_order_col].astype(str).str.replace(' ', '', regex=False).str.strip()
        order_df['_main_clean'] = order_df[main_order_col].astype(str).str.replace(' ', '', regex=False).str.strip()

        result = pd.Series(0.0, index=order_df.index)
        for idx, row in order_df.iterrows():
            sub_id = row['_sub_clean']
            main_id = row['_main_clean']
            # 优先子订单号匹配
            if sub_id in report_map:
                result.at[idx] = round(report_map[sub_id], 2)
            elif main_id in report_map:
                result.at[idx] = round(report_map[main_id], 2)

        order_df[col_name] = result
        sub_totals[report_name] = round(float(result.sum()), 2)

    # 清理临时列
    for temp_col in ['_sub_clean', '_main_clean']:
        if temp_col in order_df.columns:
            order_df.drop(columns=[temp_col], inplace=True)

    # 汇总：所有子报表求和
    order_df['品牌新享_金额'] = 0.0
    for col in sub_columns:
        if col in order_df.columns:
            order_df['品牌新享_金额'] += pd.to_numeric(order_df[col], errors='coerce').fillna(0)
    order_df['品牌新享_金额'] = order_df['品牌新享_金额'].round(2)

    actual_total = round(float(order_df['品牌新享_金额'].sum()), 2)

    # 与基础报表交叉验证
    validation = {
        '各子报表金额': sub_totals,
        '订单匹配总金额': actual_total,
        '基础报表估算值': None,
        '差异率': None,
        'message': '',
    }

    if base_report_df is not None:
        # 基础报表通常有"佣金预估"列，按天按商品ID汇总
        estimate_col = None
        for candidate in ['佣金预估', '预估佣金', '佣金', '费用', '金额']:
            if candidate in base_report_df.columns:
                estimate_col = candidate
                break
        if estimate_col:
            estimate_total = round(float(
                base_report_df[estimate_col].apply(parse_money).sum()
            ), 2)
            validation['基础报表估算值'] = estimate_total
            if estimate_total > 0:
                diff_rate = abs(actual_total - estimate_total) / estimate_total
                validation['差异率'] = round(diff_rate * 100, 1)
                if diff_rate < 0.1:
                    validation['message'] = (
                        f'品牌新享验证通过：订单匹配¥{actual_total}，'
                        f'基础报表估算¥{estimate_total}，差异{validation["差异率"]}%'
                    )
                else:
                    validation['message'] = (
                        f'⚠️ 品牌新享差异较大：订单匹配¥{actual_total}，'
                        f'基础报表估算¥{estimate_total}，差异{validation["差异率"]}%。'
                        f'建议用户检查是否有遗漏的子报表数据。'
                    )
    else:
        validation['message'] = f'品牌新享订单匹配总金额¥{actual_total}（无基础报表可验证）'

    # 清理主订单号临时列
    if main_order_col == '_主订单号' and '_主订单号' in order_df.columns:
        order_df.drop(columns=['_主订单号'], inplace=True)

    return order_df, validation


# ============================================================
# 函数13: allocate_wanxiangtai — 万相台推广费取报表总额（不做订单级分摊）
# ============================================================

def allocate_wanxiangtai(wxt_df, order_df,
                          sub_order_col='子订单号',
                          payable_col='买家应付货款',
                          order_date_col='订单创建时间',
                          product_id_col='商品ID'):
    """
    万相台推广费：直接取商品报表总额作为店铺级推广费用。

    v3.1 修复（2026-04-19）：
    - 万相台是店铺级推广费用，不做订单级分摊
    - 直接从商品报表汇总"花费"列得到总额
    - 不做售后调减（报表总额即最终金额）
    - 订单表不写入万相台分摊列（无意义），总额记入结论文档

    参数:
        wxt_df:          万相台报表DataFrame（商品报表，分日分商品ID）
        order_df:        订单DataFrame（传入但不修改万相台列）
        其余参数保留向后兼容，不再使用

    返回:
        order_df:  不新增万相台分摊列（万相台为店铺级费用）
        dict:      验证信息 {总推广费、覆盖天数、商品ID数}
    """
    # 识别万相台报表的花费列
    wxt_amount_col = None
    for candidate in ['花费', '消耗', '总花费', '推广费', '花费(元)', '消耗(元)']:
        if candidate in wxt_df.columns:
            wxt_amount_col = candidate
            break

    if wxt_amount_col is None:
        return order_df, {
            'message': '⚠️ 无法识别万相台报表的花费列',
            '总推广费': 0,
        }

    # 识别日期列和商品ID列（用于完整性检查）
    wxt_date_col = None
    wxt_product_col = None
    for candidate in ['日期', '统计日期', '报表日期', '消耗日期']:
        if candidate in wxt_df.columns:
            wxt_date_col = candidate
            break
    for candidate in ['商品id', '商品ID', '主体ID', '主体id', '宝贝id', '宝贝ID', '商品编号']:
        if candidate in wxt_df.columns:
            wxt_product_col = candidate
            break

    # 直接汇总报表总额
    wxt_clean = wxt_df.copy()
    wxt_clean['_amount'] = wxt_clean[wxt_amount_col].apply(parse_money)
    total_wxt_cost = round(float(wxt_clean['_amount'].sum()), 2)

    # 完整性信息
    covered_days = 0
    product_count = 0
    if wxt_date_col:
        wxt_clean['_date'] = pd.to_datetime(wxt_clean[wxt_date_col], errors='coerce')
        covered_days = int(wxt_clean['_date'].dt.strftime('%Y-%m-%d').nunique())
    if wxt_product_col:
        product_count = int(wxt_clean[wxt_product_col].astype(str).str.strip().nunique())

    validation = {
        '总推广费': total_wxt_cost,
        '覆盖天数': covered_days,
        '商品ID数': product_count,
        'message': f'万相台推广费（报表总额）：¥{total_wxt_cost:,.2f}，覆盖{covered_days}天、{product_count}个商品ID',
    }

    return order_df, validation


# ============================================================
# 函数14: verify_fee_rate — 费率验证
# ============================================================

def verify_fee_rate(order_df, fee_col, base_col, expected_rate, tolerance=0.10):
    """
    验证某类费用的实际费率是否符合预期。

    参数:
        order_df:      订单DataFrame
        fee_col:       费用金额列名
        base_col:      计费基数列名（如应付货款）
        expected_rate: 预期费率（如0.006代表0.6%）
        tolerance:     允许偏差比例（默认10%）

    返回:
        dict: {
            'total_orders':   有费用的订单数,
            'passed':         费率正常的订单数,
            'pass_rate':      通过率（%）,
            'anomalies':      异常订单索引列表,
            'message':        验证结论
        }
    """
    fees = pd.to_numeric(order_df[fee_col], errors='coerce').fillna(0)
    bases = pd.to_numeric(order_df[base_col], errors='coerce').fillna(0)

    # 只验证费用>0且基数>0的订单
    mask = (fees > 0) & (bases > 0)
    valid = order_df[mask].copy()

    if len(valid) == 0:
        return {
            'total_orders': 0, 'passed': 0, 'pass_rate': 0,
            'anomalies': [], 'message': '无可验证的订单'
        }

    actual_rates = fees[mask] / bases[mask]
    lower = expected_rate * (1 - tolerance)
    upper = expected_rate * (1 + tolerance)

    passed_mask = (actual_rates >= lower) & (actual_rates <= upper)
    passed = int(passed_mask.sum())
    total = len(valid)
    anomaly_indices = valid[~passed_mask].index.tolist()

    pass_rate = passed / total * 100

    if pass_rate >= 95:
        message = f'费率验证通过（{expected_rate*100:.1f}%）：{passed}/{total}（{pass_rate:.1f}%）'
    else:
        message = f'费率验证有偏差（期望{expected_rate*100:.1f}%）：{passed}/{total}（{pass_rate:.1f}%），{len(anomaly_indices)}个异常'

    return {
        'total_orders': total,
        'passed': passed,
        'pass_rate': round(pass_rate, 1),
        'anomalies': anomaly_indices[:100],
        'message': message,
    }


# ============================================================
# 函数15: allocate_pdd_ad_cost — 拼多多推广费拆分到商品ID
# ============================================================

def load_pdd_ad_files(file_paths):
    """
    加载并合并多个拼多多推广文件（商品维度 Sheet）。

    支持用户提供多个文件（如原始文件+补充文件），合并后去重。
    优先使用含 `推广场景` 列的 Sheet（商品维度），跳过汇总 Sheet。

    参数:
        file_paths: 单个文件路径（str）或路径列表

    返回:
        合并后的 DataFrame
    """
    import os

    if isinstance(file_paths, str):
        file_paths = [file_paths]

    dfs = []
    for fpath in file_paths:
        ext = os.path.splitext(fpath)[1].lower()
        try:
            if ext in ('.xlsx', '.xls'):
                xl = pd.ExcelFile(fpath)
                for sheet in xl.sheet_names:
                    df = xl.parse(sheet, dtype=str)
                    df.columns = [c.strip() for c in df.columns]
                    if '推广场景' in df.columns and '实际成交花费(元)' in df.columns:
                        dfs.append(df)
                        break  # 找到商品维度 Sheet 即停止
            elif ext == '.csv':
                for enc in ['gbk', 'gb2312', 'utf-8-sig', 'utf-8']:
                    try:
                        df = pd.read_csv(fpath, encoding=enc, dtype=str)
                        df.columns = [c.strip() for c in df.columns]
                        if '推广场景' in df.columns and '实际成交花费(元)' in df.columns:
                            dfs.append(df)
                        break
                    except (UnicodeDecodeError, UnicodeError):
                        continue
        except Exception as e:
            print(f"[Step08] 加载推广文件 {os.path.basename(fpath)} 失败: {e}")

    if not dfs:
        return pd.DataFrame()

    merged = pd.concat(dfs, ignore_index=True)
    # 去重：按日期+推广场景+商品ID去重
    key_cols = [c for c in ['日期', '推广场景', '商品ID'] if c in merged.columns]
    if key_cols:
        merged = merged.drop_duplicates(subset=key_cols)
    return merged


def allocate_pdd_ad_cost(ff_df_or_paths, shop_name=None, date_range=None):
    """
    拼多多推广费：按核算周期筛选后，对所有推广场景的 `实际成交花费(元)` 求和。

    支持多个推广场景（全店托管、稳定成本推广等），NaN视为0。
    支持传入多个文件路径，自动合并去重后再计算。

    参数:
        ff_df_or_paths: FF文件的DataFrame，或文件路径（str/list）
        shop_name:      店铺名过滤（如"店铺A（拼多多）"），None则不过滤
        date_range:     日期筛选范围，格式 (start_date, end_date)，如 ('2026-01-01', '2026-01-31')
                        None则不筛选

    返回:
        dict: {
            'total': 所有推广场景实际成交花费合计,
            'by_scene': {推广场景: 花费小计},
            'df': 筛选后的明细DataFrame,
            'message': 结论描述
        }
    """
    # 支持传入文件路径
    if isinstance(ff_df_or_paths, (str, list)):
        df = load_pdd_ad_files(ff_df_or_paths)
    else:
        df = ff_df_or_paths.copy()

    if df.empty:
        return {'total': 0.0, 'by_scene': {}, 'df': df, 'message': '⚠️ 无推广数据'}

    # 清洗列名
    df.columns = [c.strip() for c in df.columns]

    # 按店铺过滤
    if shop_name and '店铺名文本' in df.columns:
        df = df[df['店铺名文本'] == shop_name].copy()

    # 解析日期
    if '日期' in df.columns:
        df['_日期'] = pd.to_datetime(df['日期'], errors='coerce')
    else:
        df['_日期'] = pd.NaT

    # 按日期范围筛选
    if date_range is not None:
        start, end = pd.to_datetime(date_range[0]), pd.to_datetime(date_range[1])
        df = df[(df['_日期'] >= start) & (df['_日期'] <= end)].copy()

    # 解析实际成交花费
    df['_花费'] = pd.to_numeric(df['实际成交花费(元)'], errors='coerce').fillna(0)

    # 按推广场景汇总
    by_scene = {}
    if '推广场景' in df.columns:
        for scene, grp in df.groupby('推广场景'):
            by_scene[scene] = round(float(grp['_花费'].sum()), 2)
    total = round(float(df['_花费'].sum()), 2)

    scene_desc = '、'.join(f'{k}¥{v:,.2f}' for k, v in by_scene.items()) if by_scene else '无场景分类'
    message = f'拼多多推广费合计¥{total:,.2f}（{scene_desc}）'

    return {
        'total': total,
        'by_scene': by_scene,
        'df': df.drop(columns=['_日期', '_花费'], errors='ignore'),
        'message': message,
    }
