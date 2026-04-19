"""
Step07 物流成本计算 - 工具函数库

版本: Druid-v0.1
创建时间: 2026-04-10
更新时间: 2026-04-16
用途: 提供物流账单匹配、费用计算的工具函数

⚠️ 关键规则:
  1. 物流账单中的店铺名完全不可信，禁止使用物流账单中的店铺名作为任何匹配/过滤依据
  2. 短驳费按发货重量还原（发货kg ÷ 1000 × 吨价），不能直接取短驳sheet金额
  3. 集运费CSV是天猫后台按店铺导出的，直接全取，无需过滤
  4. 费用列识别用数据特征（逐行最大且≈其他金额列之和），不依赖列名关键词
"""

import pandas as pd
import numpy as np
from pathlib import Path


def _normalize_waybill(val):
    """
    将运单号/订单号/ID 强制转为干净的文本格式。

    解决的问题：
    - Excel 把纯数字运单号 777380122630676 存为浮点数 → pd.read_excel 读出来变成 7.7738e+14
    - .astype(str) 后变成 '777380122630676.0' 带小数点
    - 导致与订单表中的 '777380122630676' 永远无法匹配

    处理逻辑：
    - float/int → str(int(val))，去掉 .0
    - 字符串 '777380122630676.0' → '777380122630676'
    - 科学计数法 '7.7738e+14' → '777380000000000'
    - 文本运单号 'YT8837720491600' → 原样保留
    - None/NaN → ''
    """
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ''
    if isinstance(val, (int, np.integer)):
        return str(val)
    if isinstance(val, (float, np.floating)):
        try:
            return str(int(val))
        except (ValueError, OverflowError):
            return str(val).strip()
    s = str(val).strip()
    if s in ('', 'nan', 'None', 'NaT'):
        return ''
    # '777380122630676.0' → '777380122630676'
    try:
        f = float(s)
        if f == int(f) and ('.' in s or 'e' in s.lower()):
            return str(int(f))
    except (ValueError, OverflowError):
        pass
    return s


def _normalize_waybill_series(series):
    """对整列运单号/ID 批量执行 _normalize_waybill()"""
    return series.apply(_normalize_waybill)


def load_logistics_bill(file_path, bill_type='yuantong'):
    """
    加载物流账单

    Args:
        file_path: 账单文件路径
        bill_type: 账单类型 ('yuantong', 'shentong', 'zhongtong', 'yunda')

    Returns:
        DataFrame with columns: ['运单号', '日期', '重量', '费用']
    """
    if bill_type == 'yuantong':
        return load_yuantong_bill(file_path)
    elif bill_type == 'shentong':
        return load_shentong_bill(file_path)
    else:
        raise ValueError(f"不支持的账单类型: {bill_type}")


def load_yuantong_bill(file_path):
    """
    加载圆通账单（多工作表格式）

    Returns:
        DataFrame with columns: ['运单号', '日期', '重量', '费用']
    """
    import openpyxl

    wb = openpyxl.load_workbook(file_path, data_only=True)

    # 查找明细工作表（跳过汇总类/跳称/问题件sheet）
    skip_keywords = ['汇总', '合计', '统计', '总计', 'summary', '跳称', '问题件']
    detail_sheets = [
        name for name in wb.sheetnames
        if '明细' in name or not any(kw in name for kw in skip_keywords)
    ]

    all_data = []

    for sheet_name in detail_sheets:
        # 先读取原始表头检测格式
        df_raw = pd.read_excel(file_path, sheet_name=sheet_name, header=None, nrows=3)
        first_row = [str(v).strip() if v is not None else '' for v in df_raw.iloc[0]]

        # 如果第一行包含运单相关关键词，说明它就是表头行
        has_header = any(kw in cell for cell in first_row for kw in ['运单', '单号'])

        if has_header:
            # 第一行是表头，用 header=0 读取
            df = pd.read_excel(file_path, sheet_name=sheet_name, header=0)
            df.columns = [str(c).strip() for c in df.columns]

            # 找到需要的列
            def find_col(keywords, cols):
                for kw in keywords:
                    for c in cols:
                        if kw in c:
                            return c
                return None

            wb_col = find_col(['运单号码', '运单号', '单号'], df.columns)
            dt_col = find_col(['扫描时间', '揽收时间', '日期'], df.columns)
            wt_col = find_col(['计费重量', '重量'], df.columns)
            # 费用列优先取合计/小计
            fee_col = find_col(['合计', '小计'], df.columns)
            if fee_col is None:
                fee_col = find_col(['金额', '费用'], df.columns)

            if wb_col is None or fee_col is None:
                continue

            df_clean = pd.DataFrame({
                '运单号': _normalize_waybill_series(df[wb_col]),
                '日期': df[dt_col] if dt_col else None,
                '重量': pd.to_numeric(df[wt_col], errors='coerce').fillna(0) if wt_col else 0,
                '总费用': pd.to_numeric(df[fee_col], errors='coerce').fillna(0)
            })
        else:
            # 传统格式：跳过2行标题，按列数硬编码列名
            df = pd.read_excel(file_path, sheet_name=sheet_name, header=None, skiprows=2)

            # 根据列数判断是A1小件还是A2大件
            if len(df.columns) == 10:
                df.columns = ['运单号', '日期', '重量', '省份', '目的地', '续重费', '其他费', '基础费', '总费用', '备注']
            elif len(df.columns) == 11:
                df.columns = ['运单号', '日期', '重量', '省份', '目的地', '续重费', '其他费1', '其他费2', '基础费', '总费用', '备注']
            else:
                continue

            df_clean = df[['运单号', '日期', '重量', '总费用']].copy()
            df_clean['运单号'] = _normalize_waybill_series(df_clean['运单号'])
            df_clean['总费用'] = pd.to_numeric(df_clean['总费用'], errors='coerce').fillna(0)

        # 过滤汇总行（FD-5新增）
        df_clean = df_clean[
            df_clean['运单号'].notna() &
            (df_clean['运单号'] != '') &
            (df_clean['运单号'] != 'nan') &
            (~df_clean['运单号'].str.contains('合计|小计|总计|汇总', na=False))
        ]
        # 过滤可疑超大金额（单笔>500元）
        df_clean = df_clean[df_clean['总费用'] <= 500]

        all_data.append(df_clean)

    # 合并所有明细
    result = pd.concat(all_data, ignore_index=True)
    result.columns = ['运单号', '日期', '重量', '费用']

    return result


def _detect_total_fee_column(df, exclude_cols=None):
    """
    从 DataFrame 中自动识别"总费用"列（数据驱动，不依赖列名）。

    业务逻辑：物流账单中，总费用列的特征是——
      1. 它是数值型列
      2. 它在每行的值 ≈ 其他金额列的加总（即它是明细费用的合计）
      3. 当只有一个金额列时，它就是费用列

    这种方式不依赖会计的命名习惯（小计/总共/合计/金额/应付 都能识别）。

    Args:
        df:           物流账单 DataFrame
        exclude_cols: 已被映射为其他用途的列名集合（运单号、日期、重量等），不参与识别

    Returns:
        总费用列的原始列名，或 None（识别失败）
    """
    if exclude_cols is None:
        exclude_cols = set()

    # 找出所有数值型的"金额候选列"（排除已映射的列、排除明显非金额的列）
    non_fee_keywords = ['序号', '编号', '数量', '件数', '票数', '行号']
    candidate_cols = []
    for col in df.columns:
        if col in exclude_cols:
            continue
        col_lower = str(col).lower().strip()
        if any(kw in col_lower for kw in non_fee_keywords):
            continue
        series = pd.to_numeric(df[col], errors='coerce')
        valid_ratio = series.notna().mean()
        if valid_ratio < 0.5:
            continue
        median_val = series.median()
        # 金额列特征：中位数>=0（加收列可以是0）且不是超大数（排除时间戳、ID等）
        if median_val >= 0 and median_val < 1e9:
            candidate_cols.append(col)

    if not candidate_cols:
        return None
    if len(candidate_cols) == 1:
        return candidate_cols[0]

    # 多个金额候选列：找"逐行最大且≈其他列之和"的那个
    numeric_df = pd.DataFrame()
    for col in candidate_cols:
        numeric_df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)

    # 取有效数据行（至少有2列>0的行才有比较意义）
    valid_mask = (numeric_df > 0).sum(axis=1) >= 2
    if valid_mask.sum() < 10:
        # 有效行太少，fallback到列名关键词
        return _fallback_fee_column_by_name(candidate_cols)

    sample = numeric_df[valid_mask]

    best_col = None
    best_score = 0

    for col in candidate_cols:
        other_cols = [c for c in candidate_cols if c != col]
        if not other_cols:
            continue
        col_vals = sample[col]
        other_sum = sample[other_cols].sum(axis=1)
        # 检查该列≈其他列之和的比例（允许1%误差）
        close_mask = np.isclose(col_vals, other_sum, rtol=0.01, atol=0.01)
        score = close_mask.mean()
        if score > best_score:
            best_score = score
            best_col = col

    # 如果最佳列有>60%的行满足"≈其他列之和"，认定它就是总费用列
    if best_col is not None and best_score >= 0.6:
        return best_col

    # 没有明确的加总关系，取逐行中位值最大的列（通常就是总费用）
    medians = {col: numeric_df[col].median() for col in candidate_cols}
    max_col = max(medians, key=medians.get)

    # 额外验证：最大列的中位值应明显大于最小列（至少1.1倍），否则可能不是加总列
    min_median = min(medians.values())
    if min_median > 0 and medians[max_col] / min_median >= 1.1:
        return max_col

    # 实在无法区分，fallback到列名关键词
    return _fallback_fee_column_by_name(candidate_cols)


def _fallback_fee_column_by_name(candidate_cols):
    """当数据特征无法识别总费用列时，按列名关键词兜底。"""
    # 优先级：小计/总费用/合计 > 费用/运费/金额
    for col in candidate_cols:
        col_lower = str(col).lower().strip()
        if any(kw in col_lower for kw in ['小计', '总费用', '合计', '总共', '总计']):
            return col
    for col in candidate_cols:
        col_lower = str(col).lower().strip()
        if any(kw in col_lower for kw in ['费用', '运费', '结算金额', '应付', '金额']):
            return col
    return candidate_cols[0] if candidate_cols else None


def load_shentong_bill(file_path):
    """
    加载申通账单

    申通账单常见格式特征：
    - 通常为单sheet或多sheet的Excel文件
    - 常见列名：运单号/单号、寄件日期/日期、重量/计费重量、费用/运费/结算金额
    - 可能包含：目的地/收件省份、首重费、续重费
    - 需要跳过汇总sheet和汇总行

    Returns:
        DataFrame with columns: ['运单号', '日期', '重量', '费用']
    """
    import openpyxl

    wb = openpyxl.load_workbook(file_path, data_only=True)

    # 跳过非运费明细的sheet（汇总、退改件、短驳、问题件、赔付等）
    skip_keywords = ['汇总', '合计', '统计', '总计', 'summary', '退改件', '退件', '短驳', '问题件', '赔付', '不充单号', '跳称', '涨价', '批货']
    detail_sheets = [
        name for name in wb.sheetnames
        if not any(kw in name for kw in skip_keywords)
    ]

    if not detail_sheets:
        detail_sheets = wb.sheetnames  # 如果全被跳过了，使用所有sheet

    all_data = []

    for sheet_name in detail_sheets:
        df = pd.read_excel(file_path, sheet_name=sheet_name)

        if df.empty:
            continue

        # 先 strip 列名空格（申通账单常见列名带前后空格）
        df.columns = [str(c).strip() for c in df.columns]

        # 列名标准化映射（申通常见的列名变体）
        col_mapping = {}
        cols_lower = {col: col.lower().strip() for col in df.columns}

        for orig_col, lower_col in cols_lower.items():
            if any(kw in lower_col for kw in ['运单', '单号', '快递单']):
                col_mapping[orig_col] = '运单号'
            elif any(kw in lower_col for kw in ['日期', '寄件', '发货时间', '揽收', '业务时间']):
                col_mapping[orig_col] = '日期'
            elif any(kw in lower_col for kw in ['重量', '计费重', '实际重', '结算重']):
                col_mapping[orig_col] = '重量'

        # v0.1 v2: 费用列不再靠列名关键词，而是用数据特征识别
        # 业务逻辑：总费用列 = 逐行最大的金额列，且它 ≈ 其他金额列之和
        # 这种方式不依赖会计的命名习惯（小计/总共/合计/金额 都能识别）
        fee_col_found = _detect_total_fee_column(df, exclude_cols=set(col_mapping.keys()))

        if fee_col_found is not None:
            col_mapping[fee_col_found] = '费用'

        # 检查是否找到了必要的列
        mapped_cols = set(col_mapping.values())
        if '运单号' not in mapped_cols or '费用' not in mapped_cols:
            continue  # 这个sheet不像是明细表

        df = df.rename(columns=col_mapping)

        # 如果缺少日期或重量列，填充默认值
        if '日期' not in df.columns:
            df['日期'] = None
        if '重量' not in df.columns:
            df['重量'] = 0

        # 提取需要的列
        df_clean = df[['运单号', '日期', '重量', '费用']].copy()
        df_clean['运单号'] = _normalize_waybill_series(df_clean['运单号'])
        df_clean['费用'] = pd.to_numeric(df_clean['费用'], errors='coerce').fillna(0)
        df_clean['重量'] = pd.to_numeric(df_clean['重量'], errors='coerce').fillna(0)

        # 过滤汇总行：运单号为空/含"合计"/"小计"/"总计"的行
        df_clean = df_clean[
            df_clean['运单号'].notna() &
            (df_clean['运单号'] != '') &
            (df_clean['运单号'] != 'nan') &
            (~df_clean['运单号'].str.contains('合计|小计|总计|汇总', na=False))
        ]

        # 过滤可疑的超大金额行（单笔>500元标记可疑）
        df_clean = df_clean[df_clean['费用'] <= 500]

        all_data.append(df_clean)

    if not all_data:
        return pd.DataFrame(columns=['运单号', '日期', '重量', '费用'])

    result = pd.concat(all_data, ignore_index=True)
    return result


def merge_shipment_waybills(orders_df, shipment_df,
                            order_id_column='子订单编号',
                            shipment_order_column='订单号',
                            shipment_waybill_column='运单号',
                            shipment_warehouse_column=None,
                            shipment_courier_column=None,
                            shipment_weight_column=None,
                            target_waybill_column='物流单号'):
    """
    从发货表中提取每个子订单的所有运单号，合并到订单索引表。

    一个子订单可能有多个发货单（多包裹发货），发货表中对应多条记录。
    本函数将同一子订单的所有运单号用逗号拼接，写入订单索引表的物流单号列。
    同时合并仓库、快递公司、发货重量等字段（均用逗号拼接多值）。

    必须在 match_logistics_cost() 之前调用。

    Args:
        orders_df:               订单索引表 DataFrame
        shipment_df:             发货表 DataFrame
        order_id_column:         订单索引表中的子订单号列名
        shipment_order_column:   发货表中的订单号列名（用于关联子订单）
        shipment_waybill_column: 发货表中的运单号列名
        shipment_warehouse_column: 发货表中的仓库列名（可选）
        shipment_courier_column:   发货表中的快递公司列名（可选）
        shipment_weight_column:    发货表中的发货重量列名（可选）
        target_waybill_column:   写入订单索引表的物流单号列名

    Returns:
        更新后的 orders_df，物流单号列为逗号拼接的多值（多包裹时）
    """
    df = orders_df.copy()
    ship = shipment_df.copy()

    # 清洗发货表的订单号和运单号
    ship[shipment_order_column] = _normalize_waybill_series(ship[shipment_order_column])
    ship[shipment_waybill_column] = _normalize_waybill_series(ship[shipment_waybill_column])
    # 过滤无效运单号
    ship = ship[
        ship[shipment_waybill_column].notna() &
        (ship[shipment_waybill_column] != '') &
        (ship[shipment_waybill_column] != 'nan') &
        (ship[shipment_waybill_column] != 'None')
    ]

    # 按订单号分组，拼接运单号和其他字段
    agg_dict = {shipment_waybill_column: lambda x: ','.join(x.unique())}

    if shipment_warehouse_column and shipment_warehouse_column in ship.columns:
        agg_dict[shipment_warehouse_column] = lambda x: ','.join(x.astype(str).unique())
    if shipment_courier_column and shipment_courier_column in ship.columns:
        agg_dict[shipment_courier_column] = lambda x: ','.join(x.astype(str).unique())
    if shipment_weight_column and shipment_weight_column in ship.columns:
        ship[shipment_weight_column] = pd.to_numeric(ship[shipment_weight_column], errors='coerce').fillna(0)
        agg_dict[shipment_weight_column] = 'sum'

    grouped = ship.groupby(shipment_order_column).agg(agg_dict).reset_index()

    # 同时记录发货单数
    ship_counts = ship.groupby(shipment_order_column).size().reset_index(name='_shipment_count')
    grouped = grouped.merge(ship_counts, on=shipment_order_column, how='left')

    # 合并到订单索引表
    df[order_id_column] = _normalize_waybill_series(df[order_id_column])

    # 用 merge 写入
    merge_cols = {shipment_waybill_column: target_waybill_column}
    rename_map = {shipment_waybill_column: target_waybill_column}

    if shipment_warehouse_column and shipment_warehouse_column in grouped.columns:
        rename_map[shipment_warehouse_column] = shipment_warehouse_column + '_merged'
    if shipment_courier_column and shipment_courier_column in grouped.columns:
        rename_map[shipment_courier_column] = shipment_courier_column + '_merged'

    grouped_renamed = grouped.rename(columns=rename_map)

    # left join
    df = df.merge(
        grouped_renamed,
        left_on=order_id_column,
        right_on=shipment_order_column,
        how='left',
        suffixes=('_old', '')
    )

    # 如果原表已有物流单号列，用新合并的覆盖
    if target_waybill_column + '_old' in df.columns:
        df[target_waybill_column] = df[target_waybill_column].fillna(df[target_waybill_column + '_old'])
        df = df.drop(columns=[target_waybill_column + '_old'])

    # 写入发货单数
    if '_shipment_count' in df.columns:
        if '发货单数' in df.columns:
            df['发货单数'] = df['_shipment_count'].fillna(df['发货单数'])
        else:
            df['发货单数'] = df['_shipment_count']
        df = df.drop(columns=['_shipment_count'])

    # 清理多余的 merge key 列
    if shipment_order_column in df.columns and shipment_order_column != order_id_column:
        df = df.drop(columns=[shipment_order_column], errors='ignore')

    return df


def match_logistics_cost(orders_df, logistics_bills, waybill_column='物流单号',
                         company_column='物流公司', warehouse_column=None,
                         order_status_column=None):
    """
    匹配订单与物流账单

    支持拆单发货：运单号、快递公司、仓库字段均可为逗号分隔的多值。
    多值场景下，按逗号拆分后逐个匹配运单号并累加费用。

    FD-9 修复:
    - 运单号去重：同一运单号只能被计费一次，防止拦截+补发场景重复计费
    - 交易关闭过滤：交易关闭的子订单物流成本=0，不分摊兄弟子订单的运费

    Args:
        orders_df: 订单DataFrame
        logistics_bills: 物流账单字典 {bill_key: df, ...}，key为调用方自定义标识
        waybill_column: 订单表中的运单号列名
        company_column: 订单表中的物流公司列名
        warehouse_column: 订单表中的仓库列名（可选，用于拆单时对应关系）
        order_status_column: 订单状态列名（可选，用于过滤交易关闭的订单）

    Returns:
        orders_df with new columns: ['物流成本', '匹配状态']
    """
    # 创建运单号到费用的映射
    waybill_to_cost = {}

    for bill_key, bill_df in logistics_bills.items():
        for _, row in bill_df.iterrows():
            waybill = _normalize_waybill(row['运单号'])
            cost = row['费用']
            if waybill:
                waybill_to_cost[waybill] = cost

    # FD-9: 运单号去重集合，每个运单号只能被计费一次
    used_waybills = set()

    # 匹配函数
    def match_single_order(row):
        # FD-9: 交易关闭的子订单，物流成本=0
        if order_status_column and order_status_column in row.index:
            status = str(row[order_status_column])
            if '交易关闭' in status:
                return 0, '交易关闭-不计物流'

        raw_waybill = row[waybill_column]
        raw_company = str(row[company_column]) if company_column in row.index else ''

        if pd.isna(raw_waybill):
            return 0, '无物流单号'

        waybill_str = _normalize_waybill(raw_waybill)
        if waybill_str == '':
            return 0, '无物流单号'

        # 统一按逗号拆分（支持中文逗号）
        waybill_str = waybill_str.replace('，', ',')
        waybills = [_normalize_waybill(w) for w in waybill_str.split(',') if _normalize_waybill(w)]

        if not waybills:
            return 0, '无物流单号'

        total_cost = 0
        matched = 0
        skipped_dup = 0
        for wb in waybills:
            if wb in waybill_to_cost:
                # FD-9: 运单号去重 — 已被其他订单使用的运单不重复计费
                if wb in used_waybills:
                    skipped_dup += 1
                    continue
                used_waybills.add(wb)
                total_cost += waybill_to_cost[wb]
                matched += 1

        if skipped_dup > 0 and matched == 0:
            return 0, '运单已被其他订单计费'

        if len(waybills) == 1:
            if matched == 1:
                return total_cost, '已匹配'
            elif skipped_dup > 0:
                return 0, '运单已被其他订单计费'
            else:
                return 0, f'{raw_company}未匹配'
        else:
            if matched > 0:
                suffix = f'(去重跳过{skipped_dup}个)' if skipped_dup > 0 else ''
                return total_cost, f'匹配{matched}/{len(waybills)}个运单{suffix}'
            else:
                return 0, f'未匹配({len(waybills)}个运单)'

    # 应用匹配
    orders_df[['物流成本', '匹配状态']] = orders_df.apply(
        lambda row: pd.Series(match_single_order(row)), axis=1
    )

    return orders_df


def calculate_match_rate(orders_df, status_column='匹配状态'):
    """
    计算物流成本匹配率

    Args:
        orders_df: 订单DataFrame
        status_column: 匹配状态列名

    Returns:
        {'total': 总订单数, 'matched': 已匹配数, 'rate': 匹配率}
    """
    total = len(orders_df)

    # 统计已匹配的订单（包括部分匹配，排除"未匹配"状态）
    matched = orders_df[status_column].str.contains('匹配', na=False).sum() - \
              orders_df[status_column].str.contains('未匹配', na=False).sum()

    # 排除无物流单号的订单
    has_waybill = (orders_df[status_column] != '无物流单号').sum()

    rate = (matched / has_waybill * 100) if has_waybill > 0 else 0

    return {
        'total': total,
        'has_waybill': has_waybill,
        'matched': matched,
        'rate': rate
    }


def generate_logistics_report(orders_df, logistics_bills, output_path):
    """
    生成物流成本匹配报告

    Args:
        orders_df: 订单DataFrame
        logistics_bills: 物流账单字典
        output_path: 输出文件路径
    """
    match_stats = calculate_match_rate(orders_df)

    # 统计各快递公司的匹配情况
    company_stats = orders_df.groupby('物流公司').agg({
        '物流成本': 'sum',
        '匹配状态': lambda x: (x == '已匹配').sum()
    }).reset_index()

    # 生成报告
    report = f"""# 物流成本匹配报告

## 匹配统计

- 订单总数: {match_stats['total']}
- 有物流单号: {match_stats['has_waybill']}
- 已匹配: {match_stats['matched']}
- 匹配率: {match_stats['rate']:.1f}%

## 各快递公司匹配情况

{company_stats.to_markdown(index=False)}

## 物流账单统计

"""

    for company, bill_df in logistics_bills.items():
        total_cost = bill_df['费用'].sum()
        count = len(bill_df)
        report += f"- {company}: {count}条运单, 总费用 ¥{total_cost:.2f}\n"

    # 写入文件
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write(report)


# ============================================================
# 功能1: 运费推算引擎
# ============================================================

def build_price_table(matched_orders_df, provider_col, courier_col,
                      province_col, weight_col, cost_col):
    """
    从已匹配的订单中构建运费报价表。

    按 (服务商, 快递, 省份分区, 重量段) 聚合统计均价，
    返回一个可用于 estimate_freight() 推算的价格表字典。

    Args:
        matched_orders_df: 已匹配到物流费用的订单 DataFrame
        provider_col: 服务商列名
        courier_col:  快递公司列名
        province_col: 省份列名
        weight_col:   重量列名 (kg)
        cost_col:     费用列名

    Returns:
        dict — 嵌套字典结构:
        {
            (provider, courier): {
                province_zone: {
                    weight_bucket: {
                        'mean': 均价, 'count': 样本数, 'std': 标准差
                    }
                }
            }
        }
    """
    import json
    from pathlib import Path

    df = matched_orders_df.copy()

    # 过滤掉无效行
    df = df.dropna(subset=[provider_col, courier_col, province_col, weight_col, cost_col])
    df[weight_col] = pd.to_numeric(df[weight_col], errors='coerce')
    df[cost_col] = pd.to_numeric(df[cost_col], errors='coerce')
    df = df.dropna(subset=[weight_col, cost_col])
    df = df[df[cost_col] > 0]

    # 加载省份→大区映射
    zones_file = Path(__file__).parent / '物流报价体系' / 'data' / 'zones' / 'standard_provinces.json'
    province_to_zone = {}
    if zones_file.exists():
        with open(zones_file, 'r', encoding='utf-8') as f:
            zones_data = json.load(f)
        for p in zones_data.get('provinces', []):
            name = p['name']
            region = p.get('region', '其他')
            province_to_zone[name] = region
            for alias in p.get('alias', []):
                province_to_zone[alias] = region

    def _normalize_province(prov):
        """简易省份标准化"""
        prov = str(prov).strip().replace('省', '').replace('市', '').replace('自治区', '')
        if prov in province_to_zone:
            return province_to_zone[prov]
        for key, zone in province_to_zone.items():
            if key in prov or prov in key:
                return zone
        return '其他'

    def _weight_bucket(w):
        """将重量映射到重量段标签"""
        if w <= 1:
            return '0-1kg'
        elif w <= 3:
            return '1-3kg'
        elif w <= 5:
            return '3-5kg'
        elif w <= 10:
            return '5-10kg'
        elif w <= 20:
            return '10-20kg'
        else:
            return '20kg+'

    df['_zone'] = df[province_col].apply(_normalize_province)
    df['_bucket'] = df[weight_col].apply(_weight_bucket)

    price_table = {}
    grouped = df.groupby([provider_col, courier_col, '_zone', '_bucket'])

    for (provider, courier, zone, bucket), group in grouped:
        key = (str(provider), str(courier))
        if key not in price_table:
            price_table[key] = {}
        if zone not in price_table[key]:
            price_table[key][zone] = {}

        costs = group[cost_col]
        price_table[key][zone][bucket] = {
            'mean': round(float(costs.mean()), 2),
            'count': int(len(costs)),
            'std': round(float(costs.std()), 2) if len(costs) > 1 else 0.0,
        }

    return price_table


def estimate_freight(province, weight_kg, provider_id, courier_type, price_table):
    """
    根据省份 + 重量推算运费。

    Args:
        province:     目的省份
        weight_kg:    重量 (kg)
        provider_id:  服务商标识
        courier_type: 快递公司标识
        price_table:  由 build_price_table() 构建的价格表

    Returns:
        (推算金额, 精度等级)
        精度等级:
            'high'   — 同分区同重量段有 5+ 样本
            'medium' — 有数据但样本 < 5
            'low'    — 使用全局平均（无精确匹配）
    """
    import json
    from pathlib import Path

    # 省份→分区
    zones_file = Path(__file__).parent / '物流报价体系' / 'data' / 'zones' / 'standard_provinces.json'
    province_to_zone = {}
    if zones_file.exists():
        with open(zones_file, 'r', encoding='utf-8') as f:
            zones_data = json.load(f)
        for p in zones_data.get('provinces', []):
            name = p['name']
            region = p.get('region', '其他')
            province_to_zone[name] = region
            for alias in p.get('alias', []):
                province_to_zone[alias] = region

    prov_clean = str(province).strip().replace('省', '').replace('市', '').replace('自治区', '')
    zone = province_to_zone.get(prov_clean, None)
    if zone is None:
        for key, z in province_to_zone.items():
            if key in prov_clean or prov_clean in key:
                zone = z
                break
    if zone is None:
        zone = '其他'

    # 重量段
    if weight_kg <= 1:
        bucket = '0-1kg'
    elif weight_kg <= 3:
        bucket = '1-3kg'
    elif weight_kg <= 5:
        bucket = '3-5kg'
    elif weight_kg <= 10:
        bucket = '5-10kg'
    elif weight_kg <= 20:
        bucket = '10-20kg'
    else:
        bucket = '20kg+'

    key = (str(provider_id), str(courier_type))

    # 优先精确匹配
    if key in price_table and zone in price_table[key] and bucket in price_table[key][zone]:
        entry = price_table[key][zone][bucket]
        confidence = 'high' if entry['count'] >= 5 else 'medium'
        return round(entry['mean'], 2), confidence

    # 次选: 同服务商+快递下该分区所有重量段的加权平均
    if key in price_table and zone in price_table[key]:
        zone_data = price_table[key][zone]
        total_cost = sum(v['mean'] * v['count'] for v in zone_data.values())
        total_count = sum(v['count'] for v in zone_data.values())
        if total_count > 0:
            return round(total_cost / total_count, 2), 'low'

    # 兜底: 同服务商+快递全局平均
    if key in price_table:
        all_costs = []
        all_counts = []
        for z_data in price_table[key].values():
            for b_data in z_data.values():
                all_costs.append(b_data['mean'] * b_data['count'])
                all_counts.append(b_data['count'])
        total_count = sum(all_counts)
        if total_count > 0:
            return round(sum(all_costs) / total_count, 2), 'low'

    return 0.0, 'low'


# ============================================================
# 功能3: 问题件还原计算
# ============================================================

def calculate_problem_package_reduction(bill_df, problem_amount,
                                        weight_col='重量', waybill_col='运单号'):
    """
    按均摊法计算问题件费用还原。

    减免单价 = problem_amount / 总重量
    每单减免 = 减免单价 × 该单重量

    注意：此函数只处理单个服务商 × 单个快递 × 单个结算周期的账单。
    隔离性由调用方保证。

    Args:
        bill_df:        单组账单 DataFrame
        problem_amount: 问题件减免总金额 (正数表示应减免的金额)
        weight_col:     重量列名
        waybill_col:    运单号列名

    Returns:
        DataFrame with columns: [运单号, 发货重量, 减免金额]
    """
    df = bill_df.copy()
    df[weight_col] = pd.to_numeric(df[weight_col], errors='coerce').fillna(0)

    total_weight = df[weight_col].sum()
    if total_weight <= 0:
        result = df[[waybill_col, weight_col]].copy()
        result.columns = ['运单号', '发货重量']
        result['减免金额'] = 0.0
        return result

    unit_reduction = problem_amount / total_weight

    result = pd.DataFrame({
        '运单号': df[waybill_col].values,
        '发货重量': df[weight_col].values,
        '减免金额': (df[weight_col] * unit_reduction).round(2).values,
    })

    return result


# ============================================================
# 功能4: 跳称检测与还原
# ============================================================

def detect_weight_discrepancy(orders_df, erp_weight_col, bill_weight_col,
                              threshold_ratio=1.5):
    """
    检测跳称：计费重量远大于商品重量（只挑多收，少收不管）。

    当 bill_weight / erp_weight >= threshold_ratio 时标记为跳称。

    Args:
        orders_df:        已匹配的订单 DataFrame（需同时包含 ERP 重量和账单重量）
        erp_weight_col:   ERP 中的商品/发货重量列名
        bill_weight_col:  物流账单中的计费重量列名
        threshold_ratio:  判定跳称的倍率阈值 (默认 1.5 倍)

    Returns:
        {
            'flagged_orders': DataFrame (跳称订单明细，含差异重量和估算多收金额),
            'total_overcharge': float (按差异重量 × 均价估算的多收总额),
            'total_count': int (跳称订单数)
        }
    """
    df = orders_df.copy()
    df[erp_weight_col] = pd.to_numeric(df[erp_weight_col], errors='coerce')
    df[bill_weight_col] = pd.to_numeric(df[bill_weight_col], errors='coerce')

    # 过滤：两列都有有效值且 ERP 重量 > 0
    valid = df.dropna(subset=[erp_weight_col, bill_weight_col])
    valid = valid[valid[erp_weight_col] > 0]
    valid = valid[valid[bill_weight_col] > 0]

    # 计算比率
    valid = valid.copy()
    valid['_ratio'] = valid[bill_weight_col] / valid[erp_weight_col]

    # 只挑多收（比率 >= 阈值）
    flagged = valid[valid['_ratio'] >= threshold_ratio].copy()

    flagged['差异重量'] = (flagged[bill_weight_col] - flagged[erp_weight_col]).round(3)

    # 估算均价（用所有有效订单的费用/计费重量）
    cost_col_candidates = ['费用', '物流成本', '总费用']
    cost_col = None
    for c in cost_col_candidates:
        if c in valid.columns:
            cost_col = c
            break

    total_overcharge = 0.0
    if cost_col and len(valid) > 0:
        valid_costs = valid[valid[cost_col] > 0]
        if len(valid_costs) > 0:
            avg_unit_price = valid_costs[cost_col].sum() / valid_costs[bill_weight_col].sum()
            flagged['估算多收金额'] = (flagged['差异重量'] * avg_unit_price).round(2)
            total_overcharge = float(flagged['估算多收金额'].sum())
    else:
        flagged['估算多收金额'] = 0.0

    # 清理临时列
    flagged = flagged.drop(columns=['_ratio'], errors='ignore')

    return {
        'flagged_orders': flagged.reset_index(drop=True),
        'total_overcharge': round(total_overcharge, 2),
        'total_count': len(flagged),
    }


# ============================================================
# 功能5: 短驳费计算
# ============================================================

def calculate_short_haul_fee(orders_df, weight_col, warehouse_col, config,
                             short_haul_bill_df=None, short_haul_bill_config=None,
                             shop_col=None, shop_name=None):
    """
    计算短驳运费（入仓模式的货物运输费用）。

    v0.1 变更: 短驳费按每单发货重量还原，公式：发货重量(kg) ÷ 1000 × 吨价
    ⚠️ 禁止使用物流账单中的店铺名做过滤（店铺名不可信）。
    ⚠️ 禁止直接取短驳sheet的金额总数（入库量≠出库量）。
    ✅ 从短驳sheet读取各仓库的单价（元/吨），配置中的单价作为 fallback。

    Args:
        orders_df:     当前店铺的订单 DataFrame（必须已按运单号匹配过滤，不依赖店铺名）
        weight_col:    重量列名 (kg)
        warehouse_col: 仓库列名
        config:        短驳费配置字典，格式:
                       {
                           '仓库名A': {'rate_per_ton': 60, 'enabled': True, 'mode': 'inbound'},
                           '仓库名B': {'rate_per_ton': 60, 'enabled': False, 'mode': 'direct'},
                           ...
                       }
                       rate_per_ton 为 fallback 单价，优先从短驳sheet读取。
                       mode='direct'(直取)的仓库自动跳过，无短驳费。
        short_haul_bill_df:     短驳sheet的 DataFrame（可选，传入则从中提取单价）
        short_haul_bill_config: 短驳sheet的列配置，格式:
                                {'warehouse_col': '仓库', 'unit_price_col': '单价'}
        shop_col:      已弃用（v0.1），传入会被忽略
        shop_name:     已弃用（v0.1），传入会被忽略

    Returns:
        {'仓库名A': 总短驳费, '仓库名B': 总短驳费, ..., 'total': 总计,
         'weight_tons': {'仓库名A': 吨数, ...},
         'rate_per_ton': {'仓库名A': 单价, ...},       # 实际使用的单价
         'rate_source': {'仓库名A': 'bill'/'config', ...}}  # 单价来源
    """
    df = orders_df.copy()
    df[weight_col] = pd.to_numeric(df[weight_col], errors='coerce').fillna(0)

    # 从短驳sheet提取各仓库单价
    bill_rates = {}
    if short_haul_bill_df is not None and short_haul_bill_config is not None:
        wh_col = short_haul_bill_config.get('warehouse_col', '仓库')
        price_col = short_haul_bill_config.get('unit_price_col', '单价')
        if wh_col in short_haul_bill_df.columns and price_col in short_haul_bill_df.columns:
            bill_df = short_haul_bill_df.copy()
            bill_df[price_col] = pd.to_numeric(bill_df[price_col], errors='coerce')
            for wh_name in bill_df[wh_col].dropna().unique():
                wh_prices = bill_df.loc[bill_df[wh_col] == wh_name, price_col].dropna().unique()
                if len(wh_prices) == 1:
                    bill_rates[str(wh_name).strip()] = float(wh_prices[0])
                elif len(wh_prices) > 1:
                    # 同仓库多个单价，取加权平均并记录警告
                    wh_rows = bill_df[bill_df[wh_col] == wh_name]
                    weight_col_bill = short_haul_bill_config.get('weight_col', '吨数')
                    if weight_col_bill in wh_rows.columns:
                        wh_rows_clean = wh_rows.dropna(subset=[price_col, weight_col_bill])
                        weights = pd.to_numeric(wh_rows_clean[weight_col_bill], errors='coerce').fillna(0)
                        prices = pd.to_numeric(wh_rows_clean[price_col], errors='coerce').fillna(0)
                        total_w = weights.sum()
                        if total_w > 0:
                            bill_rates[str(wh_name).strip()] = round(float((prices * weights).sum() / total_w), 2)
                        else:
                            bill_rates[str(wh_name).strip()] = float(wh_prices[0])
                    else:
                        bill_rates[str(wh_name).strip()] = float(wh_prices[0])

    result = {}
    weight_tons = {}
    rate_per_ton_used = {}
    rate_source = {}
    total = 0.0

    for warehouse_name, cfg in config.items():
        # 直取模式或显式禁用 → 无短驳费
        if not cfg.get('enabled', True) or cfg.get('mode', 'inbound') == 'direct':
            result[warehouse_name] = 0.0
            weight_tons[warehouse_name] = 0.0
            rate_per_ton_used[warehouse_name] = 0
            rate_source[warehouse_name] = 'skip'
            continue

        # 优先从短驳sheet取单价，fallback到配置
        matched_rate = None
        for bill_wh, bill_rate in bill_rates.items():
            if bill_wh in warehouse_name or warehouse_name in bill_wh:
                matched_rate = bill_rate
                break
        if matched_rate is not None:
            rate = matched_rate
            source = 'bill'
        else:
            rate = cfg.get('rate_per_ton', 0)
            source = 'config'

        # 支持仓库字段含逗号分隔的多值
        mask = df[warehouse_col].astype(str).apply(
            lambda x: warehouse_name in [w.strip() for w in x.replace('，', ',').split(',')]
        )
        warehouse_orders = df[mask]
        total_weight_kg = warehouse_orders[weight_col].sum()
        total_weight_ton = total_weight_kg / 1000.0

        # v0.1-fix: 逐单计算短驳费后汇总（每单 = rate/1000 × weight_kg, 保留2位小数）
        # 这样与手工按单还原的结果一致，避免聚合后再乘的舍入偏差
        per_order_fees = (warehouse_orders[weight_col] / 1000.0 * rate).round(2)
        fee = round(float(per_order_fees.sum()), 2)

        result[warehouse_name] = fee
        weight_tons[warehouse_name] = round(total_weight_ton, 3)
        rate_per_ton_used[warehouse_name] = rate
        rate_source[warehouse_name] = source
        total += fee

    result['total'] = round(total, 2)
    result['weight_tons'] = weight_tons
    result['rate_per_ton'] = rate_per_ton_used
    result['rate_source'] = rate_source
    return result


# ============================================================
# 功能7: 文件日期智能检测
# ============================================================

def detect_bill_actual_period(bill_df, date_column, filename=''):
    """
    检测账单的实际业务时间。

    统计日期列中各年月的分布，并与文件名中的年份对比。
    如果文件名中的年份与数据中的主要年份不一致，返回提示。

    Args:
        bill_df:      账单 DataFrame
        date_column:  日期列名
        filename:     文件名 (可选，用于检测文件名笔误)

    Returns:
        {
            'detected_year': int,         主要年份
            'detected_months': [int],     包含的月份列表
            'filename_mismatch': bool,    文件名年份是否与数据不一致
            'message': str                友好提示信息
        }
    """
    import re

    df = bill_df.copy()
    df['_parsed_date'] = pd.to_datetime(df[date_column], errors='coerce')
    valid_dates = df['_parsed_date'].dropna()

    if len(valid_dates) == 0:
        return {
            'detected_year': None,
            'detected_months': [],
            'filename_mismatch': False,
            'message': '日期列无有效日期数据',
        }

    # 统计年份分布
    year_counts = valid_dates.dt.year.value_counts()
    detected_year = int(year_counts.index[0])  # 出现最多的年份

    # 统计月份
    detected_months = sorted(valid_dates.dt.month.unique().tolist())

    # 检查文件名中的年份
    filename_mismatch = False
    message = f'数据主要为 {detected_year} 年 {detected_months} 月'

    if filename:
        # 从文件名中提取年份（匹配 2020-2099）
        year_matches = re.findall(r'(20[2-9]\d)', str(filename))
        if year_matches:
            filename_year = int(year_matches[0])
            if filename_year != detected_year:
                filename_mismatch = True
                message = (
                    f'注意：文件名「{filename}」标注为 {filename_year} 年，'
                    f'但数据中 {year_counts.get(detected_year, 0)}/{len(valid_dates)} 条'
                    f'记录实际为 {detected_year} 年。文件名可能存在笔误。'
                )

    # 如果年份分布不均匀，也提示
    if len(year_counts) > 1:
        dist_info = ', '.join([f'{int(y)}年{int(c)}条' for y, c in year_counts.items()])
        message += f'\n年份分布: {dist_info}'

    return {
        'detected_year': detected_year,
        'detected_months': detected_months,
        'filename_mismatch': filename_mismatch,
        'message': message,
    }


# ============================================================
# 原有工具函数（保留）
# ============================================================

def find_unmatched_waybills(orders_df, logistics_bills):
    """
    查找未匹配的运单号

    Args:
        orders_df: 订单DataFrame
        logistics_bills: 物流账单字典

    Returns:
        {'in_order_not_in_bill': [], 'in_bill_not_in_order': []}
    """
    # 订单中的运单号
    order_waybills = set()
    for waybill in orders_df['物流单号'].dropna():
        waybill_str = str(waybill).strip()
        if ',' in waybill_str:
            order_waybills.update([w.strip() for w in waybill_str.split(',')])
        else:
            order_waybills.add(waybill_str)

    # 账单中的运单号
    bill_waybills = set()
    for company, bill_df in logistics_bills.items():
        bill_waybills.update(bill_df['运单号'].astype(str).str.strip().tolist())

    # 找出差异
    in_order_not_in_bill = order_waybills - bill_waybills
    in_bill_not_in_order = bill_waybills - order_waybills

    return {
        'in_order_not_in_bill': list(in_order_not_in_bill),
        'in_bill_not_in_order': list(in_bill_not_in_order)
    }


# ============================================================
# 功能8: 独立物流费用归集（FD-9 新增）
# ============================================================

def aggregate_independent_logistics_fees(bill_file_paths, csv_file_paths=None,
                                          shop_filter_keyword=None,
                                          order_waybills=None,
                                          warehouse_weight_tons=None):
    """
    从物流账单和平台CSV中归集独立物流费用（不分摊到单个订单）。

    归集三类独立费用：
    1. 短驳费：按仓库发货重量×吨价还原（不再直接取短驳sheet金额）
    2. 退改件费用：物流账单中"退改件/退件/改件"sheet，按运单号匹配
    3. 商家集运物流服务费：天猫店铺后台导出的CSV，直接全取（数据本身已按店铺隔离）

    ⚠️ v0.1 重要变更:
    - 短驳费: 不再从短驳sheet取金额！改为按发货重量还原
    - 集运费: 天猫后台按店铺导出，无需过滤（不是多店混合的物流服务商报表）
    - 禁止使用物流账单中的店铺名作为任何过滤依据

    Args:
        bill_file_paths: 物流账单文件路径列表 (Excel)
        csv_file_paths: 天猫平台CSV文件路径列表（可选）
        shop_filter_keyword: 店铺过滤关键词（如"店铺A"），仅用于短驳费按货品名过滤
        order_waybills: 本店铺的发货运单号集合（set），用于退改件运单号匹配
        warehouse_weight_tons: 各仓库发货吨数和吨价（v0.1新增），格式:
                               {
                                   '仓库名': {'tons': 发货吨数, 'rate_per_ton': 吨价},
                                   ...
                               }
                               如果提供此参数，短驳费按此计算；否则回退到从短驳sheet读取

    Returns:
        {
            'short_haul': {
                'total': float,
                'details': [{'仓库': str, '吨数': float, '吨价': float, '金额': float}, ...]
            },
            'return_reship': {
                'total': float,
                'matched_count': int,
                'details': [{'来源': str, '金额': float, '件数': int}, ...]
            },
            'consolidation': {
                'total': float,
                'details': [{'文件': str, '金额': float, '笔数': int}, ...]
            },
            'grand_total': float
        }
    """
    import openpyxl

    result = {
        'short_haul': {'total': 0.0, 'details': []},
        'return_reship': {'total': 0.0, 'matched_count': 0, 'details': []},
        'consolidation': {'total': 0.0, 'details': []},
        'grand_total': 0.0,
    }

    if bill_file_paths is None:
        bill_file_paths = []
    if csv_file_paths is None:
        csv_file_paths = []
    if order_waybills is None:
        order_waybills = set()

    # --- 1. 短驳费：按仓库发货重量×吨价还原（v0.1） ---
    if warehouse_weight_tons:
        for warehouse_name, cfg in warehouse_weight_tons.items():
            tons = cfg.get('tons', 0)
            rate = cfg.get('rate_per_ton', 0)
            fee = round(tons * rate, 2)
            if fee > 0:
                result['short_haul']['total'] += fee
                result['short_haul']['details'].append({
                    '仓库': warehouse_name,
                    '吨数': round(tons, 3),
                    '吨价': rate,
                    '金额': fee,
                })

    # --- 2. 退改件费用：遍历物流账单Excel ---
    for file_path in bill_file_paths:
        try:
            wb = openpyxl.load_workbook(file_path, data_only=True)
        except Exception:
            continue

        file_name = Path(file_path).name

        for sheet_name in wb.sheetnames:
            # 退改件 sheet
            if any(kw in sheet_name for kw in ['退改件', '退件', '改件']):
                try:
                    df = pd.read_excel(file_path, sheet_name=sheet_name)
                    if df.empty:
                        continue
                    # strip 列名空格
                    df.columns = [str(c).strip() for c in df.columns]

                    wb_col = _find_waybill_column(df)
                    fee_col = _find_fee_column(df)
                    if wb_col is None or fee_col is None:
                        continue

                    df[wb_col] = _normalize_waybill_series(df[wb_col])
                    df[fee_col] = pd.to_numeric(df[fee_col], errors='coerce').fillna(0)

                    # 按运单号匹配本店铺订单
                    if order_waybills:
                        matched = df[df[wb_col].isin(order_waybills)]
                    else:
                        matched = df

                    fee_total = round(float(matched[fee_col].sum()), 2)
                    matched_count = len(matched)

                    if fee_total > 0 or matched_count > 0:
                        result['return_reship']['total'] += fee_total
                        result['return_reship']['matched_count'] += matched_count
                        result['return_reship']['details'].append({
                            '来源': f'{file_name}/{sheet_name}',
                            '金额': fee_total,
                            '件数': matched_count,
                        })
                except Exception:
                    continue

    # --- 3. 商家集运物流服务费：天猫后台按店铺导出，直接全取 ---
    for csv_path in csv_file_paths:
        csv_name = Path(csv_path).name
        if '商家集运物流服务费' not in csv_name and '集运' not in csv_name:
            continue

        try:
            df = None
            for encoding in ['gbk', 'utf-8', 'gb18030']:
                try:
                    df = pd.read_csv(csv_path, encoding=encoding)
                    break
                except UnicodeDecodeError:
                    continue
            if df is None:
                continue

            df.columns = [str(c).strip().replace('\t', '') for c in df.columns]
            for col in df.columns:
                if df[col].dtype == object:
                    df[col] = df[col].astype(str).str.strip().str.replace('\t', '', regex=False)

            fee_col = _find_fee_column(df)
            if fee_col is None:
                continue

            df[fee_col] = pd.to_numeric(df[fee_col], errors='coerce').fillna(0)

            # 天猫后台CSV按店铺导出，数据已是当前店铺的，无需再过滤

            fee_total = round(float(df[fee_col].sum()), 2)
            row_count = len(df)

            if fee_total > 0:
                result['consolidation']['total'] += fee_total
                result['consolidation']['details'].append({
                    '文件': csv_name,
                    '金额': fee_total,
                    '笔数': row_count,
                })
        except Exception:
            continue

    # 汇总
    result['short_haul']['total'] = round(result['short_haul']['total'], 2)
    result['return_reship']['total'] = round(result['return_reship']['total'], 2)
    result['consolidation']['total'] = round(result['consolidation']['total'], 2)
    result['grand_total'] = round(
        result['short_haul']['total'] +
        result['return_reship']['total'] +
        result['consolidation']['total'],
        2
    )

    return result


def _find_fee_column(df):
    """在DataFrame中查找金额/费用列。优先匹配精确的费用列名，跳过非数值列。"""
    # 按优先级排列：精确费用列名 > 通用金额关键词
    fee_keywords_priority = [
        ['价格', '总费用', '合计金额', '短驳费'],  # 最精确
        ['费用', '金额', '运费', '应付'],           # 通用
    ]
    # '结算' 单独处理，因为 '结算科目'/'结算日期'/'结算重量' 不是费用列
    settlement_keywords = ['结算金额', '结算费']

    for keywords in fee_keywords_priority:
        for col in df.columns:
            col_str = str(col).strip()
            if any(kw in col_str for kw in keywords):
                # 验证该列包含数值数据
                numeric_vals = pd.to_numeric(df[col], errors='coerce')
                if numeric_vals.notna().mean() > 0.3:
                    return col

    # 结算类关键词需要更严格匹配（排除结算科目/结算日期/结算重量）
    for col in df.columns:
        col_str = str(col).strip()
        if any(kw in col_str for kw in settlement_keywords):
            numeric_vals = pd.to_numeric(df[col], errors='coerce')
            if numeric_vals.notna().mean() > 0.3:
                return col

    return None


def _find_waybill_column(df):
    """在DataFrame中查找运单号列"""
    wb_keywords = ['运单', '单号', '快递单']
    for col in df.columns:
        col_str = str(col).strip().lower()
        if any(kw in col_str for kw in wb_keywords):
            return col
    return None


def _extract_courier_from_sheet_name(sheet_name):
    """从sheet名称中提取快递公司名"""
    couriers = ['圆通', '申通', '中通', '韵达', '极兔', '顺丰', '百世', '邮政']
    for c in couriers:
        if c in sheet_name:
            return c
    return '未知'
