"""
Step 06: 计算产品成本 - 工具函数
用途：加载成本表、匹配SKU、估算成本、检测异常成本率、发货维度判定
v2.0 新增：订单成本类型判定(A/B/C/D/E)、拦截件检测、理论vs实际成本比较
v2.2 新增：拦截还原（P06）关键词扩展、基于数量的刷单识别（P04）
v2.3 新增：calculate_cost_with_shipment_validation() 强制发货表交叉验证，修复未发货订单被错误计入成本的bug
v2.5 新增（修复 2026-04-18）：
  1. PDD发货表匹配改为"包含匹配"，支持组合SKU拆单发货（如WJGL15P5KG+HT50拆为多个包裹）
  2. 新增双路成本核对：同时计算"订单SKU成本"和"发货表SKU成本"，有差异时标记提请用户确认
  3. _match_shipment_contains() 辅助函数处理拆分订单号归属
v2.6 修复（2026-04-19 验证）：
  1. 拦截件不再清零FD6产品成本，改为保留发货成本 + 新增"拦截还原金额"列
  2. 拦截关键词移除"不发货"（刷单暗号，非拦截标记）
  3. calculate_actual_cost()类型D返回原成本而非0
v2.7 修复（2026-04-19 验证第二轮）：
  1. detect_intercept_order() 增加 _x002B_ 反转义，修复 openpyxl 写入xlsx时
     将 '+' 转义为 '_x002B_' 导致拦截关键词被割裂的问题
  2. calculate_cost_with_shipment_validation() / calculate_tmall_baby_cost()
     新增 original_remarks_map 参数，支持传入原始数据备注做交叉验证拦截件，
     防止索引表备注在数据搬运过程中被截断导致拦截件漏识别
"""

import pandas as pd
from difflib import SequenceMatcher


def load_cost_table(file_path, sku_col='商家编码', cost_col='成本价'):
    """加载成本表，建立 SKU → 成本 映射"""
    if file_path.endswith('.csv'):
        for enc in ['utf-8-sig', 'utf-8', 'gbk', 'gb2312']:
            try:
                df = pd.read_csv(file_path, encoding=enc)
                break
            except (UnicodeDecodeError, UnicodeError):
                continue
    else:
        df = pd.read_excel(file_path)

    cost_map = {}
    for _, row in df.iterrows():
        sku = str(row.get(sku_col, '')).strip()
        cost = pd.to_numeric(row.get(cost_col, 0), errors='coerce')
        if sku and pd.notna(cost):
            cost_map[sku] = cost
    return cost_map, df


def match_cost_by_sku(order_sku, cost_map):
    """通过 SKU 精确匹配成本"""
    return cost_map.get(str(order_sku).strip(), None)


def fuzzy_match_cost(product_name, cost_df, name_col='商品名称', cost_col='成本价', threshold=0.8):
    """通过商品名称模糊匹配成本"""
    best_match = None
    best_ratio = 0

    for _, row in cost_df.iterrows():
        ratio = SequenceMatcher(None, str(product_name), str(row.get(name_col, ''))).ratio()
        if ratio > best_ratio and ratio >= threshold:
            best_ratio = ratio
            best_match = row.get(cost_col)

    return best_match, best_ratio


def calculate_average_cost_rate(df, cost_col='产品成本', income_col='实收金额（确认）'):
    """计算已匹配订单的平均成本率"""
    costs = pd.to_numeric(df[cost_col], errors='coerce')
    incomes = pd.to_numeric(df[income_col], errors='coerce')
    valid = (costs > 0) & (incomes > 0)
    if valid.sum() == 0:
        return 0.5  # 默认 50%
    return (costs[valid] / incomes[valid]).mean()


def estimate_cost_by_rate(price, cost_rate):
    """使用成本率估算成本"""
    return round(price * cost_rate, 2)


def detect_abnormal_cost_rate(cost_rate):
    """检测异常成本率"""
    if cost_rate > 0.8:
        return 'high', '成本率过高（>80%），可能亏本或数据错误'
    elif cost_rate < 0.2:
        return 'low', '成本率过低（<20%），可能数据错误'
    return 'normal', '正常'


# ============================================================
# v2.0 新增：发货维度判定函数
# ============================================================

def classify_order_cost_type(quantity, shipment_count, sku_variety_count, remarks='',
                             order_status='', has_tracking_number=True):
    """判定订单成本类型

    根据订单数量、发货单数、发货商品编码种类数和备注信息，
    将订单分为 A/B/C/D/E 五种成本类型。

    Args:
        quantity: 订单中的商品数量
        shipment_count: 该订单对应的发货单数（通过运单号匹配发货表得到）
        sku_variety_count: 发货单中涉及的不同商品编码种类数
        remarks: 商家备注文本（用于检测拦截件）
        order_status: 订单状态文本（用于P04刷单检测）
        has_tracking_number: 发货表中是否存在对应运单号（用于P04刷单检测）

    Returns:
        dict: {
            'type': 'A'|'B'|'C'|'D'|'E',
            'description': 类型中文描述,
            'rule': 判定依据说明,
            'annotation': 附加标注（如刷单标记）
        }
    """
    qty = int(quantity) if quantity else 0
    ship = int(shipment_count) if shipment_count else 0
    variety = int(sku_variety_count) if sku_variety_count else 0

    # 判定优先级：C → D → E → B → A

    # 类型C：未发货
    if ship == 0:
        fake_result = detect_fake_order_by_quantity(order_status, qty, has_tracking_number)
        return {
            'type': 'C',
            'description': '未发货',
            'rule': f'发货单数=0，产品成本=0',
            'annotation': fake_result['annotation']
        }

    # 类型D：拦截件
    if detect_intercept_order(remarks):
        return {
            'type': 'D',
            'description': '拦截件',
            'rule': f'备注含拦截标记，产品成本待扣回',
            'annotation': ''
        }

    # 类型E：多品混合
    if qty > 1 and variety > 1:
        return {
            'type': 'E',
            'description': '多品混合订单',
            'rule': f'数量={qty}，商品编码种类={variety}，需分别查询汇总',
            'annotation': ''
        }

    # 类型B：多件同品
    if qty > 1:
        return {
            'type': 'B',
            'description': '多件同品',
            'rule': f'数量={qty}，商品编码种类≤1，成本=单价×数量',
            'annotation': ''
        }

    # 类型A：简单订单（默认）
    return {
        'type': 'A',
        'description': '简单订单',
        'rule': f'数量=1，发货单数={ship}，商品编码种类={variety}',
        'annotation': ''
    }


def calculate_actual_cost(cost_type, unit_cost, quantity):
    """根据订单成本类型计算实际发货产品成本

    Args:
        cost_type: 订单成本类型 ('A'|'B'|'C'|'D'|'E')
        unit_cost: 单件产品成本查询值（从成本表中查到的）
        quantity: 订单中的商品数量

    Returns:
        dict: {
            'cost': 实际产品成本（float），
            'formula': 计算公式说明，
            'annotation': Druid 标注文本
        }
    """
    unit = float(unit_cost) if unit_cost else 0.0
    qty = int(quantity) if quantity else 0

    if cost_type == 'A':
        return {
            'cost': unit,
            'formula': f'成本表查询={unit}',
            'annotation': f'Step06: 产品成本已确认 | 简单订单 | 成本=¥{unit:.2f}'
        }

    if cost_type == 'B':
        total = round(unit * qty, 2)
        return {
            'cost': total,
            'formula': f'¥{unit:.2f}×{qty}=¥{total:.2f}',
            'annotation': f'Step06: 产品成本已确认 | 多件同品 | 单价¥{unit:.2f}×数量{qty}=¥{total:.2f}'
        }

    if cost_type == 'C':
        return {
            'cost': 0.0,
            'formula': '未发货，成本=0',
            'annotation': 'Step06: 产品成本=0 | 未发货'
        }

    if cost_type == 'D':
        # v2.6修复：拦截件不再返回cost=0，返回原始发货成本
        # 拦截还原在业务报表中单独列行冲抵，不在明细层面清零
        return {
            'cost': unit,
            'formula': f'拦截件，发货成本¥{unit:.2f}保留，拦截还原在报表中单独体现',
            'annotation': f'Step06: 拦截件 | 发货成本¥{unit:.2f} | 拦截还原¥{unit:.2f}'
        }

    if cost_type == 'E':
        # 多品混合/多子订单：需要调用 calculate_multi_sub_order_cost() 处理
        # 此处返回 None 提示调用方使用更细粒度的函数
        return {
            'cost': None,
            'formula': '多品混合/多子订单，需按子订单粒度计算（调用 calculate_multi_sub_order_cost）',
            'annotation': 'Step06: 产品成本需按子订单粒度计算 | 多品混合订单'
        }

    # 未知类型
    return {
        'cost': None,
        'formula': f'未知成本类型: {cost_type}',
        'annotation': f'Step06: 未知成本类型 {cost_type}'
    }


def detect_intercept_order(remarks_text, keywords=None):
    """检测拦截件

    通过检查商家备注中是否包含拦截相关关键词来判定。
    当前默认使用"拦截"关键词，基于店铺A的标记方式。

    v2.7修复：openpyxl 写入 xlsx 时会将 '+' 转义为 '_x002B_'（XML转义），
    导致 '拦截+飞书' 变成 '拦截_x002B_飞书'。虽然 '拦' 关键词仍能匹配，
    但为防止未来因转义导致的边界case，统一在匹配前反转义。

    Args:
        remarks_text: 商家备注文本
        keywords: 自定义拦截关键词列表。默认为 ['拦截']。
            不同店铺可能使用不同的标记方式，可通过此参数扩展。

    Returns:
        bool: True 表示是拦截件
    """
    if not remarks_text:
        return False

    text = str(remarks_text).strip()
    if not text:
        return False

    # v2.7修复：反转义 openpyxl 的 XML 转义字符
    text = text.replace('_x002B_', '+').replace('_x000A_', '\n')

    if keywords is None:
        # v2.6修复：移除'不发货'。"不发货"是刷单暗号（ERP人员看到后发空包），
        # 不是拦截标记。拦截件只用 '拦'/'揽'/'拦截' 识别。
        keywords = ['拦', '揽', '拦截']

    return any(kw in text for kw in keywords)


def calculate_multi_sub_order_cost(sub_orders):
    """计算多子订单的实际产品成本

    当一个主订单包含多个子订单时（天猫"宝贝模式"），需要按子订单粒度
    判断是否实际发出。未发出（交易关闭）的子订单成本应为0。

    子订单号与主订单号的关系：第12-13位（0-indexed）递增。
    例如主订单 3180174024171461550 → 子订单 ...2461550（交易成功）+ ...3461550（交易关闭）

    Args:
        sub_orders: list of dict, 每个子订单包含:
            - sub_order_id: 子订单号
            - status: 交易状态（'交易成功'/'交易关闭'等）
            - product_cost: 该子订单的产品成本查询值

    Returns:
        dict: {
            'total_cost': 实际总成本（仅交易成功的子订单）,
            'details': list, 每个子订单的成本明细,
            'closed_count': 交易关闭的子订单数,
            'success_count': 交易成功的子订单数,
            'annotation': Druid标注
        }
    """
    details = []
    total_cost = 0.0
    closed_count = 0
    success_count = 0

    for sub in sub_orders:
        sub_id = str(sub.get('sub_order_id', ''))
        status = str(sub.get('status', '')).strip()
        cost = float(sub.get('product_cost', 0)) if sub.get('product_cost') else 0.0

        if status == '交易成功':
            details.append({
                'sub_order_id': sub_id,
                'status': status,
                'cost': cost,
                'included': True
            })
            total_cost += cost
            success_count += 1
        else:
            # 交易关闭或其他非成功状态，成本为0
            details.append({
                'sub_order_id': sub_id,
                'status': status,
                'cost': 0.0,
                'original_cost': cost,
                'included': False
            })
            closed_count += 1

    total_cost = round(total_cost, 2)

    # 构建标注
    detail_parts = []
    for d in details:
        if d['included']:
            detail_parts.append(f"子单{d['sub_order_id'][-6:]}成本=¥{d['cost']:.2f}")
        else:
            detail_parts.append(f"子单{d['sub_order_id'][-6:]}交易关闭成本=0")

    annotation = f"Step06: 产品成本已确认 | 多子订单 | {', '.join(detail_parts)}"

    return {
        'total_cost': total_cost,
        'details': details,
        'closed_count': closed_count,
        'success_count': success_count,
        'annotation': annotation
    }


def detect_fake_order(product_cost_query, shipped_cost, freight, threshold_freight=5.0):
    """检测疑似刷单订单

    当发货产品成本=0但产品成本查询>0且有运费时，标记为疑似刷单。
    刷单订单的特征：在ERP中将商品替换为无成本的虚拟商品编码发出空包。

    典型表现：
    - 有运费（通常很低，如¥1.50，实际有物流记录）
    - 发货产品成本 = ¥0（ERP中的发货商品编码没有对应的产品成本）
    - 产品成本查询 > 0（原始订单的商品编码是有成本的）

    Args:
        product_cost_query: 产品成本查询值（原始商品编码对应的成本）
        shipped_cost: 发货产品成本（ERP中实际发出的商品成本）
        freight: 物流运费
        threshold_freight: 运费阈值，低于此值的运费更可能是刷单（空包运费通常很低）

    Returns:
        dict: {
            'is_fake': bool,
            'confidence': 'high'|'medium'|'low',
            'product_cost': 实际应计成本（刷单=0），
            'annotation': str
        }
    """
    query = float(product_cost_query) if product_cost_query else 0.0
    shipped = float(shipped_cost) if shipped_cost else 0.0
    frt = float(freight) if freight else 0.0

    # 三个条件同时满足：发货成本=0、查询成本>0、有运费
    if shipped == 0 and query > 0 and frt > 0:
        # 判断置信度
        if frt <= threshold_freight:
            confidence = 'high'  # 低运费更可能是空包
        else:
            confidence = 'medium'  # 运费较高，可能有其他原因

        return {
            'is_fake': True,
            'confidence': confidence,
            'product_cost': 0.0,
            'annotation': f'Step06: 产品成本=0 | 疑似刷单 | 原商品成本¥{query:.2f}'
        }

    return {
        'is_fake': False,
        'confidence': 'low',
        'product_cost': None,  # 不干预原有成本计算
        'annotation': ''
    }


def detect_fake_order_by_quantity(order_status, quantity, has_tracking_number,
                                   abs_threshold=50, ratio_threshold=5, normal_qty=1):
    """检测疑似刷单订单（基于数量异常，适用于P04已收货退款）

    拼多多刷单特征：已收货退款 + 发货表无运单号 + 订单数量异常高。

    Args:
        order_status: 订单状态，需为"已收货，退款成功"（P04）
        quantity: 订单商品数量
        has_tracking_number: 发货表中是否存在对应运单号（bool）
        abs_threshold: 数量绝对值阈值，超过此值视为异常（默认50）
        ratio_threshold: 数量倍数阈值，超过正常订单数量N倍视为异常（默认5）
        normal_qty: 正常订单参考数量（默认1）

    Returns:
        dict: {
            'is_fake': bool,
            'product_cost': 0.0 if fake else None,
            'annotation': str
        }
    """
    qty = int(quantity) if quantity else 0

    is_p04 = str(order_status).strip() == '已收货，退款成功'
    qty_abnormal = qty > abs_threshold or qty > (normal_qty * ratio_threshold)

    if is_p04 and not has_tracking_number and qty_abnormal:
        return {
            'is_fake': True,
            'product_cost': 0.0,
            'annotation': f'Step06: 产品成本=0 | 疑似刷单，产品成本已排除 | 数量={qty}'
        }

    return {'is_fake': False, 'product_cost': None, 'annotation': ''}


def _match_shipment_contains(ship_df, order_ids, ship_order_col):
    """将发货表中无法精确匹配的记录，通过"包含"匹配归属到订单。

    组合SKU拆单发货时，ERP发货表中拆分出来的记录的订单号字段
    可能是 "原订单号,拆分信息:原订单号" 格式（如
    "260131-548782773852328,17190526:260131-548782773852328"），
    精确匹配找不到，但"包含"原订单号。

    Args:
        ship_df: 发货表 DataFrame（已清洗）
        order_ids: set，所有原始订单号
        ship_order_col: 发货表订单号列名

    Returns:
        Series: 与 ship_df 同长，每行填入匹配到的原始订单号，
                无匹配则为 NaN
    """
    matched = pd.Series(index=ship_df.index, dtype='object')
    # 仅处理精确匹配不上的行
    unmatched_mask = ~ship_df[ship_order_col].isin(order_ids)
    for idx in ship_df.index[unmatched_mask]:
        ship_oid = ship_df.at[idx, ship_order_col]
        for oid in order_ids:
            if oid in ship_oid:
                matched.at[idx] = oid
                break
    return matched


def calculate_cost_with_shipment_validation(orders_df, shipment_df, cost_map,
                                            order_id_col='订单号',
                                            ship_order_col='线上订单号',
                                            ship_sku_col='商品编码',
                                            ship_qty_col='数量',
                                            order_sku_col='商家编码-规格维度',
                                            order_qty_col='商品数量(件)',
                                            order_status_col='订单状态',
                                            remarks_col='商家备注',
                                            platform=None,
                                            original_remarks_map=None):
    """强制发货表交叉验证计算产品成本（v2.5 修复）

    修复bug：之前直接用订单表SKU×数量，导致未发货退款订单被错误计入成本。
    正确逻辑：有发货记录才算成本，无发货记录成本=0。

    v2.5 修复：
    1. PDD平台发货表匹配改为"包含匹配"，支持组合SKU拆单发货场景。
       拆分后的订单号格式如 "原订单号,拆分信息:原订单号"，精确匹配不到。
    2. 新增双路成本核对：同时计算"订单SKU成本"和"发货表SKU成本"，
       有差异时标记 '成本核对差异' 列，提请用户人工确认。

    ⚠️ Bug3 修复（FD-9）：必须按子订单维度匹配，禁止按主订单号聚合。
    天猫多子订单场景下，主订单总成本不能重复填入每个子订单。
    正确做法：用子订单号（order_id_col）去发货表（ship_order_col）逐一匹配。
    如果发货表只有主订单号，请改用 calculate_tmall_baby_cost()。

    Args:
        orders_df: 订单表 DataFrame（必须是子订单级，order_id_col 为子订单号）
        shipment_df: 发货表 DataFrame（聚水潭ERP导出）
        cost_map: dict，SKU → 含包装成本
        *_col: 各表的列名参数
        platform: 平台标识，'pdd'时启用包含匹配
        original_remarks_map: v2.7新增，可选。dict，订单号→原始商家备注。
            用于防止索引表备注在数据搬运过程中被截断导致拦截件漏识别。
            当索引表备注中未检测到拦截关键词时，会用此map中的原始备注做交叉验证。
            典型用法：从原始天猫宝贝明细表中提取 {子订单编号: 商家备注} 传入。

    Returns:
        DataFrame，新增列：
        - 发货单数: 该订单在发货表中的记录数
        - FD6产品成本: 交叉验证后的产品成本（基于发货表SKU）
        - 产品成本查询: 基于订单表SKU×数量的理论成本
        - 成本核对差异: 两种计算路径的差异标记（空=一致, 有值=有差异需人工确认）
        - 成本来源: 'shipment'/'zero_no_shipment'/'intercept'
    """
    result = orders_df.copy()
    result[order_id_col] = result[order_id_col].astype(str).str.strip()

    ship = shipment_df.copy()
    ship[ship_order_col] = ship[ship_order_col].astype(str).str.strip()
    ship[ship_sku_col] = ship[ship_sku_col].astype(str).str.strip()
    ship[ship_qty_col] = pd.to_numeric(ship[ship_qty_col], errors='coerce').fillna(1)
    ship['_单行成本'] = ship[ship_sku_col].map(cost_map) * ship[ship_qty_col]

    # ---- PDD包含匹配：将拆单发货记录归属到原始订单号 ----
    is_pdd = platform and platform.lower() in ('pdd', '拼多多')
    if is_pdd:
        order_ids = set(result[order_id_col])
        # 对精确匹配不上的行，尝试包含匹配
        contains_match = _match_shipment_contains(ship, order_ids, ship_order_col)
        # 将匹配到的行的订单号替换为原始订单号
        has_match = contains_match.notna()
        if has_match.any():
            ship.loc[has_match, ship_order_col] = contains_match[has_match]

    # 按订单汇总发货成本和发货单数
    ship_agg = ship.groupby(ship_order_col).agg(
        发货单数=(ship_order_col, 'count'),
        FD6产品成本=('_单行成本', 'sum')
    ).reset_index().rename(columns={ship_order_col: order_id_col})

    result = result.merge(ship_agg, on=order_id_col, how='left')
    result['发货单数'] = result['发货单数'].fillna(0).astype(int)
    result['FD6产品成本'] = result['FD6产品成本'].fillna(0)

    # ---- 双路成本核对：订单SKU成本 vs 发货表SKU成本 ----
    if order_sku_col in result.columns and order_qty_col in result.columns:
        result['_订单SKU'] = result[order_sku_col].astype(str).str.strip()
        result['_订单数量'] = pd.to_numeric(result[order_qty_col], errors='coerce').fillna(1)
        result['产品成本查询'] = result['_订单SKU'].map(cost_map).fillna(0) * result['_订单数量']
        result.drop(columns=['_订单SKU', '_订单数量'], inplace=True)

        # 标记差异：两种路径不一致时提醒用户
        result['成本核对差异'] = ''
        diff_mask = (
            (result['发货单数'] > 0) &
            (abs(result['FD6产品成本'] - result['产品成本查询']) > 0.01)
        )
        result.loc[diff_mask, '成本核对差异'] = result.apply(
            lambda r: (
                f"订单SKU成本=¥{r['产品成本查询']:.2f}, "
                f"发货表SKU成本=¥{r['FD6产品成本']:.2f}, "
                f"差异=¥{r['FD6产品成本'] - r['产品成本查询']:+.2f}, 需人工确认"
            ) if diff_mask.get(r.name, False) else '',
            axis=1
        )

    # 未发货订单强制成本=0（类型C）
    no_ship_mask = result['发货单数'] == 0
    result.loc[no_ship_mask, 'FD6产品成本'] = 0

    # 拦截件识别（类型D）—— v2.6修复：不再清零FD6产品成本
    # 正确逻辑：拦截件的发货产品成本正常保留（因为确实发了货），
    # 拦截还原金额作为单独一列输出，在业务报表中单独列行冲抵。
    if remarks_col in result.columns:
        intercept_mask = result[remarks_col].apply(
            lambda x: detect_intercept_order(x) if pd.notna(x) else False
        )
        # v2.7修复：交叉验证原始备注，防止索引表备注被截断导致漏识别
        # 场景：原始备注 "物流异常拦截+补发(xxx)#" 在数据搬运中被截断为 "补发(xxx)#"
        if original_remarks_map:
            orig_intercept_mask = result[order_id_col].apply(
                lambda x: detect_intercept_order(
                    original_remarks_map.get(str(x).strip(), '')
                )
            )
            intercept_mask = intercept_mask | orig_intercept_mask
        intercept_mask = intercept_mask & ~no_ship_mask
    else:
        intercept_mask = pd.Series(False, index=result.index)

    # 拦截还原金额 = 拦截件的FD6产品成本（发货表口径的成本）
    result['拦截还原金额'] = 0.0
    result.loc[intercept_mask, '拦截还原金额'] = result.loc[intercept_mask, 'FD6产品成本']
    # 注意：FD6产品成本保持不变，不清零

    # 标注成本来源
    result['成本来源'] = 'shipment'
    result.loc[no_ship_mask, '成本来源'] = 'zero_no_shipment'
    result.loc[intercept_mask, '成本来源'] = 'intercept'

    return result


def calculate_tmall_baby_cost(baby_df, shipment_df, cost_map,
                              sub_order_col='子订单编号',
                              ship_sub_order_col='线上子订单编号',
                              ship_sku_col='商品编码',
                              ship_qty_col='数量',
                              remarks_col='商家备注',
                              original_remarks_map=None):
    """天猫宝贝明细表专用产品成本计算（v2.4 新增）

    ⚠️ 天猫宝贝明细表是子订单级，必须按子订单号匹配发货表，禁止按主订单号聚合。
    多子订单的主订单，每个子订单按自己的SKU独立计算成本。

    根因：FD-7曾用发货商品字段解析，导致发货前取消订单(04类型)被错误计入成本，
    多算约¥4,509.80。

    Args:
        baby_df: 天猫宝贝明细表（子订单级，含'子订单编号'列）
        shipment_df: ERP发货表（含'线上子订单编号'列）
        cost_map: dict，SKU → 含包装成本
        sub_order_col: 宝贝明细表子订单号列名
        ship_sub_order_col: 发货表子订单号列名
        ship_sku_col: 发货表SKU列名
        ship_qty_col: 发货表数量列名
        remarks_col: 宝贝明细表商家备注列名
        original_remarks_map: v2.7新增，可选。dict，子订单号→原始商家备注。
            从原始天猫宝贝明细表中提取，用于拦截件交叉验证。

    Returns:
        DataFrame，新增列：FD6产品成本、发货单数、成本来源
    """
    return calculate_cost_with_shipment_validation(
        baby_df, shipment_df, cost_map,
        order_id_col=sub_order_col,
        ship_order_col=ship_sub_order_col,
        ship_sku_col=ship_sku_col,
        ship_qty_col=ship_qty_col,
        remarks_col=remarks_col,
        original_remarks_map=original_remarks_map,
    )


def validate_cost_totals(orders_df, cost_col='FD6产品成本',
                          order_status_col='订单状态', shipment_count_col='发货单数'):
    """验证成本计算结果，输出告警（v2.3 新增）

    检查：未发货订单是否有成本、成本合计是否合理。

    Returns:
        dict: {'warnings': list, 'total_cost': float, 'zero_cost_orders': int}
    """
    warnings = []
    df = orders_df.copy()
    df[cost_col] = pd.to_numeric(df[cost_col], errors='coerce').fillna(0)

    # 检查未发货订单是否有成本
    if shipment_count_col in df.columns:
        no_ship_with_cost = df[(df[shipment_count_col] == 0) & (df[cost_col] > 0)]
        if len(no_ship_with_cost) > 0:
            warnings.append(
                f"⚠️ {len(no_ship_with_cost)}单发货单数=0但成本>0，"
                f"合计¥{no_ship_with_cost[cost_col].sum():.2f}，需检查"
            )

    total = df[cost_col].sum()
    zero_count = (df[cost_col] == 0).sum()
    return {'warnings': warnings, 'total_cost': total, 'zero_cost_orders': zero_count}


def compare_query_vs_actual_cost(query_cost, actual_cost, tolerance=0.01):
    """比较产品成本查询值（理论）与发货产品成本（实际）

    Druid 同时保留理论成本和实际成本两个值，通过比较判断数据可靠性。

    Args:
        query_cost: 产品成本查询值（通过 SKU 从成本表查到的理论值）
        actual_cost: 发货产品成本（交叉发货表得到的实际值）
        tolerance: 允许的数值差异容忍度（绝对值），默认 0.01

    Returns:
        tuple: (status, detail)
            status: 'confirmed' | 'mismatch' | 'no_query' | 'no_actual'
            detail: 描述信息
    """
    q = float(query_cost) if query_cost else None
    a = float(actual_cost) if actual_cost else None

    if q is None and a is None:
        return 'no_data', '理论成本和实际成本均为空'

    if q is None:
        return 'no_query', f'无成本查询值，实际成本=¥{a:.2f}'

    if a is None:
        return 'no_actual', f'成本查询=¥{q:.2f}，无发货成本数据'

    if abs(q - a) <= tolerance:
        return 'confirmed', f'成本一致：¥{q:.2f}'

    diff = a - q
    return 'mismatch', f'成本不一致：查询=¥{q:.2f}，实际=¥{a:.2f}，差异=¥{diff:+.2f}'
