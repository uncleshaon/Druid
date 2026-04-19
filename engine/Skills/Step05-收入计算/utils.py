"""
Step 05: 计算收入 - 工具函数
用途：识别订单类型、计算实收金额、双重验证、生成编码
版本：v3.4 (2026-04-19) — 修复：已收货退款区分全额/部分退；跨月售后用超时时间识别
  v3.4 修复（大和确认版，2026-04-19）：
    - calculate_pdd_business_income(): 重写已收货退款逻辑
      - A类全额退：售后退款+优惠券=商家实收 → 实收=0，退款=商家实收
      - B类部分退：售后退款<商家实收且不涉及优惠券退款 → 实收=商家实收-售后退款，退款=售后退款
      - C类跨月：售后表超时时间超出报表覆盖期 → 标记跨月，退款=售后退款金额
      - 售后表无退款记录 → 实收=商家实收，退款=0，标注待确认
    - calculate_pdd_revenue_summary(): 退款扣减改用实际售后退款金额，不再用商家实收全额
      - 已收货退款=所有P03订单的(商家实收-实收_业务)，含全额退和部分退
      - 已收货退款(跨月)=P03C标记的订单
    - calculate_pdd_small_payment(): 修正小额打款为支出项（金额取负）
  v3.3 修复（大和确认版，2026-04-19）：
    - calculate_pdd_small_payment(): 修正筛选条件
      - 从 账务类型.contains('小额打款') 改为 业务描述="0040001|售后费用-小额打款"
  v3.2 (2026-04-17) — PDD收入模块重构：GMV含已取消；技术服务费含返还；新增扣款/申诉/消费者体验等
  v3.2 PDD收入修复（大和确认版）：
    - calculate_pdd_business_income(): 重写
      - 新增 P07 已取消（未付款），GMV 仍计入但实收=0
      - 已收货退款细分 P03(全额)/P04(部分)，已发货退款细分 P06a(全额)/P06b(部分)
      - 售后查询排除"已撤销"，修正原代码 matched.get() 隐患
    - 新增 calculate_pdd_tech_service_fee(): 技术服务费净额 = 扣款 + 返还
      （修复漏掉退款订单的技术服务费返还¥690.82）
    - 新增 calculate_pdd_order_deductions(): 本月订单扣款 + 无头扣款(仅展示)
    - 新增 calculate_pdd_small_payment(): 小额打款
    - 新增 calculate_pdd_consumer_experience_fee(): 消费者体验提升计划费用(支出)
    - 新增 calculate_pdd_appeal_recovery(): 申诉找回
    - 新增 calculate_pdd_revenue_summary(): PDD完整 GMV→GSV 瀑布
      GSV = GMV - 退款 - 扣款 - 技术服务费 + 申诉找回 + 小额打款 - 消费者体验提升
  v3.1 修复（大和确认版）：
    - summarize_deposit_and_small_payment(): order_ids 改为必填，强制按订单号匹配
    - 新增 calculate_platform_fees(): 统一平台费用计算，支持子/主订单号退化匹配
    - 新增 detect_uncleared_orders(): 检测未清账订单（K20）
    - 新增 detect_long_cycle_aftersale(): 检测跨月售后（K21）
  v3.0 重定义（大和确认版）：
    - GSV = GMV - 售后退款(2) - 未清账订单(3) - 平台费用(4)
    - 废除"净收入"概念，GSV 即最终收入
  v2.4 修复：实收 = 买家应付货款 - 退款金额；K17确认收货后售后退款
  v2.3 修复：K17: 46笔确认收货后售后退款的实收恢复为全额
  v2.2 修复：订单类型编码修正为6种标准类型；新增保证金/小额打款独立统计
"""

import re
import pandas as pd


# ---------------------------------------------------------------------------
# K3: 子订单号 → 主订单号
# ---------------------------------------------------------------------------

def extract_main_order_id(sub_order_id):
    """
    从天猫子订单号中提取主订单号。
    天猫多SKU订单：子订单号 = 主订单号 + 后7位。
    如果订单号长度 ≤ 15 位，视为本身就是主订单号，原样返回。
    """
    s = str(sub_order_id).strip()
    if len(s) > 15:
        return s[:-7]
    return s


# ---------------------------------------------------------------------------
# K1 + K2 + K3 + K8: 货款匹配（核心函数，重写）
# ---------------------------------------------------------------------------

def match_financial_income(order_id, financial_dfs, order_col='订单号', amount_col='收入金额'):
    """
    从财务数据中通过订单号匹配实收金额。

    变更（v2.0）:
      K1 — 匹配前对订单号做 strip() 去空格
      K2 — financial_dfs 改为列表，依次尝试多个月份
      K3 — 先用完整订单号匹配，失败则退化为主订单号匹配
      K8 — 同一订单号多笔货款自动 SUM 汇总

    参数:
      order_id: 待匹配的订单号（子订单号）
      financial_dfs: 财务数据列表，每项为 (月份标签, DataFrame)
                     例如 [('1月货款', df_jan), ('2月货款', df_feb)]
                     也接受单个 DataFrame（向后兼容）
      order_col:  财务表中的订单号列名
      amount_col: 财务表中的金额列名

    返回:
      (金额, 匹配说明) 或 (None, '未匹配')
      匹配说明示例: '1月货款匹配', '2月货款匹配(主订单号)'
    """
    # 向后兼容：如果传入单个 DataFrame，自动包装
    if isinstance(financial_dfs, pd.DataFrame):
        financial_dfs = [('当月货款', financial_dfs)]

    order_id_clean = str(order_id).strip()
    main_order_id = extract_main_order_id(order_id_clean)

    for month_label, fin_df in financial_dfs:
        # K1: strip 财务表订单号
        fin_order_col = fin_df[order_col].astype(str).str.strip()

        # 尝试1: 完整订单号精确匹配
        matched = fin_df[fin_order_col == order_id_clean]
        if len(matched) > 0:
            # K8: 多笔货款 SUM
            return matched[amount_col].sum(), f'{month_label}匹配'

        # 尝试2: K3 退化为主订单号匹配（仅当子订单号≠主订单号时）
        if main_order_id != order_id_clean:
            matched = fin_df[fin_order_col == main_order_id]
            if len(matched) > 0:
                return matched[amount_col].sum(), f'{month_label}匹配(主订单号)'

    return None, '未匹配'


# ---------------------------------------------------------------------------
# K4 + K10: 订单类型判断（增加售中退款类型）
# ---------------------------------------------------------------------------

def calculate_business_income(row, aftersale_df=None, aftersale_order_col='订单号',
                               aftersale_type_col='售后类型', aftersale_status_col='退款状态'):
    """
    计算商家实收金额（业务端），返回 (金额, 订单类型编码, 说明)。

    订单类型编码（第3-4位，与编码规范对齐）:
      01=正常完成单, 02=售后全额退款, 03=售后部分退款,
      04=发货前取消, 05=未付款取消, 06=零金额异常/发货后退款关闭,
      07=售中退款（K4新增，内部使用，不在规范6种之列）

    变更（v2.0）:
      K4  — 新增类型07"售中退款"：售后表标记为售中退款 + 打款为空 + 无运单号
      K10 — 打款为空不再一律标记异常，而是分类判断
      K15 — 售中退款不再一刀切，区分未发货和已发货
      K16 — 收入口径从买家实付金额改为买家应付货款（天猫平台打款=应付货款）
    """
    status = str(row.get('订单状态', ''))
    # K16(FD-5 v2.2): 天猫收入口径用买家应付货款，不是实付金额
    _payable = pd.to_numeric(row.get('买家应付货款', 0), errors='coerce')
    payable = 0 if pd.isna(_payable) else float(_payable)
    _paid = pd.to_numeric(row.get('买家实付金额', 0), errors='coerce')
    paid = 0 if pd.isna(_paid) else float(_paid)
    _refund = pd.to_numeric(row.get('退款金额', 0), errors='coerce')
    refund = 0 if pd.isna(_refund) else float(_refund)
    # 收入基数：优先用应付货款（天猫），回退到实付金额
    income_base = payable if payable > 0 else paid

    # K4: 检查是否为售中退款
    # K15(FD-5 v2.2): 售中退款不再一刀切为零收入。
    #   - 交易关闭 + 售中退款 + 无运单号 → 真正的未发货退款，实收=0
    #   - 交易成功 + 售中退款 + 有实付/有退款 → 发货后的部分退款，按正常逻辑处理
    #   判断依据：交易状态 + 是否有运单号（发货记录）
    if aftersale_df is not None:
        order_id = str(row.get('订单号', '')).strip()
        main_id = extract_main_order_id(order_id)
        aftersale_type = _lookup_aftersale_type(order_id, main_id, aftersale_df,
                                                 aftersale_order_col, aftersale_type_col)
        if '售中退款' in aftersale_type:
            # 只有交易关闭且无运单号（未发货）才是真正的售中退款
            waybill = str(row.get('运单号', row.get('物流单号', ''))).strip()
            if '交易关闭' in status and (not waybill or waybill == 'nan' or waybill == ''):
                return 0, '07', '售中退款-未发货退款，实收=0'
            # 否则走正常的交易成功/交易关闭逻辑（可能是发货后部分退款）

    if '交易成功' in status:
        if income_base == 0:
            # 零金额异常：应付和实付均=0但交易成功
            return 0, '06', '发货后退款关闭'

        # K17 优先判断：检查售后表是否有确认收货后售后退款
        # K17场景：买家确认收货后才发起售后退款，平台已按全额打款给商家
        # 此时无论订单表退款是否>0，实收都取全额，退款在退款列/售后列单独列示
        if aftersale_df is not None:
            order_id = str(row.get('订单号', '')).strip()
            aftersale_result = scan_post_delivery_refund(
                order_id, row, aftersale_df,
                aftersale_order_col, aftersale_status_col
            )
            aftersale_refund = aftersale_result.get('total', 0)
            if aftersale_refund > 0:
                note_type = '全额' if aftersale_refund >= income_base * 0.99 else '部分'
                type_code = '02' if aftersale_refund >= income_base * 0.99 else '03'
                return income_base, type_code, f'K17确认收货后售后{note_type}退款，实收={income_base}(全额)，退款={aftersale_refund}(售后报表)'

        # 非K17：按订单表退款计算实收
        if refund == 0:
            return income_base, '01', '正常完成单'
        elif refund >= income_base * 0.99:
            # 类型02：订单表退款≈全额 → 实收 = 应付 - 退款 ≈ 0
            return round(income_base - refund, 2), '02', f'售后全额退款，实收={round(income_base - refund, 2)}(应付{income_base}-退款{refund})'
        else:
            # 类型03：订单表部分退款 → 实收 = 应付 - 退款
            return round(income_base - refund, 2), '03', f'售后部分退款，实收={round(income_base - refund, 2)}(应付{income_base}-退款{refund})'
    elif '交易关闭' in status:
        if income_base == 0:
            return 0, '05', '未付款取消'
        else:
            return 0, '04', '发货前取消'
    return 0, '99', '其他未识别'


def scan_post_delivery_refund(order_id, order_row, aftersale_df,
                              order_col='订单号', status_col='退款状态',
                              refund_time_col='退款时间', confirm_time_col='确认收货时间',
                              amount_col='退款金额'):
    """
    Bug B 修复：扫描确认收货后发生的售后退款。
    识别方式：订单状态=交易成功 AND 售后表中存在该订单的退款记录 AND 退款时间 > 确认收货时间。
    返回 dict: {'total': float, 'count': int, 'detail': str}
    """
    order_id_clean = str(order_id).strip()
    col = aftersale_df[order_col].astype(str).str.strip()
    matched = aftersale_df[col == order_id_clean]

    if len(matched) == 0:
        return {'total': 0, 'count': 0, 'detail': '无售后记录'}

    # 只取退款成功的记录
    if status_col in matched.columns:
        matched = matched[matched[status_col].astype(str).str.contains('退款成功', na=False)]

    if len(matched) == 0:
        return {'total': 0, 'count': 0, 'detail': '无有效退款'}

    # 尝试过滤"退款时间 > 确认收货时间"
    confirm_time = order_row.get(confirm_time_col, None)
    if confirm_time is not None and refund_time_col in matched.columns:
        try:
            confirm_dt = pd.to_datetime(confirm_time, errors='coerce')
            refund_times = pd.to_datetime(matched[refund_time_col], errors='coerce')
            if pd.notna(confirm_dt):
                matched = matched[refund_times > confirm_dt]
        except Exception:
            pass  # 时间解析失败则不过滤，保守地包含所有退款

    if len(matched) == 0:
        return {'total': 0, 'count': 0, 'detail': '无确认收货后退款'}

    # 查找金额列
    for amt_col in [amount_col, '退款总额', '申请退款金额']:
        if amt_col in matched.columns:
            total = pd.to_numeric(matched[amt_col], errors='coerce').fillna(0).sum()
            return {'total': round(float(total), 2), 'count': len(matched),
                    'detail': f'确认收货后售后退款={total:.2f}，{len(matched)}笔'}

    return {'total': 0, 'count': 0, 'detail': '退款金额列未找到'}


def _lookup_aftersale_type(order_id, main_order_id, aftersale_df,
                            order_col='订单号', type_col='售后类型'):
    """在售后表中查找订单的售后类型（先完整匹配，再主订单号匹配）"""
    col = aftersale_df[order_col].astype(str).str.strip()
    matched = aftersale_df[col == order_id]
    if len(matched) == 0 and main_order_id != order_id:
        matched = aftersale_df[col == main_order_id]
    if len(matched) == 0:
        return ''
    return '|'.join(matched[type_col].dropna().unique())


# ---------------------------------------------------------------------------
# K10: 打款为空的分类诊断
# ---------------------------------------------------------------------------

def diagnose_empty_payment(row, aftersale_df=None, financial_dfs=None,
                            aftersale_order_col='订单号', aftersale_type_col='售后类型',
                            fin_order_col='订单号', fin_amount_col='收入金额'):
    """
    K10: 当平台打款金额为空时，不能简单标异常，需分类判断:
      1. 售中退款（K4）→ 类型07
      2. 未付款取消 → 类型05
      3. 跨月打款（K2）→ 在后续月份匹配
      4. 真正异常 → 标注待查

    返回: (诊断结果, 说明)
    """
    order_id = str(row.get('订单号', '')).strip()
    paid = pd.to_numeric(row.get('买家实付金额', 0), errors='coerce') or 0

    # 情况1: 未付款
    if paid == 0:
        return '未付款取消', 'Step05: 打款为空-未付款取消订单'

    # 情况2: 售中退款
    if aftersale_df is not None:
        main_id = extract_main_order_id(order_id)
        aftersale_type = _lookup_aftersale_type(order_id, main_id, aftersale_df,
                                                 aftersale_order_col, aftersale_type_col)
        if '售中退款' in aftersale_type:
            return '售中退款', 'Step05: 打款为空-售中退款，未发货即退，实收=0'

    # 情况3: 跨月打款
    if financial_dfs is not None:
        amount, match_note = match_financial_income(order_id, financial_dfs,
                                                     fin_order_col, fin_amount_col)
        if amount is not None:
            return '跨月打款', f'Step05: 打款为空但{match_note}，金额={amount}'

    # 情况4: 真正异常
    return '待查', 'Step05: 打款为空-原因待查，需人工核实'


# ---------------------------------------------------------------------------
# K6 + K7 + K9: 售后金额汇总（排除退款关闭，区分退运费）
# ---------------------------------------------------------------------------

def aggregate_aftersale_amount(order_id, aftersale_df, order_col='订单号',
                                amount_col='退款金额', status_col='退款状态',
                                type_col='售后类型'):
    """
    汇总某订单的有效售后金额。

    变更（v2.0）:
      K7 — 过滤掉"退款关闭"状态，只取"退款成功"
      K6 — 分别统计"退货退款"和"退运费"金额
      K9 — 同一订单多次售后自动 SUM 汇总

    参数:
      order_id:     订单号
      aftersale_df: 售后报表 DataFrame
      order_col:    售后表中的订单号列名
      amount_col:   售后表中的退款金额列名
      status_col:   售后表中的退款状态列名
      type_col:     售后表中的售后类型列名

    返回:
      dict: {
        'total': 有效退款总额,
        'refund': 退货退款金额,
        'freight': 退运费金额,
        'other': 其他类型退款金额,
        'count': 有效售后笔数,
        'detail': 说明
      }
    """
    order_id_clean = str(order_id).strip()
    main_id = extract_main_order_id(order_id_clean)

    col = aftersale_df[order_col].astype(str).str.strip()

    # 先用完整订单号，再退化为主订单号
    matched = aftersale_df[col == order_id_clean]
    if len(matched) == 0 and main_id != order_id_clean:
        matched = aftersale_df[col == main_id]

    if len(matched) == 0:
        return {'total': 0, 'refund': 0, 'freight': 0, 'other': 0, 'count': 0, 'detail': '无售后记录'}

    # K7: 只取退款成功的记录
    if status_col in matched.columns:
        effective = matched[matched[status_col].astype(str).str.contains('退款成功|成功', na=False)]
    else:
        effective = matched

    if len(effective) == 0:
        return {'total': 0, 'refund': 0, 'freight': 0, 'other': 0,
                'count': 0, 'detail': '售后记录均为退款关闭'}

    amounts = pd.to_numeric(effective[amount_col], errors='coerce').fillna(0)

    # K6: 区分退运费
    refund_amount = 0
    freight_amount = 0
    other_amount = 0

    if type_col in effective.columns:
        for _, r in effective.iterrows():
            amt = pd.to_numeric(r.get(amount_col, 0), errors='coerce') or 0
            stype = str(r.get(type_col, ''))
            if '退运费' in stype:
                freight_amount += amt
            elif '退货退款' in stype or '退款' in stype:
                refund_amount += amt
            else:
                other_amount += amt
    else:
        refund_amount = amounts.sum()

    total = refund_amount + freight_amount + other_amount
    detail_parts = []
    if refund_amount > 0:
        detail_parts.append(f'退货退款{refund_amount:.2f}')
    if freight_amount > 0:
        detail_parts.append(f'退运费{freight_amount:.2f}')
    if other_amount > 0:
        detail_parts.append(f'其他{other_amount:.2f}')

    return {
        'total': total,
        'refund': refund_amount,
        'freight': freight_amount,
        'other': other_amount,
        'count': len(effective),
        'detail': '+'.join(detail_parts) if detail_parts else '无有效退款'
    }


# ---------------------------------------------------------------------------
# K5: 拦截件检测
# ---------------------------------------------------------------------------

def detect_intercept(row, remark_col='订单备注'):
    """
    K5: 检测订单备注中是否包含"拦截"关键词。
    拦截件 = 发货后被拦截退回仓库，发货成本应还原。

    返回: (是否拦截, Druid标注)
    """
    remark = str(row.get(remark_col, ''))
    if '拦截' in remark:
        return True, 'Step05: 订单备注含拦截标记，发货成本待还原(默认拦截回仓率100%)'
    return False, ''


# ---------------------------------------------------------------------------
# K13: 售后责任归属
# ---------------------------------------------------------------------------

_RESPONSIBILITY_RULES = [
    # (关键词列表, 责任方, 责任类型)
    (['不吃', '吐了', '拉稀', '拉肚', '过敏', '虫', '发霉', '变质', '异味', '品质'],
     '供应链', '产品品质问题'),
    (['物流不更新', '破损', '少件', '漏发', '错发', '包装破'],
     '物流服务商', '物流服务问题'),
    (['不想要', '买错', '拍错', '多拍', '不需要', '不喜欢'],
     '客户', '客户自身原因'),
]


def detect_responsibility(row, remark_col='订单备注'):
    """
    K13: 从订单备注中提取售后责任归属。

    返回: (责任方, 责任类型, Druid标注) 或 (None, None, '')
    """
    remark = str(row.get(remark_col, ''))
    if not remark or remark == 'nan':
        return None, None, ''

    for keywords, party, reason in _RESPONSIBILITY_RULES:
        for kw in keywords:
            if kw in remark:
                annotation = f'Step05: 售后责任归属={party}({reason})，关键词[{kw}]'
                return party, reason, annotation

    return None, None, ''


# ---------------------------------------------------------------------------
# K12: 保价退差价
# ---------------------------------------------------------------------------

def detect_price_protection(row, remark_col='订单备注'):
    """
    K12: 检测保价退差价场景。

    返回: (是否保价退差, Druid标注)
    """
    remark = str(row.get(remark_col, ''))
    if '保价' in remark or '退差' in remark:
        return True, 'Step05: 保价退差价订单，退款金额为差价部分'
    return False, ''


# ---------------------------------------------------------------------------
# 双重验证（保持兼容，增强说明）
# ---------------------------------------------------------------------------

def verify_income(business, financial, tolerance=0.02):
    """
    双重验证：对比业务金额与财务金额。
    返回 (确认金额, 类型'confirmed'/'inferred', 说明)
    """
    if financial is None:
        return business, 'inferred', '未找到财务数据'

    diff = abs(business - financial)
    if diff <= tolerance:
        note = '已确认' if diff == 0 else f'已确认（差异{diff:.2f}元）'
        return financial, 'confirmed', note
    else:
        return business, 'inferred', f'业务{business:.2f}元，财务{financial:.2f}元，差额{diff:.2f}元'


# ---------------------------------------------------------------------------
# 订单类型编码生成（保持兼容）
# ---------------------------------------------------------------------------

def generate_order_code(platform, order_type, row):
    """
    生成11位订单类型编码。
    结构：平台(2) + 类型(2) + 退款(1) + 店铺优惠(1) + 平台优惠(1) + 推广(1) + 物流(1) + 服务(1) + 售后(1)
    """
    platform_codes = {'天猫': '01', '拼多多': '02', '抖音': '03', '淘宝': '04', '京东': '05'}
    p = platform_codes.get(platform, '99')

    paid = pd.to_numeric(row.get('买家实付金额', 0), errors='coerce') or 0
    refund = pd.to_numeric(row.get('退款金额', 0), errors='coerce') or 0
    if refund == 0 or paid == 0:
        r = '0'
    elif refund >= paid * 0.99:
        r = '1'
    elif refund >= paid * 0.5:
        r = '3'
    else:
        r = '2'

    payable = pd.to_numeric(row.get('买家应付货款', 0), errors='coerce') or 0
    shop_disc = '1' if payable != paid and payable > 0 else '0'
    plat_disc = '0'

    promo = '0'
    logistics = '0'
    service = '0'
    aftersale = '0'

    return f"{p}{order_type}{r}{shop_disc}{plat_disc}{promo}{logistics}{service}{aftersale}"


# ---------------------------------------------------------------------------
# 汇总计算 v3.0：GSV = GMV - 售后 - 未清账 - 平台费
# ---------------------------------------------------------------------------

def _to_numeric_col(df, col):
    """将列转为数值，自动清洗 ¥ 符号和逗号。"""
    if col not in df.columns:
        return pd.Series(0, index=df.index)
    return pd.to_numeric(
        df[col].astype(str).str.replace('¥', '', regex=False).str.replace(',', '', regex=False),
        errors='coerce'
    ).fillna(0)


def calculate_revenue_summary(df, payable_col='买家应付货款',
                               base_aftersale_col='基础售后',
                               freight_refund_col='售后退运费',
                               uncleared_col='未清账订单',
                               long_cycle_col='长周期售后',
                               deposit=0, small_payment=0,
                               platform_fees=None):
    """
    v3.0: 计算完整的 GMV → GSV 瀑布。

    GSV = GMV - 售后退款扣款 - 未清账 - 保证金 - 小额打款 - 平台费

    参数:
      df: 订单明细表 DataFrame
      payable_col: 买家应付货款列名
      base_aftersale_col: 基础售后列名（售后表匹配，排除退款关闭和退运费）
      freight_refund_col: 退运费列名（售后表匹配，仅退运费类型）
      uncleared_col: 未清账订单列名（子/主订单匹配问题挂起金额）
      long_cycle_col: 长周期售后列名（超出货款收入覆盖周期的售后，不计入当期）
      deposit: 保证金扣款总额（从保证金报表汇总，非订单级别）
      small_payment: 小额打款总额（从小额打款报表汇总，非订单级别）
      platform_fees: 平台费用 dict，如 {'类目服务费': 11475.52, '基础软件服务费': 2755.46, ...}

    返回:
      dict: 完整的 GMV → GSV 瀑布分项
    """
    payable = _to_numeric_col(df, payable_col)
    gmv = payable.sum()

    # 2.1 基础售后
    base_aftersale = _to_numeric_col(df, base_aftersale_col).sum()

    # 2.2 退运费
    freight_refund = _to_numeric_col(df, freight_refund_col).sum()

    # 长周期售后（不计入当期）
    long_cycle = 0
    if long_cycle_col:
        long_cycle = _to_numeric_col(df, long_cycle_col).sum()

    # 售后退款扣款 = 基础售后 + 退运费 - 长周期不计入
    aftersale_deduction = round(base_aftersale + freight_refund - long_cycle, 2)

    # 3. 未清账订单
    uncleared = _to_numeric_col(df, uncleared_col).sum()

    # 4. 平台费用
    platform_fees = platform_fees or {}
    platform_total = round(sum(platform_fees.values()), 2)

    # GSV
    gsv = round(gmv - aftersale_deduction - uncleared - deposit - small_payment - platform_total, 2)

    # 售后率（基于售后退款扣款 / GMV）
    aftersale_rate = aftersale_deduction / gmv * 100 if gmv > 0 else 0

    return {
        'GMV': round(gmv, 2),
        '售后退款扣款': aftersale_deduction,
        '基础售后': round(base_aftersale, 2),
        '退运费': round(freight_refund, 2),
        '长周期售后(不计入)': round(long_cycle, 2),
        '未清账订单': round(uncleared, 2),
        '保证金扣款': round(deposit, 2),
        '小额打款': round(small_payment, 2),
        '平台费用合计': platform_total,
        '平台费用明细': platform_fees,
        'GSV': gsv,
        '售后率': f"{aftersale_rate:.1f}%",
    }


def calculate_summary(df, income_col='实收金额（确认）', payable_col='买家应付货款',
                      refund_col='售后退款总额', order_type_col='订单类型编码'):
    """旧版汇总函数，保留向后兼容。新代码请用 calculate_revenue_summary()。"""
    payable = pd.to_numeric(df[payable_col], errors='coerce').fillna(0)
    income = pd.to_numeric(df[income_col], errors='coerce').fillna(0)
    refund = pd.to_numeric(df[refund_col], errors='coerce').fillna(0)

    gmv = payable.sum()
    gsv = income.sum()
    refund_total = refund.sum()
    refund_rate = refund_total / gmv * 100 if gmv > 0 else 0

    return {
        'GMV': gmv,
        'GSV': gsv,
        '售后金额': refund_total,
        '售后率': f"{refund_rate:.1f}%"
    }


# ---------------------------------------------------------------------------
# K14 v2.2: 保证金退款与小额打款独立统计
# ---------------------------------------------------------------------------

# ---------------------------------------------------------------------------
# v3.1: 跨月售后检测（新增，K21）
# ---------------------------------------------------------------------------

def detect_long_cycle_aftersale(order_id, aftersale_df, financial_dfs,
                                 aftersale_order_col='订单号',
                                 aftersale_amount_col='退款金额',
                                 aftersale_status_col='退款状态',
                                 aftersale_type_col='售后类型',
                                 aftersale_time_col='退款申请时间',
                                 fin_order_col='订单号',
                                 fin_amount_col='收入金额',
                                 fin_refund_col='退款金额'):
    """
    v3.1 新增（修复，K21）：检测跨月售后（长周期售后）。

    当售后退款出现在售后报表中，但对应的货款收入报表中该订单的退款金额
    与售后报表不一致时，说明售后发生在货款收入覆盖周期之外（跨月售后）。

    判断逻辑：
      1. 售后表有该订单的退款记录
      2. 货款收入表中也能查到该订单
      3. 但货款收入的退款金额 ≠ 售后表退款金额（通常货款退款更少）
      → 差额部分就是跨月售后金额，不计入当期

    实战案例（1月店铺A）：3单共¥53.54，售后在3月，但货款只覆盖1-2月。

    参数:
        order_id:       订单号
        aftersale_df:   售后报表
        financial_dfs:  货款收入数据列表
        其余:           各列名参数

    返回:
        dict: {
            'is_long_cycle': bool,
            'aftersale_amount': float,  售后表退款金额
            'financial_refund': float,  货款收入退款金额
            'diff': float,              差额（跨月部分）
            'detail': str,
        }
    """
    order_id_clean = str(order_id).strip()

    # 1. 查售后退款
    aftersale = aggregate_aftersale_amount(
        order_id_clean, aftersale_df,
        order_col=aftersale_order_col,
        amount_col=aftersale_amount_col,
        status_col=aftersale_status_col,
        type_col=aftersale_type_col,
    )
    aftersale_total = aftersale['total']

    if aftersale_total <= 0:
        return {'is_long_cycle': False, 'aftersale_amount': 0, 'financial_refund': 0,
                'diff': 0, 'detail': '无售后'}

    # 2. 查货款收入中的退款金额
    main_id = extract_main_order_id(order_id_clean)
    financial_refund = 0
    matched_any = False

    if isinstance(financial_dfs, pd.DataFrame):
        financial_dfs = [('当月货款', financial_dfs)]

    for month_label, fin_df in financial_dfs:
        fin_order = fin_df[fin_order_col].astype(str).str.strip()

        # 先子订单号匹配
        matched = fin_df[fin_order == order_id_clean]
        if len(matched) == 0 and main_id != order_id_clean:
            matched = fin_df[fin_order == main_id]

        if len(matched) > 0:
            matched_any = True
            if fin_refund_col in matched.columns:
                refund = pd.to_numeric(matched[fin_refund_col], errors='coerce').fillna(0).sum()
                financial_refund += abs(refund)

    if not matched_any:
        # 货款收入中完全没有该订单，无法判断跨月
        return {'is_long_cycle': False, 'aftersale_amount': aftersale_total,
                'financial_refund': 0, 'diff': 0,
                'detail': '货款收入中无此订单，无法判断跨月'}

    # 3. 比较差异
    diff = round(aftersale_total - financial_refund, 2)
    if diff > 0.01:
        return {
            'is_long_cycle': True,
            'aftersale_amount': round(aftersale_total, 2),
            'financial_refund': round(financial_refund, 2),
            'diff': diff,
            'detail': f'跨月售后：售后退款{aftersale_total:.2f}，货款退款{financial_refund:.2f}，差额{diff:.2f}不计入当期',
        }

    return {'is_long_cycle': False, 'aftersale_amount': round(aftersale_total, 2),
            'financial_refund': round(financial_refund, 2), 'diff': 0,
            'detail': '售后与货款退款一致'}


# ---------------------------------------------------------------------------
# v3.1: 未清账订单检测（新增，K20）
# ---------------------------------------------------------------------------

def detect_uncleared_orders(df, aftersale_df, financial_dfs,
                             payable_col='买家应付货款',
                             order_col='订单号',
                             aftersale_order_col='订单号',
                             aftersale_amount_col='退款金额',
                             aftersale_status_col='退款状态',
                             aftersale_type_col='售后类型',
                             fin_order_col='订单号',
                             fin_amount_col='收入金额'):
    """
    v3.1 新增（修复，K20）：检测未清账订单。

    未清账订单 = 顾客已付款，用户(商家)未发货也未退款，货款悬挂在平台。
    特征：
      - 买家应付货款 > 0
      - 售后表中用子订单号查退款 = 0（子/主订单匹配问题）
      - 货款收入中查不到该订单（收款=0）
      - 验证等式不通过：应付货款 - 售后退款 ≠ 货款收入

    实战案例（1月店铺A）：12单共¥1,988.22，多为偏远地区拒发的挂起订单。
    特例：9012345678901234569 是保价退款，需甩单确认。

    参数:
        df:             订单明细表
        aftersale_df:   售后报表
        financial_dfs:  货款收入数据列表
        其余:           各列名参数

    返回:
        dict: {
            'orders': list of dict，每个包含 {订单号, 金额, 说明},
            'total': float 未清账总额,
            'count': int 未清账单数,
        }
    """
    uncleared = []

    for _, row in df.iterrows():
        payable = pd.to_numeric(row.get(payable_col, 0), errors='coerce')
        if pd.isna(payable) or payable <= 0:
            continue

        oid = str(row.get(order_col, '')).strip()
        if not oid or oid == 'nan':
            continue

        # 1. 查售后退款（排除退款关闭、排除退运费）
        aftersale = aggregate_aftersale_amount(
            oid, aftersale_df,
            order_col=aftersale_order_col,
            amount_col=aftersale_amount_col,
            status_col=aftersale_status_col,
            type_col=aftersale_type_col,
        )
        aftersale_total = aftersale['total']

        # 2. 查货款收入
        fin_amount, fin_note = match_financial_income(
            oid, financial_dfs,
            order_col=fin_order_col,
            amount_col=fin_amount_col,
        )

        # 3. 判断未清账：应付 > 0，售后查不到退款，货款也查不到
        # 核心条件：货款收入=0（或None），且应付货款-售后退款≠0（说明钱没到账也没退）
        if fin_amount is None or fin_amount == 0:
            remaining = payable - aftersale_total
            if remaining > 0.01:  # 有未解决的金额
                # 检查是否为保价退款（订单表有退款但售后表无记录）
                order_refund = pd.to_numeric(row.get('退款金额', 0), errors='coerce') or 0
                note = '未清账订单：顾客已付款，用户未发货未退款'
                if order_refund > 0 and aftersale_total == 0:
                    note += f'（疑似保价退款，订单表退款={order_refund}，请在保价中心确认）'

                uncleared.append({
                    '订单号': oid,
                    '金额': round(float(remaining), 2),
                    '应付货款': round(float(payable), 2),
                    '售后退款': round(float(aftersale_total), 2),
                    '货款收入': 0,
                    '说明': note,
                })
        else:
            # v3.2 修复：即使货款收入有记录，也要检查保价退款特例
            # 保价退款特征：订单表有退款金额，但售后表无对应记录
            # 此时虽然货款收入表有该订单，但实际商家未收到款项
            order_refund = pd.to_numeric(row.get('退款金额', 0), errors='coerce') or 0
            if order_refund > 0 and aftersale_total == 0:
                # 订单表显示有退款，但售后表没有记录 → 疑似保价退款
                remaining = payable - order_refund
                uncleared.append({
                    '订单号': oid,
                    '金额': round(float(payable), 2),
                    '应付货款': round(float(payable), 2),
                    '售后退款': 0,
                    '货款收入': round(float(fin_amount), 2),
                    '说明': f'疑似保价退款：订单表退款={order_refund}，售后表无记录，请在保价中心确认',
                })

    total = sum(item['金额'] for item in uncleared)
    return {
        'orders': uncleared,
        'total': round(total, 2),
        'count': len(uncleared),
    }


# ---------------------------------------------------------------------------
# v3.1: 平台费用计算（新增）
# ---------------------------------------------------------------------------

def calculate_platform_fees(order_ids, fee_dfs, consumer_experience_total=0):
    """
    v3.1 新增（修复）：计算平台费用合计。

    之前没有统一函数，Agent 内联代码匹配不完整（缺少主订单号退化匹配），
    导致平台费用少算 ¥1,122.56。

    逻辑：
      1. 从各费用报表中，按子订单号/主订单号匹配当月订单
      2. 汇总每类费用的总额
      3. 消费者体验提升计划只有月度总金额，直接传入

    参数:
        order_ids:   当月订单号集合（子订单号列表/集合）
        fee_dfs:     费用报表列表，每项为 (费用名称, DataFrame, 订单号列名, 金额列名)
                     例如: [
                         ('类目软件服务费', df_commission, '子订单号', '金额'),
                         ('基础软件服务费', df_basic, '子订单号', '金额'),
                         ('返点积分', df_rebate, '主订单号', '金额'),
                         ('先用后付服务费', df_bnpl, '子订单号', '金额'),
                     ]
        consumer_experience_total: 消费者体验提升计划月度总金额（无明细，直接传入）

    返回:
        dict: {
            '类目软件服务费': float,
            '基础软件服务费': float,
            '返点积分': float,
            '先用后付服务费': float,
            '消费者体验提升计划': float,
            ...（其他传入的费用类型）
        }
    """
    # 构建匹配集合：子订单号 + 主订单号
    order_id_set = set(str(oid).strip() for oid in order_ids)
    main_id_set = set(extract_main_order_id(oid) for oid in order_id_set)
    all_ids = order_id_set | main_id_set

    result = {}

    for item in fee_dfs:
        fee_name, df, order_col, amount_col = item

        if df is None or df.empty:
            result[fee_name] = 0.0
            continue

        if order_col not in df.columns or amount_col not in df.columns:
            result[fee_name] = 0.0
            continue

        # 匹配订单号（strip后匹配）
        df_orders = df[order_col].astype(str).str.strip()
        # v3.2 修复：报表订单号也可能是19位子订单号格式，需要转为12位主订单号再匹配
        # 实战案例：返点积分报表中26条记录因订单号为19位子订单号格式未被匹配，少算¥23.48
        df_orders_main = df_orders.apply(extract_main_order_id)
        mask = df_orders.isin(all_ids) | df_orders_main.isin(all_ids)
        matched = df[mask]

        if len(matched) == 0:
            result[fee_name] = 0.0
            continue

        # 汇总金额（取绝对值后求和，因为有些费用是负值表示退回）
        amounts = pd.to_numeric(matched[amount_col], errors='coerce').fillna(0)
        # 注意：费用通常为正值=扣费，负值=退回，直接sum得到净额
        total = amounts.sum()
        result[fee_name] = round(abs(total), 2)

    # 消费者体验提升计划（只有月度总金额）
    if consumer_experience_total > 0:
        result['消费者体验提升计划'] = round(consumer_experience_total, 2)

    return result


# ---------------------------------------------------------------------------
# PDD 专用函数
# ---------------------------------------------------------------------------

def load_pdd_orders(csv_path):
    """加载PDD订单CSV（UTF-8编码）。"""
    return pd.read_csv(csv_path, encoding='utf-8', dtype=str)


def load_pdd_bill(csv_path):
    """加载PDD资金流水CSV（GB2312编码，跳过前4行）。"""
    return pd.read_csv(csv_path, encoding='gb2312', skiprows=4, dtype=str)


def load_pdd_aftersale(xlsx_path):
    """加载PDD售后表（xlsx）。注意订单号字段名是'订单编号'。"""
    return pd.read_excel(xlsx_path, dtype=str)


def calculate_pdd_business_income(row, aftersale_df=None, aftersale_timeout_max=None):
    """
    计算PDD订单的业务收入。
    返回 (金额, 订单类型编码, 说明)，订单类型编码：P01~P07

    v3.4 变更（2026-04-19 修复）：
      已收货退款分三类：
      - A类全额退：售后退款+优惠券=商家实收 → 实收=0，退款=商家实收
      - B类部分退：售后退款<商家实收且退款金额≠0 → 实收=商家实收-售后退款，退款=售后退款
        注意B类不涉及优惠券退款，退款金额就是售后表中的退款金额。
      - C类跨月：售后表中该订单的超时时间超出报表覆盖期 → P03C标记
        售后金额计入售后报表中的金额。
      - 售后表无退款记录 → 实收=商家实收，退款=0，标注待确认

    aftersale_timeout_max: 报表覆盖截止日期（pd.Timestamp），超出此日期的售后标记为跨月。
                            例如核算1月+2月报表，传入 pd.Timestamp('2026-03-01')。
    """
    status = str(row.get('订单状态', ''))
    _income = pd.to_numeric(row.get('商家实收金额(元)', 0), errors='coerce')
    income = 0 if pd.isna(_income) else float(_income)

    # P07: 已取消（未付款），GMV 计入但实收=0
    if '已取消' in status:
        return 0, 'P07', '已取消（未付款），实收=0'

    # 查找售后退款金额（排除已撤销的售后）
    refund = 0
    has_aftersale_record = False
    is_cross_month = False
    if aftersale_df is not None:
        order_id = str(row.get('订单号', '')).strip()
        col = aftersale_df['订单编号'].astype(str).str.strip()
        matched = aftersale_df[col == order_id]
        if '售后状态' in matched.columns:
            # 排除已撤销的售后记录
            effective = matched[
                matched['售后状态'].astype(str).str.contains('退款成功', na=False)
            ]
        else:
            effective = matched
        if len(effective) > 0 and '退款金额' in effective.columns:
            refund = pd.to_numeric(effective['退款金额'], errors='coerce').fillna(0).sum()
            has_aftersale_record = True

            # C类跨月检测：售后表超时时间超出报表覆盖期
            if aftersale_timeout_max is not None and '超时时间' in effective.columns:
                try:
                    timeout_vals = pd.to_datetime(effective['超时时间'], errors='coerce')
                    # 如果任一超时时间超出覆盖期，标记为跨月
                    if timeout_vals.notna().any() and (timeout_vals > aftersale_timeout_max).any():
                        is_cross_month = True
                except Exception:
                    pass

    # 获取平台优惠折扣（优惠券金额）
    _platform_disc = pd.to_numeric(row.get('平台优惠折扣(元)', 0), errors='coerce')
    platform_disc = 0 if pd.isna(_platform_disc) else float(_platform_disc)

    if '未发货，退款成功' in status:
        return 0, 'P02', '未发货退款，实收=0'

    if '已收货' in status and '退款成功' in status:
        if has_aftersale_record:
            # C类跨月：售后超时时间超出报表覆盖期
            if is_cross_month:
                return round(income - refund, 2), 'P03C', f'已收货退款(跨月)，退款={refund:.2f}(售后表)，实收={round(income - refund, 2):.2f}'

            # A类全额退：售后退款+优惠券≈商家实收 → 实收=0
            actual_refund = refund + platform_disc
            if abs(actual_refund - income) < 0.1:
                return 0, 'P03', f'已收货全额退款，实收=0，退款={actual_refund:.2f}(售后{refund:.2f}+优惠券{platform_disc:.2f})'

            # B类部分退：售后退款<商家实收 → 实收=商家实收-售后退款
            # B类不涉及优惠券退款，退款金额=售后退款金额
            net_income = round(income - refund, 2)
            return net_income, 'P03', f'已收货部分退款，实收={net_income:.2f}，退款={refund:.2f}(售后表)'
        else:
            # 售后表查不到退款记录 → 退款=0，实收=商家实收
            return income, 'P01', '已收货退款成功但售后表无退款记录，实收=商家实收（待确认）'

    if '已发货' in status and '退款成功' in status:
        # 已发货退款成功 = 全额退款，退款金额=售后退款+优惠券=商家实收金额
        actual_refund = refund + platform_disc
        return 0, 'P06a', f'发货后全额退款，实收=0，退款={actual_refund:.2f}(售后{refund:.2f}+优惠券{platform_disc:.2f})'

    if '已收货' in status:
        return income, 'P01', '正常完成单'

    if '已发货' in status and '待收货' in status:
        return income, 'P05', '已发货待收货'

    return income, 'P01', '正常完成单'


def match_pdd_financial_income(order_id, bill_dfs):
    """
    从PDD资金流水中匹配订单收入。只取账务类型='交易收入'的记录。
    返回 (交易收入金额, 优惠券收入金额, 匹配说明)
    """
    if isinstance(bill_dfs, pd.DataFrame):
        bill_dfs = [('当月流水', bill_dfs)]

    order_id_clean = str(order_id).strip()

    for label, df in bill_dfs:
        col = df['商户订单号'].astype(str).str.strip()
        matched = df[col == order_id_clean]
        if len(matched) == 0:
            continue

        def _sum_col(rows, col_name):
            return pd.to_numeric(rows.get(col_name, pd.Series(dtype=float)), errors='coerce').fillna(0).sum()

        trade = matched[matched['账务类型'].astype(str).str.strip() == '交易收入']
        coupon = matched[matched['账务类型'].astype(str).str.strip() == '优惠券收入']
        trade_income = _sum_col(trade, '收入金额（+元）')
        coupon_income = _sum_col(coupon, '收入金额（+元）')
        return trade_income, coupon_income, f'{label}匹配'

    return 0, 0, '未匹配'


def verify_pdd_income(business, trade_income, coupon_income, tolerance=0.02):
    """
    PDD双重验证：商家实收金额 = 交易收入 + 优惠券收入
    返回 (确认金额, 类型'confirmed'/'inferred', 说明)
    """
    financial_total = trade_income + coupon_income
    diff = abs(business - financial_total)
    if diff <= tolerance:
        note = '已确认' if diff == 0 else f'已确认（差异{diff:.2f}元）'
        return financial_total, 'confirmed', note
    return business, 'inferred', f'业务{business:.2f}，交易收入{trade_income:.2f}+优惠券{coupon_income:.2f}={financial_total:.2f}，差额{diff:.2f}'


def calculate_pdd_tech_service_fee(bill_dfs, order_ids):
    """
    v3.2 新增：计算PDD技术服务费净额（扣款 + 返还）。

    之前 Druid 只取了账务类型包含"技术"的扣费记录，漏掉了退款订单的
    技术服务费返还（备注包含"技术服务费返还"）。
    实战案例：1月店铺A扣款¥-5,643.27 + 返还¥+690.82 = 净额¥-4,952.45。

    参数:
        bill_dfs:   资金流水列表，每项为 (月份标签, DataFrame)
        order_ids:  订单号集合，用于匹配当月订单

    返回:
        dict: {
            '扣款': float,     # 负数，技术服务费扣费
            '返还': float,     # 正数，退款订单的技术服务费返还
            '净额': float,     # 扣款 + 返还
            '扣款笔数': int,
            '返还笔数': int,
            '净笔数': int,     # 扣款笔数 - 返还笔数（实际需缴费的订单数）
        }
    """
    if isinstance(bill_dfs, pd.DataFrame):
        bill_dfs = [('当月流水', bill_dfs)]

    order_id_set = set(str(oid).strip() for oid in order_ids)

    total_charge = 0.0
    total_refund = 0.0
    charge_count = 0
    refund_count = 0

    for label, df in bill_dfs:
        if df is None or df.empty:
            continue

        # 匹配当月订单
        if '商户订单号' in df.columns:
            df_orders = df['商户订单号'].astype(str).str.strip()
            mask = df_orders.isin(order_id_set)
            matched = df[mask]
        else:
            continue

        if len(matched) == 0:
            continue

        # 技术服务费扣款：账务类型包含"技术"
        if '账务类型' in matched.columns:
            tech_rows = matched[
                matched['账务类型'].astype(str).str.contains('技术', na=False)
            ]
            if len(tech_rows) > 0 and '支出金额（-元）' in tech_rows.columns:
                amounts = pd.to_numeric(tech_rows['支出金额（-元）'], errors='coerce').fillna(0)
                # 支出金额是负数，取绝对值后加负号
                total_charge -= abs(amounts.sum())
                charge_count += len(tech_rows)

        # 技术服务费返还：备注包含"技术服务费返还"
        if '备注' in matched.columns:
            refund_rows = matched[
                matched['备注'].astype(str).str.contains('技术服务费返还', na=False)
            ]
            if len(refund_rows) > 0 and '收入金额（+元）' in refund_rows.columns:
                amounts = pd.to_numeric(refund_rows['收入金额（+元）'], errors='coerce').fillna(0)
                total_refund += amounts.sum()
                refund_count += len(refund_rows)

    return {
        '扣款': round(total_charge, 2),
        '返还': round(total_refund, 2),
        '净额': round(total_charge + total_refund, 2),
        '扣款笔数': charge_count,
        '返还笔数': refund_count,
        '净笔数': charge_count - refund_count,
    }


def calculate_pdd_order_deductions(bill_dfs, order_ids):
    """
    v3.2 新增：计算PDD订单级别的扣款（本月订单扣款）。

    从财务报表中，抓取账务类型=扣款的记录，按订单号匹配当月订单。
    注意支出金额是负数，需要还原绝对值。

    参数:
        bill_dfs:   资金流水列表，每项为 (月份标签, DataFrame)
        order_ids:  订单号集合

    返回:
        dict: {
            '本月订单扣款': float,   # 负数
            '本月订单扣款笔数': int,
            '无头扣款': float,       # 负数，历史月份订单的扣款出现在当月
            '无头扣款笔数': int,
            '明细': list,            # 每项 {'订单号': str, '金额': float, '类型': '本月'|'无头'}
        }
    """
    if isinstance(bill_dfs, pd.DataFrame):
        bill_dfs = [('当月流水', bill_dfs)]

    order_id_set = set(str(oid).strip() for oid in order_ids)

    current_total = 0.0
    current_count = 0
    headless_total = 0.0
    headless_count = 0
    details = []

    for label, df in bill_dfs:
        if df is None or df.empty:
            continue

        # 筛选账务类型=扣款
        if '账务类型' not in df.columns:
            continue
        deduction_rows = df[df['账务类型'].astype(str).str.strip() == '扣款']
        if len(deduction_rows) == 0:
            continue

        if '商户订单号' not in deduction_rows.columns or '支出金额（-元）' not in deduction_rows.columns:
            continue

        for _, row in deduction_rows.iterrows():
            oid = str(row.get('商户订单号', '')).strip()
            amount = pd.to_numeric(row.get('支出金额（-元）', 0), errors='coerce')
            if pd.isna(amount) or amount == 0:
                continue
            amount = abs(float(amount))

            if oid in order_id_set:
                current_total -= amount
                current_count += 1
                details.append({'订单号': oid, '金额': -amount, '类型': '本月'})
            else:
                headless_total -= amount
                headless_count += 1
                details.append({'订单号': oid, '金额': -amount, '类型': '无头'})

    return {
        '本月订单扣款': round(current_total, 2),
        '本月订单扣款笔数': current_count,
        '无头扣款': round(headless_total, 2),
        '无头扣款笔数': headless_count,
        '明细': details,
    }


def calculate_pdd_small_payment(bill_dfs, order_ids):
    """
    v3.2 新增 / v3.3 修正：计算PDD小额打款。

    从财务报表中筛选小额打款记录，按订单号匹配当月订单。

    v3.3 修正（2026-04-19）：
      筛选条件从 账务类型.contains('小额打款') 改为
      业务描述="0040001|售后费用-小额打款"，与大和手工核算口径一致。

    v3.4 修正（2026-04-19 修复）：
      小额打款是支出项，取支出金额列（负数）。之前取收入金额列导致金额为0。

    参数:
        bill_dfs:   资金流水列表
        order_ids:  订单号集合

    返回:
        dict: {'金额': float, '笔数': int}
    """
    if isinstance(bill_dfs, pd.DataFrame):
        bill_dfs = [('当月流水', bill_dfs)]

    order_id_set = set(str(oid).strip() for oid in order_ids)
    total = 0.0
    count = 0

    for label, df in bill_dfs:
        if df is None or df.empty:
            continue
        if '商户订单号' not in df.columns:
            continue

        # v3.3: 按业务描述筛选小额打款
        small_rows = pd.DataFrame()
        if '业务描述' in df.columns:
            small_rows = df[df['业务描述'].astype(str).str.contains('小额打款', na=False)]
        elif '账务类型' in df.columns:
            # 回退: 如果没有业务描述列，用账务类型
            small_rows = df[df['账务类型'].astype(str).str.contains('小额打款', na=False)]

        if len(small_rows) == 0:
            continue

        df_orders = small_rows['商户订单号'].astype(str).str.strip()
        mask = df_orders.isin(order_id_set)
        matched = small_rows[mask]

        if len(matched) > 0:
            # v3.4: 小额打款是支出项，优先取支出金额列
            if '支出金额（-元）' in matched.columns:
                amounts = pd.to_numeric(matched['支出金额（-元）'], errors='coerce').fillna(0)
                total -= abs(amounts.sum())  # 支出为负，取绝对值后加负号
            elif '收入金额（+元）' in matched.columns:
                amounts = pd.to_numeric(matched['收入金额（+元）'], errors='coerce').fillna(0)
                total += amounts.sum()
            count += len(matched)

    return {'金额': round(total, 2), '笔数': count}


def calculate_pdd_consumer_experience_fee(bill_dfs, order_ids):
    """
    v3.2 新增：计算PDD消费者体验提升计划费用。

    从财务报表中筛选备注包含"消费者体验提升计划费用"的记录。
    这是一笔支出（从收入中扣除）。

    参数:
        bill_dfs:   资金流水列表
        order_ids:  订单号集合

    返回:
        dict: {'金额': float, '笔数': int}  # 金额为负数
    """
    if isinstance(bill_dfs, pd.DataFrame):
        bill_dfs = [('当月流水', bill_dfs)]

    order_id_set = set(str(oid).strip() for oid in order_ids)
    total = 0.0
    count = 0

    for label, df in bill_dfs:
        if df is None or df.empty:
            continue
        if '备注' not in df.columns or '商户订单号' not in df.columns:
            continue

        ce_rows = df[df['备注'].astype(str).str.contains('消费者体验提升计划费用', na=False)]
        if len(ce_rows) == 0:
            continue

        df_orders = ce_rows['商户订单号'].astype(str).str.strip()
        mask = df_orders.isin(order_id_set)
        matched = ce_rows[mask]

        if len(matched) > 0 and '支出金额（-元）' in matched.columns:
            amounts = pd.to_numeric(matched['支出金额（-元）'], errors='coerce').fillna(0)
            total -= abs(amounts.sum())
            count += len(matched)

    return {'金额': round(total, 2), '笔数': count}


def calculate_pdd_appeal_recovery(bill_dfs, order_ids):
    """
    v3.2 新增：计算PDD申诉找回金额。

    从财务报表中筛选业务描述包含"申诉补回"的记录。
    这是一笔收入（加回收入）。

    参数:
        bill_dfs:   资金流水列表
        order_ids:  订单号集合

    返回:
        dict: {'金额': float, '笔数': int}  # 金额为正数
    """
    if isinstance(bill_dfs, pd.DataFrame):
        bill_dfs = [('当月流水', bill_dfs)]

    order_id_set = set(str(oid).strip() for oid in order_ids)
    total = 0.0
    count = 0

    for label, df in bill_dfs:
        if df is None or df.empty:
            continue
        if '业务描述' not in df.columns or '商户订单号' not in df.columns:
            continue

        appeal_rows = df[df['业务描述'].astype(str).str.contains('申诉补回', na=False)]
        if len(appeal_rows) == 0:
            continue

        df_orders = appeal_rows['商户订单号'].astype(str).str.strip()
        mask = df_orders.isin(order_id_set)
        matched = appeal_rows[mask]

        if len(matched) > 0 and '收入金额（+元）' in matched.columns:
            amounts = pd.to_numeric(matched['收入金额（+元）'], errors='coerce').fillna(0)
            total += amounts.sum()
            count += len(matched)

    return {'金额': round(total, 2), '笔数': count}


def calculate_pdd_revenue_summary(order_df, bill_dfs, aftersale_df=None,
                                   income_col='商家实收金额(元)',
                                   confirmed_income_col='实收金额_业务'):
    """
    v3.2 PDD 完整收入计算（GMV → GSV 瀑布），v3.3 修正。

    核心逻辑（v3.3 修正）：
      GMV = 所有订单的商家实收金额总和（含已取消）
      退款 = 各类退款订单的退款金额（= 商家实收 - 实收_业务）
      GSV = GMV - 退款 - 扣款 - 技术服务费 + 申诉找回 + 小额打款 - 消费者体验提升

    v3.4 变更（2026-04-19 修复）：
      - 已收货退款区分全额退和部分退，不再一刀切为全额退
      - 已收货退款拆分为 P03(含全额退+部分退) 和 P03C(跨月)
      - 退款扣减 = 各退款类型订单的(商家实收 - 实收_业务)
    v3.3 变更：
      - 消除 P04/P06b 误判

    参数:
        order_df:    订单明细表 DataFrame（必须已包含 订单类型码 和 实收金额_业务 列）
        bill_dfs:    资金流水列表
        aftersale_df: 售后表（可选）
        income_col:  商家实收金额列名
        confirmed_income_col: 实收金额列名（由 calculate_pdd_business_income 计算后写入）

    返回:
        dict: 完整的 GMV → GSV 瀑布分项
    """
    order_ids = set(order_df['订单号'].astype(str).str.strip())
    income = _to_numeric_col(order_df, income_col)
    confirmed = _to_numeric_col(order_df, confirmed_income_col)

    # 每个订单的退款扣减 = 商家实收 - 实收金额
    refund_per_order = income - confirmed

    # 1. GMV = 所有订单的商家实收金额总和（含已取消）
    gmv = round(income.sum(), 2)

    # 2. 各类退款（按订单类型码汇总退款扣减）
    type_col = '订单类型码'
    if type_col in order_df.columns:
        types = order_df[type_col].astype(str)
    else:
        types = pd.Series('P01', index=order_df.index)

    status_col = '订单状态'
    if status_col in order_df.columns:
        statuses = order_df[status_col].astype(str)
    else:
        statuses = pd.Series('', index=order_df.index)

    # 未发货退款 = P02 订单的退款扣减（= 商家实收，因为实收=0）
    p02_mask = types == 'P02'
    unfulfilled_refund = round(refund_per_order[p02_mask].sum(), 2)
    unfulfilled_count = p02_mask.sum()

    # 已收货退款 = P03 订单的退款扣减（含全额退和部分退）
    # v3.4: P03 包含 A类全额退(实收=0) 和 B类部分退(实收>0)，退款扣减 = 商家实收 - 实收_业务
    p03_mask = types == 'P03'
    received_refund = round(refund_per_order[p03_mask].sum(), 2)
    received_count = int(p03_mask.sum())

    # 已收货退款（跨月）：类型码为 P03C 的订单
    # v3.4: 跨月退款由 calculate_pdd_business_income 通过售后表超时时间标记为 P03C
    p03c_mask = types == 'P03C'
    crossmonth_received_refund = round(refund_per_order[p03c_mask].sum(), 2)
    crossmonth_received_count = int(p03c_mask.sum())

    # 已发货退款 = P06a 订单的退款扣减
    # v3.3: 不再有 P06b，已发货退款成功都是全额退
    p06a_mask = types == 'P06a'
    shipped_refund = round(refund_per_order[p06a_mask].sum(), 2)
    shipped_count = int(p06a_mask.sum())

    # 3. 从财务报表计算其他项
    tech_fee = calculate_pdd_tech_service_fee(bill_dfs, order_ids)
    deductions = calculate_pdd_order_deductions(bill_dfs, order_ids)
    small_pay = calculate_pdd_small_payment(bill_dfs, order_ids)
    consumer_exp = calculate_pdd_consumer_experience_fee(bill_dfs, order_ids)
    appeal = calculate_pdd_appeal_recovery(bill_dfs, order_ids)

    # 4. GSV = sum(实收金额) + 财务调整项
    sum_confirmed = round(confirmed.sum(), 2)
    gsv = round(
        sum_confirmed
        + deductions['本月订单扣款']      # 负数，所以加等于减
        + tech_fee['净额']                # 负数
        + appeal['金额']                  # 正数
        + small_pay['金额']               # 正数
        + consumer_exp['金额']            # 负数
    , 2)

    return {
        'GMV': gmv,
        'GMV订单数': len(order_df),
        '未发货退款': unfulfilled_refund,
        '未发货退款单数': int(unfulfilled_count),
        '已收货退款': received_refund,
        '已收货退款单数': received_count,
        '已收货退款_跨月': crossmonth_received_refund,
        '已收货退款_跨月单数': crossmonth_received_count,
        '已发货退款': shipped_refund,
        '已发货退款单数': shipped_count,
        '售后总扣款': deductions['本月订单扣款'],
        '售后总扣款笔数': deductions['本月订单扣款笔数'],
        '无头扣款(仅展示)': deductions['无头扣款'],
        '无头扣款笔数': deductions['无头扣款笔数'],
        '技术服务费_扣款': tech_fee['扣款'],
        '技术服务费_返还': tech_fee['返还'],
        '技术服务费_净额': tech_fee['净额'],
        '技术服务费_净笔数': tech_fee['净笔数'],
        '申诉找回': appeal['金额'],
        '申诉找回笔数': appeal['笔数'],
        '小额打款': small_pay['金额'],
        '小额打款笔数': small_pay['笔数'],
        '消费者体验提升计划': consumer_exp['金额'],
        '消费者体验提升计划笔数': consumer_exp['笔数'],
        'GSV': gsv,
    }


def summarize_deposit_and_small_payment(financial_dfs, order_ids):
    """
    从财务数据中汇总保证金退款和小额打款金额。

    这两项不属于订单交易收入，应在收入板块中独立列示。

    ⚠️ v3.1 修正（修复）：order_ids 改为必填参数。
    之前 order_ids=None 时会对报表全量求和，导致把非当月订单的记录也算进去。
    实战案例：保证金报表35条只有19条匹配当月订单，全量求和多算¥304.17。

    参数:
        financial_dfs: 财务数据列表，每项为 (月份标签, DataFrame, 类型)
                       类型可以是 'deposit'(保证金) 或 'small_payment'(小额打款)
                       也接受 (月份标签, DataFrame) 格式
        order_ids:     订单号集合（set/list），用于匹配当月订单。
                       必须传入，不允许为 None。
                       应包含子订单号和主订单号两种格式以确保匹配完整。

    返回:
        dict: {
            '保证金退款': {'金额': float, '笔数': int, '明细': list},
            '小额打款': {'金额': float, '笔数': int, '明细': list},
        }
    """
    result = {
        '保证金退款': {'金额': 0.0, '笔数': 0, '明细': []},
        '小额打款': {'金额': 0.0, '笔数': 0, '明细': []},
    }

    if not financial_dfs:
        return result

    # 构建匹配用的订单号集合（包含子订单号和主订单号）
    order_id_set = set(str(oid).strip() for oid in order_ids)
    # 同时加入主订单号，确保子/主订单号都能匹配
    main_ids = set(extract_main_order_id(oid) for oid in order_id_set)
    order_id_set = order_id_set | main_ids

    for item in financial_dfs:
        if len(item) == 3:
            label, df, data_type = item
        else:
            label, df = item
            # 根据列名或标签自动判断类型
            data_type = 'deposit' if '保证金' in label else 'small_payment'

        if df is None or df.empty:
            continue

        # 查找金额列
        amount_col = None
        for candidate in ['金额', '退款金额', '打款金额', '收入金额']:
            if candidate in df.columns:
                amount_col = candidate
                break
        if amount_col is None:
            continue

        # 查找订单号列
        order_col = None
        for candidate in ['订单号', '交易订单号', '交易子订单号']:
            if candidate in df.columns:
                order_col = candidate
                break

        amounts = pd.to_numeric(df[amount_col], errors='coerce').fillna(0)

        if order_col is not None:
            # 按订单号匹配，只统计属于当月订单的记录
            df_order_ids = df[order_col].astype(str).str.strip()
            mask = df_order_ids.isin(order_id_set)
            matched_df = df[mask]
            amounts = amounts[mask]

            # 记录匹配明细
            target = '保证金退款' if data_type == 'deposit' else '小额打款'
            for _, row in matched_df.iterrows():
                amt = pd.to_numeric(row.get(amount_col, 0), errors='coerce') or 0
                # v3.2 修复：保证金只记录扣款（负数），忽略充值（正数）
                if data_type == 'deposit' and amt >= 0:
                    continue
                if amt != 0:
                    result[target]['明细'].append({
                        '订单号': str(row.get(order_col, '')).strip(),
                        '金额': round(float(amt), 2),
                        '来源': label,
                    })
        else:
            # 没有订单号列时无法匹配，跳过并警告
            continue

        # v3.2 修复：保证金是动态平衡机制，每笔扣款都伴随一笔等额充值。
        # 充值（正数）必须忽略，只计算扣款（负数）。不做抵消。
        # 实战案例：70笔保证金记录（扣款¥523.84 + 充值¥523.84），
        #   旧逻辑 abs(sum) = 0（错误抵消），正确应为 ¥219.67（仅匹配当月19笔扣款）
        if data_type == 'deposit':
            # 保证金只算扣款（负数），忽略充值（正数）
            deductions = amounts[amounts < 0]
            total = abs(deductions.sum())
            count = len(deductions)
        else:
            total = abs(amounts.sum())
            count = (amounts != 0).sum()

        target = '保证金退款' if data_type == 'deposit' else '小额打款'
        result[target]['金额'] += round(total, 2)
        result[target]['笔数'] += int(count)

    return result
