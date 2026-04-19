"""
Step 04: 划定核算范围 - 工具函数
用途：确定核算时间范围、建立核算订单索引表、标记订单
版本：v1.3 (2026-04-19)
  v1.3 修复：
    - create_index_table(): 安全网扩展为覆盖"日期列在范围外"的行
      之前v1.2只补救日期列为空的行，但PDD跨天支付订单（如260131前缀
      下单日期1月31日，支付时间2月1日）有支付时间但不在范围内，也会被漏掉。
      现在：任何被过滤掉的行，只要订单号前6位日期在范围内，都会被捞回来。
  v1.2 修复：
    - create_index_table(): PDD平台使用订单号前6位日期过滤
      ⚠️ 已取消订单的支付时间为空，如果用支付时间过滤会丢失这些订单
      修复：即使走非PDD路径，也会检查日期列为空的行，对PDD格式订单号
      尝试用前6位日期补救，避免丢失已取消/未付款订单
"""

import pandas as pd
from datetime import datetime, timedelta


def determine_time_range(df, date_column, user_specified=None):
    """
    确定核算时间范围。
    user_specified: 如 "2026-01" 或 ("2026-01-01", "2026-01-31")
    """
    if user_specified:
        if isinstance(user_specified, str):
            # "2026-01" 格式
            year, month = map(int, user_specified.split("-"))
            start = datetime(year, month, 1)
            if month == 12:
                end = datetime(year + 1, 1, 1) - timedelta(seconds=1)
            else:
                end = datetime(year, month + 1, 1) - timedelta(seconds=1)
            return start, end
        else:
            return pd.to_datetime(user_specified[0]), pd.to_datetime(user_specified[1])

    # 从数据推测
    df[date_column] = pd.to_datetime(df[date_column])
    min_date = df[date_column].min()
    max_date = df[date_column].max()

    if min_date.day == 1:
        start = min_date.replace(hour=0, minute=0, second=0)
        # 取该月最后一天
        if min_date.month == 12:
            end_date = datetime(min_date.year + 1, 1, 1) - timedelta(seconds=1)
        else:
            end_date = datetime(min_date.year, min_date.month + 1, 1) - timedelta(seconds=1)
        return start, end_date

    return None, None  # 无法自动判断，需询问用户


def extract_date_from_pdd_order_id(order_id):
    """从拼多多订单号前6位提取下单日期。

    PDD订单号格式：前6位是日期（如260131=2026年01月31日），
    第7位起是序列号，中间可能有短横线。

    Args:
        order_id: 订单号字符串

    Returns:
        datetime or NaT: 解析出的下单日期，解析失败返回 NaT
    """
    oid = str(order_id).strip().replace('-', '')
    if len(oid) < 6:
        return pd.NaT
    date_str = oid[:6]  # 如 "260131"
    try:
        yy = int(date_str[:2])
        mm = int(date_str[2:4])
        dd = int(date_str[4:6])
        return datetime(2000 + yy, mm, dd)
    except (ValueError, OverflowError):
        return pd.NaT


def create_index_table(df, start_time, end_time, date_column,
                       order_id_col=None, platform=None):
    """创建核算订单索引表，筛选时间范围内的订单。

    对拼多多(PDD)平台，使用订单号前6位提取的下单日期进行过滤，
    而非支付时间，因为PDD的支付时间可能跨月（如1月31日下单、2月1日支付）。
    其他平台（天猫等）保持原有的按 date_column 过滤逻辑。

    Args:
        df: 订单 DataFrame
        start_time: 核算起始时间
        end_time: 核算截止时间
        date_column: 日期列名（支付时间等）
        order_id_col: 订单号列名，PDD平台必填（用于从前6位提取日期）
        platform: 平台标识，'pdd'时启用订单号日期过滤
    """
    if platform and platform.lower() in ('pdd', '拼多多') and order_id_col and order_id_col in df.columns:
        # PDD: 按订单号前6位的下单日期过滤
        df['_下单日期'] = df[order_id_col].apply(extract_date_from_pdd_order_id)
        start_date = pd.to_datetime(start_time).normalize()
        end_date = pd.to_datetime(end_time).normalize()
        mask = (df['_下单日期'] >= start_date) & (df['_下单日期'] <= end_date)
        filtered = df[mask].copy()
        filtered.drop(columns=['_下单日期'], inplace=True)
    else:
        # 天猫等其他平台：按原有 date_column 过滤
        df[date_column] = pd.to_datetime(df[date_column], errors='coerce')
        mask = (df[date_column] >= start_time) & (df[date_column] <= end_time)
        filtered = df[mask].copy()

        # v1.3 安全网：对日期列为空 或 日期列在范围外的行，
        # 如果订单号前6位解析出的下单日期在范围内，也要捞回来。
        # 场景：PDD订单1月31日下单(260131)但2月1日支付，按支付时间会被过滤掉。
        if order_id_col and order_id_col in df.columns:
            excluded = df[~mask | df[date_column].isna()]
            if len(excluded) > 0:
                excluded = excluded.copy()
                excluded['_下单日期'] = excluded[order_id_col].apply(
                    extract_date_from_pdd_order_id
                )
                start_date = pd.to_datetime(start_time).normalize()
                end_date = pd.to_datetime(end_time).normalize()
                rescue_mask = (
                    excluded['_下单日期'].notna()
                    & (excluded['_下单日期'] >= start_date)
                    & (excluded['_下单日期'] <= end_date)
                )
                rescued = excluded[rescue_mask].drop(columns=['_下单日期'])
                if len(rescued) > 0:
                    filtered = pd.concat([filtered, rescued], ignore_index=True)

    filtered.insert(0, 'Druid标注', 'Step04: 建立索引')
    return filtered


def mark_orders_in_original(df, start_time, end_time, date_column):
    """在Druid核算物料的订单表中标记是否作为索引"""
    df[date_column] = pd.to_datetime(df[date_column])
    df['Druid标注'] = df[date_column].apply(
        lambda dt: 'Step04: 作为索引' if start_time <= dt <= end_time else 'Step04: 未作为索引'
    )
    return df


def assess_data_completeness(end_time):
    """评估数据完整性：核算周期距今的天数"""
    days_diff = (datetime.now() - end_time).days
    if days_diff < 15:
        return "warning", f"核算周期距今仅 {days_diff} 天，很多订单可能还未确认收货，财务数据可能不全"
    elif days_diff < 30:
        return "caution", f"核算周期距今 {days_diff} 天，部分订单可能还未确认收货"
    else:
        return "ok", f"核算周期距今已 {days_diff} 天，大部分订单应已确认收货"
