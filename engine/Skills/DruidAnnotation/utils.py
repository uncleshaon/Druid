"""
Druid标注子Agent - 工具函数库

版本: Druid-FD-8
创建时间: 2026-04-10
用途: 提供标注写入、异常管理、状态总表维护的工具函数
"""

import os
import json
from datetime import datetime
from pathlib import Path


# ==================== 配置 ====================

def get_session_path():
    """获取当前会话路径"""
    # 从环境变量或配置文件读取当前会话ID
    # 这里需要主Agent在启动时设置
    session_id = os.environ.get('DRUID_SESSION_ID', '2026-04-10-1')
    base_path = Path(os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))), 'workspace', 'LOG'))
    return base_path / session_id


def get_timestamp():
    """获取当前时间戳 格式: yyyymmdd-HHMM"""
    return datetime.now().strftime('%Y%m%d-%H%M')


# ==================== 标注管理 ====================

def write_annotation(file_path, annotation_type, shop_name, task, step=None):
    """
    写入Druid标注到文件

    Args:
        file_path: 文件路径
        annotation_type: 标注类型 ('used', 'unused', 'logistics_used', 'logistics_unused')
        shop_name: 店铺名称
        task: 核算任务
        step: 步骤描述（可选）

    Returns:
        标注字符串
    """
    timestamp = get_timestamp()

    if annotation_type == 'used':
        # 已核算文件标注
        annotation = f"{timestamp}|用于|{shop_name}|{task}|{step}"
    elif annotation_type == 'unused':
        # 备选/未用文件标注
        annotation = f"{timestamp}|{shop_name}|{task}|已确认不属于该任务"
    elif annotation_type == 'logistics_used':
        # 物流账单已匹配
        annotation = f"用于|{shop_name}|{task}|{step}"
    elif annotation_type == 'logistics_unused':
        # 物流账单未匹配
        annotation = f"不属于|{shop_name}|{task}|{step}"
    else:
        raise ValueError(f"未知的标注类型: {annotation_type}")

    return annotation


def read_annotation(file_path):
    """
    读取文件的Druid标注

    Args:
        file_path: 文件路径（支持 .xlsx, .xls, .csv）

    Returns:
        DataFrame 包含 Druid标注 列的数据，如果无标注列则返回 None
    """
    import pandas as pd

    try:
        if file_path.endswith('.csv'):
            for enc in ['utf-8-sig', 'utf-8', 'gbk', 'gb2312']:
                try:
                    df = pd.read_csv(file_path, encoding=enc)
                    break
                except (UnicodeDecodeError, UnicodeError):
                    continue
            else:
                return None
        elif file_path.endswith(('.xlsx', '.xls')):
            df = pd.read_excel(file_path)
        else:
            return None

        if 'Druid标注' in df.columns:
            return df[['Druid标注']].copy()
        return None
    except Exception:
        return None


def update_annotation(file_path, row_filter, new_annotation):
    """
    更新文件指定行的Druid标注

    Args:
        file_path: 文件路径（支持 .xlsx, .csv）
        row_filter: 行筛选条件（dict），如 {'订单号': '123456'}
        new_annotation: 新的标注字符串（追加到已有标注末尾）
    """
    import pandas as pd

    try:
        if file_path.endswith('.csv'):
            for enc in ['utf-8-sig', 'utf-8', 'gbk', 'gb2312']:
                try:
                    df = pd.read_csv(file_path, encoding=enc, dtype=str)
                    break
                except (UnicodeDecodeError, UnicodeError):
                    continue
            else:
                return

            if 'Druid标注' not in df.columns:
                return

            # 应用筛选条件
            mask = pd.Series([True] * len(df))
            for col, val in row_filter.items():
                if col in df.columns:
                    mask = mask & (df[col].astype(str) == str(val))

            # 追加标注
            for idx in df[mask].index:
                existing = str(df.at[idx, 'Druid标注']) if pd.notna(df.at[idx, 'Druid标注']) else ''
                separator = ' | ' if existing else ''
                df.at[idx, 'Druid标注'] = existing + separator + new_annotation

            df.to_csv(file_path, index=False, encoding='utf-8-sig')

        elif file_path.endswith(('.xlsx', '.xls')):
            import openpyxl
            wb = openpyxl.load_workbook(file_path)
            for ws in wb.worksheets:
                headers = [cell.value for cell in ws[1]]
                if 'Druid标注' not in headers:
                    continue
                anno_col = headers.index('Druid标注') + 1

                # 找到筛选列的位置
                filter_cols = {}
                for col_name, val in row_filter.items():
                    if col_name in headers:
                        filter_cols[headers.index(col_name) + 1] = str(val)

                for row in range(2, ws.max_row + 1):
                    match = all(
                        str(ws.cell(row=row, column=col).value) == val
                        for col, val in filter_cols.items()
                    )
                    if match:
                        existing = str(ws.cell(row=row, column=anno_col).value or '')
                        separator = ' | ' if existing else ''
                        ws.cell(row=row, column=anno_col).value = existing + separator + new_annotation

            wb.save(file_path)
    except Exception:
        pass


# ==================== 异常管理 ====================

def get_exception_file():
    """获取异常文档路径"""
    session_path = get_session_path()
    return session_path / '异常文档.md'


def create_exception(exception_id, title, step, description, impact, solution):
    """
    创建新异常

    Args:
        exception_id: 异常ID（整数）
        title: 异常标题
        step: 发现步骤
        description: 问题描述
        impact: 影响范围（列表）
        solution: 解决方案
    """
    timestamp = datetime.now().strftime('%Y-%m-%d %H:%M')
    exception_file = get_exception_file()

    # 读取现有内容
    if exception_file.exists():
        with open(exception_file, 'r', encoding='utf-8') as f:
            content = f.read()
    else:
        content = "# 异常文档\n\n**会话ID**: {}\n**创建时间**: {}\n\n---\n\n## 异常记录\n\n".format(
            os.environ.get('DRUID_SESSION_ID', '2026-04-10-1'),
            timestamp
        )

    # 构建异常记录
    impact_str = '\n'.join([f"- {item}" for item in impact])

    exception_record = f"""
### 异常 #{exception_id}: {title}

**发现时间**: {timestamp}
**发现步骤**: {step}
**当前状态**: 未解决

**问题描述**:
{description}

**影响范围**:
{impact_str}

**解决方案**:
{solution}

**状态更新记录**:
- {timestamp} - 创建异常，状态：未解决

---

**Druid标注**: {get_timestamp()}|异常#{exception_id}|未解决|{timestamp}

"""

    # 追加到文件
    with open(exception_file, 'a', encoding='utf-8') as f:
        f.write(exception_record)


def update_exception_status(exception_id, new_status, update_note):
    """
    更新异常状态

    Args:
        exception_id: 异常ID
        new_status: 新状态 ('未解决', '部分解决', '已解决')
        update_note: 更新说明
    """
    timestamp = datetime.now().strftime('%Y-%m-%d %H:%M')
    exception_file = get_exception_file()

    if not exception_file.exists():
        raise FileNotFoundError(f"异常文档不存在: {exception_file}")

    with open(exception_file, 'r', encoding='utf-8') as f:
        content = f.read()

    # 查找异常记录
    exception_marker = f"### 异常 #{exception_id}:"
    if exception_marker not in content:
        raise ValueError(f"异常 #{exception_id} 不存在")

    # 更新状态
    lines = content.split('\n')
    new_lines = []
    in_target_exception = False

    for line in lines:
        if exception_marker in line:
            in_target_exception = True
            new_lines.append(line)
        elif in_target_exception and line.startswith('**当前状态**:'):
            new_lines.append(f'**当前状态**: {new_status}  ')
        elif in_target_exception and line.startswith('**状态更新记录**:'):
            new_lines.append(line)
            new_lines.append(f'- {timestamp} - {update_note}，状态：{new_status}')
        elif in_target_exception and line.startswith('**Druid标注**:'):
            new_lines.append(f'**Druid标注**: {get_timestamp()}|异常#{exception_id}|{new_status}|{timestamp}')
            in_target_exception = False
        else:
            new_lines.append(line)

    # 写回文件
    with open(exception_file, 'w', encoding='utf-8') as f:
        f.write('\n'.join(new_lines))


def query_exception_status(exception_id):
    """
    查询异常状态

    Args:
        exception_id: 异常ID

    Returns:
        {'status': '状态', 'last_update': '最后更新时间'}
    """
    exception_file = get_exception_file()

    if not exception_file.exists():
        return None

    with open(exception_file, 'r', encoding='utf-8') as f:
        content = f.read()

    # 查找异常记录
    exception_marker = f"### 异常 #{exception_id}:"
    if exception_marker not in content:
        return None

    # 提取状态
    lines = content.split('\n')
    status = None
    last_update = None

    in_target_exception = False
    for line in lines:
        if exception_marker in line:
            in_target_exception = True
        elif in_target_exception and line.startswith('**当前状态**:'):
            status = line.split(':')[1].strip()
        elif in_target_exception and '- ' in line and '状态：' in line:
            last_update = line.split('-')[1].strip().split('，')[0].strip()
        elif in_target_exception and line.startswith('---'):
            break

    return {'status': status, 'last_update': last_update}


def close_exception(exception_id, resolution_note):
    """
    关闭异常（标记为已解决）

    Args:
        exception_id: 异常ID
        resolution_note: 解决说明
    """
    update_exception_status(exception_id, '已解决', resolution_note)


def get_all_exceptions():
    """
    获取所有异常列表

    Returns:
        [{'id': 1, 'title': '标题', 'status': '状态', 'step': '步骤'}, ...]
    """
    exception_file = get_exception_file()

    if not exception_file.exists():
        return []

    with open(exception_file, 'r', encoding='utf-8') as f:
        content = f.read()

    exceptions = []
    lines = content.split('\n')

    current_exception = None
    for line in lines:
        if line.startswith('### 异常 #'):
            # 提取异常ID和标题
            parts = line.split(':')
            id_part = parts[0].replace('### 异常 #', '').strip()
            title = parts[1].strip() if len(parts) > 1 else ''
            current_exception = {'id': int(id_part), 'title': title}
        elif current_exception and line.startswith('**发现步骤**:'):
            current_exception['step'] = line.split(':')[1].strip()
        elif current_exception and line.startswith('**当前状态**:'):
            current_exception['status'] = line.split(':')[1].strip()
            exceptions.append(current_exception)
            current_exception = None

    return exceptions


# ==================== 状态总表管理 ====================

def get_status_table_file():
    """获取状态总表路径"""
    session_path = get_session_path()
    return session_path / '状态总表.md'


def init_status_table(session_id, shop_name, month):
    """
    初始化状态总表

    Args:
        session_id: 会话ID
        shop_name: 店铺名称
        month: 核算月份
    """
    timestamp = datetime.now().strftime('%Y-%m-%d %H:%M')
    status_file = get_status_table_file()

    content = f"""# Druid 状态总表

**会话ID**: {session_id}
**店铺**: {shop_name}
**核算月份**: {month}
**创建时间**: {timestamp}
**最后更新**: {timestamp}

---

## 执行状态

| Step | 状态 | 关键输出 | 异常 | 完成时间 |
|------|------|---------|------|---------|
| 01 | 未开始 | - | - | - |
| 02 | 未开始 | - | - | - |
| 03 | 未开始 | - | - | - |
| 04 | 未开始 | - | - | - |
| 05 | 未开始 | - | - | - |
| 06 | 未开始 | - | - | - |
| 07 | 未开始 | - | - | - |
| 08 | 未开始 | - | - | - |
| 09 | 未开始 | - | - | - |
| 10 | 未开始 | - | - | - |

---

## 关键数据汇总

### 收入数据
- 订单总数: -
- 确认收货打款金额: -
- 平台扣费: -
- 商家实收: -

### 成本数据
- 产品成本: -
- 物流成本: -
- 推广费用: -
- 人工成本: -

### 毛利数据
- 订单毛利: -

---

## 异常汇总

| 异常ID | 标题 | 状态 | 发现步骤 | 最后更新 |
|--------|------|------|---------|---------|

---

**Druid标注**: {get_timestamp()}|状态总表|初始化|{timestamp}
"""

    # 确保目录存在
    status_file.parent.mkdir(parents=True, exist_ok=True)

    with open(status_file, 'w', encoding='utf-8') as f:
        f.write(content)


def update_step_status(step, status, key_output, exception, completion_time):
    """
    更新步骤状态

    Args:
        step: 步骤编号 ('01', '02', ...)
        status: 状态 ('完成', '异常', '进行中')
        key_output: 关键输出
        exception: 异常描述（如 '#1:产品成本缺失(未解决)'）
        completion_time: 完成时间 ('HH:MM')
    """
    status_file = get_status_table_file()

    if not status_file.exists():
        raise FileNotFoundError(f"状态总表不存在: {status_file}")

    with open(status_file, 'r', encoding='utf-8') as f:
        content = f.read()

    # 更新最后更新时间
    timestamp = datetime.now().strftime('%Y-%m-%d %H:%M')
    content = content.replace('**最后更新**: ', f'**最后更新**: {timestamp}  \n**原最后更新**: ')

    # 更新步骤状态
    lines = content.split('\n')
    new_lines = []

    status_icon = '✅完成' if status == '完成' else '⚠️异常' if status == '异常' else '🔄进行中'
    exception_str = exception if exception else '无'

    for line in lines:
        if line.startswith(f'| {step} |'):
            new_lines.append(f'| {step} | {status_icon} | {key_output} | {exception_str} | {completion_time} |')
        else:
            new_lines.append(line)

    # 写回文件
    with open(status_file, 'w', encoding='utf-8') as f:
        f.write('\n'.join(new_lines))


def get_step_status(step):
    """
    查询单个步骤状态

    Args:
        step: 步骤编号

    Returns:
        {'status': '状态', 'key_output': '关键输出', 'exception': '异常', 'completion_time': '完成时间'}
    """
    status_file = get_status_table_file()

    if not status_file.exists():
        return None

    with open(status_file, 'r', encoding='utf-8') as f:
        content = f.read()

    lines = content.split('\n')
    for line in lines:
        if line.startswith(f'| {step} |'):
            parts = [p.strip() for p in line.split('|')]
            return {
                'status': parts[2],
                'key_output': parts[3],
                'exception': parts[4],
                'completion_time': parts[5]
            }

    return None


def get_all_status():
    """
    获取所有步骤状态

    Returns:
        完整的状态字典
    """
    status_file = get_status_table_file()

    if not status_file.exists():
        return None

    with open(status_file, 'r', encoding='utf-8') as f:
        content = f.read()

    # 解析状态总表
    # 这里简化实现，实际使用时需要完整解析
    return {'raw_content': content}


def update_key_data(data_type, value):
    """
    更新状态总表中的关键数据

    Args:
        data_type: 数据类型 ('revenue', 'product_cost', 'logistics_cost', 'promotion_cost', 'labor_cost')
        value: 数据字典，如 {'gmv': 100000, 'gsv': 90000, 'refund': 10000}
    """
    status_file = get_status_table_file()

    if not status_file.exists():
        raise FileNotFoundError(f"状态总表不存在: {status_file}")

    with open(status_file, 'r', encoding='utf-8') as f:
        content = f.read()

    # 更新最后更新时间
    timestamp = datetime.now().strftime('%Y-%m-%d %H:%M')

    # 根据数据类型更新对应的字段
    data_mapping = {
        'revenue': {
            '订单总数': value.get('order_count', '-'),
            '确认收货打款金额': value.get('gsv', '-'),
            '平台扣费': value.get('platform_fee', '-'),
            '商家实收': value.get('net_revenue', '-'),
        },
        'product_cost': {
            '产品成本': value.get('total', '-'),
        },
        'logistics_cost': {
            '物流成本': value.get('total', '-'),
        },
        'promotion_cost': {
            '推广费用': value.get('total', '-'),
        },
        'labor_cost': {
            '人工成本': value.get('total', '-'),
        },
    }

    if data_type in data_mapping:
        for field_name, field_value in data_mapping[data_type].items():
            # 替换字段值（格式为 "- 字段名: -" 或 "- 字段名: 旧值"）
            import re
            pattern = f"- {field_name}: .*"
            replacement = f"- {field_name}: {field_value}"
            content = re.sub(pattern, replacement, content)

    # 同步更新毛利数据
    if data_type in ('revenue', 'product_cost'):
        # 尝试计算毛利（如果收入和成本都已填充）
        try:
            import re
            revenue_match = re.search(r'- 商家实收: ([\d.]+)', content)
            cost_match = re.search(r'- 产品成本: ([\d.]+)', content)
            if revenue_match and cost_match:
                revenue = float(revenue_match.group(1))
                cost = float(cost_match.group(1))
                gross_profit = revenue - cost
                content = re.sub(r'- 订单毛利: .*', f'- 订单毛利: {gross_profit:.2f}', content)
        except (ValueError, AttributeError):
            pass

    with open(status_file, 'w', encoding='utf-8') as f:
        f.write(content)


# ==================== 心跳支持 ====================

def heartbeat_check(last_step):
    """
    心跳检查

    Args:
        last_step: 上一步骤编号

    Returns:
        {'status': 'ok'/'warning'/'error', 'message': '描述', 'unclosed_exceptions': [], 'missing_annotations': []}
    """
    # 检查上一步是否正确闭环
    step_status = get_step_status(last_step)

    if not step_status:
        return {
            'status': 'error',
            'message': f'Step{last_step} 状态未记录',
            'unclosed_exceptions': [],
            'missing_annotations': []
        }

    # 检查是否有未闭环的高优先级异常
    all_exceptions = get_all_exceptions()
    unclosed = [e for e in all_exceptions if e['status'] == '未解决' and e['step'] == f'Step{last_step}']

    if unclosed:
        return {
            'status': 'warning',
            'message': f'Step{last_step} 有未解决的异常',
            'unclosed_exceptions': unclosed,
            'missing_annotations': []
        }

    return {
        'status': 'ok',
        'message': f'Step{last_step} 已正确闭环',
        'unclosed_exceptions': [],
        'missing_annotations': []
    }


def get_current_context():
    """
    获取当前核算上下文（动态读取状态总表）

    Returns:
        完整的上下文字典
    """
    status_file = get_status_table_file()

    if not status_file.exists():
        return None

    with open(status_file, 'r', encoding='utf-8') as f:
        content = f.read()

    # 动态解析状态总表
    import re

    # 提取会话信息
    session_id = os.environ.get('DRUID_SESSION_ID', '')
    shop_match = re.search(r'\*\*店铺\*\*: (.+)', content)
    month_match = re.search(r'\*\*核算月份\*\*: (.+)', content)

    shop_name = shop_match.group(1).strip() if shop_match else '未知'
    month = month_match.group(1).strip() if month_match else '未知'

    # 解析各步骤状态
    completed_steps = []
    pending_steps = []
    current_step = None

    for step_num in ['01', '02', '03', '04', '05', '06', '07', '08', '09', '10']:
        step_status = get_step_status(step_num)
        if step_status:
            status_text = step_status.get('status', '未开始')
            if '完成' in status_text:
                completed_steps.append(step_num)
            elif '进行中' in status_text:
                current_step = step_num
            else:
                pending_steps.append(step_num)
        else:
            pending_steps.append(step_num)

    # 如果没有明确的进行中步骤，取 pending_steps 中最小的
    if not current_step and pending_steps:
        current_step = pending_steps[0]

    # 提取关键数据
    key_data = {}
    for field in ['订单总数', '确认收货打款金额', '商家实收', '产品成本', '物流成本', '推广费用', '人工成本', '订单毛利']:
        match = re.search(f'- {field}: (.+)', content)
        if match and match.group(1).strip() != '-':
            key_data[field] = match.group(1).strip()

    context = {
        'session_id': session_id,
        'shop_name': shop_name,
        'month': month,
        'current_step': current_step,
        'completed_steps': completed_steps,
        'pending_steps': pending_steps,
        'active_exceptions': get_all_exceptions(),
        'key_data': key_data
    }

    return context
