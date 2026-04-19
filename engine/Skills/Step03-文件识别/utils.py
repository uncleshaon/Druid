"""
Step 03: 文件识别与归类 - 工具函数
用途：建立会话文件夹、添加Druid标注列、粗扫描文件、文件归类
"""

import os
import shutil
import zipfile
import tempfile
import pandas as pd
from datetime import datetime


def scan_max_session_number(base_path, date_str):
    """扫描指定日期的最大序号"""
    existing = []
    if os.path.exists(base_path):
        for folder in os.listdir(base_path):
            if folder.startswith(date_str + "-"):
                try:
                    num = int(folder.split("-")[-1])
                    existing.append(num)
                except ValueError:
                    pass
    return max(existing) if existing else 0


def is_task_completed(folder_path):
    """
    判断会话文件夹中的任务是否已完成。

    检查逻辑（任一条件满足即视为已完成）：
    1. 存在明确的完成标记文件
    2. 存在业务结算单（任何格式：.md, .xlsx, .csv）
    3. Druid核算/ 下存在 Step10 开头的文件（表示已走到最后一步）
    """
    # 直接标记文件
    if os.path.exists(os.path.join(folder_path, "核算完成标记.txt")):
        return True

    # 业务结算单（支持多种格式）
    for ext in [".md", ".xlsx", ".csv"]:
        if os.path.exists(os.path.join(folder_path, f"业务结算单{ext}")):
            return True

    # Druid核算/ 下的 Step10 文件
    druid_folder = os.path.join(folder_path, "Druid核算")
    if os.path.exists(druid_folder):
        for f in os.listdir(druid_folder):
            if f.startswith("Step10"):
                return True

    return False


def create_session_folder(base_path):
    """
    创建会话文件夹，包含序号递增逻辑。

    ⚠️ 这是创建/获取会话文件夹的唯一入口。
    禁止在任何其他地方手动构造 LOG 路径或直接 os.makedirs。
    违反此规则会导致会话文件夹覆盖和数据丢失。

    逻辑：
    1. 扫描当日所有已存在的序号
    2. 始终创建 max+1（不续接旧文件夹，每个新窗口都是全新会话）
    3. 安全保护：确保目标序号不存在
    """
    today = datetime.now().strftime("%Y-%m-%d")
    max_num = scan_max_session_number(base_path, today)

    new_num = max_num + 1 if max_num > 0 else 1

    new_folder = os.path.join(base_path, f"{today}-{new_num}")

    # 安全检查：如果目标文件夹已存在（不应发生），持续递增直到找到空位
    while os.path.exists(new_folder):
        new_num += 1
        new_folder = os.path.join(base_path, f"{today}-{new_num}")

    os.makedirs(os.path.join(new_folder, "原始文件"))
    os.makedirs(os.path.join(new_folder, "Druid核算"))

    # 初始化异常文档
    init_exception_doc(new_folder)

    # 写入会话锁定标记，防止其他窗口误续接
    _write_session_lock(new_folder)

    return new_folder


def _is_empty_session(folder_path):
    """
    判断会话文件夹是否为空（刚创建、还没有放入任何用户文件）。
    只有空文件夹才允许被续接，防止抢占正在使用中的文件夹。
    """
    originals = os.path.join(folder_path, "原始文件")
    if os.path.exists(originals):
        files = [f for f in os.listdir(originals) if not f.startswith('.')]
        if len(files) > 0:
            return False  # 已有原始文件，说明有窗口在用
    # 检查是否有核算范围、粗扫描结论等核心文件
    core_files = ["粗扫描结论.md", "核算范围.md", "对话日志.md"]
    for cf in core_files:
        if os.path.exists(os.path.join(folder_path, cf)):
            return False  # 已有核心产出，不能续接
    return True


def _write_session_lock(folder_path):
    """写入会话锁定标记，记录创建时间，防止并发冲突"""
    lock_path = os.path.join(folder_path, ".session_lock")
    with open(lock_path, 'w', encoding='utf-8') as f:
        f.write(f"created: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        f.write(f"pid: {os.getpid()}\n")


def init_exception_doc(session_folder):
    """在会话文件夹中初始化异常文档.md"""
    exception_path = os.path.join(session_folder, "异常文档.md")
    if not os.path.exists(exception_path):
        timestamp = datetime.now().strftime('%Y-%m-%d %H:%M')
        session_id = os.path.basename(session_folder)
        content = f"""# 异常文档

**会话ID**: {session_id}
**创建时间**: {timestamp}

---

## 异常记录

"""
        with open(exception_path, 'w', encoding='utf-8') as f:
            f.write(content)


def move_files_to_originals(source_files, originals_folder):
    """将用户提供的文件移动（不是复制）到原始文件夹"""
    moved = []
    for src in source_files:
        dst = os.path.join(originals_folder, os.path.basename(src))
        shutil.move(src, dst)
        moved.append(dst)
    return moved


def set_readonly(folder_path):
    """将原始文件夹中的所有文件设为只读（chmod 444）"""
    for f in os.listdir(folder_path):
        fp = os.path.join(folder_path, f)
        if os.path.isfile(fp):
            os.chmod(fp, 0o444)


def _fix_id_columns_format(ws):
    """
    FD-9修复：对工作表中疑似ID列（订单号、运单号等）设置文本格式，防止科学计数法。
    遍历表头，识别含"订单"、"编号"、"单号"、"运单"、"商户"等关键词的列，
    将整列设为文本格式（number_format='@'），并将float型纯整数转为字符串。
    """
    from openpyxl.utils import get_column_letter
    if ws.max_row < 1:
        return
    # 识别需要文本格式的列（基于表头关键词）
    id_keywords = ['订单', '编号', '单号', '运单', '商户', '快递单', '售后编号',
                   '商品id', '商品编码', '商家编码', 'sku', '条形码', '物流单']
    id_col_indices = []
    for col_idx in range(1, ws.max_column + 1):
        header = ws.cell(row=1, column=col_idx).value
        if header and any(kw in str(header).lower() for kw in id_keywords):
            id_col_indices.append(col_idx)
    # 对ID列的所有单元格设置文本格式
    for col_idx in id_col_indices:
        for row_idx in range(1, ws.max_row + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.number_format = '@'
            # 将float型纯整数（如 1.23456789e+17）还原为字符串
            if isinstance(cell.value, float) and cell.value == int(cell.value):
                cell.value = str(int(cell.value))


def add_druid_column(file_path, output_path):
    """
    为表格文件添加Druid标注列（第一列）。
    FD-9修复：
    1. 无论输入是csv还是xlsx，统一输出xlsx格式
    2. 使用openpyxl直接操作，对ID列设置文本格式防止科学计数法
    3. CSV读取时对疑似ID列使用str类型
    """
    from openpyxl import Workbook
    import copy

    # 确保输出路径为xlsx
    if not output_path.endswith('.xlsx'):
        output_path = os.path.splitext(output_path)[0] + '.xlsx'

    if file_path.endswith('.csv'):
        # CSV输入 → xlsx输出
        df = None
        # 修复：增加gb18030编码支持
        for enc in ['utf-8-sig', 'utf-8', 'gb18030', 'gbk', 'gb2312']:
            try:
                # 先用str类型读取所有列，避免ID列被转为float
                df = pd.read_csv(file_path, encoding=enc, dtype=str)
                break
            except (UnicodeDecodeError, UnicodeError):
                continue
        if df is None:
            raise ValueError(f"无法读取CSV文件: {file_path}")
        df.insert(0, 'Druid标注', '')
        df.to_excel(output_path, index=False, engine='openpyxl')
        # 用openpyxl修正ID列格式
        from openpyxl import load_workbook
        wb = load_workbook(output_path)
        _fix_id_columns_format(wb.active)
        wb.save(output_path)

    elif file_path.endswith(('.xlsx', '.xls')):
        # Excel输入 → xlsx输出（用openpyxl操作）
        excel_file = pd.ExcelFile(file_path)
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            for sheet_name in excel_file.sheet_names:
                df = pd.read_excel(file_path, sheet_name=sheet_name, dtype=str)
                df.insert(0, 'Druid标注', '')
                df.to_excel(writer, sheet_name=sheet_name, index=False)
        # 用openpyxl修正每个sheet的ID列格式
        from openpyxl import load_workbook
        wb = load_workbook(output_path)
        for ws in wb.worksheets:
            _fix_id_columns_format(ws)
        wb.save(output_path)

    return output_path


def scan_file(file_path):
    """粗扫描文件，返回基本信息"""
    result = {
        "filename": os.path.basename(file_path),
        "size": os.path.getsize(file_path),
        "extension": os.path.splitext(file_path)[1].lower(),
        "sheets": []
    }

    try:
        if result["extension"] == '.csv':
            # 修复：增加gb18030编码支持，天猫货款CSV使用此编码
            for enc in ['utf-8-sig', 'utf-8', 'gb18030', 'gbk', 'gb2312']:
                try:
                    # FD-9修复：用dtype=str读取，防止ID列变为float64
                    df = pd.read_csv(file_path, encoding=enc, dtype=str)
                    result["sheets"].append({
                        "name": "Sheet1",
                        "rows": len(df),
                        "cols": len(df.columns),
                        "columns": list(df.columns)
                    })
                    break
                except (UnicodeDecodeError, UnicodeError):
                    continue
        elif result["extension"] in ('.xlsx', '.xls'):
            excel_file = pd.ExcelFile(file_path)
            for sheet_name in excel_file.sheet_names:
                # FD-9修复：用dtype=str读取，防止ID列变为float64
                df = pd.read_excel(file_path, sheet_name=sheet_name, nrows=5, dtype=str)
                full_df = pd.read_excel(file_path, sheet_name=sheet_name, dtype=str)
                result["sheets"].append({
                    "name": sheet_name,
                    "rows": len(full_df),
                    "cols": len(df.columns),
                    "columns": list(df.columns)
                })
    except Exception as e:
        result["error"] = str(e)

    return result


def extract_and_scan_zip(zip_path):
    """
    问题9：解压 .zip 文件到临时目录，对解压后的每个文件执行 scan_file + classify_file。
    返回 list of (file_info, category, category_name)
    """
    results = []
    with tempfile.TemporaryDirectory() as tmpdir:
        with zipfile.ZipFile(zip_path, 'r') as zf:
            zf.extractall(tmpdir)
        for fname in os.listdir(tmpdir):
            fpath = os.path.join(tmpdir, fname)
            if os.path.isfile(fpath) and fname.lower().endswith(('.xlsx', '.xls', '.csv')):
                info = scan_file(fpath)
                cat, cat_name = classify_file(info)
                results.append((info, cat, cat_name))
    return results


def classify_file(file_info):
    """
    文件归类为6大类（FD-9 修复版）：
    1-关于收入, 2-产品成本, 3-物流成本,
    4-市场营销推广成本, 5-人力资源成本, 6-其他和未识别
    """
    filename = file_info["filename"].lower()
    columns = []
    for sheet in file_info.get("sheets", []):
        columns.extend([col.lower() for col in sheet.get("columns", [])])
    col_text = " ".join(columns)

    # ============ 问题6：聚水潭文件优先归物流（最高优先级）============
    if "聚水潭" in filename:
        return 3, "物流成本"

    # ============ 组合判断规则（运单号+重量+金额 → 物流账单）============
    has_waybill_col = any(kw in col_text for kw in ["运单号", "运单", "快递单号", "物流单号"])
    has_weight_col = any(kw in col_text for kw in ["重量", "计费重", "件数", "实际重量"])
    has_amount_col = any(kw in col_text for kw in [
        "运费", "费用", "金额", "结算金额", "总费用", "应付金额",
        "续重费", "基础费", "首重费"
    ])
    if has_waybill_col and has_weight_col and has_amount_col:
        return 3, "物流成本"

    # ============ 类别3：物流成本（文件名判断）============
    logistics_company_keywords = [
        "圆通", "申通", "中通", "韵达", "邮政", "极兔", "顺丰",
        "德邦", "百世", "丰网", "ems", "京东物流", "菜鸟"
    ]
    # 问题4：移除"账单"，问题5：快递公司关键词已完整
    logistics_file_keywords = ["物流", "运费", "快递"]

    if any(kw in filename for kw in logistics_company_keywords):
        return 3, "物流成本"
    if any(kw in filename for kw in logistics_file_keywords):
        return 3, "物流成本"
    # ---- 防截胡：文件名明确属于收入/售后时，不走宽松物流规则 ----
    income_priority_keywords = [
        "订单", "交易", "收入", "结算", "资金", "明细", "售后",
        "exportorderlist", "orders_export", "pdd-mall-bill-detail"
    ]
    if has_waybill_col and (has_weight_col or has_amount_col):
        # 文件名含收入类关键词 → 跳过，留给后面的收入判断
        if not any(kw in filename for kw in income_priority_keywords):
            return 3, "物流成本"

    # ============ 类别1：关于收入 ============
    # 问题7：天猫结算收入类文件名关键词
    income_tmall_settlement_keywords = [
        "淘金币合作费用", "消费积分", "消费券合作费用补贴", "限时红包"
    ]
    # 问题1：补充英文关键词；问题2：移除"流水"
    # 修复：增加"part_1"(保证金流水)、"小额打款"、"保证金"
    income_file_keywords = [
        "订单", "交易", "收入", "结算", "资金", "明细",
        "exportorderlist", "orders_export", "pdd-mall-bill-detail", "售后",
        "part_1", "小额打款", "保证金"
    ]
    income_col_keywords = [
        "订单号", "买家", "实付", "应付", "买家应付", "买家实付",
        "确认收货打款", "商家实收"
    ]

    if any(kw in filename for kw in income_tmall_settlement_keywords):
        return 1, "关于收入"
    # 问题3：天猫货款收入报表（类目名文件名，靠列名识别）
    if "账单大类" in col_text and "打款时间" in col_text:
        return 1, "关于收入"
    if any(kw in filename for kw in income_file_keywords) \
       or any(kw in col_text for kw in income_col_keywords):
        return 1, "关于收入"

    # ============ 类别4：推广费用 ============
    # 问题7：天猫结算支出类文件名关键词归推广
    promo_tmall_settlement_keywords = [
        "品牌新享", "先用后付技术服务费", "基础软件服务费", "类目软件服务费",
        "营销托管软件服务费", "消费者体验提升计划服务费", "商家集运物流服务费",
        "淘特营销推广服务费", "返点积分"
    ]
    # 万相台报表：文件名含维度关键词（商品报表、计划报表等）且含"花费"列
    wanxiangtai_report_keywords = [
        '商品报表', '计划报表', '关键词报表', '单元报表',
        '创意报表', '人群报表', '地域报表', '内容报表',
        '营销场景报表', '权益报表',
    ]
    if any(kw in filename for kw in wanxiangtai_report_keywords) and '花费' in col_text:
        return 4, "市场营销推广成本"

    promo_file_keywords = ["推广", "营销", "广告", "直通车", "万相台", "服务费", "返点", "淘特"]
    promo_col_keywords = ["推广费", "点击", "展现", "roi", "花费", "消耗",
                          "点击量", "展现量", "转化"]

    if any(kw in filename for kw in promo_tmall_settlement_keywords):
        return 4, "市场营销推广成本"
    if any(kw in filename for kw in promo_file_keywords) \
       or any(kw in col_text for kw in promo_col_keywords):
        return 4, "市场营销推广成本"

    # ============ 类别2：产品成本 ============
    cost_file_keywords = ["成本", "采购", "进货", "库存", "编码成本", "商品编码"]
    cost_col_keywords = ["成本价", "采购价", "sku", "商品编码", "进货价", "商品名称"]
    if any(kw in filename for kw in cost_file_keywords) \
       or any(kw in col_text for kw in cost_col_keywords):
        return 2, "产品成本"

    # ============ 类别5：人力成本 ============
    hr_file_keywords = ["工资", "人力", "薪资", "人事", "工时"]
    hr_col_keywords = ["员工", "工资", "社保", "公积金", "薪资", "基本工资"]
    if any(kw in filename for kw in hr_file_keywords) \
       or any(kw in col_text for kw in hr_col_keywords):
        return 5, "人力资源成本"

    # ============ 类别6：其他 ============
    return 6, "其他和未识别"
