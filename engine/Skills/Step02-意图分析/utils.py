"""
Step 02: 意图分析 - 工具函数
用途：解析用户意图，识别平台、店铺、时间范围，收集文件列表
"""

import os
import json
import re
from datetime import datetime


PLATFORM_KEYWORDS = {
    "天猫": ["天猫", "tmall", "订单明细"],
    "拼多多": ["拼多多", "pdd", "店铺B"],
    "抖音": ["抖音", "douyin"],
    "淘宝": ["淘宝", "taobao"],
    "京东": ["京东", "jd"],
}


def parse_user_intent(user_message):
    """解析用户意图，提取平台、时间范围等信息"""
    intent = {
        "platform": [],
        "shop": [],
        "period": None,
        "files_provided": []
    }

    # 识别平台
    for platform, keywords in PLATFORM_KEYWORDS.items():
        if any(kw in user_message for kw in keywords):
            intent["platform"].append(platform)

    # 识别时间范围
    year_month = re.search(r'(\d{4})年(\d{1,2})月', user_message)
    month_only = re.search(r'(\d{1,2})月', user_message)

    if year_month:
        intent["period"] = f"{year_month.group(1)}-{year_month.group(2).zfill(2)}"
    elif month_only:
        current_year = datetime.now().year
        intent["period"] = f"{current_year}-{month_only.group(1).zfill(2)}"

    return intent


def collect_files_from_path(path):
    """从指定路径收集数据文件（xlsx/xls/csv/zip）"""
    supported_ext = ('.xlsx', '.xls', '.csv', '.zip')
    files = []
    if os.path.isdir(path):
        for root, dirs, filenames in os.walk(path):
            for filename in filenames:
                if filename.endswith(supported_ext) and not filename.startswith('~$'):
                    files.append(os.path.join(root, filename))
    elif os.path.isfile(path):
        files.append(path)
    return files


def save_intent_record(intent, output_path):
    """保存用户意图记录为JSON"""
    record = {
        "session_start": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "user_intent": intent
    }
    with open(output_path, 'w', encoding='utf-8') as f:
        json.dump(record, f, ensure_ascii=False, indent=2)
