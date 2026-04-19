#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
物流报价体系 - 通用框架工具

本工具提供标准化的数据操作接口，不包含任何具体业务数据。
所有业务数据应从 data/ 目录下的JSON文件加载。

使用方法:
    python logistics_framework.py --help
"""

import json
import os
import math
from pathlib import Path
from typing import List, Dict, Any, Optional
from dataclasses import dataclass

# 基础路径
BASE_DIR = Path(__file__).parent.parent
DATA_DIR = BASE_DIR / "data"

def load_json(filepath: Path) -> Dict:
    """加载JSON文件"""
    if not filepath.exists():
        return {}
    with open(filepath, 'r', encoding='utf-8') as f:
        return json.load(f)

def save_json(filepath: Path, data: Dict):
    """保存JSON文件"""
    filepath.parent.mkdir(parents=True, exist_ok=True)
    with open(filepath, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

@dataclass
class Shipment:
    """发货记录数据类"""
    province: str
    weight: float
    count: int = 1
    
    def to_dict(self) -> Dict:
        return {
            "province": self.province,
            "weight": self.weight,
            "count": self.count
        }

class LogisticsFramework:
    """
    物流报价框架核心类
    
    提供标准化的数据加载、价格计算、对比等功能。
    所有业务数据从JSON文件动态加载，不包含硬编码数据。
    """
    
    def __init__(self):
        self.providers = {}
        self.price_records = {}
        self.provinces = {}
        self.templates = {}
        self._load_base_data()
    
    def _load_base_data(self):
        """加载基础数据文件"""
        # 加载标准省份表
        provinces_file = DATA_DIR / "zones" / "standard_provinces.json"
        data = load_json(provinces_file)
        self.provinces = {p["name"]: p for p in data.get("provinces", [])}
        
        # 加载计价模板
        templates_file = DATA_DIR / "price_templates.json"
        data = load_json(templates_file)
        self.templates = {t["id"]: t for t in data.get("templates", [])}
        
        # 加载物流商档案
        providers_file = DATA_DIR / "providers.json"
        data = load_json(providers_file)
        self.providers = {p["id"]: p for p in data.get("providers", [])}
        
        # 加载所有报价记录
        price_records_dir = DATA_DIR / "price_records"
        if price_records_dir.exists():
            for provider_dir in price_records_dir.iterdir():
                if provider_dir.is_dir():
                    provider_id = provider_dir.name
                    self.price_records[provider_id] = []
                    for price_file in provider_dir.glob("*.json"):
                        try:
                            self.price_records[provider_id].append(load_json(price_file))
                        except:
                            pass
    
    def normalize_province(self, province_name: str) -> Optional[str]:
        """
        标准化省份名称
        
        支持：全称、简称、别名映射
        
        Args:
            province_name: 输入的省份名称
            
        Returns:
            标准省份名称，无法识别返回None
        """
        if not province_name:
            return None
            
        # 清理输入
        name = province_name.strip().replace("省", "").replace("市", "")
        
        # 直接匹配
        if name in self.provinces:
            return name
        
        # 匹配别名
        for std_name, info in self.provinces.items():
            if name in info.get("alias", []):
                return std_name
            if name in std_name:
                return std_name
        
        return None
    
    def get_active_prices(self, provider_id: str) -> List[Dict]:
        """获取指定物流商的有效报价"""
        if provider_id not in self.price_records:
            return []
        
        return [
            p for p in self.price_records[provider_id]
            if p.get("status") == "active"
        ]
    
    def calculate_price(self, provider_id: str, shipment: Shipment) -> Dict:
        """
        计算单个发货记录的价格
        
        根据物流商的报价记录和计价模板计算价格
        
        Args:
            provider_id: 物流商ID
            shipment: 发货记录
            
        Returns:
            包含价格计算结果的字典
        """
        result = {
            "provider_id": provider_id,
            "shipment": shipment.to_dict(),
            "price": None,
            "breakdown": [],
            "notes": [],
            "errors": []
        }
        
        # 标准化省份
        normalized_province = self.normalize_province(shipment.province)
        if not normalized_province:
            result["errors"].append(f"无法识别的省份: {shipment.province}")
            return result
        
        result["normalized_province"] = normalized_province
        
        # 获取有效报价
        active_prices = self.get_active_prices(provider_id)
        if not active_prices:
            result["errors"].append(f"找不到有效的报价: {provider_id}")
            return result
        
        # 使用第一个有效报价（可按日期选择最新）
        price_record = active_prices[-1]
        
        # 查找对应的分区
        zone_price = None
        for zone in price_record.get("zone_prices", []):
            if normalized_province in zone.get("provinces", []):
                zone_price = zone
                break
        
        if not zone_price:
            result["errors"].append(f"该物流商不送达此省份: {shipment.province}")
            return result
        
        # 查找重量段
        weight_tier = None
        for tier in zone_price.get("weight_tiers", []):
            min_w = tier.get("weight_min", 0)
            max_w = tier.get("weight_max", float('inf'))
            if min_w <= shipment.weight <= max_w:
                weight_tier = tier
                break
        
        if not weight_tier:
            result["errors"].append(f"找不到对应重量段: {shipment.weight}kg")
            return result
        
        # 计算价格
        base_price = weight_tier.get("price", 0)
        calculation_method = weight_tier.get("calculation_method", "fixed")
        
        if calculation_method == "fixed":
            unit_price = base_price
        else:
            unit_price = base_price
        
        # 处理重量取整
        rounding = weight_tier.get("rounding_rules", {})
        rounding_method = rounding.get("default", "ceil")
        
        effective_weight = shipment.weight
        if rounding_method == "ceil":
            effective_weight = math.ceil(shipment.weight)
        elif rounding_method == "floor":
            effective_weight = math.floor(shipment.weight)
        elif rounding_method == "round":
            effective_weight = round(shipment.weight)
        
        # 应用例外规则
        for exception in rounding.get("exceptions", []):
            condition = exception.get("condition", "")
            # 简化处理，实际应该解析condition
            if "<=" in condition and "treat_as" in exception:
                try:
                    threshold = float(condition.split("<=")[1].strip())
                    if shipment.weight <= threshold:
                        effective_weight = exception["treat_as"]
                        result["notes"].append(f"应用取整例外: {exception.get('note', '')}")
                        break
                except:
                    pass
        
        # 计算总价
        total_price = unit_price * shipment.count
        
        result["price"] = round(total_price, 2)
        result["unit_price"] = unit_price
        result["effective_weight"] = effective_weight
        result["breakdown"] = [
            {
                "item": "基础运费",
                "zone": zone_price.get("zone_name", ""),
                "tier": weight_tier.get("tier_id", ""),
                "amount": unit_price,
                "weight": shipment.weight,
                "effective_weight": effective_weight
            }
        ]
        
        # 添加特殊规则说明
        if weight_tier.get("notes"):
            result["notes"].append(weight_tier["notes"])
        
        # 应用特殊规则
        for rule in price_record.get("special_rules", []):
            if rule.get("rule_type") == "audit_risk":
                result["warnings"] = result.get("warnings", [])
                result["warnings"].append(rule.get("description", ""))
        
        return result
    
    def compare_prices(self, shipments: List[Shipment], provider_ids: List[str] = None) -> Dict:
        """
        对比多个物流商的价格
        
        Args:
            shipments: 发货记录列表
            provider_ids: 要对比的物流商ID列表，None表示全部
            
        Returns:
            对比结果，包含各物流商总成本
        """
        if provider_ids is None:
            provider_ids = list(self.providers.keys())
        
        results = []
        
        for provider_id in provider_ids:
            provider = self.providers.get(provider_id, {})
            provider_name = provider.get("name", provider_id)
            
            total_cost = 0
            breakdown = []
            errors = []
            warnings = []
            
            for shipment in shipments:
                calc_result = self.calculate_price(provider_id, shipment)
                
                if calc_result.get("errors"):
                    errors.extend(calc_result["errors"])
                    continue
                
                cost = calc_result.get("price") or 0
                total_cost += cost
                
                item = {
                    "province": shipment.province,
                    "weight": shipment.weight,
                    "count": shipment.count,
                    "unit_price": calc_result.get("unit_price"),
                    "cost": cost
                }
                if calc_result.get("notes"):
                    item["notes"] = calc_result["notes"]
                breakdown.append(item)
                
                if calc_result.get("warnings"):
                    warnings.extend(calc_result["warnings"])
            
            results.append({
                "provider_id": provider_id,
                "provider_name": provider_name,
                "total_cost": round(total_cost, 2),
                "breakdown": breakdown,
                "errors": errors,
                "warnings": warnings
            })
        
        # 排序：按总成本升序
        results.sort(key=lambda x: x["total_cost"])
        
        return {
            "shipments": [s.to_dict() for s in shipments],
            "comparison": results,
            "recommendation": results[0] if results else None
        }
    
    def create_provider(self, provider_data: Dict) -> str:
        """
        创建新的物流商档案
        
        Args:
            provider_data: 物流商数据
            
        Returns:
            物流商ID
        """
        provider_id = provider_data.get("id")
        if not provider_id:
            raise ValueError("provider_data must contain 'id'")
        
        # 更新内存
        self.providers[provider_id] = provider_data
        
        # 保存到文件
        providers_file = DATA_DIR / "providers.json"
        existing = load_json(providers_file)
        providers = existing.get("providers", [])
        
        # 更新或添加
        existing_idx = None
        for i, p in enumerate(providers):
            if p.get("id") == provider_id:
                existing_idx = i
                break
        
        if existing_idx is not None:
            providers[existing_idx] = provider_data
        else:
            providers.append(provider_data)
        
        existing["providers"] = providers
        save_json(providers_file, existing)
        
        return provider_id
    
    def create_price_record(self, provider_id: str, price_data: Dict) -> str:
        """
        创建新的报价记录
        
        Args:
            provider_id: 物流商ID
            price_data: 报价数据
            
        Returns:
            保存的文件路径
        """
        # 确保物流商目录存在
        save_dir = DATA_DIR / "price_records" / provider_id
        save_dir.mkdir(parents=True, exist_ok=True)
        
        # 生成文件名
        price_id = price_data.get("price_id", f"{provider_id}_{price_data.get('effective_date', 'unknown')}")
        
        filepath = save_dir / f"{price_id}.json"
        save_json(filepath, price_data)
        
        # 更新内存
        if provider_id not in self.price_records:
            self.price_records[provider_id] = []
        self.price_records[provider_id].append(price_data)
        
        return str(filepath)

def main():
    """命令行入口"""
    import argparse
    
    parser = argparse.ArgumentParser(
        description="物流报价体系框架工具",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  # 列出所有物流商
  python logistics_framework.py --list-providers
  
  # 计算单个订单价格
  python logistics_framework.py --calc --provider {物流商ID} --province 河北 --weight 2.5
  
  # 对比多个物流商
  python logistics_framework.py --compare --shipment 河北 2.5 --shipment 江苏 4.0
        """
    )
    
    parser.add_argument("--list-providers", action="store_true", help="列出所有物流商")
    parser.add_argument("--list-provinces", action="store_true", help="列出标准省份表")
    parser.add_argument("--calc", action="store_true", help="计算价格")
    parser.add_argument("--compare", action="store_true", help="对比价格")
    parser.add_argument("--provider", help="物流商ID")
    parser.add_argument("--province", help="省份")
    parser.add_argument("--weight", type=float, help="重量(kg)")
    parser.add_argument("--count", type=int, default=1, help="数量")
    parser.add_argument("--shipment", nargs=2, metavar=("PROVINCE", "WEIGHT"), 
                        action="append", help="发货记录: 省份 重量")
    
    args = parser.parse_args()
    
    framework = LogisticsFramework()
    
    if args.list_providers:
        print(json.dumps(framework.providers, ensure_ascii=False, indent=2))
    
    elif args.list_provinces:
        print(json.dumps(framework.provinces, ensure_ascii=False, indent=2))
    
    elif args.calc and args.provider and args.province and args.weight:
        shipment = Shipment(province=args.province, weight=args.weight, count=args.count)
        result = framework.calculate_price(args.provider, shipment)
        print(json.dumps(result, ensure_ascii=False, indent=2))
    
    elif args.compare:
        shipments = []
        for s in args.shipment or []:
            shipments.append(Shipment(province=s[0], weight=float(s[1])))
        
        result = framework.compare_prices(shipments)
        print(json.dumps(result, ensure_ascii=False, indent=2))
    
    else:
        parser.print_help()

if __name__ == "__main__":
    main()
