# 物流报价体系框架

一套通用的、可扩展的物流报价管理框架，支持从任意来源（对话、图片、Excel）提取报价信息，并进行标准化存储、价格对比和结算对账。

## 框架特点

- **通用性强**：不绑定任何具体业务数据，纯框架定义
- **标准化**：以31省为统一粒度，所有分区映射到标准省份
- **Agent友好**：JSON为核心格式，易于程序处理
- **可扩展**：支持自定义计价模板和特殊规则

## 目录结构

```
物流报价体系/
├── AGENTS.md              # 核心框架文档（必读）
├── README.md              # 本文档
├── tools/
│   └── logistics_framework.py  # 核心工具类
├── data/
│   ├── providers.json     # 物流商档案（初始为空）
│   ├── price_templates.json   # 计价模板定义
│   ├── price_records/     # 报价记录（按物流商分目录）
│   ├── zones/
│   │   └── standard_provinces.json  # 标准31省表
│   ├── shipments/         # 发货数据
│   ├── bills/             # 原始账单
│   ├── reconciliation/    # 对账结果
│   └── rules/             # 结算规则
└── examples/              # 示例模板
    ├── provider_template.json
    ├── price_record_template.json
    └── shipment_data_template.json
```

## 快速开始

### 1. 添加物流商

复制模板并填写：

```bash
cp examples/provider_template.json data/providers/yingda_beijing.json
# 编辑填写具体信息
```

然后添加到主档案：

```python
from tools.logistics_framework import LogisticsFramework

framework = LogisticsFramework()

provider = {
    "id": "yingda_beijing",
    "name": "北京韵达",
    "company": "韵达快递",
    # ... 其他字段
}

framework.create_provider(provider)
```

### 2. 录入报价

从对话中提取信息后，创建报价记录：

```python
price_data = {
    "price_id": "yingda_beijing_202401_tiered",
    "provider_id": "yingda_beijing",
    "template_id": "tiered_by_weight",
    "effective_date": "2024-01-01",
    "zone_prices": [
        {
            "zone_id": "zone_1",
            "zone_name": "京津冀",
            "provinces": ["北京", "天津", "河北"],
            "weight_tiers": [
                {"weight_min": 0, "weight_max": 3, "price": 2.5, "calculation_method": "fixed"}
            ]
        }
    ]
    # ... 其他字段
}

framework.create_price_record("yingda_beijing", price_data)
```

### 3. 价格对比

```python
from tools.logistics_framework import Shipment

shipments = [
    Shipment(province="河北", weight=2.5, count=100),
    Shipment(province="江苏", weight=4.0, count=50),
]

result = framework.compare_prices(shipments)
print(result)
```

### 4. 命令行工具

```bash
# 列出所有物流商
python tools/logistics_framework.py --list-providers

# 列出标准省份
python tools/logistics_framework.py --list-provinces

# 计算价格
python tools/logistics_framework.py --calc --provider yingda_beijing --province 河北 --weight 2.5

# 对比价格
python tools/logistics_framework.py --compare --shipment 河北 2.5 --shipment 江苏 4.0
```

## 核心概念

### 物流商 (Provider)

一个物流服务提供方，唯一标识为 `{company}_{branch}`。

### 报价记录 (Price Record)

某个物流商在特定时间段的价格方案，核心是 `zone_prices` 分区价格表。

### 分区价格 (Zone Price)

将一组省份归为一个路向，定义该路向下各重量段的价格。

### 计价模板 (Price Template)

定义如何计算价格的公式，支持：
- 阶梯重量计价
- 首重续重计价
- 纯重量计价
- 混合计价

### 特殊规则 (Special Rules)

报价中的例外情况，如：
- 重量取整规则
- 最低单量要求
- 稽核风险提示
- 各类附加费

## 工作流程

### 录入新报价

1. **从来源提取**：解析对话/图片/Excel中的价格信息
2. **标准化省份**：将物流商的省份分组映射到标准31省
3. **构建JSON**：按照 price_record_template.json 的格式组织数据
4. **保存记录**：保存到 `data/price_records/{provider_id}/`

### 价格对比

1. 准备发货数据（省份 + 重量 + 数量）
2. 加载所有有效的报价记录
3. 对每个发货记录，找到对应的分区和重量段价格
4. 汇总各物流商的总成本
5. 输出对比结果和推荐

### 结算对账

1. 解析物流商账单Excel
2. 根据该物流商的报价计算预期金额
3. 逐行对比，标记差异
4. 分析差异原因（跳称、附加费、价格变动等）
5. 生成对账报告

## 扩展指南

### 添加新的计价模板

在 `data/price_templates.json` 中添加：

```json
{
  "id": "new_template",
  "name": "新计价方式",
  "description": "描述",
  "calculation_logic": "计算逻辑说明",
  "params": {...}
}
```

### 添加新的特殊规则类型

在报价记录的 `special_rules` 中添加：

```json
{
  "rule_type": "custom_rule",
  "description": "规则描述",
  "config": {
    // 自定义配置
  }
}
```

### 添加新的结算费用类型

在 `data/rules/` 下创建新的费用类型定义。

## 数据迁移

框架数据可以导出为其他格式：

- **Excel**: 便于人类阅读和批量编辑
- **飞书多维表格**: 便于团队协作
- **Notion/Obsidian**: 便于知识管理
- **NocoDB**: 便于数据库化管理

导出脚本可自行编写，遵循本框架的JSON Schema即可。

## 注意事项

1. **省份标准化**：所有省份名称必须映射到 `standard_provinces.json` 中的标准名称
2. **ID唯一性**：物流商ID和报价ID必须唯一
3. **状态管理**：过期报价及时标记为 `expired`
4. **来源追溯**：建议记录报价的来源（对话/图片/文件）

## 参考文档

- [AGENTS.md](AGENTS.md) - 完整的框架文档和数据模型定义
- [examples/](examples/) - 各种模板文件

## 许可证

MIT License - 可自由使用和修改
