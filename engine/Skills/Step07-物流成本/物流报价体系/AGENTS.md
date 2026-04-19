# 物流报价体系 - Agent 通用框架指南

> **版本**: v1.0  
> **类型**: 通用框架（Framework）  
> **适用范围**: 任何需要管理物流报价、进行价格对比和结算对账的场景

---

## 1. 框架概述

本框架定义了一套标准化的数据结构和处理流程，使任何 Agent 能够：
- 从任意来源（对话、图片、Excel、PDF）提取报价信息
- 标准化存储物流价格数据
- 对比不同物流商的价格
- 进行结算对账

**核心原则**:
- 数据与业务分离：框架只定义结构，具体数据由用户提供
- 省份为最细粒度：所有分区映射到标准31省
- JSON为核心格式：便于 Agent 读写和处理

---

## 2. 数据模型定义

### 2.1 物流服务商 (Provider)

**用途**: 定义一个物流服务提供方的基本信息

```json
{
  "id": "{company}_{branch}",           // 唯一标识：公司_网点，如 yuantong_qingxu
  "name": "string",                      // 网点名称，如 "地区A圆通"
  "company": "string",                   // 所属公司，如 "圆通速递"
  "type": "string",                      // 网点类型：直营/加盟/代理
  
  "location": {
    "province": "string",                // 省份
    "city": "string",                    // 城市
    "district": "string",                // 区县（可选）
    "pickup_location": "string"          // 取货地点/仓库
  },
  
  "contact": {
    "person": "string",                  // 联系人
    "phone": "string",                   // 电话
    "wechat": "string"                   // 微信
  },
  
  "account_info": {
    "account_type": "string",            // 公司账户/个人账户
    "status": "string",                  // 已开户/待开户/已关闭
    "required_docs": ["string"]          // 开户所需材料清单
  },
  
  "business_terms": {
    "min_daily_volume": number,          // 最低日单量要求（可选）
    "settlement_cycle": "string",        // 结算周期：月结/周结/现结
    "payment_terms": "string"            // 付款条件
  },
  
  "metadata": {
    "created_at": "YYYY-MM-DD",
    "updated_at": "YYYY-MM-DD",
    "status": "active/inactive/pending",
    "notes": "string"
  }
}
```

**存储位置**: `data/providers.json`

---

### 2.2 报价记录 (Price Record)

**用途**: 记录某个物流商在特定时间的价格方案

```json
{
  "price_id": "string",                  // 唯一标识：{provider}_{生效日期}_{版本}
  "provider_id": "string",               // 关联的物流商ID
  "price_version": "string",             // 版本号，如 "2024-01"
  "effective_date": "YYYY-MM-DD",        // 生效日期
  "expiry_date": "YYYY-MM-DD|null",      // 失效日期，null表示长期有效
  "status": "active/inactive/expired",   // 状态
  
  "template_id": "string",               // 使用的计价模板（见2.3）
  "description": "string",               // 价格方案描述
  
  // 核心：分区价格表
  "zone_prices": [
    {
      "zone_id": "string",               // 分区标识
      "zone_name": "string",             // 分区名称（便于人阅读）
      "provinces": ["string"],           // 包含的省份列表（标准名称）
      
      "weight_tiers": [                  // 重量段价格
        {
          "tier_id": "string",           // 段标识
          "weight_min": number,          // 最小重量（kg）
          "weight_max": number,          // 最大重量（kg）
          "unit": "kg",
          "price": number,               // 价格（元）
          "calculation_method": "fixed|per_kg",  // fixed固定价 / per_kg每公斤
          "notes": "string"              // 特殊说明
        }
      ]
    }
  ],
  
  // 特殊规则
  "special_rules": [
    {
      "rule_type": "string",             // 规则类型标识
      "description": "string",           // 规则描述
      "config": {}                       // 规则配置（根据类型自定义结构）
    }
  ],
  
  // 报价来源追溯
  "source": {
    "type": "conversation|excel|pdf|image|api",
    "date": "YYYY-MM-DD",
    "contact": "string",                 // 报价联系人
    "channel": "string",                 // 渠道：微信/电话/邮件等
    "reference_file": "string",          // 原始文件路径（可选）
    "raw_content": "string"              // 原始报价内容（可选）
  },
  
  "created_by": "string",                // 创建者
  "created_at": "YYYY-MM-DD",
  "notes": "string"
}
```

**存储位置**: `data/price_records/{provider_id}/{price_id}.json`

---

### 2.3 计价模板 (Price Template)

**用途**: 定义不同计价方式的计算逻辑

```json
{
  "templates": [
    {
      "id": "tiered_by_weight",
      "name": "阶梯重量计价",
      "description": "按重量段划分，每段一个固定价格",
      "calculation_logic": "根据实际重量找到对应重量段，返回该段固定价格",
      "params": {
        "weight_ranges": [{"min": number, "max": number, "unit": "kg"}]
      }
    },
    {
      "id": "first_additional",
      "name": "首重续重计价",
      "description": "首重价格 + 续重每公斤价格",
      "calculation_logic": "首重价 + (向上取整(实际重量) - 首重) × 续重单价",
      "params": {
        "first_weight": {"type": "number", "default": 1, "unit": "kg"},
        "first_weight_price": "number",
        "additional_price_per_kg": "number"
      }
    },
    {
      "id": "pure_weight",
      "name": "纯重量计价",
      "description": "每公斤统一价格",
      "calculation_logic": "取整(实际重量, 取整单位) × 每公斤价格",
      "params": {
        "price_per_kg": "number",
        "rounding_method": {"type": "enum", "values": ["ceil", "floor", "round"]},
        "rounding_unit": {"type": "number", "default": 1, "unit": "kg"}
      }
    }
  ]
}
```

**存储位置**: `data/price_templates.json`

---

### 2.4 标准省份表

**用途**: 统一所有物流商的省份命名

```json
{
  "version": "1.0",
  "provinces": [
    {"code": "11", "name": "北京", "region": "华北", "alias": ["京"]},
    {"code": "12", "name": "天津", "region": "华北", "alias": ["津"]},
    {"code": "13", "name": "河北", "region": "华北", "alias": ["冀"]},
    // ... 完整31省
  ]
}
```

**存储位置**: `data/zones/standard_provinces.json`

---

## 3. Agent 处理流程

### 3.1 从对话提取报价

**输入**: 用户与物流商的对话文本
**输出**: 标准化的报价记录JSON

**处理步骤**:
1. **识别物流商信息**
   - 公司名称（圆通、申通、邮政等）
   - 网点/地区（地区A、地区B、地区C等）
   - 联系人信息

2. **提取价格结构**
   - 重量段划分（如 0-3kg, 3-5kg）
   - 省份分组（如 "京津冀鲁豫晋"）
   - 每组对应的价格

3. **标准化省份**
   - 将物流商的省份分组映射到标准31省
   - 处理简称/别名（如 "冀" → "河北"）

4. **识别特殊规则**
   - 重量取整规则（向上取整、1.1kg按1kg等）
   - 最低单量要求
   - 附加费用说明

5. **生成报价记录**
   - 按照2.2的Schema生成JSON
   - 保存到 `data/price_records/{provider_id}/`

---

### 3.2 从图片提取报价

**输入**: 报价单图片
**输出**: 标准化的报价记录JSON

**处理步骤**:
1. OCR识别图片中的文字
2. 解析表格结构（重量段 × 省份/区域）
3. 提取价格数字
4. 按照3.1的步骤3-5处理

---

### 3.3 从Excel账单提取信息

**输入**: 物流商提供的账单Excel
**输出**: 解析后的账单数据 + 可选的对账分析

**处理步骤**:
1. **读取Excel**
   - 识别表头（运单号、重量、省份、金额等）
   - 解析每一行数据

2. **字段映射**
   - 将物流商的字段名映射到标准字段
   - 常见字段：运单号、揽收时间、重量（计费/结算）、省份、金额

3. **标准化数据**
   - 省份名称标准化
   - 重量单位统一（kg）
   - 金额格式统一

4. **输出**
   - 保存为JSON或CSV便于后续处理
   - 可选：根据已有报价进行对账

---

### 3.4 价格对比

**输入**: 
- 发货数据列表（省份 + 重量 + 数量）
- 可选：指定对比的物流商列表

**输出**: 各物流商的总成本对比

**处理步骤**:
1. 加载所有 active 状态的报价
2. 对于每个发货记录：
   - 找到该省份对应的分区
   - 根据重量找到对应的价格段
   - 应用特殊规则（取整、附加费等）
   - 计算单价 × 数量
3. 汇总每个物流商的总成本
4. 排序并输出推荐

---

### 3.5 结算对账

**输入**: 
- 物流商账单（Excel）
- 该物流商的报价记录

**输出**: 对账结果（一致项、差异项、异常分析）

**处理步骤**:
1. 解析账单Excel（见3.3）
2. 根据报价规则计算"应该付多少"
3. 对比实际账单金额
4. 标记差异：
   - 正常差异（在容差范围内）
   - 需核实差异（超出容差）
5. 分析可能原因（跳称、附加费未计入、价格变动等）

---

## 4. 文件命名规范

### 4.1 报价文件
```
data/price_records/{provider_id}/{price_id}.json

price_id 格式: {provider_id}_{生效日期}_{版本描述}
示例: yuantong_qingxu_202401_tiered_v2
```

### 4.2 账单文件（原始）
```
data/bills/{provider_id}/{账期}_原始.xlsx
示例: yuantong_qingxu/202401_原始.xlsx
```

### 4.3 对账结果
```
data/reconciliation/{账期}_{provider_id}_对账结果.json
示例: 202401_yuantong_qingxu_对账结果.json
```

---

## 5. 扩展机制

### 5.1 添加新的特殊规则类型

在 `price_record.special_rules` 中可以自定义规则类型：

```json
{
  "rule_type": "custom_rule_name",
  "description": "规则描述",
  "config": {
    // 自定义配置结构
  }
}
```

### 5.2 添加新的计价模板

在 `price_templates.json` 中添加新模板，需要定义：
- `id` - 唯一标识
- `calculation_logic` - 计算逻辑说明（供Agent实现）
- `params` - 需要的参数

### 5.3 结算规则迭代

结算规则是持续迭代的，建议在 `data/rules/` 目录下：
- 每类费用一个JSON文件
- 记录规则的识别特征（如列名关键词、金额特征）
- 记录计算方法

---

## 6. 示例工作流

### 场景1: 录入新报价
```
用户: 今天谈了个新价格，邮政给我3kg内河北2.6元...

Agent:
1. 从对话提取：物流商=地区C邮政，重量段=3kg，省份组=[河北,河南...]，价格=2.6
2. 创建 provider 记录（如果不存在）
3. 创建 price_record JSON
4. 保存到 data/price_records/youzheng_xingtai/
5. 返回：已录入，ID=youzheng_xingtai_202402_3kg
```

### 场景2: 对比价格
```
用户: 帮我看看这批货走哪家便宜？河北200单2.5kg，江苏100单4kg

Agent:
1. 构建 shipment 列表
2. 加载所有 active 报价
3. 计算每个物流商的成本
4. 返回：邮政¥800，极兔¥950，推荐邮政
```

### 场景3: 对账
```
用户: 这是圆通1月账单，帮我核对一下

Agent:
1. 解析Excel账单
2. 加载圆通最新报价
3. 逐行计算预期金额
4. 对比标记差异
5. 输出：共1000单，差异50元，3单需核实
```

---

## 7. 实施建议

### 7.1 初始化步骤
1. 创建标准省份表（使用模板）
2. 定义已有的物流商档案
3. 录入现有报价（从对话/Excel/图片）
4. 建立定期更新机制

### 7.2 数据同步
- 主数据存储为JSON（Agent友好）
- 可导出为Excel（人类阅读）
- 可选：同步到飞书/Notion/NocoDB

### 7.3 持续维护
- 新报价录入时标记来源和日期
- 定期清理 expired 的报价
- 结算规则随业务场景逐步补充

---

## 附录

### A. 省份标准名称列表
```
北京、天津、河北、山西、内蒙古
辽宁、吉林、黑龙江
上海、江苏、浙江、安徽、福建、江西、山东
河南、湖北、湖南
广东、广西、海南
重庆、四川、贵州、云南、西藏
陕西、甘肃、青海、宁夏、新疆
```

### B. 常见特殊规则类型
| 规则类型 | 说明 | 示例 |
|---------|------|------|
| weight_rounding | 重量取整 | 向上取整、1.1kg按1kg |
| audit_risk | 稽核风险 | 3.2kg按3kg有风险 |
| volume_requirement | 单量要求 | 最低500单/天 |
| province_surcharge | 省份加收 | 广东+0.2元 |
| seasonal_surcharge | 季节加收 | 冬季补贴 |
| time_surcharge | 时段加收 | 特定日期加收 |

### C. 常见结算项类型
- BASE: 基础运费
- JUMP: 跳称调整
- RETURN: 退改件
- SHORT: 短驳费
- CLAIM: 赔付
- SURCHARGE_*: 各类附加费
