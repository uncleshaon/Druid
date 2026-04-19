# Druid v0.1

电商业务数据核算系统 — AI Agent 驱动的自动化核算工具。

## 目录结构

```
Druid-v0.1/
├── engine/          # 系统核心（版本控制）
│   ├── Druid主文档.md
│   ├── 启动指南.md
│   ├── 订单类型编码规范.md
│   ├── Skills/      # 10步骤核算流程 + DruidAnnotation
│   ├── VERSION
│   └── CHANGELOG.md
│
├── workspace/       # 用户工作区（不纳入版本控制）
│   ├── LOG/
│   └── user-config.md
│
├── .gitignore
└── README.md
```

## 快速开始

1. 阅读 `engine/启动指南.md`
2. 根据 `workspace/user-config.md` 模板配置你的店铺信息
3. 将核算所需的原始数据文件准备好
4. 启动 Druid Agent，按启动指南中的提示词开始核算

## 版本信息

- 当前版本: v0.1
- 基于: FD-9（分段式构建第9段）
- 核算流程: 10步骤（环境检查 → 结算汇总）
