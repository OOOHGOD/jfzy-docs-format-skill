# jfzy-docs-format

> 一套面向 WorkBuddy 的「金颂财务文档」技能包：**采购预算清单 / 借支审批单 / 付款审批表** 三合一。
> 把公司财务单据的格式规范、母版填值流程和踩坑记录全部固化成一个可复用的 Skill。

## 能做什么

| 需求 | 走哪条 | 产出 |
|---|---|---|
| 采购清单 / 采购预算 / 设备采购单 | 功能① 采购预算清单（docx 自建版式） | 排好版的 `.docx` + `.pdf` |
| 自己垫钱，之后凭票冲账 | 功能② XM-HR-015 借支审批单 | 母版填值 `.xlsx` + `.pdf` |
| 对外付款 / 报销（非合同 / 合同） | 功能③ XM-HR-014 / XM-HR-019 付款审批表 | 母版填值 `.xlsx` + `.pdf` |

- **采购清单**：四段式骨架（项目信息卡 → 采购明细清单 → 分类汇总 → 费用口径说明 → 采购要求与验收标准），A4 / 微软雅黑 + Calibri / 品牌绿 `#0F6E56` / 斑马纹 / 合计行底纹，附一键生成与 28 项合规校验脚本。
- **借支 / 付款**：复制公司财务母版副本 → 本地 Office 编辑通道填值（上下两联同步）→ 导出 A4 单页 PDF → 关键词点名验证（新值 × 联数、旧值 = 0）。含字段坐标表与全部踩坑记录。

## 目录结构

```
jfzy-docs-format-skill/
├── SKILL.md                     # 主入口：功能路由 + 采购清单完整规范 + 通用规则
├── references/
│   ├── format-spec.md           # 采购清单全部 OOXML 数值（像素级版式）
│   ├── writing-rules.md         # 金额 / 文案口径规则
│   └── office-forms.md          # XM-HR-014/015/019 字段坐标、填值流程、踩坑总表
├── scripts/
│   ├── build_purchase_list.py   # JSON → docx 一键生成（含金额勾稽）
│   └── check_purchase_list.py   # 28 项合规校验器
└── examples/
    ├── ai_workstation.json      # 样例：AI 开发工作站主机采购清单
    └── website_project.json     # 样例：官网建设项目采购清单
```

## 安装

把整个文件夹放进 WorkBuddy 技能目录（本机用户目录下的 `.workbuddy\skills\`），重启 WorkBuddy 生效。

对话里出现「采购清单 / 采购预算 / 借支 / 付款审批 / XM-HR-015」等触发词时自动加载。

## 快速开始（采购清单）

```bash
# 1. 写一份 JSON（结构见 examples/ai_workstation.json）
# 2. 生成 docx（脚本内自动做金额勾稽）
python scripts/build_purchase_list.py --input my_list.json --output 采购预算清单.docx

# 3. 校验 28 项格式与文案口径
python scripts/check_purchase_list.py 采购预算清单.docx

# 4. 转 PDF（Windows 可用 Word COM）
```

依赖：`python-docx`（生成 / 校验）、Word 或 LibreOffice（转 PDF）。

## 借支 / 付款表单流程（摘要）

完整流程见 `references/office-forms.md`，核心只有三条：

1. **只填复印件**：母版原件锁抽屉，每次 `cp` 副本填值，先解除只读。
2. **上下两联同步**：借支单为一页两联，同一字段两处都要写。
3. **审批栏全部留白**：部门负责人 / 财务 / 总经理 / 董事签字是手写地盘，机器不代签。

关键坑（详见 references）：

- COM 残留的无窗口 WORD / EXCEL 进程会锁文件，覆盖保存报 `PermissionError`；清理前先看 `MainWindowTitle`，别杀用户自己开着的窗口。
- 母版合并单元格默认不开自动换行，长文本（职务 / 事由 / 备注）会被相邻格裁掉。
- 单 sheet 副本每次重开后 `sheet_id` 会变，必须重新查询。
- `.xls` 母版可能带上一任填表人的真实数据，必须逐格覆盖并全文扫描确认。
- 收款账号缺失写「待填」，**绝不编造**。

## 设计原则

- 金额三处一致：明细 = 小计 = 总额，`¥19,668` 格式、千分位逗号。
- 数字与中文之间加半角空格：`1 台`、`5 个工作日`。
- 价格未定写 `—` 不写 `0`；真实免费项写 `¥0` 并注明来源。
- 采购渠道写具体主体，不写「网上」。

## 许可

内部工作规范沉淀，公开供参考。涉及公司名称、内部路径与个人信息的内容请自行替换后使用。
