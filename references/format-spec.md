# 版式技术规格（数值全表）

> 全部数值直接从两份基准范本的 OOXML 中提取，可直接用于 python-docx 实现。
> 范本：`19,668金峰产业社区官网建设项目-采购预算清单.docx`、`AI开发主机-采购预算清单（排版）.docx`

---

## 1. 页面

| 项 | 值 | 备注 |
|---|---|---|
| 纸张 | A4 `595.3 × 841.9 pt`（21 × 29.7 cm） | |
| 上/下边距 | `70.9 pt` = 2.5 cm | 1134 twips |
| 左/右边距 | `56.7 pt` = 2.0 cm | 1134 twips |
| 正文可用宽 | **9638 twips** | 11906 − 2×1134 |

python-docx：`section.page_width = Cm(21)`、`left_margin = Cm(2)`、`top_margin = Cm(2.5)`。

## 2. 字体

`docDefaults / rPrDefault / rPr`：

| 属性 | 值 |
|---|---|
| `w:ascii` / `w:hAnsi` / `w:cs` | `Calibri` |
| `w:eastAsia` | `微软雅黑` |
| `w:sz` | `21`（= 10.5 pt） |
| `w:color` | `262626` |

段落默认间距：`after=100`（5 pt）、`line=288 lineRule=auto`（1.2 倍）。

> ⚠️ 必须同时设 `eastAsia`，否则中文回落到宋体/等线，和范本不一致。

## 3. 样式表

| 样式名 | 类型 | 字号 | 粗 | 颜色 | 对齐 | 段前/段后 |
|---|---|---|---|---|---|---|
| `Doc Title` | paragraph | 36（18 pt） | ✔ | `0F6E56` | center | 0 / 80 |
| `Heading 1` | paragraph | 28（14 pt） | ✔ | `0F6E56` | left | 360 / 140 |
| `Heading 2` | paragraph | 24（12 pt） | ✔ | `0F6E56` | left | 240 / 100 |
| `Meta Label` | paragraph | 19（9.5 pt） | ✔ | `0F6E56` | left | 0 / 0 |
| `Meta Value` | paragraph | 19（9.5 pt） | — | `262626` | left | 0 / 0 |
| `Table Header` | paragraph | 18（9 pt） | ✔ | `FFFFFF` | left | 0 / 0（行距 240 单倍） |
| `Table Cell` | paragraph | 18（9 pt） | — | `262626` | left | 同上 |
| `Table Cell Center` | paragraph | 18（9 pt） | — | `262626` | center | 同上 |
| `Table Cell Right` | paragraph | 18（9 pt） | — | `262626` | right | 同上 |
| `Table Group` | paragraph | 18（9 pt） | ✔ | `0F6E56` | left | 同上 |
| `Table Total` | paragraph | 18（9 pt） | ✔ | `0F6E56` | right | 同上 |
| `Table Total Amount` | paragraph | 18（9 pt） | ✔ | `0F6E56` | right | 同上 |
| `Signature` | paragraph | 21（10.5 pt） | — | `595959` | right | 0 / 40 |

`Heading 1` 需带 `<w:outlineLvl w:val="0"/>`、`Heading 2` 为 `1`（保证导航窗格可用）。

## 4. 色板

| 用途 | HEX |
|---|---|
| 主色（品牌绿）：标题、表头底、合计字、Meta 标签 | `0F6E56` |
| 分组行 / 小计行 / 总额行底纹 | `E8F1ED` |
| 斑马纹（偶数数据行）底纹 | `F4F8F6` |
| 正文 | `262626` |
| 次要文字（页眉页脚、落款） | `595959` |
| 表格外框线 | `A9C6BC`（`sz=8` = 1 pt） |
| 表格内线 / 页眉下划线 | `DCE6E2`（`sz=4` = 0.5 pt） |

## 5. 表格通用属性

```
tblW            w:w="5000" w:type="pct"      # 100% 版心宽
tblLayout       w:type="fixed"               # 固定布局，autofit = False
tblCellMar      top=40  start=0  bottom=40  end=113   (dxa)
tblBorders      top    = single, sz 8, color A9C6BC
                bottom = single, sz 8, color A9C6BC
                left   = none,   sz 0, color auto
                right  = none,   sz 0, color auto
                insideH= single, sz 4, color DCE6E2
                insideV= single, sz 4, color DCE6E2
```

- 每个单元格：`w:vAlign = center`（垂直居中）
- 表头行：`<w:tblHeader/>`（跨页自动重复）
- 数据行：`<w:cantSplit/>`（禁止跨页断行）
- 底纹：`<w:shd w:val="clear" w:color="auto" w:fill="XXXXXX"/>`

## 6. 各张表的列宽（twips，合计 = 9638）

> 官网范本的列宽合计实际是 9808（略超版心 170 twips），AI 主机范本是精确的 9638。
> `build_purchase_list.py` 会把任意输入列宽**等比缩放**到合计 9638，让表格严格铺满版心。

### 表 0 · 项目信息卡（4 列，无边框）

`[1240, 3579, 1240, 3579]` —— 约 13% / 37% / 13% / 37%

| 行 | 列1 | 列2 | 列3 | 列4 |
|---|---|---|---|---|
| 1 | 项目名称 | … | 申请单位 | 运营部 |
| 2 | 项目负责人 | 刘德超（运营专员-AI应用部署方向） | 编制日期 | 2026 年 9 月 11 日 |
| 3 | 预算总额 | ¥19,668（… + …） | 建设周期 / 设备类型 / 交付方式 | … |

标签用 `Meta Label`，值用 `Meta Value`。**整表无边框**。

### 表 1 · 采购明细清单（7 列）

服务/项目类（`序号 | 类别 | 采购项目 / 规格说明 | 数量 | 单价 | 小计 | 采购渠道`）：
`[661, 1037, 3961, 754, 943, 943, 1509]`

设备/硬件类（`序号 | 物品名称 | 规格型号 | 数量 | 参考单价 | 小计 | 用途说明`）：
`[625, 1428, 3302, 714, 892, 892, 1785]`

对齐：序号 center / 名称 center / 描述 left / 数量 center / 单价 right / 小计 right / 末列 left

### 表 2 · 分类汇总

- 按类别汇总（3 列 `类别 | 小计 | 说明`）：`[1569, 981, 7258]`，金额列 right
- 硬件配置分解（5 列 `序号 | 部件 | 推荐型号 / 规格要点 | 备选型号 | 参考单价`）：`[696, 994, 4173, 2583, 1192]`

小计列 right。末行「合计 / 配置合计（参考）」用 `Table Total Amount`，**不加底纹**
（范本如此：明细表合计行有 `#E8F1ED`，汇总表合计行无底纹，避免两块重色相邻）。

### 表 3 · 费用口径说明

- 项目类（3 列 `类别 | 项目 | 口径说明`）
- 硬件类（2 列 `用途 | 说明与配置依据`）：`[1542, 8096]`

首列 center，其余 left。

### 表 4 · 采购要求与验收标准（2 列 `事项 | 要求`）

`[1542, 8096]`，全部 left。（仅设备/硬件类清单需要）

## 7. 标题分隔线

`Doc Title` 与项目信息卡之间有一个**空段落**，带下边框：

```
<w:pBdr><w:bottom w:val="single" w:color="0F6E56" w:sz="12" w:space="6"/></w:pBdr>
```

即 1.5 pt 品牌绿横线，紧贴标题下方。这是全文唯一一条正文横线，**不能省**。

## 8. 斑马纹规则

`F4F8F6` 只上在**普通数据行**上，按全表数据行序号**偶数行**上色：

- 分组行 / 小计行 / 总额行不计入序号（明细表里它们固定用 `E8F1ED`）
- 汇总表的「小计」「合计」行不计入序号，且**无底纹**
- 官网范本汇总表第 12 行（配套办公外设）是个例外（它把「小计」行计入了序号），
  新生成的文档统一按本规则走，不复制这个例外

## 9. 合并单元格规则

| 行类型 | 做法 |
|---|---|
| 分组行 `（一）xxx` | 合并第 1→最后一列（`gridSpan = N`），底纹 `E8F1ED`，样式 `Table Group` |
| 分组小计行 | 合并第 1→倒数第 3 列；**倒数第 2 列（小计列）填金额**；最后一列留空；底纹 `E8F1ED` |
| 总额行 `预算总额（A + B）` | 同上，底纹 `E8F1ED`，金额用 `Table Total Amount` |

示例（7 列，合并前 5 列 = 7228 twips，第 6 列金额，第 7 列空）：
```
[ 网站建设小计 (span 5, w=7228) ][ ¥17,639 (w=927) ][ (空, w=1483) ]
```

## 10. 页眉 / 页脚

**页眉**：右对齐，8 pt（`sz=16`）`#595959`
段落下边框：`<w:bottom w:val="single" w:sz="4" w:color="DCE6E2" w:space="4"/>`
内容：`<项目名> · 采购预算清单`（比正文标题少「（单 N）」后缀）

**页脚**：居中，8 pt `#595959`
内容：`第 ` + `PAGE` 域 + ` 页  共 ` + `NUMPAGES` 域 + ` 页`

python-docx 插入域：
```python
fld = OxmlElement('w:fldSimple'); fld.set(qn('w:instr'), ' PAGE ')
run = paragraph.add_run('1'); fld.append(run._r); paragraph._p.append(fld)
```

## 11. 文档骨架（元素顺序）

```
[Doc Title]   金峰产业社区官网建设项目 · 采购预算清单（单 1）
[空段落]      1.5pt 品牌绿分隔线（pBdr，见 §7）
[表0]         项目信息卡（无边框 4 列 3 行）
[空行]
[Heading 1]   一、采购明细清单
[表1]         明细（分组行 + 小计行 + 总额行）
[空行]
[Heading 1]   二、分类汇总
[表2]         汇总
[空行]
[Heading 1]   三、费用口径说明
[表3]         口径
[空行]
[Heading 1]   四、采购要求与验收标准      ← 仅硬件类
[表4]         要求
[空行][空行]
[Signature]   运营部 · 刘德超（运营专员-AI应用部署方向）
[Signature]   2026 年 9 月 11 日
```
