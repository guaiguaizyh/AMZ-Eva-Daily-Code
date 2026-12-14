---
name: ad-adjustment-review
version: "1.0.0"
description: 广告调整效果复盘。以飞书台账「广告」子表里记录的每次人为调整（改预算/降竞价/加词/关停…）为锚点，用本地导出的广告日数据做前后 7 天日均对比、扣除同期大盘，逐条判定有效/无效/无明显变化/待观察/已停投/无本地数据，并给出下一步动作；产出可回写飞书的「总览 + 明细」两张子表、本地 Excel 与 JSON。触发场景——上次那些调整到底有没有用、复盘一下我们改过的广告、调整后效果怎么样、下一步该动哪些、给我一份能直接照着改后台的复盘表。与 ad-deterioration-diagnosis 的分工——那个不看台账，直接扫数据自己找恶化给建议；本技能看的是「人已经做过的动作」的回报率，回答「上次改得对不对 + 下次怎么改」。与 ad-full-product-action-list 的分工——那个按全月 ACoS 给待办清单，本技能只评已执行的动作。
agent_created: true
author: Eva
---

# 广告调整效果复盘（ad-adjustment-review）

## 解决什么

台账里记了几十条「12/01 降到 $20」「11/30 加了竞价」，但没人回答**「这些改动作到底有没有用，下一步该动哪几条」**。

本技能把「台账里写的动作」和「账户里真实发生的数据」对齐：

1. 每条广告活动取**最近一次带日期的调整**为 T0；
2. 比 T0 前 7 天 vs 后 7 天的**日均**花费 / 订单 / ACOS / CPC；
3. 订单变化**扣掉同期全账户大盘涨跌**（否则黑五后整体回落会被误判成"调整无效"）；
4. 出判定 + 下一步动作 + 优先级，落成一张能直接照着改后台的表。

## 和另外三个广告技能的边界

| 技能 | 输入 | 回答的问题 |
|---|---|---|
| `ad-adjustment-review`（本技能） | 飞书台账调整记录 + 广告日数据 | 上次改得对不对？下次怎么改？ |
| `ad-deterioration-diagnosis` | 只读广告日数据 | 这几天哪些活动变差了？每个活动改哪些词/位/ASIN？ |
| `ad-full-product-action-list` | 全月广告数据 | 全部活动按 ACoS 分级，谁停谁降谁加预算？ |
| `amazon-ad-analyzer` | 月度 + 8 周趋势 | 整体表现、竞品动态、归因结论 |

判决口径不同不要混用：本技能判的是**相对大盘**，那两个判的是**绝对 ACoS 档位**。

## 数据源

| 类型 | 路径 / 位置 | 说明 |
|---|---|---|
| 调整台账 | 飞书「链接管理」→ `广告` 子表（`5bEVZd`） | 只读；c4 活动名、c7 类型、c10 状态、c20 目标费比、c23–c37 按月备注 |
| 广告日数据 | `D:\Work\带的产品\运营日志\广告信息源\3-广告\IB&KK-Eva-*.xlsx` | 只读；SP（含少量 SD），**SB 视频 / SD 未导出** |

台账拉取（JSON 会落盘，避免 stdout 截断）：

```powershell
lark-cli sheets +csv-get --spreadsheet-token AUbWsImw2hYlRrt9TuPcLo1xnxb --sheet-name "广告" --range "A1:AL500" --format json --output-path "D:\Work\带的产品\Skills产出\亚马逊运营\广告调整效果复盘\ledger.json"
```

`review.py --ledger` 直接吃这个 JSON（也吃裸 CSV）。

## 运行环境

```powershell
C:\Users\ZhangYihui\.workbuddy\binaries\python\envs\eva\Scripts\python.exe
```

该 venv 有 openpyxl + pandas。3.13.12 裸解释器缺 openpyxl。

## 执行步骤

```powershell
cd "D:\Work\带的产品\Skills\亚马逊运营\广告调整效果复盘"
& "C:\Users\ZhangYihui\.workbuddy\binaries\python\envs\eva\Scripts\python.exe" review.py `
  --ledger "D:\Work\带的产品\Skills产出\亚马逊运营\广告调整效果复盘\ledger.json" `
  --feishu-payload
```

1. **拉台账**（上一条命令），确认行数变化 —— 台账被人加过行属正常。
2. **跑 review.py**，看控制台四行：数据截止日 / 活动数 / 匹配数 / 判定分布。
3. **异常先查再写表**：`无本地数据` 突然变多 → 源目录少月份文件；`未匹配` 变多 → 活动改名。
4. **回写飞书**（见下节，先总览后明细，顺序决定 tab 位置）。
5. **交付**：给总览 / 明细两个 sheet 链接，正文只讲结论。
6. **留档**：`review_YYYYMMDD.json` + `广告调整效果复盘_YYYYMMDD.xlsx` 已在产出目录。

## 回写飞书（原地刷新，不新建表）

固定两张子表名：`调整效果总览`（`config.feishu_writeback.overview_sheet`）、`调整效果复盘明细`。策略 **in-place-refresh**：按名字匹配，存在就清空重写，不存在才建；**绝不写台账 `广告` 与 `共享表`**。

```powershell
$T = "AUbWsImw2hYlRrt9TuPcLo1xnxb"
$P = "D:\Work\带的产品\Skills产出\亚马逊运营\广告调整效果复盘\feishu_20261206"

# 0) 先查子表是否存在
lark-cli sheets +workbook-info --spreadsheet-token $T -q '[.data.sheets[]|.sheet_name]'

# 1) 总览：不存在则新建（必须先建，tab 才会在明细前面）
lark-cli sheets +sheet-create --spreadsheet-token $T --title "调整效果总览" --row-count 60 --col-count 6

# 2) 总览若已存在：先拆合并、再清空，否则旧合并会吞掉新行
lark-cli sheets +cells-unmerge --spreadsheet-token $T --sheet-name "调整效果总览" --range "A1:F60"
lark-cli sheets +cells-clear   --spreadsheet-token $T --sheet-name "调整效果总览" --range "A1:F60" --scope all --yes

# 3) 写总览（块结构，列含义随区块变，只能用 cells-set）
lark-cli sheets +cells-set  --spreadsheet-token $T --sheet-name "调整效果总览" --writes "@$P\payload_overview.json"
lark-cli sheets +styles-put --spreadsheet-token $T --styles "@$P\styles_overview.json"

# 4) 写明细（typed，自动建表 + 带样式一步到位）
lark-cli sheets +table-put --spreadsheet-token $T --sheets "@$P\payload_detail.json" --styles "@$P\styles_detail.json"
```

明细行数变化时（活动增删）行高/边框范围由 `payload` 自带，无需手工改。

## 口径铁律（改代码前先读）

1. **日均口径**：所有对比都是「窗口内合计 ÷ 窗口天数」，不是总和。跨窗口天数不同的情况下总和没有可比性。
2. **扣大盘**：`相对变化 = 活动订单变化 − 同期全账户订单变化`。判「有效/无效」看的是这个差值，绝对跌幅只作描述。
3. **后窗口不足 5 天 → 待观察**，不硬判；数据截止日之后的调整一律待观察。
4. **已停投前置**：调整前日均花费 ≥ $3 且调整后 ≤ $0.5，先判「已停投」，不要混进「无效」——那多半是主动关的。
5. **只认带日期的调整**：备注里没有 `12/14:` 这类日期的不参与判定，标「无调整记录」。
6. **目标 ACOS 取台账 c20**（0 < v ≤ 60 视为百分比），取不到用 `config.review.default_target_acos`。
7. **台账只读**：脚本从不写台账；飞书写回只碰两张结果子表。
8. **数据截止日以源为准**：`--end` 只能往前收，不能超过源里最大日期。

## 参数

| 参数 | 默认 | 说明 |
|---|---|---|
| `--ledger` | 必填 | 台账 CSV / `+csv-get` 落盘的 JSON |
| `--base` | `config.paths.ad_source_dir` | 广告源目录 |
| `--glob` | `IB&KK-Eva-*.xlsx` | 源文件名匹配 |
| `--out` | `config.paths.out_dir` | 产出目录 |
| `--end` | 源最大日期 | 数据截止日 `YYYY-MM-DD` |
| `--months` | 全部 | 只加载这些月份文件，如 `11,12` / `1-10`（源多了再开） |
| `--product` | 无 | 只看某产品前缀，如 `KPE` |
| `--window` | 7 | 前后窗口天数 |
| `--target-acos` | 30 | 默认目标 ACOS（%），台账有值以台账为准 |
| `--feishu-payload` | 关 | 额外产出 4 个飞书 payload 文件 |

## 输出

```
D:\Work\带的产品\Skills产出\亚马逊运营\广告调整效果复盘\
├── ledger.json                      # 台账快照（+csv-get 落盘）
├── review_YYYYMMDD.json             # meta + 逐活动明细
├── 广告调整效果复盘_YYYYMMDD.xlsx     # 总览 / 明细 两 sheet
└── feishu_YYYYMMDD\
    ├── payload_detail.json          # +table-put --sheets
    ├── styles_detail.json           # +table-put --styles
    ├── payload_overview.json        # +cells-set --writes
    └── styles_overview.json         # +styles-put --styles
```

## 关键坑（血泪）

- **`+csv-get` 超过 50KB 会落盘**，只回 `output_path`；用 `--output-path` 显式指定，别去读 stdout。`--jq` 不能与 `--output-path` 同用。
- **`+table-put` 的单元格不能是 `null`**，空值要用 `{}` 占位，否则报 `value does not match any of oneOf`。
- **总览不能用 `+table-put`**：它一段是「判定/数量/占比/说明」，下一段是「活动/动作/花费/订单/ACOS/建议」，列含义随区块变，只能用 `+cells-set --writes` 按块写。
- **重写前必须 unmerge**：旧的 `D6:F13` 合并留在原地，会把新写入的行吞进合并区，表现为「内容少了几行」。
- **合计行行号 = 起始行 + 行数 − 1**，写成 `起始行 + 行数` 会空出一行，整个下半部分错位一格。
- **3-广告的日期列是字符串** `'2026-11-01'`，不是 datetime，统一 `str(v)[:10]`。
- **产品线汇总行要剔除**：活动名以 `ReelsCasting |` / `ReelsSpinning |` / `ReelsSpin Cast |` 开头，或既无广告类型又无广告组。
- **SB 视频 / SD 没有本地源**：`3-广告` 目录只有 SP，`IB-SB-*` 指向的旧目录 `5-广告` 已不存在。这部分一律「无本地数据」，别按 SP 口径硬判。
- **产品名列有 `#N/A`**：台账里是错误值，脚本统一输出 `—`。
- **台账日期写法混乱**：`12/14:`、`26/2/11:`、`2026/12/2`、`1028:` 混用，解析器已兼容，新增写法先补正则再跑。
- **openpyxl 读源会报 `no default style` 警告**，脚本已 `warnings.filterwarnings("ignore")`，不是错误。

## 版本记录

- v1.0.0（2026-12-14）：从一次性分析固化。含日均口径 + 大盘校正、7 类判定、23 列明细、总览块结构、飞书原地刷新回写。
