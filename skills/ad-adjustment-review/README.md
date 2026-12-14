# 广告调整效果复盘

回答一个问题：**台账里那些调整，到底有没有用？下一步改哪几条？**

以飞书台账「广告」子表的调整记录为锚点，用本地广告日数据做前后 7 天日均对比、扣掉同期大盘，出判定 + 下一步动作，落成飞书两张子表。

## 快速开始

```powershell
# 1) 拉台账
lark-cli sheets +csv-get --spreadsheet-token AUbWsImw2hYlRrt9TuPcLo1xnxb `
  --sheet-name "广告" --range "A1:AL500" --format json `
  --output-path "D:\Work\带的产品\Skills产出\亚马逊运营\广告调整效果复盘\ledger.json"

# 2) 跑分析（出 JSON + Excel + 飞书 payload）
cd "D:\Work\带的产品\Skills\亚马逊运营\广告调整效果复盘"
& "C:\Users\ZhangYihui\.workbuddy\binaries\python\envs\eva\Scripts\python.exe" review.py `
  --ledger "D:\Work\带的产品\Skills产出\亚马逊运营\广告调整效果复盘\ledger.json" `
  --feishu-payload
```

回写飞书见 `SKILL.md` 的「回写飞书」一节。

## 判定

| 判定 | 含义 |
|---|---|
| 有效 | 跑赢同期大盘，或 ACOS 明显改善 |
| 无效 | 跑输大盘 / ACOS 反升 / 本想放量却没花出去 |
| 无明显变化 | 花费与订单几乎未动，调整可能没落到账户 |
| 待观察 | 调整后不足 5 天，或调整发生在数据截止日之后 |
| 已停投 | 调整后日均花费 ≈ 0 |
| 无本地数据 | SB 视频 / SD 未导出到本地源 |
| 无调整记录 | 台账里没有带日期的调整 |

口径、参数、坑见 `SKILL.md`。
