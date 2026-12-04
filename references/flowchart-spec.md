# 流程图规格（matplotlib）

## 1 观感硬值（与实验一~三一致）

| 项 | 值 |
|---|---|
| 尺寸单位 | pt，`figsize = (W/72, H/72)`，1 单位 = 1pt |
| dpi | 220 |
| 填充 | `#E9E4F8` |
| 边框 | `#3B2E7E`，线宽 1.1 |
| 连线/文字 | `#1F1F1F` / `#111111`，线宽 1.0 |
| 字体 | Microsoft YaHei（回退 SimHei / SimSun），`axes.unicode_minus = False` |
| 画布 | `add_axes([0,0,1,1])`、`set_xlim(0,W)`、`set_ylim(H,0)`、`axis('off')` |
| 出图 | `savefig(dpi=220, facecolor='white')` |

## 2 图元

| 形状 | 画法 | 默认 |
|---|---|---|
| 开始/结束 `term` | `FancyBboxPatch(rounding_size=14)` 填充 | 86×28，字号 10.5 |
| 处理 `proc` | `rounding_size=7` 填充 | 180×30，字号 10 |
| 输入/输出 `io` | 平行四边形（`Polygon`，斜切 9）填充 | 200×30，字号 10 |
| 判断 `dec` | 菱形（`Polygon`）**白底** | 150×56，字号 9.5 |
| 连线 `arr` | `Line2D` + 末端 `FancyArrowPatch('-|>', mutation_scale=9)` | 折线用点多段 |

文字 `ha='center', va='center'`；「是/否」标签放在分叉线上，加白底小框避免压线。

## 3 布局规则

- 主干走中间 x；分支处理放右侧（如 x+185）。
- 判断的"否"直下、"是"右侧绕行再回到主干；回边画成折线，不要穿过图形。
- 同题多函数：一题一张，或一槽多图（`row` 排布）。
- 画布宽高按内容定，出图后按 `宽≤340 / 高≤400` 等比缩放插入。

## 4 用脚本生成

`scripts\make_flow.py` 吃 spec：

```json
{
  "figures": [
    {
      "name": "exp4_1_printMax",
      "w": 420, "h": 380,
      "items": [
        {"k": "term", "x": 210, "y": 30,  "t": "开始"},
        {"k": "io",   "x": 210, "y": 80,  "t": "输入 a、b"},
        {"k": "dec",  "x": 210, "y": 150, "t": "a > b ?"},
        {"k": "proc", "x": 400, "y": 150, "t": "max = a"},
        {"k": "io",   "x": 210, "y": 240, "t": "输出 max"}
      ],
      "links": [
        {"pts": [[210, 44], [210, 64]]},
        {"pts": [[210, 96], [210, 122]]},
        {"pts": [[285, 150], [320, 150]], "t": "是", "at": [302, 140]},
        {"pts": [[210, 178], [210, 224]], "t": "否", "at": [224, 200]}
      ]
    }
  ]
}
```

`python scripts\make_flow.py --spec flows.json --out flow` → `flow\exp4_1_printMax.png`。

手写时直接用 `flowlib.Flow`：`f.term(x,y,t)` / `f.proc` / `f.io` / `f.dec` / `f.arr([...])` / `f.save()`。`--demo` 会给一份可跑的样例。

## 5 检查

- 文字压线/出框：`viz_check` 或人工看。
- 锯齿：dpi 必须 220；插入宽 ≤340 时仍清晰。
- 与旧图配色不一致：别改填充/边框色，实验一~三都是这组值。
