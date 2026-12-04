# 插图与验收（Word COM 细节）

## 0 三个输入文件

### plan.json（fill_report.py）

```json
{
  "base": "images/",
  "slots": [
    {"ord": 0, "label": "流程图：", "images": ["flow/1.png"]},
    {"ord": 1, "label": "源代码：", "images": [{"file": "shots/1_code.png"}]},
    {"ord": 2, "label": "运行结果：", "layout": "row", "images": ["a.png", "b.png"]},
    {"ord": 4, "label": "运行结果：", "images": [
        {"file": "run1.png", "caption": "输入6 3"},
        {"file": "run2.png", "caption": "输入5 2"}]}
  ]
}
```

- `ord` = probe 输出里的标签序号（0 起，全部标签的顺序）；`label` 只做断言，对不上直接报错。
- `images` 元素可以是路径字符串，或对象；对象可带 `width`/`height`（pt）、`caption`。
- `layout`：`stack`（默认，一张一段，上下排）/ `row`（同段并排、等比等高、总宽 ≤400pt；写 415 会折行跨页）。
- 可选 `fmt`（图片段格式）/ `capfmt`（说明行格式）覆盖默认：`{"style","sb","sa","lsr","al"}` / `{"font","size"}`。
- 没写进 plan 的槽位保持空。
- 先 `--dry-run` 看一遍块数和路径，再动 Word。

### summary.json

```json
{"paragraphs": ["第一段", "第二段"], "font": "宋体", "size": 12, "indent": 24, "align": 3, "lsr": 0}
```

### runs.json（capture_runs.py）

```json
[{"name": "1", "input": ["6 3"], "out": "exp1_1_run", "expect": ["较大的数"]}]
```

- `name` = .c 文件名（不带扩展名）；`input` 每元素一行输入；`expect` 必须出现在控制台里的子串（读不到控制台时自动跳过校验）。

## 1 打开与保存

- 模板/成品：`Documents.Open(path, ReadOnly=True, AddToRecentFiles=False)`。
- 副本：`shutil.copyfile(template, out)` 后 `Documents.Open(out)` 可写。
- 收尾：`doc.Save()` → `doc.Close(False)` → `app.Quit()`，全放 `try/finally`（不导出 PDF）。
- 残留 `WINWORD.EXE` 会让下一次打开卡死：报错时先 `taskkill /F /IM WINWORD.EXE`。

## 2 文本清洗

段落文本带 `\r` 和单元格结束符 `\x07`，比较前必须去掉控制字符：

`python
def clean(t):
    return ''.join(c for c in t if ord(c) >= 32).strip()
`

（等价于 `re.sub(r'[\x00-\x1f]', '', t).strip()`。）

## 3 定位

- 段落号会随插图漂移：**先一次性扫出全部标签的 ord→段号**，填充时每插完一槽重新扫或从后往前处理。
- 标签判定用 `clean(text) in ('流程图：','源代码：','运行结果：','正确的代码：')`；无冒号小节标题（如「（一）安装成功截图」）按"下一个非空段是标签"识别。
- 槽位右界 = 下一个标签段；末槽右界 = `实验（训）总结` 段。

## 4 插图

`python
s = doc.InlineShapes.AddPicture(path, False, True, doc.Range(p.Range.Start, p.Range.Start))
s.LockAspectRatio = 0
s.Width, s.Height = w, h
`

- 同一段第二张起：锚点用上一张的 `last.Range.End` —— `doc.Range(last.Range.End, last.Range.End)`。
- 必须 `LockAspectRatio = 0` 再设宽高，否则设高会改宽。
- 图片段落固定：`SpaceBefore = 0`、`SpaceAfter = 6`、`LineSpacingRule = 0`、`KeepTogether = True`。
- 标签段 `KeepWithNext = True`。

## 4.1 单元格末段的限制（实测）

正文那一行表格的单元格里，**最后一段**只能放内容和图，不能在其后新建段落：

- `Paragraphs.Item(末段).Range.InsertParagraphAfter()` → 报"无法编辑 Range"。
- `Range.Cells.Item(1)` 在它之后那个"幻影段"会失败；在幻影段起点 `AddPicture` 也失败。

脚本的降级顺序：① 用标签后的空段 → ② 在上一段后新建段 → ③ 都在不了就**并入同段**（先 `InsertAfter(chr(11))` 换行再插图），并打印"图并入同段"。

结论：**最后一个任务尽量用 `row` 排布或只放 1 张图**，否则多段会并成一段（看得见，但和图注挤在一起）。

## 5 空段策略（最容易翻车）

- 占位空段 = 标签后**紧跟的连续空段**。插完图把这一串里没用完的删掉，只留 1 个（`--keep-blank 1`）。
- 不要"一刀切删所有空段"：实验二成品保留了 7 个任务间隔空行，全删会少 7 段。
- 标签后没有空段（实验四第 8 题）时：`doc.Paragraphs.Item(lab).Range.InsertParagraphAfter()` 再往里插。
- 删除：`doc.Paragraphs.Item(i).Range.Delete()`，**必须倒序**删除，否则段号失效。
- 总结区：`实验（训）总结` 与 `实验（训）成绩评定` 之间的空段，前 N 个填正文，多余删掉只留末尾 1 个。

## 6 总结写入

`python
p = doc.Paragraphs.Item(idx)
p.Range.InsertBefore(text)
r = p.Range
r.Font.Name = r.Font.NameAscii = r.Font.NameFarEast = '宋体'
r.Font.Size = 12
p.FirstLineIndent = 24
p.Alignment = 3          # 两端对齐
p.LineSpacingRule = 0    # 单倍
`

## 7 导出与统计

- `doc.ComputeStatistics(2)` = 页数；`doc.Paragraphs.Count` = 段数；`doc.InlineShapes.Count` = 图片数（含印章 1）。

## 8 落单标签检测（不依赖 PDF）

用 Word 的段落页码直接判：

1. 标签段 `p.Range.Information(3)` 取所在页。
2. 该槽（下一个标签之前）第一张图所在段的页码。
3. 图页码 > 标签页码 → **落单**。
4. 输出 `(页码, 标签)` 清单。

自动修复顺序：先按可用高度缩图（上限 400 → 320），再谈分页。不要用 `PageBreakBefore` / 显式分页符 / 段前距 —— 在正文大表格行里都不生效（实测把落单从 7 处弄到 9 处）。

## 9 页数验收

- 有成品基准：页数必须相同；段数差 ≤1/任务；图数相同；标签序列完全相同。
- 无基准（新实验）：不少于模板页数；每任务至少 1 页；无半页空白。
- 整图被推到下一页属正常，不算错。
