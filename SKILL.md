---
name: c-lab-report
description: 补全或重建长沙工业学院《C 语言实验（训）报告》(模板 `学号-姓名-实验N-…doc`) 时加载。流程：读任务书 → 写 .c → 本机 gcc 验输出 → matplotlib 流程图 → Dev-C++ 自动截代码图与运行结果图 → 按模板标签槽位插图 → 写总结 → 验收（结构+自洽+落单）。有代码可自动生成流程图；出稿只交 .doc，不导出 PDF。用户说"写/补实验报告""实验四""截代码图""画流程图""插图""验收报告"时触发。
---

# C 语言实验报告工作流

**技能目录**：`D:\Skill\.dsh\skills\c-lab-report\`，脚本在 `scripts\`。
**数据现状**（2026-11 实测）：源码与模板在 `E:\code\C\schoolwork\实验N\`；该工作区 `test\` 下有实验一~三的模板 + 成品，可当对照基准。
一个实验 = 一个目录；中间产物全部放 `实验N\work\`，不写进目录根。

## 0 适用范围（先看这一段）

**能处理**
- 长沙工业学院《C 语言实验（训）报告》模板（`学号-姓名-实验N-….doc`）：正文为 6 行 2 列表格、标签是「流程图／源代码／运行结果／正确的代码」的那一类，实验一~五已实测。
- 每任务 1~3 个槽位；某类槽位缺失（如实验二没有流程图）自动跳过。
- 由 `.c` 自动生成流程图：`flow_from_code.py`，支持顺序语句、if/else、while/for、return、scanf/printf；switch/goto/多层嵌套会降级成顺序块并提示。
- Dev-C++ 5.11 自动截图（代码 + 运行结果），按项跳过（长代码 / 长输出 / 含 rand）。
- 插图（等比缩放、代码图限高 480）、写总结、逐槽对账、内容自洽检查、落单清单、就地补丁。

**不能处理 / 需要人工**
- 非上述模板（版式不同、正文不在表格里）——要先改 `fill_report` 的定位逻辑。
- 没有 Dev-C++ 或屏幕不可用时不能自动截图，只能出流程图 + 文字稿。
- 报告版式重排（合并单元格、改表结构）与封面以外的特殊页。
- PDF 导出（已按要求移除，只交 `.doc`）。

**开工前必须核对**：`preflight.py`。出现「新增栏目」「疑似新增槽位」「代码文件少于任务组」时，**立即暂停**，把清单发给用户、给出处理建议，等到明确答复再继续；`build.py` 默认会在这里拦住（退出码 4），确认后加 `--ack-diff`。

## 0.2 运行环境（缺一不可）

- Windows + 已安装 Microsoft Word（脚本全部走 COM：win32com）。
- Python 3，需 `pywin32`、`Pillow`；截图脚本另需 `pywin32` 的 win32gui/win32api。
- Dev-C++ 5.11（默认 `D:\Dev-Cpp\devcpp.exe`）与其自带 MinGW gcc（`D:\Dev-Cpp\MinGW64\bin\gcc.exe`）；路径不同时用脚本参数覆盖。
- 屏幕缩放 150%（截图按此调过字宽/行距）；换缩放比例时截图会偏，需按 `references\screenshot-spec.md` 重算。
- 没有 Dev-C++ 或屏幕不可用时：只能出流程图与文字稿，代码/运行截图必须人工补。

## 0.3 分享与换机

整个 `c-lab-report` 目录即完整技能，换机三步：

1. 复制到对方工作区 `<工作区>\.dsh\skills\c-lab-report\`（必须就是这一层，不能嵌套）。
2. 自检并落配置：`python scripts\setup.py`（缺依赖时会列出本机其他解释器及各自装了什么）。
3. 路径不同时：`setup.py --devcpp ... --gcc ...`，或设 `CLAB_DEVCPP` / `CLAB_GCC`，或手写 `config.json`。

优先级：**环境变量 > `config.json` > 自动探测 > 内置默认值（作者机器路径）**。不加 `config.json` 时行为与旧版完全一致。
分发不带 `config.json`、`__pycache__`、`_backup_*`、`work\`、作业成品（由 `.gitignore` 保证）。出包用 `git archive --format=zip --prefix=c-lab-report/ -o <name>-vX.Y.Z.zip HEAD`，发布用 `gh release create`；依赖与剔除清单见同目录 `INSTALL.md`。

## 0.9 硬规则（违反即返工）

1. **代码冻结**：用户已有的 `.c` 不改。与任务书示例不符时只在交付说明里列出，按实际输出截图。
2. **原件只读**：模板、成品、原 `.c` 一律 `Documents.Open(path, ReadOnly=True)`；一切写入落副本。
3. **按项跳过**：代码 >54 行 → 只跳「源代码」截图；输出滚出终端、或代码含 `rand`|`srand` → 只跳「运行结果」截图；「流程图」照画照填（题目没要求流程图才跳过）。多种情况可叠加，跳过的项在交付说明里写明。
4. **截图是证据**：先验输出再拍；输出不对先改码（未冻结时）。
5. **Word COM**：`Visible=False`、`DisplayAlerts=0`；`Save()` 落盘，**不导出 PDF**（只交 `.doc`）；`try/finally` 关文档与 Word。
6. **成品与模板并列**：成品写到模板同目录；中间产物放同级 `work\`，验收通过后用 `build.py --clean` 删掉（护栏会拒绝误删）。
7. **发现差异先暂停**：`preflight.py` 报出「新增栏目 / 代码少于任务组 / 未知标签」时，立刻停下整个流程，把清单发给用户并说明建议方案；**得到明确答复后再继续**，不得自行决定或边做边补。`build.py` 已内置这道闸门：核对不通过时退出码 4、不写任何文件；用户确认后加 `--ack-diff` 才继续。

## 1 七步流程

| # | 步 | 做法 | 产物 |
|---|---|---|---|
| 0 | 核对 | `python scripts\preflight.py --template <模板.doc> --dir 实验N` | 可处理 / 缺失 / 新增 清单（有新增或缺失先问用户） |
| 0.5 | 盘点 | `python scripts\probe_template.py <模板.doc> -o work\slots.json` | 标签 ord 表、空段位置、总结段 |
| 1 | 写码 | `实验N\N.c`：gnu89（变量块首声明、函数先声明后定义）、GBK+CRLF、输出格式照任务书示例 | `.c` |
| 2 | 验码 | `gcc -std=gnu89 N.c -o %TEMP%\N.exe`，跑示例+边界，GBK 解码逐字比对 | 输出记录 |
| 3 | 流程图 | 有代码：`python scripts\flow_from_code.py --src N.c --out work\flow\N.png`；需精细控制时用 `make_flow.py --spec work\flows.json` | PNG |
| 4 | 截图 | `capture_codes.py` + `capture_runs.py`（占屏 10–15 分钟，先问用户） | PNG + manifest |
| 5 | 插图 | `python scripts\fill_report.py --template T.doc --out work\report.doc --plan work\plan.json --summary work\summary.json` | `.doc` |
| 5.5 | 补写无槽位小节 | 用户确认要补时：`python scripts\add_para.py --doc 成品.doc --after-prefix "（3）分析……" [--occurrence 2] --text-file note.txt` | 正文段落 |
| 6 | 验收 | `python scripts\verify_report.py --doc work\report.doc [--ref 成品.doc]`（结构 + 逐槽对账 + 落单）＋ `consistency_check.py` ＋ `status.py`，再逐页看图 | 验收表 |

第 4 步是唯一抢占鼠标键盘的环节：先确认用户没在用电脑；脚本开头检查是否已有 Dev-C++ 实例（有则拒绝，`--force` 才强杀）。

## 2 槽位模型

- **槽位** = 标签段（`流程图：` / `源代码：` / `运行结果：` / `正确的代码：`）+ 其后紧跟的空段（占位符）。
- 模板差异（实测）：实验二**没有**「流程图：」；实验一多「（一）安装成功截图」「正确的代码：」；实验四第 8 题「流程图：」后面**没有**空段（脚本自动新建）。
- 一个标签可挂 1–3 张图，两种排布：`stack` 各占一段上下排；`row` 同段并排（等比等高，总宽 ≤400pt；415 会被 Word 折行并跨页拆开）。
- 运行结果多组用例时，每张图前可加一行说明（`caption`），成品就是这么写的。
- **按 ord 定位，不按段号**；填充从后往前，避免段号漂移。
- 单元格**最后一段**之后无法新建段落（Word 报"无法编辑 Range"）：那一槽多图会并入同段，所以末槽尽量用 `row` 或只放 1 张。

## 3 尺寸基准（实测成品）

| 类型 | 宽 | 高上限 |
|---|---|---|
| 代码 / 运行截图 | 415 pt | 480（超过会裁掉正文） |
| 流程图 | ≤340 | 400 |
| 并排两张 | 合计 ≤400 | 400 |

**等比缩放**：插入或调整大小时锁定比例、宽高同乘一个系数；代码图高 ≤420、运行图宽 415、流程图宽 ≤340（高 ≤400），同槽并排合计 ≤400。禁止只改宽或只改高（会压扁）。

图片段落：`正文文本` 样式、段前 0、段后 6、单倍行距；流程图居中，代码/运行两端对齐。细节见 `references\insert-and-verify.md`。

## 4 文字内容

- 总结两段、300–400 字：写具体 bug（递归终止条件、除零、`\0` 截断、`+6 %26` 回绕、质数 1/2 边界），不写"综上/由此可见"。
- 被跳过的任务在交付说明里列题号 + 原因，正文槽位留空。

## 5 验收阈值

| 项 | 合格 |
|---|---|
| 标签 | 数量、顺序与模板完全一致 |
| 图片 | = 计划张数，无缺无重（模板自带印章图 1 张，统计时 +1） |
| 页数 | 有基准：与基准相同；无基准：模板页数 + 每任务约 1 页 |
| 落单标签 | 0；>0 出清单（页码 + 标签名）人工挪 |
| 逐槽对账 | 每个 ord 的图片数与基准一致（fill 后用 `--ref` 自动比） |
| 内容自洽 | `consistency_check.py` 通过：每槽有图、跳过槽位为空、总结 ≥150 字、标签序列与模板一致 |
| 版式 | 每张图在单元格内、不越界、无半页空白 |

**落单** = 标签停在本页最后一行、图被挤到下一页顶。Word 在大表格行里不认 `KeepWithNext`/分页符。

处置口径（已定稿）：**接受并出清单**——验收时列出「页码 + 标签」，交付说明里附上，不自动改版；只有用户明确要求压落单时，才按页底可用高度**等比缩图**再重出一版。

## 5.1 一键出稿、就地补丁、盘点

成品默认写到**模板所在目录**（与模板并列），中间产物放同级 `work\`，验收通过后删掉。

```bat
:: 一条命令：插图+总结 -> 验收 -> 自洽(严格) -> 删 work
python scripts\build.py --template 学号-姓名-实验四.doc --student 202503120106-孙海晋 ^
    --plan work\plan.json --summary work\summary.json --ref 成品.doc --skip 3,4,5 --clean

:: 只补一个槽位的图（不重排整篇）
python scripts\patch_slot.py --doc 成品.doc --ord 14 --images run1.png,run2.png
python scripts\patch_slot.py --doc 成品.doc --ord 14 --clear

:: 就地改总结（空行分段，格式按宋体小四/首行缩进 24pt/两端对齐/单倍）
python scripts\edit_summary.py --doc 成品.doc --text-file summary.txt

:: 一键盘点：模板/成品/槽位/空槽/work/残留进程
python scripts\status.py --dir 实验N [--ref 基准.doc]
```

- `build.py`：第 0 步先跑 `preflight.py`，有新增/缺失直接停下（退出码 4，不写文件），确认后加 `--ack-diff`；自洽检查用 `--strict`；`--clean` 前有护栏（work 指向模板目录或含 .doc/.docx/.c 时拒绝删除）。
- `patch_slot.py`：按 `ord` 定位，删除该槽旧图后按比例重插；`--layout row` 可并排。
- `edit_summary.py`：只改总结区，段落数与字数随之更新，不动正文。
- `add_para.py`：按段落前缀（可指定第几次出现）在其后插入一段正文，套用宋体小四/首行缩进 24pt/两端对齐/单倍——用于模板里没有槽位的“提问小节”。
- `status.py`：没有成品报告（文件名不含学号）时只列文件与进程，属正常。
## 6 失败速查

| 症状 | 处理 |
|---|---|
| Word 报"无法打开"/命令超时 | 残留隐藏 `WINWORD.EXE`：`taskkill /F /IM WINWORD.EXE` 后重跑 |
| `AddPicture` 异常 | 用绝对路径；确认图片没被占用 |
| 段数比基准少几段 | 空段删多了：`fill_report.py --keep-blank 1` |
| 正文只剩前几页、后面全丢 | 单张图高于一页可用高度，正文表格行断不开，Word 裁掉后续内容；`fill_report` 已把代码/运行图限高 480，旧文档用 `patch_slot` 重插或限高到 480 再导出 |
| 标签落单 | 降低该图高上限重填；仍不行交人工 |
| 控制台窗口找不到 | 类名 `TMainForm`/`TSynEdit` 对不上，或标题不含 `<name>.exe` |
| 截图与旧图不一致 | 屏幕缩放不是 150%；按实际比例改字宽/行高（见 screenshot-spec） |

## 7 参考

- `references\template-contract.md` — 模板/成品实测数字、标签清单、格式值
- `references\screenshot-spec.md` — Dev-C++ 截图参数、裁剪公式、跳过与失败模式
- `references\insert-and-verify.md` — COM 插图 / 空段 / 总结 / 导出 / 落单检测
- `references\flowchart-spec.md` — 流程图配色、图元、spec 写法

内部依赖（不直接调用）：`conread.py` 读控制台输出（被 `capture_runs.py` 调）；`flowlib.py` 流程图绘制库（被 `make_flow.py`、`flow_from_code.py` 调）。
