# c-lab-report：安装、分享与换机

长沙工业学院《C 语言实验（训）报告》补全/重建工作流（DSH Skill）。
**给别人用只需要这个目录**：`<skill>/SKILL.md` + `references/` + `scripts/`。

## 1 最快装法（30 秒）

1. 把整个 `c-lab-report` 目录放到对方的 **DSH 工作区** 下：
   ```
   <工作区>/.dsh/skills/c-lab-report/
   ```
2. 确认 `<工作区>/.dsh/skills/c-lab-report/SKILL.md` 存在（**不能再嵌套一层目录**，DSH 只认这一层）。
3. 新开一轮对话，说「用 c-lab-report 做实验N」即可；当轮装完当轮调不到，下一轮才出现在技能表。

要让**多个工作区共用一份**（不必复制多份），在该工作区建 junction：

```bat
cmd /c mklink /J "E:\work\.dsh\skills" "D:\Skill\.dsh\skills"
```

## 2 依赖

| 依赖 | 用途 | 缺失后果 |
|---|---|---|
| Windows + **Microsoft Word** | 全部读写 .doc 走 COM | 完全不能出稿 |
| Python 3.8+ | 运行脚本 | — |
| `pywin32` | Word COM / 截图（win32gui） | 不能读写文档、不能截图 |
| `Pillow` | 截屏裁图 | 不能截图 |
| `matplotlib` + `numpy` | 画流程图 | 不能画流程图 |
| **Dev-C++ 5.11** | 截代码图/运行图 | 只能出流程图+文字稿 |
| 其自带 MinGW `gcc` | 编译验码 | 不能自动验输出 |
| 屏幕缩放 **150%** | 截图按此校准 | 其他缩放下字号观感不同（需按 `references/screenshot-spec.md` 重算） |

安装依赖：

```bat
pip install pywin32 Pillow matplotlib numpy
```

> 注意：用一个**装了这些包的解释器**跑脚本。DSH 自带的 python 通常没有 pywin32/matplotlib，请用系统 Python 或 Anaconda。

## 3 换机 5 步

```bat
:: 1 自检（会列出本机其他解释器及依赖情况）
<python> scripts\setup.py --check

:: 2 写配置（路径不同才需要；相同可跳过）
<python> scripts\setup.py --devcpp "C:/Dev-Cpp/devcpp.exe" --gcc "C:/Dev-Cpp/MinGW64/bin/gcc.exe"

:: 3 放任务目录：一个实验一个目录，模板 学号-姓名-实验N-….doc 与 .c 同级
:: 4 开工核对（有差异会退出码 3，先问用户）
<python> scripts\preflight.py --template 学号-姓名-实验五.doc --dir 实验5

:: 5 出稿
<python> scripts\build.py --template 学号-姓名-实验五.doc --student 学号-姓名 ^
    --plan work\plan.json --summary work\summary.json --ref 参考成品.doc --skip 3,4,5 --clean
```

## 4 配置（可选）

优先级：**环境变量 > `config.json` > 自动探测 > 内置默认值**。
作者机器上不加 `config.json` 时，行为与旧版完全一致。

`config.json`（由 `setup.py` 生成，放 skill 根目录）：

```json
{
  "devcpp": "D:/Dev-Cpp/devcpp.exe",
  "gcc": "D:/Dev-Cpp/MinGW64/bin/gcc.exe",
  "scale": 1.5
}
```

对应环境变量：`CLAB_DEVCPP`、`CLAB_GCC`、`CLAB_SCALE`。

## 5 分享时请剔除

| 不要发 | 原因 |
|---|---|
| `config.json` | 是对方机器的路径，发了反而误导 |
| `scripts/__pycache__/`、`scripts/_backup_*/`、`scripts/work/` | 缓存与本人备份 |
| 任何 `.doc`/`.pdf`/`.c` 作业成品 | 含个人学号姓名与成绩 |
| `dbg_page.py` 一类本地调试脚本 | 硬编码了作者机器路径 |

`D:\Skill\share\pack.py` 打包时已自动排除以上内容（`python share/pack.py`）。

## 6 验证装好了

```bat
<python> scripts\setup.py --check
<python> scripts\status.py --dir 某个含模板的目录
```

`setup.py --check` 全 `[OK]` 即可出稿；`[WARN]` 项按提示处理（gcc、缩放不会阻断流程图）。

## 7 与作者的差异

- 截图依赖**屏幕**：运行期间不要最小化 Dev-C++、不要切到全屏应用。
- 落单（标签在页底、图翻页）是 Word 表格行内分页的固有问题，skill 只出清单、不自动改版。
- 只交 `.doc`，不导出 PDF。
