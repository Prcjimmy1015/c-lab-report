# c-lab-report

> **《C 语言实验（训）报告》全自动补全/重建技能**（DeepSeek Harness Skill）
>
> 一份模板 + 若干 `.c` 文件丢进去，它自己完成：写代码 → 编译验输出 → 画流程图 → 驱动 Dev-C++ 截代码图与运行图 → 按模板标签槽位配图 → 写实验总结 → 结构/自洽/落单验收 → 清理中间产物。

[![skill](https://img.shields.io/badge/DSH-Skill-4b5563)](#)
[![platform](https://img.shields.io/badge/platform-Windows-0ea5e9)](#)
[![python](https://img.shields.io/badge/python-3.8%2B-3776ab)](#)

---

## 一、装它（30 秒）

### 方式 A：让 AI 自己装（推荐）

把仓库克隆或解压到本地任意目录，然后对你的 AI 助手（任何能读写文件的 Agent）说一句：

```
帮我安装这个 skill：D:\path\to\c-lab-report
```

AI 会读 [AGENTS.md](AGENTS.md) 并照做：复制到 `<工作区>\.dsh\skills\c-lab-report\` → 运行自检 → 把缺的东西列给你。

### 方式 B：下载发行包（国内网络最稳）

打开仓库的 [Releases](https://github.com/Prcjimmy1015/c-lab-report/releases) 页，下载 `c-lab-report-v1.0.0.zip`，解压后把目录**改名成 `c-lab-report`**（zip 里可能带 `-main` 后缀），放到工作区 `.dsh/skills/` 下。

> GitHub 的 Code → Download ZIP 走 `codeload.github.com`，部分网络环境会失败；Releases 资产走另一条线路，更稳。

### 方式 C：手动装

```bat
:: 1. 放到工作区的技能目录（必须是这一层，不能多套一层）
xcopy /E /I c-lab-report "<你的工作区>\.dsh\skills\c-lab-report"

:: 2. 自检（会告诉你缺什么、本机还有哪些解释器可用）
python scripts\setup.py --check

:: 3. 路径不同就写配置
python scripts\setup.py --devcpp "C:/Program Files (x86)/Dev-Cpp/devcpp.exe"
```

> DSH 只扫描 `<工作区>/.dsh/skills/<名字>/SKILL.md`。装完**当轮**调不到，**下一轮对话**才出现在技能表，这是正常现象。
>
> 想多个工作区共用一份：`cmd /c mklink /J "另一个工作区\.dsh\skills" "<你的工作区>\.dsh\skills"`

---

## 二、初始化（装完必须做一次，缺一项就出不了稿）

| # | 事项 | 说明 | 缺了会怎样 |
|---|---|---|---|
| 1 | **Windows** | 全链路依赖 Word COM + 屏幕截图 | 无法运行 |
| 2 | **Microsoft Word** | 模板/成品都是 `.doc`（Word 97-2003），读写全走 COM | 完全出不了稿 |
| 3 | **Python 3.8+** 且装 `pywin32`、`Pillow`、`matplotlib`、`numpy` | `pip install pywin32 Pillow matplotlib numpy` | 缺 pywin32 不能读写文档/截图；缺 matplotlib 不能画流程图 |
| 4 | **Dev-C++ 5.11** | 默认认 `D:\Dev-Cpp\devcpp.exe`；装在别处用 `--devcpp` 指定 | 不能自动截图，只能出流程图 + 文字稿 |
| 5 | **其自带 MinGW gcc** | 默认 `D:\Dev-Cpp\MinGW64\bin\gcc.exe` | 不能编译验码（仍可出流程图） |
| 6 | **屏幕缩放 150%** | 截图按此校准字宽/行距 | 其他缩放下截图观感与样例不同（可接受，需按 `references/screenshot-spec.md` 重算） |
| 7 | 屏幕可独占 | 截图期间不能最小化 Dev-C++、不能切全屏应用 | 截出的图会缺内容 |

**自检通过的样子**：

```
== c-lab-report 环境自检（D:\anaconda3\python.exe）
  [OK]   python-docx 已安装
  [OK]   Word COM 已注册
  [OK]   Pillow 已安装
  [OK]   matplotlib 已安装
  [OK]   numpy 已安装
  [OK]   Dev-C++：D:/Dev-Cpp/devcpp.exe
  [OK]   gcc：gcc.exe (tdm64-1) 4.9.2
  [OK]   截图基准缩放：1.50
```

全 `[OK]` 才算初始化完成。`[WARN]` 不阻断（gcc/缩放），`[FAIL]` 必须解决。

> **用哪个 Python**：DSH 自带的解释器通常没有 pywin32/matplotlib。`setup.py --check` 缺依赖时会自动列出本机其他解释器及各自装了什么，挑一个全 OK 的跑，例如 `D:\anaconda3\python.exe scripts\setup.py`。

---

## 三、怎么用

### 一句话触发

```
用 c-lab-report 做实验五，模板和 .c 在 实验5\ 目录
```

AI 会按 `SKILL.md` 的七步流程走，中间**只在两种情况停下来问你**：

1. **开工核对发现差异**（模板里多出没有槽位的栏目、代码文件数少于任务组、出现未知标签）→ 退出码 3/4，把清单给你，等你答复；确认后加 `--ack-diff` 继续。
2. **需要你定内容**（比如模板里的「（3）分析以上二者的异同」没有槽位、要写还是留空）。

### 它自己决定、不烦你的事

| 情况 | 处理 |
|---|---|
| 代码 > 54 行（超一屏） | 只跳过「源代码」截图，运行截图照拍 |
| 输出滚出终端 / 代码含 `rand`、`srand` | 只跳过「运行结果」截图 |
| 多种情况叠加 | 分别跳过对应项 |
| 流程图 | **始终画**（只有题目没要求时才空） |
| 图片尺寸 | 按每张图自己的像素尺寸等比缩放（代码图限高 480，流程图 ≤340×400，并排合计 ≤400） |

### 交付物

- **只交 `.doc`**，不导出 PDF（PDF 已按要求移除）。
- 成品写在模板同目录，文件名 `学号-姓名-实验N-….doc`。
- 中间产物放同级 `work\`，验收通过后 `build.py --clean` 自动删。

### 常用命令

```bat
:: 开工核对（有新增/缺失 → 先问你）
python scripts\preflight.py --template 202503120106-孙海晋-实验五.doc --dir 实验5

:: 一键出稿（插图 + 总结 → 验收 → 自洽 → 清理）
python scripts\build.py --template 202503120106-孙海晋-实验五.doc --student 202503120106-孙海晋 ^
    --plan work\plan.json --summary work\summary.json --ref 参考成品.doc --clean

:: 只补一个槽位的图（不重排整篇）
python scripts\patch_slot.py --doc 成品.doc --ord 14 --images a.png,b.png

:: 就地改总结
python scripts\edit_summary.py --doc 成品.doc --text-file summary.txt

:: 盘点现状（页/段/图/槽/总结字数/空槽）
python scripts\status.py --dir 实验5
```

---

## 四、目录结构

```
c-lab-report/
├── SKILL.md                     # 技能主入口（DSH 读这个）
├── INSTALL.md                   # 详细安装/依赖/配置/剔除清单
├── AGENTS.md                    # 给 AI 的安装协议（"帮我装这个 skill" 时读它）
├── README.md                    # 你正在看的
├── config.example.json          # 配置模板（复制成 config.json 再改）
├── references/                  # 模板契约、截图规格、流程图规格、插图与验收
└── scripts/
    ├── setup.py                 # 换机自检 + 生成 config.json
    ├── preflight.py             # 开工核对（差异闸门）
    ├── build.py                 # 一键出稿
    ├── capture_codes.py         # 截 Dev-C++ 代码图
    ├── capture_runs.py          # 编译 + 运行 + 截运行结果
    ├── flow_from_code.py        # 从 .c 生成流程图
    ├── fill_report.py           # 按槽位插图 + 写总结
    ├── verify_report.py         # 结构与落单验收
    ├── consistency_check.py     # 内容自洽检查
    ├── status.py                # 盘点
    └── patch_slot.py / edit_summary.py / add_para.py / ...
```

---

## 五、已知边界

| 不能做 | 原因 |
|---|---|
| 非该系列模板（版式不同、正文不在表格里） | 定位逻辑绑定模板契约，见 `references/template-contract.md` |
| 没有 Dev-C++ 或屏幕不可用 | 只能出流程图 + 文字稿，代码/运行图需人工补 |
| 报告版式重排 | 只按槽位填内容，不动表格结构 |
| 导出 PDF | 已按要求移除 |
| 消除全部落单 | Word 表格行内分页无法程序控制，只输出清单（页 / 标签 / 任务） |

落单（标签在页底、图翻到下一页）是已知固有问题，skill 只**报告**、不自动改版；需要压时人工在 Word 里挪。

---

## 六、配置优先级

**环境变量 > `config.json` > 自动探测 > 内置默认值（作者机器路径）**

| 配置项 | 环境变量 | 默认 |
|---|---|---|
| Dev-C++ 路径 | `CLAB_DEVCPP` | `D:/Dev-Cpp/devcpp.exe` |
| gcc 路径 | `CLAB_GCC` | `D:/Dev-Cpp/MinGW64/bin/gcc.exe` |
| 屏幕缩放 | `CLAB_SCALE` | `1.5` |

`config.json` 由 `setup.py` 生成，**不要提交到仓库**（已在 `.gitignore`）。

---

## 七、License

MIT，见 [LICENSE](LICENSE)。
