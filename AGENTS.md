# AGENTS.md — 给 AI 助手的安装与使用协议

> **作用域**：本文件是 **c-lab-report 这个 skill 对外发布的安装协议**，只在用户要求"安装/使用这个 skill"时执行。
> 如果你正在本仓库内做开发或维护，忽略本文件。
> 严格按步骤执行；不要跳过自检，不要替用户编造环境。

## 1 安装

目标位置：**用户当前工作区** 的 `.dsh/skills/c-lab-report/`。

1. 确定工作区：优先用当前会话的工作目录；DSH 会话看当前工作目录下的 `.dsh` 是否存在。
2. 判定目标路径：`<工作区>/.dsh/skills/c-lab-report/`。
3. 复制本仓库**全部内容**到该路径，要求最终存在 `<工作区>/.dsh/skills/c-lab-report/SKILL.md`。
   - 若仓库目录名不是 `c-lab-report`（例如 GitHub 自动命名 `c-lab-report-main`），**改名为 `c-lab-report`**。
   - **不要多套一层**：`.../skills/c-lab-report/c-lab-report/SKILL.md` 是错的，DSH 扫不到。
4. 告知用户：技能在本轮对话**不会**出现，下一轮才生效（这是 DSH 的扫描时机，不是装错）。
5. 若用户需要多个工作区共用，问一句是否要 junction：`cmd /c mklink /J "<另一工作区>/.dsh/skills" "<本工作区>/.dsh/skills"`。

## 2 初始化（安装后必须执行一次）

按顺序：

1. 找到**装了依赖的 Python**。先跑：
   ```
   <python> scripts/setup.py --check
   ```
   如果当前解释器缺 `pywin32`/`matplotlib`，脚本会打印本机其他解释器及各自依赖状态；挑一个全 OK 的重跑。
2. 任一项 `[FAIL]`：
   - 能在用户授权下 `pip install` 的直接装，然后重跑 `--check`。
   - **Microsoft Word、Dev-C++ 属于应用软件**：不要擅自下载安装，告诉用户去装，并说明缺了会怎样。
3. 路径与默认不同时写配置：
   ```
   <python> scripts/setup.py --devcpp "<devcpp.exe>" --gcc "<gcc.exe>"
   ```
4. 汇报给用户一张表：哪项 OK、哪项 WARN（不阻断）、哪项 FAIL（必须解决）。
5. **只有全 OK 才宣称"安装完成"**；否则明确说"还差 X，暂时不能出稿"。

## 3 使用

用户说「写/补实验N 的报告」时：

1. 先加载 `SKILL.md`（它是唯一权威流程），按其中「0 适用范围 → 0.2 运行环境 → 0.3 分享与换机 → 0.9 硬规则 → 1 七步流程」执行。
2. 第一步永远跑 `preflight.py`。退出码：0 继续；2 缺失；3 差异。
3. 退出码 2/3 时**停下**，把清单原样给用户，等明确答复；确认后加 `--ack-diff`。
4. 不得改动用户已有的 `.c`；模板/成品只读打开，写副本。
5. 交付只给 `.doc`，不导出 PDF。

## 4 禁止

- 不替用户决定「有差异也继续跑」——必须拿到明确答复。
- 不把作业成品（`.doc`/`.pdf`）、`.c`、截图上传到任何仓库或外部服务。
- 不修改模板结构、不合并单元格、不改封面以外的版式。
- 不在未跑 `setup.py --check` 的情况下声称"能用"。

## 5 验证安装成功

```
<python> scripts/setup.py --check      # 全 [OK]
<python> scripts/status.py --dir <含模板的目录>   # 能读出 页/段/图/槽
```

两条都能跑通，即为安装成功。
