# Dev-C++ 截图规格（2026-11 实测）

## 1 环境硬值

| 项 | 值 |
|---|---|
| 编辑器 | `D:\Dev-Cpp\devcpp.exe`（TDM-GCC 4.9.2，默认 gnu89） |
| 编译器 | `D:\Dev-Cpp\MinGW64\bin\gcc.exe` |
| 屏幕 | 2560×1600 @150% |
| 编辑器字体 | Consolas 10 → 屏上字宽 ≈10.5px、行高 ≈22.5px |
| 视口上限 | 约 64 行（最大化后） |
| 控制台 | `#0C0C0C` 底、`#CCCCCC` 字，`ConsolePause=1` → 结束停在「请按任意键继续」 |

**关键**：`devcpp.exe` 未声明 DPI 感知，Windows 把它 96dpi 渲染后放大 1.5×，所以字是虚的、带 ClearType 彩边 —— 旧图就是这样。必须**屏幕抓取**（`ImageGrab`），不能用 `PrintWindow`（那是清晰的 96dpi 位图，和旧图放一起明显两套）。抓图脚本开头必须 `SetProcessDpiAwareness(2)`，否则拿到的是缩放后的坐标。

## 2 窗口与控件

| 目标 | 识别方式 |
|---|---|
| 主窗口 | 可见 + `GetClassName == 'TMainForm'` + 标题含文件名 |
| 编辑器 | 子控件 `'TSynEdit'` |
| 标签条/左边缘 | 子控件 `'TPageControl'` 且 `rect[0] >= 200`（避开左侧工程面板） |
| 控制台 | 可见 + 标题含 `<name>.exe` |

## 3 代码图

1. `taskkill /F /IM devcpp.exe` → `subprocess.Popen([devcpp, 源文件])` → 等 6.5–7s。
2. 主窗 `ShowWindow(SW_MAXIMIZE)`（不修改用户窗口尺寸记录）。
3. 取 bbox = (`pcx0, pcy0, synx1, syny1`) 抓屏。
4. 裁切：暗像素（`sum(RGB) < 420`）的行/列包围盒，右 +16px、下 +14px，顶部保留标签条（y 从 0 开始）。
5. 连拍 2–3 张取"无竖线光标"的那张（差异像素最少）。

行内宽高参考：宽 ≈ 71 + 最长行字符数 × 10.5；高 ≈ 45 + 行数 × 22.5。只用于判断会不会超出视口，不用于摆窗口。

## 4 运行图

1. 点编辑器内部（`SetCursorPos` + 鼠标左键）拿到焦点 → `F11`（VK `0x7A`）。
2. 轮询 30×0.4s 找标题含 `<name>.exe` 的窗口。
3. 点控制台内部聚焦 → 逐行 `keybd_event` 输入 → 每行回车。
4. 可选：读控制台全文比对期望（`conread.py`，见 §6）。
5. 抓控制台窗口 bbox → 存 raw → 裁到**亮像素**（`max(RGB) > 70`）包围盒，四边 +8~12px。
   - 必须屏蔽：顶部 50–60px（标题栏/标签栏）、底部 20–40px、右侧 20–70px（滚动条）。
   - 结果里只有纯黑底和文字，和实验三一致。
6. 回车关控制台 → `devcpp` 进程 `terminate()`。

## 5 输入按键

| 字符 | VK |
|---|---|
| 0–9 | 0x30–0x39 |
| 空格 | 0x20（keybd_event 会被终端吞；现用 SendInput Unicode，见 capture_runs.type_text） |
| `-` | 0xBD |
| `.` | 0xBE |
| 回车 | 0x0D |
| F11 | 0x7A |

字母/大写/中文输入不要用 keybd_event（受输入法与键盘布局影响）：需要时改用 `SendMessage(WM_CHAR)` 或直接以程序内重定向做验证。

## 6 读控制台文本（验证输出用，尽力而为）

`AttachConsole(pid)` + `ReadConsoleOutputCharacterW` 读可视区。**必须在独立进程里做**：调用前要 `FreeConsole()`，会摘掉当前进程的控制台，主进程里做会丢 stdout。故 `conread.py <pid>` 用 `subprocess.run` 调用，父进程只看它的 stdout。

坑：在 ConPTY / 沙箱终端（例如 DSH 的 bash）里，`AttachConsole` 返回 ERROR_ACCESS_DENIED(5)，读到空串。此时脚本不判失败，只打印提示；**改用截图核对**——把 `.png` 交给读图工具，逐字比对期望输出。普通 PowerShell / cmd 窗口下可以正常读。

另一个坑：控制台窗口的 pid 属于 `ConsolePauser.exe`，`GetWindowThreadProcessId` 拿到的不是程序本身；要按进程名找 `<name>.exe` 再 attach。

## 7 跳过规则（任一满足即不自动截图）

| 条件 | 判据 |
|---|---|
| 代码过长 | `.c` 行数 > 54（视口约 64 行，留 10 行余量） |
| 输出过长 | 输出滚出控制台可视区（读控制台时首行不是程序起始提示） |
| 随机 | 源码含 `rand` 或 `srand`（每次输出不同，截图不可复现） |

跳过的任务：槽位留空，交付说明里写题号 + 原因，由用户手截。

## 8 失败模式

| 症状 | 原因 | 处理 |
|---|---|---|
| 找不到主窗口 | 启动慢 / 已有实例 | 等更久；先 `taskkill` 全部 `devcpp.exe` |
| 控制台不出现 | 编译失败 | 截图/读日志留证，报错回写码，别拍 |
| 图里带光标 | 闪烁竖线 | 连拍取无光标帧 |
| 裁出大片黑 | 控制台未输出完 | 等 `ConsolePause` 提示出现再拍 |
| 字宽不是 10.5px | 屏幕缩放不是 150% | 按实测比例换算；先在屏幕上量一行已知字符数 |
| QuickEdit 卡住 | 误点控制台内部选区 | 发送 `Esc`；程序恢复后重来 |
| `SetForegroundWindow` 报 no error message | 前台窗口被别的进程（Word、浏览器）占着，Windows 拒绝抢焦点 | 关掉抢占前台的窗口，用 `--names 该文件 --force` 只补这一张；整批会在此中断 |
| 已有 Dev-C++ 实例 | 新进程起来就退出 | 先 `taskkill /F /IM devcpp.exe`，或加 `--force` |
