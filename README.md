# ExcelCalc

Windows 任务栏上的算式条 + 随手可开的表格面板。  
A Windows desktop calculator that lives in the taskbar, with an embedded spreadsheet panel.

- 下载 / Download: [最新版 ExcelCalc v6.3](https://github.com/xiaoyu7044/excel-calc/releases/latest)
- 更新记录 / Changelog: [CHANGELOG.md](CHANGELOG.md)
- 许可证 / License: [MIT](LICENSE)

## 功能特性

### 任务栏算式条（纯 Win32，常驻不占内存）

- 贴在任务栏上：Win11 放在开始按钮左侧，Win10 嵌在通知区左侧；找不到任务栏时退回贴底的 AppBar；按住底栏（输入框外空白处）可拖到任意显示器
- 跟随系统深浅色主题与强调色（任务栏、输入框、面板同步换色）
- 输入算式回车即算（按 `=` 也直接出结果），结果自动复制到剪贴板
- 边输入边预览结果（停顿 0.15 秒即出），出错按回车显示具体原因（如「括号未闭合」「除以 0」「未知函数 xxx」）
- 支持 `+ - * / % ^ ( )`、`sqrt sin cos tan sind cosd tand asin acos atan abs ln log log10 exp floor ceil round mod pow min max`、`pi`、`e`；`sin/cos/tan` 用弧度，`sind/cosd/tand` 用角度（`sind(30)` = 0.5）；`asin/acos/atan` 返回弧度，`asind/acosd/atand` 返回角度。多参数函数如 `min(3,1,2)`、`round(x,2)`、`log(8,2)`，另有阶乘 `5!`、组合 `C(n,k)`、排列 `P(n,k)` 和上次结果 `ans`（如 `ans*2`）
- **单位感知算式**：`3.5m + 250mm`、`10kN * 2m` → 20 kJ、`50mm^2 * 235MPa` → 11.75 kN、`sqrt(400mm^2)`、`hypot(3m,4m)`；量纲（L/M/T）自动推导并配 SI 前缀（`100kN/50mm^2` → 2 GPa），量纲不符明确报错（长度 + 力），无量纲数按同单位补齐（`10kN * 2`）
- **变量与自定义函数**：`a=3m`、`b=a*1.1`、`2a+1`；`def hole(a,b)=sqrt(a^2+b^2)`、`hole(3m,4m)` → 5 m；`del a`、`undef hole`、`M+ / M- / MR / MC / MS`；变量、函数、内存都持久化（注册表），重启还在
- **求解 / 插值 / 工程常数**：`solve(0.5*x*235=11.75, x)` 求解一元方程；`interp(5.5, 5,10, 6,13)` → 11.5 查表插值；内置常数 `g0`、`rho_steel`、`e_steel`、`gan_steel`、`e_conc`、`rho_conc`、`rho_water`、`rho_sea`、`patm`、`c0`、`rg`、`na`、`kb`、`hpl`
- **进制与位运算**：字面量 `0x1F`、`0b1010`、`0o17`；运算符 `& | << >> ~`、`xor(a,b)`；`hex(255)` → 0xFF、`bin(10)` → 0b1010、`oct(8)` → 0o10
- **输入辅助**：拼写纠错（`sqrtt(4)` → 提示「是不是 sqrt？」）；粘贴多行时取第一条可算的行，自动去掉 `=` 前缀、全角空格和尾部分号
- 百分比按计算器语义：`200*15%` = 30、`200+10%` = 220、`200-10%` = 180、`10%` = 0.1；取模用 `mod(a,b)`
- 连算：出结果后直接输入 `+5` / `*2` / `/3` 会接着上次结果算；输入框为空按回车把上次结果填回
- 计算历史：输入框 ↑/↓ 翻看上次算过的算式，或右键菜单「历史记录」点选填回（默认保存最近 200 条，工具面板「历史」里可调 20~200，支持搜索与 ⭐ 收藏置顶，重启保留）
- 工具面板（顶部「工具」按钮）：草稿纸（多行算式、`r1` 引用第 1 行结果，可导出 `.md / .csv`，勾选条目用于卡片图）、批量计算（多行数据 + 算式模板）、卡片图（勾选/最近 8 条结果画图并复制）、常数库、变量（查看/删除/添加变量与自定义函数，导出导入 `.txt`）、历史（搜索/收藏/保留条数）
- 输入联想：输入函数/单位/算式到第 2 个字母时弹出候选（函数带参数签名和中文说明、单位带分类、历史算式），↑↓ 选择、Tab 或鼠标点击接受、Esc 收起；接受函数自动补 `()` 并把光标放进括号
- 换算目标联想：写到 `to` 后面（`0.10446 MPa to `）直接列出同类可换算单位，右侧显示换算结果预览；`->`、`→` 同样触发，继续打字按前缀筛
- 括号自动成对：输入 `(` 立即补上 `)`、光标留在中间；光标后已有 `)` 时再键入 `)` 直接跳过、不重复插入；退格删空 `()` 时成对删除；回车时漏写的右括号也会自动补齐（如 `sqrt(9` 直接回车 = 3）
- 结果区放得下时带算式回显（`200*15% = 30`），放不下只显示结果；出错时结果文字变为红色；设置里可选结果有效位（10 / 12 / 15 位）和千分位分隔
- 内联单位换算：`10 m to mm`、`5 in to mm`、`100 °C to °F`、`1 kip to kN`（也认 `->` 和 `→`），复用 `unitconv.json` 单位词典
- 兼容中文输入法打出的全角符号：`× ÷ ％ ＾` 与全角括号/数字/小数点自动按半角算式计算
- 开机启动（托盘右键菜单）、托盘图标左键开合面板
- **命令行接口**：`ExcelCalc.exe -e "10kN*2m"`（可多次）、`--json`、`--stdin` 逐行读、`-v`、`-h`；`--stdin` 里也能存变量/定义函数，例如 `a=3m`、`def stress(P,A)=P/A`，后续行直接用 `2a+1`、`stress(100kN,50mm^2)`。`-e "50mm^2*235MPa" --json` → `{"ok":true,"value":11.75,"unit":"kN",...}`

### 表格面板（WebView2 + Luckysheet）

- 点任务栏上的表格按钮 / 结果区 / 托盘图标弹出，点外部或按 Esc 收起
- 底栏输入的算式或数字会实时同步到表格当前选中的单元格（`=` 开头按公式写入）
- **新建**：清空当前表格，回到空白工作表（有内容时页内确认框确认，不依赖系统弹窗）
- **打开 Excel**：支持 `.xlsx / .xlsm / .xls / .csv`，导入多工作表、公式、数值、合并单元格、列宽行高、数字/日期格式，以及字体/字号/粗体/斜体/下划线/字色/底色/对齐/换行/边框/冻结窗格等样式（上限 5000 行 × 200 列、20 MB）。当前表格有内容时先确认；打开 `.xlsm` 会提示宏不会加载/运行、保存只存 `.xlsx`；超出上限时先确认只载入前 5000 行/200 列；遇到本表格不支持的函数会在打开时列出提示
- **保存 Excel**：导出整个工作簿为 `.xlsx`（公式、格式、列宽行高、合并单元格、批注图片、冻结窗格）；默认沿用原文件名并记住上次目录，可直接覆盖原文件或改名另存；覆盖已有文件前自动把旧文件备份为 `.bak`，保存失败会说明原因
- **最近打开**：托盘右键菜单「最近打开」与顶栏打开按钮旁的下拉列表（最多 8 个），点击即打开
- **拖拽打开**：把 `.xlsx / .xlsm / .xls / .csv` 拖进面板即可打开（先确认是否替换当前内容）
- 打开 xlsx 时公式自动计算（含 openpyxl 等生成、没有缓存值的公式），首屏即显示结果；不支持的函数显示 #NAME? 并提示
- Shift + 鼠标滚轮缩放表格（10% 一档，50%–300%）；不按 Shift 时滚轮照常滚动
- 打开 CSV 自动识别编码：UTF-8（含 BOM）/ GBK（中文 Windows 上 Excel 导出的 CSV）/ UTF-16 LE，中文不再乱码
- **右键菜单**：插入行 / 插入列、删除选中行 / 删除选中列、撤销 / 重做、复制 / 粘贴、底色 / 字色、合并单元格、小数位（常规 / 0 / 0.0 / 0.00 / 0.000 / 0.0000 / 科学）、冻结窗格（首行 / 首列 / 首行+首列 / 取消）、导出当前工作表为 CSV
- **函数联想**：单元格里输入 `=` 后打到第 2 个字母即弹候选（`=SU` → SUM / SUMIF / SUMIFS / SUM…，带参数签名和中文说明），Tab 或点击接受（自动补 `()` 并把光标放进括号，再键入 `)` 会跳过不重复）、Enter 仍提交单元格
- **选区统计**：选中区域后在右下角显示求和 / 平均 / 计数 / 最小 / 最大（超过 5 万格不统计）
- **多工作表**：底部工作表栏常驻，`+` 新增工作表，右键标签可重命名 / 复制 / 删除
- 公式场景自动把全角符号转半角（字符串字面量内保持原样），普通文本不改写；支持中文输入法组合输入
- 面板可调整大小：拖四面边缘或四角即可放大/缩小（宽高下限 380×260，不会拖出屏幕），尺寸自动记住
- 单位词典快捷编辑：底栏右键菜单 →「编辑单位词典…」，直接打开可视化编辑器（没有编辑器则用系统默认程序打开 `unitconv.json`），改完保存退出自动生效
- 面板隐藏后闲置 5 分钟自动释放 WebView2 内存
- **可选自动更新**：若构建时通过 `-DAPP_UPDATE_URL=L"https://你的更新源/..."` 或私有文件 `wv2/update_url.local` 注入了更新源，程序会在启动时后台检查最新版（每天最多自动检查一次，手动检查不受限制；托盘气泡提示，点托盘打开面板查看），托盘/底栏右键菜单也有「检查更新」；下载后校验 SHA-256，弹窗按版本列出从当前版本到最新版本所有落后版本的更新内容，询问「立即更新 / 稍后 / 跳过此版本 / 今天不再提醒」，确认后先把旧版备份到 `backup-prev/` 再替换程序并重启，替换失败自动回滚旧版。只更新程序文件，不动 `unitconv.json`（单位词典）和表格数据。**开源源码不含任何更新服务器地址，默认构建不启用在线更新。**

## 运行要求

- Windows 10 / 11（x64）
- WebView2 Runtime（Win11 自带；Win10 如未安装请到微软官网安装 Evergreen Runtime）

## 安装使用

1. 解压发布包 `ExcelCalc-v6.3.zip`（含 `ExcelCalc.exe`、`UnitConvEditor.exe`、`unitconv.json`、`unitconv-editor.html`、`单位词典规范.md`、`WebView2Loader.dll`、`app/`）
2. 保持 `ExcelCalc.exe`、`WebView2Loader.dll`、`app/` 在同一目录
3. 双击 `ExcelCalc.exe` 运行，底栏会出现在任务栏上

## 从源码构建

在 Linux 上交叉编译（需要 `mingw-w64`）：

```bash
bash build_v4.sh
```

或手动编译：

```bash
x86_64-w64-mingw32-windres wv2/icon.rc -O coff -o wv2/icon_res.o
x86_64-w64-mingw32-gcc -O2 -mwindows -D_WIN32_WINNT=0x0A00 \
  -I wv2/sdk/build/native/include -o ExcelCalc.exe wv2/host.c wv2/icon_res.o \
  -lgdi32 -lmsimg32 -luser32 -lole32 -loleaut32 -luuid -lshell32 -lshlwapi -lcomdlg32 -lwinhttp -lbcrypt -lm -static
```

产物：`ExcelCalc.exe`，需与 `WebView2Loader.dll` 和 `app/` 一起分发。打 ZIP 发布包用 `python3 pack_dist.py <版本号>`（打包脚本）。如需启用在线更新，在私有文件 `wv2/update_url.local` 写入更新源地址，`build_v4.sh` 会自动注入；公开源码默认不启用。

## 目录结构

```
wv2/
  host.c              Win32 + WebView2 宿主（单文件 C）
  app/                界面资源（Luckysheet、SheetJS 本地化，无 CDN）
  ExcelCalc.ico       图标
  sdk/                WebView2 SDK 头文件与 Loader
  update_url.local    可选私有更新源（已 .gitignore，不随仓库发布）
editor/               单位词典编辑器
build_v4.sh           构建脚本
pack_dist.py          发布包打包脚本
```

`dist/` 为本地构建产物，不纳入版本控制。

## 第三方组件

| 组件 | 用途 | 许可 |
|------|------|------|
| [Luckysheet](https://github.com/mengshukeji/Luckysheet) | 表格网格界面 | MIT |
| [SheetJS Community Edition](https://sheetjs.com/) | 读写 `.xlsx` | Apache-2.0 |
| [jQuery](https://jquery.com/) | Luckysheet 依赖 | MIT |
| Microsoft Edge WebView2 SDK | 内嵌浏览器 | 微软软件许可条款 |
| Microsoft YaHei | 界面字体（系统自带） | - |

## 许可

本项目自身代码以 [MIT License](LICENSE) 开源。所依赖的第三方组件（Luckysheet、SheetJS、jQuery、WebView2 SDK）保留其原许可，版权声明与许可全文见 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)。

---

## English

ExcelCalc is a lightweight Windows utility consisting of:

- A native Win32 formula bar docked to the taskbar (Win11: left of Start button, Win10: left of the notification area, AppBar fallback). Type an expression, press Enter, result is copied. Follows system light/dark theme and accent color. The parser is unit-aware (`10kN * 2m` → 20 kJ, `50mm^2 * 235MPa` → 11.75 kN), supports variables and user functions (`a=3m`, `def hole(a,b)=sqrt(a^2+b^2)`), `solve(...)`, `interp(...)`, bitwise/hex literals, and a CLI (`-e`, `--json`, `--stdin`). Drag the bar (outside the input box) to move it to another monitor.
- A spreadsheet panel rendered by WebView2 + Luckysheet. Synced with the bar input, supports New / Open Excel (`.xlsx/.xlsm/.xls/.csv`, multi-sheet, formulas, merges, column widths, row heights), multi-sheet management (bottom sheet bar: add, rename, copy, delete) and Save Excel (whole workbook, reuses the original file name and last folder). In-page confirmation dialogs guard New/Open when the sheet has content.
- Full-width punctuation typed with a Chinese IME is normalized to half-width in formula contexts; IME composition input in cells is supported.
- Auto-update (optional): if the build injects an update feed via `-DAPP_UPDATE_URL=L"https://..."` or the private file `wv2/update_url.local`, the app checks it in the background on startup (at most once per day; manual checks are not throttled; tray balloon, plus "Check for updates" in the tray/bar menu), verifies the download with SHA-256, asks before installing, backs up the previous version to `backup-prev/` (auto-rollback on failure), and preserves `unitconv.json` and spreadsheet data. The open-source tree ships no update server address and online updates stay off by default.

Requires Windows 10/11 x64 and WebView2 Runtime. Build with `bash build_v4.sh` using mingw-w64. Licensed under MIT.
