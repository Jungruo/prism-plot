---
name: prism-plot
description: 'GraphPad Prism 原生模板驱动自动出图（柱状图、散点叠加柱状图、2组不配对 t 检验、3–7组 One-way ANOVA + Dunnett 显著性动态星号、多工作表Excel合并进同一.prism工程出图）。This skill should be used when users ask for 用 Prism 画图、GraphPad 自动作图、One-way ANOVA 显著性分析并标动态星号、指定对照组做比较（2组自动用不配对 t 检验，3组以上用 ANOVA+Dunnett）、只交付 .prism 工程文件供自行修改、一个 Excel 文件对应一个 .prism 工程且多个工作表各自出图/做统计放进同一个工程、按模板换数据重出图。适配本机 Prism 11.0.1 英文版与纯标准库 Python 3.7–3.13。'
description_zh: "用 Prism 11 生成 .prism 原生工程（2组不配对t检验、3–7组ANOVA+Dunnett动态星号；单表或Excel多工作表合进同一工程）"
agent_created: true
---

# Prism 原生模板驱动自动出图（仅交付 `.prism` 工程文件）

## 核心规则（硬性，按用户要求定制）

1. **最终只交付 `.prism` 工程文件（不交付 TIF/PDF/统计 txt 文件）**：
   - 用户需要自己打开 `.prism` 在 Prism 里改图并自行导出格式。所以 `plot`、`plot-excel`、`plot-anova` / `plot-stats` 三种模式的**最终交付目录里都只放一个 `.prism` 文件**，用 `present_files` 只交付这一个 `.prism`（除非用户另外主动要求导出 TIF/PDF）。
   - 脚本会在后台暂存目录里生成临时预览 PNG（stdout JSON 里的 `png_preview_for_qc` / `preview_pngs_for_qc` 字段给出路径）供 **AI 自己用 `ViewImage` 看图核验**，核验通过后只把 `.prism` 交给用户。`manifest.json` 也存放在暂存目录，不放进交付目录。
2. **对照组强制门禁（统计模式）**：
   - 只要做统计显著性（2组 t 检验或 3–7组 ANOVA），**必须先知道用户指定的对照组**。
   - 用户没指定或忘记说对照组时，**必须先停下来问用户**（列出数据里的候选组名），拿到明确答复前绝不运行。绝不默认第 1 组。
   - 脚本层强制：`plot-anova` 的 `--control-group` 必填且必须在列名中；`plot-excel --stats` 要求 `--control-group`（统一对照组）和/或 `--control-map`（各 Sheet 分别指定，格式 `'SheetA=Ctrl1;SheetB=Ctrl2'`），**任何一张 Sheet 的对照组缺失或不在其列名里，脚本直接报错并列出缺失的 Sheet 与候选组名（AI 必须据此去问用户后再跑）**。
3. **按组数自动选择统计方法（普通双侧检验 + 原生 Pairwise Comparisons 动态星号）**：
   - **恰好 2 组** → **不配对 t 检验（普通 Student unpaired t test，等方差、双尾，非 Welch）** + 图上自动显著性星号括号。
   - **3～7 组** → **普通 One-way ANOVA + Dunnett**（各组 vs 指定对照组）+ 图上自动显著性星号括号。
   - 其余组数（1 组或 >7 组）明确报错告知用户上限；Welch t 检验、Tukey 全两两比较、非参数等不在默认支持范围。
   - 星号显示统一格式（已固化在模板 `Format Pairwise Comparisons` 里）：**Plot 第 3 种短横线样式、线宽 `1/2 pt`、黑色实线、`Label direction: Auto`、星号字号 `9 pt`、线到文字距离 `0.15 cm`**，星号级别 `ns / * / ** / *** / ****`（GP 标准，基于多重比较校正 Adjusted P Value）。
4. **Excel 工作流（严格按用户要求）**：
   - **一个 Excel 文件 = 一个 `.prism` 工程文件**。
   - 该 Excel 里的多张工作表（每个非空 Sheet 或 `--sheets` 指定的 Sheet）各自写入一张独立数据表（表名 = Sheet 名）、生成一张独立图（图名 = Sheet 名），放进**同一个 `.prism` 工程**里。
   - 纯绘图多表用 `plot-excel`（默认模板最多 8 张 Sheet，每表最多 7 组；第 1 张表为预留的 `Template extra (unused)` 空白表）。
   - **带统计的多表**用 **`plot-excel --stats`**：每个 Sheet 按自身组数分别自动匹配 t 检验（2 组）或 ANOVA+Dunnett（3–7 组），每个分析独立计算，最后通过 Prism 原生 `File → Merge...` 合并进**同一个 `.prism`**（工程里表、图、分析**恰好等于 Sheet 数量**，没有多余备用表、没有 `Copy of` 前缀，表名/图名/分析名均与 Sheet 名对应）。每个 Sheet 的控制组若都同名可用 `--control-group`，不同名用 `--control-map`。
5. **星标槽位机制（如实告知用户）**：
   - 统计模板固定以 Column A 为第 1 组比较位置，脚本把指定的对照组连同其数据移到第 1 列（其余组按原相对顺序顺延），因此**图上对照组显示在 X 轴最左侧**，交付时顺带说明一句。
6. **配色规则**：
   - 内置模板均已内嵌 `NC(12)` 配色（蓝/橙/绿/红/紫/棕/粉…）和空心柱+散点+误差棒样式。默认**不传 `--color-scheme`**（`NC(12)` 不在 Prism 11 配色列表里，调用 `ApplyColorScheme "NC(12)"` 会报错）；只有用户点名 Prism 11 内置配色（如 `Floral`）时才传。
   - 默认 Y 轴文字为模板内嵌的 `Relative expression of Atp2a2`（或用户模板文字）——用户需要改时加 `--y-title "..."`，用户没提就不改、不追问。
7. **三层 QC 后再交付（不可省）**：
   - 脚本自动校验：`.prism` 有效 ZIP 结构、统计模式表/图/分析数量符合预期（合并模式精确等于 Sheet 数）、无 `Error` 结果、Dunnett 比较全部以指定对照组开头且数量为组数−1、ANOVA 摘要只取 `ANOVA summary` 区段（显式 `GoTo V1` 导出总表、`GoTo V2` 导出多重比较，避免默认标签页串页）。
   - **AI 必须用 `ViewImage` 查看临时预览图**（路径在 stdout JSON 的 `png_preview_for_qc` 或 `preview_pngs_for_qc` 里）：
     - 统计模式：逐个核对图上括号星号/`ns` 与 JSON 中 `comparisons[i].summary`（或 `t_test_result['P value summary']`）完全一致、括号一端确实在指定对照组柱上。有任何不符立即停下报告用户，不交付错误结论。
     - 纯绘图模式：核对柱数、组名标签和数值趋势。
8. **不改动原始文件、不干扰已有 Prism 进程**：
   - 模板和输入文件在纯英文暂存目录（`C:\Users\Public\Documents\prism_skill_work`）复制后操作；脚本末尾只 `Close` 自己打开的文件；执行器只清理本次新增的进程 PID；任务**串行**运行。
   - 多工作表统计先在一个 Prism 会话内批量生成全部单表 part；单 Sheet 跳过原生 Merge，多 Sheet 的原生 Merge 步骤由 `scripts/win32_gui_merge.py` 使用非阻塞 Win32 消息 + 剪贴板真实输入驱动 Prism 11 菜单 `File → Merge...` 完成，完成后自动保存并退出它自己拉起的 GUI。
   - 执行器读取 Prism 日志/完成标记时对 Windows 瞬时 `PermissionError` 做重试容错，避免 Prism 刚写完文件时误报失败。
9. **文件清理只给清单和命令模板，不自行删除**（用户全局规则 4）。跑完按规则 5 简短询问测试中间文件是否清理。

## 本机已验证环境

- **Prism**：GraphPad **Prism 11.0.1 (90) 英文版**，路径 `C:\Graphpad prism 11\prism.exe`（脚本 `find_prism()` 已内置优先识别，无需每次传 `--prism-exe`）。
- **Python**：Bash `python`（3.13）与 PowerShell `python`（3.7.7）均实测通过，纯标准库零依赖。
- **运行速度与会话数**：单表统计约 5–8 秒；多工作表统计先用**一个** Prism 会话批量生成全部单表 part（脚本内逐个 `SetPath → Open → Recalc → Save`，不再每个 Sheet 启动一次 Prism）。单 Sheet 工程跳过原生 Merge，共 **2 次** Prism 会话（批量生成 + 最终保存）；多 Sheet 工程共 **3 次**会话（批量生成 + 原生合并 + 最终保存），5 表约 40–60 秒。请给足命令超时（≥180–300 秒）或后台等待完成；stdout JSON 的 `pipeline` 字段会报告实际会话数。

## 内置模板（全部随 Skill 存放在 `assets/`，独立无外部依赖）
1. **`assets/family_ttest.prism`**：1 张数据表 + 1 张柱状图 + 1 个已选好 A vs B 的**普通非配对 t 检验**分析（Student，等方差双尾）+ 图上 Pairwise Comparisons 动态星号（新格式）。用于 2 组数据（A 放指定对照组，B 放另一组；C–G 列自动置空不参与分析也不画柱，已实测）。
2. **`assets/family_anova.prism`**：1 张数据表 + 1 张柱状图 + 1 个 **One-way ANOVA + Dunnett（对照 Column A）** 分析 + 图上动态星号（新格式）。用于 3～7 组（不足 7 组尾列置空，Prism 自动忽略且不多出括号，已实测）。
3. `assets/default_bar_template.pzfx` 与 `assets/multi_sheet_template.pzfx`：纯绘图单表和纯绘图 8 工位多表模板（无预设统计，内嵌 `NC(12)`）。
> 单表统计输出与多表 `--stats` 合并输出都是干净的 **1 Sheet 对应 1 表 1 图 1 分析**；单表纯绘图模式下默认模板目标表固定为 Table 2（脚本内部处理，用户只收到一个干净的 `.prism`）。

## 常用命令示例

在技能目录 `<SKILL_DIR>`（本机通常为 `C:\Users\<用户名>\.workbuddy-ai\skills\prism-plot`）下运行：

### 1. 单表统计显著性（必须先确认对照组！最终只交 .prism）
```bash
python scripts/prism_plot.py plot-anova \
  --input "D:\data\exp.csv" \
  --control-group "Vehicle" \
  --y-title "Relative expression" \
  --output "D:\results"
```
（别名 `plot-stats` 参数完全相同。2 组自动走 t 检验，3–7 组自动走 ANOVA + Dunnett。返回 JSON 中 `project_prism` 即唯一交付文件，`png_preview_for_qc` 供 AI 看图核验，`anova_summary`/`comparisons` 或 `t_test_result` 供 AI 汇报数值。）

### 2. Excel 多工作表合并进同一个工程 + 每个 Sheet 各自带统计
```bash
# 各 Sheet 共用同一个对照组名（例如都叫 Vehicle）
python scripts/prism_plot.py plot-excel \
  --excel "D:\data\multi.xlsx" --stats --control-group "Vehicle" \
  --y-title "Relative expression" --output "D:\results"

# 各 Sheet 对照组名不同（用 --control-map，格式 Sheet名=对照组名，分号分隔）
python scripts/prism_plot.py plot-excel \
  --excel "D:\data\multi.xlsx" --stats \
  --control-map "GeneA=CtrlA;GeneB=Veh;Exp2=Control" \
  --y-title "Relative expression" --output "D:\results"
```
最终 `output` 下每次生成独立子文件夹，**里面只有 `<Excel名>.prism` 一个文件**。AI 查看返回 JSON 中 `preview_pngs_for_qc` 的各张图核验后，用 `present_files` 只交付这一个 `.prism`，并按 `sheets_stats` 简明汇报每张表的统计方法、对照组与主要显著性结果。

### 3. 纯绘图模式（不做统计、只交 .prism）
```bash
# 单表纯绘图
python scripts/prism_plot.py plot --input "D:\data\bar.csv" --y-title "xxx" --output "D:\results"
# Excel 多表合并纯绘图（不加 --stats）
python scripts/prism_plot.py plot-excel --excel "D:\data\multi.xlsx" --y-title "xxx" --output "D:\results"
```

### 4. 只读环境检查
```bash
python scripts/prism_plot.py doctor
```

## 资源地图

| 文件 | 用途 |
|---|---|
| `scripts/prism_plot.py` | 三模式主执行器（`plot` / `plot-excel`（支持 `--stats`）/ `plot-anova`（别名 `plot-stats`）），统一仅向最终目录输出 `.prism` |
| `scripts/win32_gui_merge.py` | 原生 `File → Merge...` 非阻塞 GUI 驱动模块（剪贴板输入路径、合并多表工程） |
| `assets/family_ttest.prism` | 2 组普通非配对 t 检验单家族模板（新格式动态星号） |
| `assets/family_anova.prism` | 3–7 组 One-way ANOVA + Dunnett 单家族模板（新格式动态星号） |
| `assets/default_bar_template.pzfx`、`assets/multi_sheet_template.pzfx` | 纯绘图模板 |
| `references/pitfalls.md` | 脚本接口踩坑与统计/合并注意事项 |
| `references/templates-and-stats.md` | 模板内部结构、合并原理与扩展说明 |
| `THIRD_PARTY_NOTICES.txt` | 开源参考署名（MIT License） |
