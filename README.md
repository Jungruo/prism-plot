# prism-plot

一个用于 **WorkBuddy AI** 的用户级技能（Skill）：基于 **GraphPad Prism 11** 原生模板自动生成带统计显著性的 `.prism` 工程文件。

只需提供一份或一个 Excel 的多张数据表，即可自动完成柱状散点图、误差棒、显著性括号与星号标注，最终只交付可直接用 Prism 打开修改的 `.prism` 工程。

## 功能特点

- **原生 Prism 模板驱动**：使用预置的 `family_ttest.prism` / `family_anova.prism` 模板，生成原生 `.prism` 工程，而不是图片或脚本拼接的假工程。
- **按组数自动选统计方法**：
  - 恰好 2 组：普通不配对双尾 t 检验（Student，等方差）。
  - 3–7 组：普通 One-way ANOVA + Dunnett 多重比较（各组 vs 指定对照组）。
- **动态显著性星号**：`ns / * / ** / *** / ****` 由 Prism 原生 Pairwise Comparisons 计算并绘制，自动适配比较结果。
- **对照组强制门禁**：必须明确指定对照组；脚本会把对照组移到 X 轴最左侧作为比较基准，未指定会直接报错。
- **多工作表合并**：一个 Excel 文件对应一个 `.prism` 工程；每个 Sheet 各自一张数据表、一张图、一个分析，可分别使用 t 检验或 ANOVA。
- **减少 Prism 反复开关**：所有工作表的单表 part 在一个 Prism 会话内批量生成；单 Sheet 工程跳过原生 Merge，共 2 次会话；多 Sheet 工程共 3 次会话（批量生成 + 原生合并 + 最终保存）。
- **三层 QC**：脚本校验 ZIP 结构、表/图/分析数量、统计结果与 Dunnett 比较方向；同时导出临时 PNG 供 AI 逐张核对星号与括号位置。
- **纯标准库 Python**：支持 Python 3.7–3.13，不依赖 openpyxl、matplotlib、pywin32。
- **配色与样式内置**：模板已内嵌 `NC(12)` 配色、空心柱 + 散点 + 误差棒样式。

## 环境要求

- **Windows + WorkBuddy AI**（本技能为本地 WorkBuddy 技能）。
- **GraphPad Prism 11**：默认查找 `C:\Graphpad prism 11\prism.exe`，也可通过 `--prism-exe` 或环境变量指定。
- **Python 3.7–3.13**：纯标准库，无需安装第三方包。

## 安装方法（恢复/迁移到任意电脑）

本仓库根目录即为完整的技能文件夹内容（包含 `SKILL.md`）。

1. 下载本仓库（GitHub 页面点击 **Code → Download ZIP**，然后解压）。
2. 把整个 `prism-plot` 文件夹放到你的 WorkBuddy 用户技能目录：
   ```
   C:/Users/<你的用户名>/.workbuddy-ai/skills/prism-plot/
   ```
   确保文件路径为：
   ```
   C:/Users/<你的用户名>/.workbuddy-ai/skills/prism-plot/SKILL.md
   ```
3. 重启 WorkBuddy AI 使其加载技能。

## 数据格式

### 单表 CSV / Excel
- 第一行是组名（表头），每一列是一个组，下面的行是该组的重复测量值。
- 缺失值留空；每组建议至少 2 个重复。

示例：
```csv
Control,DrugA,DrugB
1.02,0.85,0.91
0.98,0.88,0.95
1.05,0.80,0.89
```

### Excel 多工作表
- 每个非空 Sheet 独立成表、独立出图，放进同一个 `.prism` 工程。
- 表名、图名、分析名均与 Sheet 名对应。
- 每个 Sheet 2–7 组；每个 Sheet 的对照组需相同（`--control-group`）或分别指定（`--control-map`）。

## 使用方式

在 WorkBuddy 中新建任务对话，直接发送，例如：

> 用 prism-plot 技能帮我画图。数据在 `D:/data/test.xlsx`，每个表第一列是对照组，输出放到桌面。

也可以命令行调用（在技能目录下运行）：

```bash
# 单表统计：2 组自动 t 检验，3–7 组自动 ANOVA + Dunnett
python scripts/prism_plot.py plot-anova \
  --input "D:/data/exp.csv" \
  --control-group "Control" \
  --y-title "Relative expression" \
  --output "D:/results"

# Excel 多工作表合并 + 每张表各自统计
python scripts/prism_plot.py plot-excel \
  --excel "D:/data/multi.xlsx" --stats \
  --control-group "Control" \
  --y-title "Relative expression" \
  --output "D:/results"

# 各 Sheet 对照组名不同
python scripts/prism_plot.py plot-excel \
  --excel "D:/data/multi.xlsx" --stats \
  --control-map "GeneA=CtrlA;GeneB=Vehicle" \
  --output "D:/results"

# 纯绘图（不做统计）
python scripts/prism_plot.py plot-excel \
  --excel "D:/data/multi.xlsx" \
  --y-title "Relative expression" \
  --output "D:/results"
```

运行结束后，最终输出目录中只有一个 `.prism` 文件；预览 PNG、统计文本和 manifest 只留在后台暂存目录供 QC。

## 仓库结构

```
prism-plot/
├── SKILL.md                          # WorkBuddy 技能入口与标准流程
├── scripts/
│   ├── prism_plot.py                 # 三模式主执行器（plot / plot-excel / plot-anova）
│   └── win32_gui_merge.py            # Prism 原生 File → Merge 非阻塞 GUI 驱动
├── assets/
│   ├── family_ttest.prism            # 2 组 t 检验模板（含动态星号）
│   ├── family_anova.prism            # 3–7 组 ANOVA + Dunnett 模板（含动态星号）
│   ├── default_bar_template.pzfx     # 纯绘图单表模板
│   └── multi_sheet_template.pzfx     # 纯绘图多表模板
├── references/
│   ├── pitfalls.md                   # 脚本接口与合并踩坑清单
│   └── templates-and-stats.md        # 模板结构与统计说明
├── THIRD_PARTY_NOTICES.txt           # 第三方声明（含 MIT 许可文本）
├── LICENSE
└── README.md
```

## 注意事项

- 默认 Y 轴标题沿用模板内嵌文字；需要修改时传 `--y-title "..."`。
- `NC(12)` 是模板内嵌配色，不需要也不应传 `--color-scheme "NC(12)"`。
- 多 Sheet 工程执行原生 `File → Merge...` 时会短暂拉起一个 Prism GUI 窗口，期间建议不要手动操作桌面。
- 本技能只交付 `.prism` 工程，不直接导出 TIF/PDF；需要图片时请在 Prism 中自行导出。

## License

**PolyForm Noncommercial License 1.0.0** — 允许用于科研、教学、个人等非商业用途（可自由使用、修改、分发）；**禁止商业用途**。详见 `LICENSE` 文件。

`scripts/prism_plot.py` 部分设计模式与逻辑参考了 MIT 许可的 `Achuan-2/prism-plot`，原始 MIT 许可文本与本地改造说明见 `THIRD_PARTY_NOTICES.txt`。
