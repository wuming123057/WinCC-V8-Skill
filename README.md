# WinCC V8 AI Skills

面向 **Siemens SIMATIC WinCC V8**（含 **PCS 7 OS 框架**）的工程自动化与只读分析 AI Skills 套件。  
以**“先查手册后执行、先预检后写入、单 STA 连接写后读回、100% 离线回归护航”**为核心原则，覆盖手册查证、项目运维、画面/事件/动态/变量 COM 自动化与零侵扰结构分析。

---

## 技能总览

### 核心技能（5 个）

| Skill | 版本 | 定位 | 是否需要 WinCC | 入口文档 |
|---|---|---|---|---|
| **wincc-overview** | `1.3.0` | 总入口：技能路由、标准 4 阶段作业流与跨技能红线 | 否 | [SKILL.md](./wincc-overview/SKILL.md) |
| **wincc-script-reference** | `1.3.0` | 离线查证 V8.1 VBS / ANSI-C / VBA / HMIGO 手册与示例；新增 **WinCC V8.2 全局 JavaScript** 边界与官方在线文档索引 | 否（仅需 `uv`） | [SKILL.md](./wincc-script-reference/SKILL.md) |
| **wincc-operations** | `1.7.0` | `CCStartStop` 项目启停/冗余停机/备份恢复、本地路径与起始画面解析、编辑器受控调度、统一任务与测试入口 | 运维需安装 WinCC；测试入口可离线 | [SKILL.md](./wincc-operations/SKILL.md) |
| **wincc-engineering** | `1.5.0` | 通过 COM 批量创建/修改画面与对象（Schema 1）、绑定 VBS/C 鼠标事件（Schema 2）、配置属性动态与直接连接（Schema 3）、画面切换/读回/受控保存及 HMIGO 变量读写 | 需要项目打开且对应编辑器运行 | [SKILL.md](./wincc-engineering/SKILL.md) |
| **wincc-analysis** | `0.3.0` | 零侵扰只读结构分析：起始画面定位、全子目录盘点与增量对比（Tier 1）、UTF-16 伴随 JSON / 脚本导航 / **PCS 7 `@PTN_*.Pdl` 离线画面树**与分组 Mermaid 审计报告（Tier 2） | 否（纯离线） | [SKILL.md](./wincc-analysis/SKILL.md) |

### 扩展工作流（可选，2 个）

| Skill | 定位 | 入口文档 |
|---|---|---|
| **wincc-cad-parser** | 从 AutoCAD `.dxf` 提取设备块与位号，生成独立 `editor.html` 供人工确认 | [SKILL.md](./wincc-cad-parser/SKILL.md) |
| **wincc-schema-builder** | 将人工确认导出的 `confirmed_layout.json` 转为 Schema 1 清单并做离线校验 | [SKILL.md](./wincc-schema-builder/SKILL.md) |

---

## 核心特性与实测状态

- **实测基线**：已在 **WinCC V8.0 Upd9 + Windows PowerShell 5.1 (STA)** 环境下完成全链路验证：
  - **画面与布局自动化**：支持 `picture.width` / `picture.height`（`1..10000` px）及静态画布越界校验；支持 `HMIPictureWindow` 等布尔属性直写与读回；`mode = "new"` 自动回填 `PictureName`；独立 `-SavePicture -PreflightOnly` + `-ConfirmSave` 受控落盘（覆盖前自动生成 `.bak`）。
  - **事件、动态与变量**：Schema 2（VBS/C 鼠标事件编译读回）、Schema 3（变量动态、VBS 周期动态、直接连接）与 `HMIGenObjects.HMIGO`（`-ListTags`）均已完成目标机实测。
  - **零侵扰项目分析**：已在三套真实工程项目（含 **PCS 7 OS 框架** 99 画面项目）上 0 告警实测通过，支持无 BOM UTF-16 LE 伴随 `.json`、PCS 7 `@*.pdl` 与 `@PTN_*.Pdl` 离线画面树解析，以及按目录或按功能角色（`-GroupByRole`）输出 Mermaid 架构图。
  - **WinCC V8.2 适配说明**：纳入 WinCC V8.2 新增 **JavaScript（目前仅限全局脚本 / 与画面无关操作）** 说明，并指向西门子官方在线文档 [`docs.wincc.siemens.cloud`](https://docs.wincc.siemens.cloud/)。

---

## 环境要求

1. **目录结构**：各 `wincc-*` 文件夹必须保持为**同级兄弟目录**（脚本间使用相对路径互相调用）。
2. **PowerShell**：涉及 WinCC COM 的操作必须使用 **Windows PowerShell 5.1 并带 `-STA`**（不要使用 PowerShell 7 或 MTA）。
3. **离线手册查询**：仅需安装 [`uv`](https://docs.astral.sh/uv/getting-started/installation/)，无需手动安装全局 Python 或 `pip`。

---

## 快速上手

以下命令均在仓库根目录（`skills/`）下执行：

### 1. 运行核心离线回归测试（不接触 WinCC）

```powershell
powershell.exe -NoProfile -File .\wincc-operations\scripts\Invoke-WinCCTask.ps1 -Action TestAll -CoreOnly
```

### 2. 离线分析 WinCC / PCS 7 项目

```powershell
# 盘点起始画面与全子目录 .pdl
powershell.exe -NoProfile -File .\wincc-analysis\scripts\Get-WinCCPictureInventory.ps1 -ProjectFile "C:\Project\Demo\Demo.mcp"

# 输出离线画面树（目录树 + 防环导航树 + PCS 7 @PTN_* 容器）
powershell.exe -NoProfile -File .\wincc-analysis\scripts\Get-WinCCPictureTree.ps1 -ProjectFile "C:\Project\Demo\Demo.mcp" -AsTree

# 输出分组 Mermaid 架构图（扁平 PCS 7 项目建议加 -GroupByRole）
powershell.exe -NoProfile -File .\wincc-analysis\scripts\Get-WinCCPictureTree.ps1 -ProjectFile "C:\Project\Demo\Demo.mcp" -AsMermaid -GroupByRole

# 导出完整 Markdown 审计报告（输出路径必须位于 WinCC 项目目录之外）
powershell.exe -NoProfile -File .\wincc-analysis\scripts\Export-WinCCProjectReport.ps1 -ProjectFile "C:\Project\Demo\Demo.mcp" -OutputPath "D:\Reports\Demo-Audit.md" -GroupByRole
```

### 3. 离线查询 WinCC 脚本与运维手册

```powershell
$reader = '.\wincc-script-reference\scripts\read_manual.py'
uv run --script $reader --vba CreateDynamic
uv run --script $reader --example ScreenName --lang vbs
uv run --script $reader --page 162
uv run --script $reader --ops --find '/td' --start 1 --end 7
```

### 4. 声明式画面校验与受控保存（Windows PowerShell STA）

```powershell
$executor = '.\wincc-engineering\scripts\New-WinCCGrafexeObject.ps1'

# 离线校验 Schema 1 清单（含画布越界静态检查）
powershell.exe -NoProfile -STA -File $executor -ManifestPath .\plan.json -ValidateOnly

# 独立保存：先只读预检，再确认落盘
powershell.exe -NoProfile -STA -File $executor -SavePicture -ConfirmedPictureName "NewPdl1" -SavePath "SubFolder\Main.Pdl" -CreateFolder -PreflightOnly
powershell.exe -NoProfile -STA -File $executor -SavePicture -ConfirmedPictureName "NewPdl1" -SavePath "SubFolder\Main.Pdl" -CreateFolder -ConfirmSave
```

---

## 安全与工程红线

- **先查后做**：任何 VBS / ANSI-C / VBA 成员、枚举与语法须先查证 `wincc-script-reference`，不在生产画面上试探接口。
- **相对 `GraCS` 完整寻址**：WinCC V8 支持跨目录同名画面，全部工具按 `folder\Name.Pdl` 精确匹配，不按窗口焦点或纯文件名猜测。
- **画布与窗口尺寸约束**：生成布局前先确认主画面宽高；任何挂载在 `HMIPictureWindow` 内的子画面尺寸不得大于所属画面窗口。
- **不强杀编辑器、不自动保存**：严禁强制终止 `Grafexe.exe`；批处理绝不自动保存或激活 Runtime；只读分析报告拒绝写入项目目录内部。
- **诚实标注证据级别**：所有结论均区分 `manual-confirmed`、`target-tested`、`offline-tested`、`inferred` 与 `unknown`。

---

## 仓库结构

```text
.
├── wincc-overview/            # 总入口与跨技能规范
├── wincc-script-reference/    # 手册索引、查表脚本、V8.2 JS 说明与随附手册
├── wincc-operations/          # CCStartStop 运维、路径解析、应用调度与统一测试入口
├── wincc-engineering/         # Grafexe COM 执行器（含 scripts/lib/ 模块）与 HMIGO 变量工具
├── wincc-analysis/            # 只读盘点、离线导航、PCS 7 画面树与 Markdown 审计报告
├── wincc-cad-parser/          # [可选] AutoCAD DXF 解析与本地可视化编辑器
└── wincc-schema-builder/      # [可选] 确认布局转 Schema 1 清单
```

---

## 免责声明

本项目为独立工程自动化技能集合，并非西门子官方产品。`Siemens`、`SIMATIC`、`WinCC`、`PCS 7` 为 Siemens AG 注册商标。在生产环境使用前，请务必在测试项目完成备份与验证。
