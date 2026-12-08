# 表析工作台 · 本地离线表格分析与自动制表工具

> **纯本地离线解析 · 表格数据绝不上传云端**  
> 面向 Google 表格与 Excel 用户的全能桌面/浏览器工作台：一键剖析整表结构、逐格拆解公式与 Apps Script 脚本、体检并一键自动修复表格错误、手把手教人从零复刻做表，并支持按自然语言需求自动生成多工作表 `.xlsx`。

---

## 核心特性与扩展功能清单

### 1. 隐私优先的离线导入与整表结构图
- **零上传本地读取**：在浏览器/桌面端本地内存直接解析 `.xlsx`、`.xlsm`、`.xls`、`.ods`、`.csv` 文件，以及直接粘贴的表格区域数据。
- **Google 表格链接本地转存**：粘贴 Google Sheets URL 后本地提取 Spreadsheet ID 与 GID，生成本人浏览器直下载 `.xlsx` 链接，不经过任何第三方云端中转。
- **整表结构拓扑图（SVG）**：自动将工作表分层归类为「参数配置层 → 原始输入层 → 中间计算层 → 输出看板层」，绘制跨表依赖流向。
- **OOXML 深度元数据解析**：提取冻结窗格、工作表保护、命名范围、条件格式、数据验证下拉规则、图表、数据透视表及 VBA 宏存在标记。

### 2. 公式、函数词典与单元格依赖图
- **逐格公式拆解**：用通俗中文大白话解释每条公式在算什么、引用了哪些上下游单元格，并附带小白举例。
- **函数词典与兼容提示**：内置 40+ 高频函数（涵盖 `SUMIFS`、`XLOOKUP`、`VLOOKUP`、`QUERY`、`ARRAYFORMULA`、`IMPORTRANGE`、`REGEXMATCH` 等）的频次统计、语法与 Google/Excel 平台兼容性说明。
- **交互式依赖图（谁算出谁）**：可视化展示聚焦单元格的完整上游输入与下游受影响单元格。
- **风险与性能瓶颈排查**：自动检测循环引用（DFS 闭环扫描）、报错公式（`#REF!` / `#DIV/0!` / `#N/A`）、易失性函数（`INDIRECT`、`OFFSET`、`TODAY`、`NOW`）及整列乘积等慢公式。

### 3. 它是怎么运行的（执行流水线与影响仿真）
- 自动将工作簿还原为「输入区 → 计算链 → 输出看板」三段链路。
- **改动影响仿真（What-If）**：点击任意输入字段，实时高亮所有会受影响的下游计算表与最终指标输出。

### 4. Apps Script 脚本静态分析
- 支持粘贴代码或上传 `.gs` / `.js` 文件，本地解析函数职责、复杂度、简单/可安装/Web 触发器（`onOpen`、`onEdit`、`ScriptApp.newTrigger` 等）。
- 识别调用的 Google Workspace 服务（`SpreadsheetApp`、`DriveApp`、`GmailApp`、`UrlFetchApp` 等）并给出权限安全与外发风险审计。

### 5. 表格体检与真实一键错误修复
- **多维度体检**：扫描循环与断裂引用、`#DIV/0!` 除零隐患、同列公式断裂/不一致、公式硬编码常数、未被引用孤立表、重复数据行、单元格前后多余空格、外部链接及个人隐私敏感字段。
- **一键自动修复**：支持单条或全部安全自动修复（补全 `IFERROR` 容错、补齐 `VLOOKUP(..., FALSE)`、同步整列公式、抽离硬编码至「参数配置」表、去重、清理空格），并直接导出修复后的 `.xlsx`。

### 6. 自动制表（给需求做表）
- 输入自然语言需求或选择常用业务场景（电商月度利润、销售阶梯提成、HR 考勤薪资、仓库进销存预警、个人收支预算），本地生成结构规范的多工作表工作簿与真实联动公式，支持在线预览与下载 `.xlsx`。

### 7. 教学模式（教人做表）与公式工具
- **手把手从零复刻指南**：按“底表 → 录入表 → 计算表 → 看板”自动生成可勾选进度的实操步骤，支持一键复制整行表头与核心公式、导出 `.md` 复刻指南。
- **自然语言生成公式**：离线中文描述转 Google Sheets / Excel 双版本公式。
- **Excel ↔ Google 表格公式互转**：支持 `ARRAYFORMULA`、`SPLIT` / `TEXTSPLIT`、`JOIN` / `TEXTJOIN`、`REGEXMATCH` / `REGEXTEST`、`HSTACK` / `VSTACK` 等语法转换与 `QUERY` / `IMPORTRANGE` 迁移提示。

### 8. 双表对比、本地历史与报告导出
- **版本/双表 Diff 对比**：自动对比“修复前后”或任意两份本地表格的工作表增删、公式变更与数值变化。
- **多格式导出**：导出 `.xlsx` 表格、单文件离线 `.html` 报告与 `.md` 分析报告。
- **本地历史回看**：分析记录仅保存于本机浏览器存储，支持随时载入或清空。

---

## 本地开发与部署

### 环境要求
- Node.js 18+（推荐 Node.js 20）

### 本地启动与构建
```bash
# 安装依赖
npm install

# 启动本地开发服务 (http://localhost:3000)
npm run dev

# 构建静态离线产物到 dist/
npm run build
```

---

## Windows / macOS 免安装便携版说明

本项目不上传任何表格数据到云端，提供以下免安装离线运行方式：

1. **应用内下载便携启动包**：进入工作台「对比、导出与离线包」页面，直接下载 **Windows 免安装包**（含 `Windows_免安装启动.bat`）或 **macOS 免安装包**（含 `macOS_免安装启动.command`）。
2. **本地打包单文件免安装桌面版（Electron）**：
   ```bash
   npm install
   npm run build
   npm install --no-save electron electron-builder

   # Windows 单文件免安装便携版 (.exe)
   npx electron-builder --config electron-builder.yml --win portable

   # macOS 免安装便携版 (.app.zip，支持 Apple Silicon & Intel)
   npx electron-builder --config electron-builder.yml --mac zip
   ```
   构建产物输出在 `release/` 目录。

---

## GitHub 自动化流水线

仓库 `.github/workflows/` 已内置两套 GitHub Actions 工作流：

1. **GitHub Pages 自动部署（`.github/workflows/deploy.yml`）**  
   推送代码到 `main` 分支后，在 GitHub 仓库 **Settings → Pages** 中将 **Source** 设为 **GitHub Actions**，即可自动发布纯静态在线版（数据处理依然全在用户本地浏览器执行）。
2. **双平台免安装桌面端云端编译（`.github/workflows/build-desktop.yml`）**  
   在 GitHub 仓库 **Actions → Build Portable Desktop Apps (Windows & macOS)** 点击 **Run workflow**（或推送 `v*` 标签），GitHub 将自动在 Windows 与 macOS 云主机编译并上传免安装 `.exe` 与 `.app.zip` 产物供直接下载。

---

## 技术栈

- **前端框架**：React 19 + TypeScript + Vite + Tailwind CSS v4
- **本地解析引擎**：SheetJS (`xlsx`) + `jszip`（本地解析 OOXML 条件格式、数据验证、冻结窗格与图表结构）
- **桌面离线封装**：Electron + `electron-builder`
