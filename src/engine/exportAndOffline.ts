import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import type {
  DiffChange,
  WorkbookAnalysis,
  WorkbookDiffResult,
} from '../types/workbook';

/** Export a WorkbookAnalysis (including any repaired formulas/rows) as a real local .xlsx file */
export function exportWorkbookToXlsx(wb: WorkbookAnalysis, customFilename?: string) {
  const outWb = XLSX.utils.book_new();
  for (const grid of wb.sheetGrids) {
    const aoa: Array<Array<XLSX.CellObject | string | number | boolean | null>> = grid.rows.map(
      (row) =>
        row.map((cell) => {
          if (!cell || (cell.v === undefined && !cell.f)) return null;
          if (cell.f) {
            return {
              t: typeof cell.v === 'number' ? 'n' : 's',
              v: cell.v ?? '',
              f: cell.f.startsWith('=') ? cell.f.slice(1) : cell.f,
            } as XLSX.CellObject;
          }
          return (cell.v ?? null) as string | number | boolean | null;
        })
    );
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    XLSX.utils.book_append_sheet(outWb, ws, grid.name.slice(0, 31));
  }

  const filename =
    customFilename ||
    (wb.name.endsWith('.xlsx') ? wb.name : `${wb.name.replace(/\.[^.]+$/, '')}.xlsx`);
  XLSX.writeFile(outWb, filename);
}

/** Compare two WorkbookAnalysis snapshots (e.g. Original vs Repaired or two uploaded versions) */
export function compareWorkbooks(
  left: WorkbookAnalysis,
  right: WorkbookAnalysis
): WorkbookDiffResult {
  const leftSheets = new Set(left.sheets.map((s) => s.name));
  const rightSheets = new Set(right.sheets.map((s) => s.name));

  const addedSheets = Array.from(rightSheets).filter((s) => !leftSheets.has(s));
  const removedSheets = Array.from(leftSheets).filter((s) => !rightSheets.has(s));
  const commonSheets = Array.from(leftSheets).filter((s) => rightSheets.has(s));

  const cellChanges: DiffChange[] = [];
  let addedCells = 0;
  let removedCells = 0;
  let formulaChanged = 0;
  let valueChanged = 0;

  for (const sheet of commonSheets) {
    const lCells = left.cellsBySheet[sheet] || {};
    const rCells = right.cellsBySheet[sheet] || {};
    const allRefs = new Set([...Object.keys(lCells), ...Object.keys(rCells)]);

    for (const ref of allRefs) {
      const lc = lCells[ref];
      const rc = rCells[ref];
      if (!lc && rc) {
        addedCells++;
        cellChanges.push({
          sheet,
          ref,
          changeType: 'added',
          afterValue: rc.formatted,
          afterFormula: rc.formula,
        });
      } else if (lc && !rc) {
        removedCells++;
        cellChanges.push({
          sheet,
          ref,
          changeType: 'removed',
          beforeValue: lc.formatted,
          beforeFormula: lc.formula,
        });
      } else if (lc && rc) {
        if ((lc.formula || '') !== (rc.formula || '')) {
          formulaChanged++;
          cellChanges.push({
            sheet,
            ref,
            changeType: 'formula-changed',
            beforeValue: lc.formatted,
            afterValue: rc.formatted,
            beforeFormula: lc.formula || '(静态值)',
            afterFormula: rc.formula || '(静态值)',
          });
        } else if (lc.formatted !== rc.formatted) {
          valueChanged++;
          cellChanges.push({
            sheet,
            ref,
            changeType: 'value-changed',
            beforeValue: lc.formatted,
            afterValue: rc.formatted,
          });
        }
      }
    }
  }

  return {
    leftName: left.name,
    rightName: right.name,
    addedSheets,
    removedSheets,
    commonSheets,
    cellChanges: cellChanges.slice(0, 300),
    summary: {
      addedCells,
      removedCells,
      formulaChanged,
      valueChanged,
    },
  };
}

/** Generate comprehensive Markdown analysis report */
export function buildMarkdownReport(wb: WorkbookAnalysis): string {
  const lines: string[] = [];
  lines.push(`# 表格深度分析报告：${wb.name}`);
  lines.push(`- 分析时间：${wb.analyzedAt}`);
  lines.push(`- 数据处理方式：100% 本地内存离线解析（零云端上传）`);
  lines.push(`- 工作表数量：${wb.sheets.length} | 公式总数：${wb.formulas.length} | 体检发现：${wb.issues.length} 项\n`);

  lines.push(`## 一、整表结构概览`);
  for (const s of wb.sheets) {
    lines.push(
      `- **${s.name}**（角色：${s.role}）— ${s.rows} 行 × ${s.cols} 列，含 ${s.formulaCount} 条公式；${s.roleReason}`
    );
  }

  lines.push(`\n## 二、它是怎么运行的（数据流链路）`);
  lines.push(`- 输入层：${wb.pipeline.inputs.map((i) => i.label).slice(0, 8).join('、') || '无'}`);
  lines.push(`- 计算层：${wb.pipeline.calculations.map((c) => `${c.sheet}(${c.formulaCount}条公式)`).join(' → ') || '无'}`);
  lines.push(`- 输出层：${wb.pipeline.outputs.map((o) => o.label).join('、') || '无'}`);

  lines.push(`\n## 三、函数使用词典（共 ${wb.functionDictionary.length} 种）`);
  for (const fn of wb.functionDictionary) {
    lines.push(`- \`${fn.name}\` × ${fn.count} 次 — ${fn.description}（语法：\`${fn.syntax}\`）`);
  }

  lines.push(`\n## 四、公式逐格解析`);
  for (const f of wb.formulas.slice(0, 60)) {
    lines.push(`- **${f.fullRef}**：\`${f.formula}\` — ${f.plainExplanation}`);
  }

  lines.push(`\n## 五、体检报告与修复建议`);
  if (wb.issues.length === 0) {
    lines.push(`- 未发现异常问题，表格结构健康！`);
  } else {
    for (const iss of wb.issues) {
      lines.push(`- [${iss.severity.toUpperCase()}] **${iss.title}** (${iss.target})：${iss.description} 建议：${iss.suggestion}`);
    }
  }

  if (wb.appsScript) {
    lines.push(`\n## 六、Apps Script 脚本分析`);
    lines.push(`- 触发器：${wb.appsScript.triggers.map((t) => t.name).join('、')}`);
    lines.push(`- 调用服务：${wb.appsScript.services.map((s) => s.name).join('、')}`);
    for (const fn of wb.appsScript.functions) {
      lines.push(`- \`${fn.name}(${fn.params.join(', ')})\`：${fn.summary}`);
    }
  }

  return lines.join('\n');
}

export function triggerTextDownload(content: string, filename: string, mime = 'text/plain;charset=utf-8') {
  const blob = new Blob([content], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

/** Export standalone offline HTML report that opens in any browser without internet */
export function exportStandaloneHtmlReport(wb: WorkbookAnalysis) {
  const md = buildMarkdownReport(wb)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
  const html = `<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8" />
  <title>${wb.name} - 离线分析报告</title>
  <style>
    body { font-family: "Microsoft YaHei", system-ui, sans-serif; max-width: 960px; margin: 40px auto; padding: 0 24px; color: #0f172a; line-height: 1.7; background: #f8fafc; }
    .card { background: #fff; border: 1px solid #e2e8f0; border-radius: 10px; padding: 28px; }
    h1, h2 { color: #064e3b; border-bottom: 1px solid #e2e8f0; padding-bottom: 8px; }
    code { background: #f1f5f9; padding: 2px 6px; border-radius: 4px; font-family: Consolas, monospace; font-size: 0.9em; }
    table { width: 100%; border-collapse: collapse; margin: 16px 0; font-size: 14px; }
    th, td { border: 1px solid #e2e8f0; padding: 8px 10px; text-align: left; }
    th { background: #f1f5f9; }
    pre { white-space: pre-wrap; font-family: inherit; }
  </style>
</head>
<body>
  <div class="card">
    <p style="font-size:12px;color:#64748b;">表析工作台 · 离线单文件分析报告（生成于 ${wb.analyzedAt}）</p>
    <h1>${wb.name}</h1>
    <p>工作表：${wb.sheets.length} 张 · 公式：${wb.formulas.length} 条 · 体检问题：${wb.issues.length} 项</p>
    <h2>核心公式明细</h2>
    <table>
      <thead><tr><th>单元格</th><th>公式</th><th>通俗解释</th></tr></thead>
      <tbody>
        ${wb.formulas
          .slice(0, 80)
          .map(
            (f) =>
              `<tr><td><code>${f.fullRef}</code></td><td><code>${f.formula.replace(/</g, '&lt;')}</code></td><td>${f.plainExplanation}</td></tr>`
          )
          .join('')}
      </tbody>
    </table>
    <h2>体检与修复建议</h2>
    <table>
      <thead><tr><th>级别</th><th>问题</th><th>位置</th><th>建议</th></tr></thead>
      <tbody>
        ${wb.issues
          .map(
            (i) =>
              `<tr><td>${i.severity}</td><td>${i.title}</td><td><code>${i.target}</code></td><td>${i.suggestion}</td></tr>`
          )
          .join('')}
      </tbody>
    </table>
    <h2>完整 Markdown 原文</h2>
    <pre>${md}</pre>
  </div>
</body>
</html>`;
  triggerTextDownload(html, `${wb.name.replace(/\.[^.]+$/, '')}_离线分析报告.html`, 'text/html;charset=utf-8');
}

/** Package Windows & macOS Portable (No-Install) Offline Launcher + Electron Kit (.zip) */
export async function downloadPortableOfflineKit(target: 'windows' | 'macos' | 'all' = 'all') {
  const zip = new JSZip();

  zip.file(
    'README-Windows与macOS免安装版说明.txt',
    `表析工作台 - Windows / macOS 离线免安装便携版运行指南
============================================================

一、隐私承诺
本工具所有解析、公式拆解、错误修复、自动制表均在您的电脑本地内存运行，
断网可用，绝不向任何云端服务器上传您的表格数据。

二、免安装直接运行方式（推荐）
【Windows 免安装版】
1. 方式 A（桌面应用独立窗口，零依赖）：用 Chrome / Edge 打开网页版后，点击地址栏右侧“安装”图标即可生成独立桌面窗口，断网照常拖拽分析本地 .xlsx 文件。
2. 方式 B（本机绿色便携运行）：若本机有 Node.js 18+，将本包文件放到项目根目录，直接双击「Windows_免安装启动.bat」即可自动在本地启动独立窗口。
3. 方式 C（生成真正单文件免安装 .exe）：执行 npm install -D electron electron-builder && npx electron-builder --config electron-builder.yml --win portable，即可生成「表析工作台-Windows免安装便携版.exe」（U盘拷走双击即用，无需安装）。

【macOS 免安装版】
1. 方式 A（Safari / Chrome 独立应用）：Safari 点击「文件 -> 添加到程序坞」即可作为独立离线 App 使用。
2. 方式 B（终端一键便携运行）：双击「macOS_免安装启动.command」（首次提示权限时执行 chmod +x macOS_免安装启动.command）。
3. 方式 C（生成 macOS 免安装 .app.zip）：执行 npx electron-builder --config electron-builder.yml --mac zip，解压即可直接运行，支持 Apple Silicon (M系列) 与 Intel。

三、GitHub Actions 云端自动打包（无需本地安装编译环境）
项目已内置 .github/workflows/build-desktop.yml：推送到 GitHub 后在 Actions 页面点击 "Build Portable Desktop Apps" -> "Run workflow"，即可自动下载编译好的 Windows 免安装 .exe 与 macOS 免安装 .app.zip！
`
  );

  if (target === 'windows' || target === 'all') {
    zip.file(
      'Windows_免安装启动.bat',
      `@echo off
chcp 65001 >nul
title 表析工作台 - Windows 免安装离线便携版
echo ==================================================
echo   表析工作台 · Windows 免安装离线版启动中...
echo   数据仅保存在您的电脑本地，绝不上传云端
echo ==================================================
where node >nul 2>nul
if %errorlevel% neq 0 (
  echo [提示] 本机未检测到 Node.js，请阅读说明文档或使用 GitHub Actions 自动打包单文件 .exe。
  notepad README-Windows与macOS免安装版说明.txt
  pause
  exit /b
)
if not exist dist (
  echo 首次启动正在本地构建离线静态资源...
  call npm install
  call npm run build
)
start "" http://127.0.0.1:4173
node local-offline-server.mjs
pause
`
    );
  }

  if (target === 'macos' || target === 'all') {
    zip.file(
      'macOS_免安装启动.command',
      `#!/bin/bash
cd "$(dirname "$0")"
echo "=================================================="
echo "  表析工作台 · macOS 免安装离线版启动中..."
echo "  数据仅保存在您的 Mac 本地，绝不上传云端"
echo "=================================================="
if ! command -v node >/dev/null 2>&1; then
  echo "[提示] 未检测到 Node.js，可使用 Safari「添加到程序坞」或通过 GitHub Actions 生成免安装 .app.zip。"
  open "README-Windows与macOS免安装版说明.txt"
  exit 1
fi
if [ ! -d "dist" ]; then
  echo "首次启动正在本地构建离线静态资源..."
  npm install
  npm run build
fi
(sleep 1 && open "http://127.0.0.1:4173") &
node local-offline-server.mjs
`
    );
  }

  zip.file(
    'local-offline-server.mjs',
    `import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';

const DIST_DIR = path.resolve(process.cwd(), 'dist');
const PORT = 4173;
const MIME = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
};

http.createServer((req, res) => {
  const cleanUrl = (req.url || '/').split('?')[0];
  let filePath = path.join(DIST_DIR, cleanUrl === '/' ? 'index.html' : cleanUrl);
  if (!fs.existsSync(filePath) || fs.statSync(filePath).isDirectory()) {
    filePath = path.join(DIST_DIR, 'index.html');
  }
  const ext = path.extname(filePath);
  res.writeHead(200, { 'Content-Type': MIME[ext] || 'application/octet-stream' });
  fs.createReadStream(filePath).pipe(res);
}).listen(PORT, '127.0.0.1', () => {
  console.log('表析工作台离线便携版已启动: http://127.0.0.1:' + PORT);
});
`
  );

  zip.file(
    'electron-main.cjs',
    `const { app, BrowserWindow, Menu } = require('electron');
const path = require('path');

function createWindow() {
  const win = new BrowserWindow({
    width: 1440,
    height: 900,
    title: '表析工作台 · 本地离线表格分析与自动制表',
    webPreferences: {
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  });
  Menu.setApplicationMenu(null);
  win.loadFile(path.join(__dirname, 'dist', 'index.html'));
}

app.whenReady().then(createWindow);
app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});
`
  );

  const blob = await zip.generateAsync({ type: 'blob' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download =
    target === 'windows'
      ? '表析工作台_Windows免安装便携包.zip'
      : target === 'macos'
      ? '表析工作台_macOS免安装便携包.zip'
      : '表析工作台_Windows与macOS免安装便携包.zip';
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

/** Keep legacy alias for any callers */
export const downloadWindowsOfflineKit = () => downloadPortableOfflineKit('windows');

