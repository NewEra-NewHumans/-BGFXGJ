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

/** Package a complete Windows Offline Launcher + Electron/Node Kit (.zip) */
export async function downloadWindowsOfflineKit() {
  const zip = new JSZip();

  zip.file(
    'README-Windows离线安装说明.txt',
    `表析工作台 - Windows 本地离线版部署与运行包
==================================================

隐私承诺：
本工具所有解析、公式分析、错误修复、自动制表均在本地内存运行，
不会向任何云端服务器上传您的表格数据或 Apps Script 代码。

运行方式一（最简单 - Chrome / Edge 桌面独立应用模式，无需装 Node）：
1. 在浏览器中打开本工具后，点击浏览器右上角菜单 -> "应用" -> "将此站点作为应用安装"（Edge/Chrome 均支持）。
2. 安装后桌面会生成独立窗口图标，断网状态下同样可直接拖拽本地 .xlsx 文件运行！

运行方式二（Windows 本地 Node / Electron 离线桌面版打包）：
1. 确保本机已安装 Node.js 18+（官网 nodejs.org 下载一次即可长期离线使用）。
2. 将源码目录与本包内文件合并，或在本目录打开终端执行：
   npm install
   npm run build
3. 双击运行「一键启动离线工作台.bat」，将自动在本地 127.0.0.1:4173 启动并打开独立窗口，全程断网可用！
4. 如需打包成 Windows 独立 .exe 安装包：
   npm install -D electron electron-builder
   npx electron-builder --win nsis
   生成的离线安装程序位于 dist-electron\\表析工作台 Setup.exe
`
  );

  zip.file(
    '一键启动离线工作台.bat',
    `@echo off
chcp 65001 >nul
title 表析工作台 - Windows 纯本地离线运行模式
echo ==================================================
echo   表析工作台 · Windows 离线本地服务启动中...
echo   数据仅保存在您的电脑本地，绝不上传云端
echo ==================================================
where node >nul 2>nul
if %errorlevel% neq 0 (
  echo [提示] 未检测到 Node.js，正在尝试使用 Edge 离线应用模式说明...
  notepad README-Windows离线安装说明.txt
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
  console.log('表析工作台离线版已启动: http://127.0.0.1:' + PORT);
});
`
  );

  zip.file(
    'electron-main.cjs',
    `const { app, BrowserWindow } = require('electron');
const path = require('path');

function createWindow() {
  const win = new BrowserWindow({
    width: 1440,
    height: 900,
    title: '表析工作台 · 本地离线表格分析与自动制表',
    webPreferences: {
      contextIsolation: true,
      nodeIntegration: false,
    },
  });
  win.setMenuBarVisibility(false);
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
  a.download = '表析工作台_Windows离线安装启动包.zip';
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}
