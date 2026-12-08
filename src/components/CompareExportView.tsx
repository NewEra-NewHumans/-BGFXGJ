import React, { useMemo, useRef, useState } from 'react';
import {
  GitCompare,
  Download,
  History,
  Trash2,
  MonitorDown,
  FileText,
  FileSpreadsheet,
  ListChecks,
  Upload,
} from 'lucide-react';
import type { HistoryRecord, WorkbookAnalysis } from '../types/workbook';
import {
  buildMarkdownReport,
  compareWorkbooks,
  downloadPortableOfflineKit,
  exportStandaloneHtmlReport,
  exportWorkbookToXlsx,
  triggerTextDownload,
} from '../engine/exportAndOffline';
import { parseLocalSpreadsheetFile } from '../engine/workbookParser';

interface CompareExportViewProps {
  workbook: WorkbookAnalysis;
  originalWorkbook: WorkbookAnalysis | null;
  history: HistoryRecord[];
  onLoadHistory: (wb: WorkbookAnalysis) => void;
  onDeleteHistory: (id: string) => void;
  onClearHistory: () => void;
  onNavigate: (tab: string) => void;
}

const EXTENDED_FEATURE_MATRIX = [
  {
    group: '核心解析与结构可视化',
    items: [
      '粘贴 Google 表格链接本地提取 ID + 本地 .xlsx / .xlsm / .xls / .ods / .csv 零上传读取',
      '整表结构图 SVG 自动生成（参数配置层 → 原始输入层 → 中间计算层 → 输出看板层）',
      'OOXML 深度元数据解析（冻结窗格、工作表保护、命名范围、条件格式、数据验证、图表、透视表、VBA 宏标记）',
      '透视网格查看器（一键切换公式源码视图与计算值视图）',
    ],
  },
  {
    group: '公式引擎、脚本与流程还原',
    items: [
      '全量公式抓取 + 逐格大白话解释 + 40+ 高频函数词典与兼容标记',
      '交互式单元格依赖关系图（谁算出谁）+ 循环引用 DFS 检测 + 易失性/慢公式瓶颈排查',
      'Apps Script (.gs/.js) 静态解析（函数职责、触发器识别、Workspace 服务权限审计、执行流水线）',
      '“它是怎么运行的”三段式业务链路还原 + 改动影响范围仿真器（What-If）',
    ],
  },
  {
    group: '体检修复、自动制表与教学扩展',
    items: [
      '全维度表格体检：断裂引用、#DIV/0! 报错、同列公式不一致、硬编码常数、孤立表、重复行、多余空格',
      '真实一键自动修复引擎（单条修复/全部修复）+ 直接导出修复后 .xlsx 工作簿',
      '自动制表（给需求做表）：按自然语言需求本地生成多表结构、联动公式与测试数据并导出 .xlsx',
      '教学模式（从零复刻教程 + 小白举例）+ 离线自然语言生成公式 + Excel 与 Google 公式互转',
    ],
  },
  {
    group: '扩展安全审计、对比与 Windows 离线化',
    items: [
      '扩展：敏感个人隐私字段识别（手机号/身份证/薪资列本地隔离提示）与外部网络函数审计',
      '扩展：双表/修复前后版本逐格 Diff 对比（工作表增删、公式变更、数值变更）',
      '扩展：本地浏览器历史记录保存与随时回看 + 一键导出单文件离线 HTML / Markdown 报告',
      '扩展：Windows / macOS 免安装便携离线启动包 + GitHub Actions 自动打包 .exe 与 .app.zip',
    ],
  },
];

export const CompareExportView: React.FC<CompareExportViewProps> = ({
  workbook,
  originalWorkbook,
  history,
  onLoadHistory,
  onDeleteHistory,
  onClearHistory,
  onNavigate,
}) => {
  const compareFileRef = useRef<HTMLInputElement | null>(null);
  const [rightWorkbook, setRightWorkbook] = useState<WorkbookAnalysis | null>(null);
  const [compareErr, setCompareErr] = useState<string | null>(null);

  const leftWb = originalWorkbook && originalWorkbook.id === workbook.id && originalWorkbook !== workbook
    ? originalWorkbook
    : workbook;
  const effectiveRight = rightWorkbook || (originalWorkbook && originalWorkbook !== workbook ? workbook : null);

  const diffResult = useMemo(() => {
    if (!effectiveRight) return null;
    return compareWorkbooks(leftWb, effectiveRight);
  }, [leftWb, effectiveRight]);

  const handleUploadCompareFile = async (files: FileList | null) => {
    if (!files || files.length === 0) return;
    setCompareErr(null);
    try {
      const parsed = await parseLocalSpreadsheetFile(files[0]);
      setRightWorkbook(parsed);
    } catch {
      setCompareErr('对比文件解析失败，请确认上传的是有效表格文件。');
    }
  };

  return (
    <div className="space-y-6">
      {/* 1. Export Reports & Windows Offline Kit */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6 items-stretch">
        <div className="bg-white border border-slate-200 rounded-lg p-6 space-y-4">
          <div className="space-y-1">
            <h2 className="text-base font-semibold text-slate-900 flex items-center gap-2">
              <Download className="w-4 h-4 text-emerald-700" />
              <span>导出表格与离线分析报告</span>
            </h2>
            <p className="text-xs text-slate-600">
              全部文件均在本地浏览器内存直接生成下载，不经过任何外部服务器。
            </p>
          </div>
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5 pt-1">
            <button
              type="button"
              onClick={() => exportWorkbookToXlsx(workbook)}
              className="flex flex-col items-start p-3.5 border border-slate-200 rounded-lg hover:border-emerald-600 hover:bg-emerald-50/40 transition-colors text-left"
            >
              <FileSpreadsheet className="w-4 h-4 text-emerald-700 mb-2" />
              <span className="text-xs font-semibold text-slate-900">导出 .xlsx 表格</span>
              <span className="text-[11px] text-slate-500 mt-0.5">含修复后公式与数据</span>
            </button>
            <button
              type="button"
              onClick={() => exportStandaloneHtmlReport(workbook)}
              className="flex flex-col items-start p-3.5 border border-slate-200 rounded-lg hover:border-emerald-600 hover:bg-emerald-50/40 transition-colors text-left"
            >
              <FileText className="w-4 h-4 text-emerald-700 mb-2" />
              <span className="text-xs font-semibold text-slate-900">离线 HTML 报告</span>
              <span className="text-[11px] text-slate-500 mt-0.5">断网双击浏览器即看</span>
            </button>
            <button
              type="button"
              onClick={() =>
                triggerTextDownload(
                  buildMarkdownReport(workbook),
                  `${workbook.name.replace(/\.[^.]+$/, '')}_分析报告.md`,
                  'text/markdown;charset=utf-8'
                )
              }
              className="flex flex-col items-start p-3.5 border border-slate-200 rounded-lg hover:border-emerald-600 hover:bg-emerald-50/40 transition-colors text-left"
            >
              <FileText className="w-4 h-4 text-slate-700 mb-2" />
              <span className="text-xs font-semibold text-slate-900">Markdown 报告</span>
              <span className="text-[11px] text-slate-500 mt-0.5">适合存档至知识库</span>
            </button>
          </div>
        </div>

        {/* Windows & macOS Portable Offline Kit */}
        <div className="bg-white border border-slate-200 rounded-lg p-6 flex flex-col justify-between space-y-4">
          <div className="space-y-1.5">
            <h2 className="text-base font-semibold text-slate-900 flex items-center gap-2">
              <MonitorDown className="w-4 h-4 text-emerald-700" />
              <span>Windows / macOS 免安装便携离线版</span>
            </h2>
            <p className="text-xs text-slate-600 leading-relaxed">
              下载免安装便携启动包（含 <code className="bg-slate-100 px-1 rounded">.bat</code> / <code className="bg-slate-100 px-1 rounded">.command</code> 一键运行脚本、Electron 便携入口），并已在源码仓库内置 GitHub Actions 自动构建配置，可在 GitHub 一键云端打包出单文件免安装 <code className="bg-slate-100 px-1 rounded">.exe</code> 与 macOS <code className="bg-slate-100 px-1 rounded">.app.zip</code>。
            </p>
          </div>
          <div className="flex flex-wrap items-center justify-between gap-2.5 pt-2 border-t border-slate-100">
            <span className="text-xs text-slate-500">
              0 KB 云端上传 · 断网可用
            </span>
            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={() => downloadPortableOfflineKit('windows')}
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-white bg-slate-900 rounded-lg hover:bg-slate-800 transition-colors whitespace-nowrap"
              >
                <MonitorDown className="w-3.5 h-3.5" />
                <span>Windows 免安装包</span>
              </button>
              <button
                type="button"
                onClick={() => downloadPortableOfflineKit('macos')}
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-800 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap"
              >
                <MonitorDown className="w-3.5 h-3.5" />
                <span>macOS 免安装包</span>
              </button>
            </div>
          </div>
        </div>
      </div>

      {/* 2. Workbook Diff Comparison */}
      <div className="bg-white border border-slate-200 rounded-lg p-6 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
          <div>
            <h2 className="text-base font-semibold text-slate-900 flex items-center gap-2">
              <GitCompare className="w-4 h-4 text-emerald-700" />
              <span>双表 / 版本差异对比</span>
            </h2>
            <p className="text-xs text-slate-600 mt-0.5">
              对比「当前工作簿」与另一份本地表格文件（或自动对比“修复前原表 vs 修复后新表”）的工作表与逐格公式变化。
            </p>
          </div>
          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={() => compareFileRef.current?.click()}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap"
            >
              <Upload className="w-3.5 h-3.5" />
              <span>选择第二份表格对比</span>
            </button>
            <input
              ref={compareFileRef}
              type="file"
              accept=".xlsx,.xlsm,.xls,.ods,.csv"
              className="hidden"
              onChange={(e) => handleUploadCompareFile(e.target.files)}
            />
          </div>
        </div>

        {compareErr && (
          <p className="text-xs text-red-700 bg-red-50 border border-red-200 p-2.5 rounded">
            {compareErr}
          </p>
        )}

        {!diffResult ? (
          <div className="p-6 bg-slate-50 border border-slate-200 rounded-lg text-center text-xs text-slate-500">
            在「体检与错误修复」执行修复后会自动生成前后对比；或点击右上角「选择第二份表格对比」上传本地对照表。
          </div>
        ) : (
          <div className="space-y-4">
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 text-xs">
              <div className="p-3 bg-slate-50 border border-slate-200 rounded">
                <span className="text-slate-500">新增单元格</span>
                <p className="text-lg font-bold text-emerald-700 tabular-nums mt-0.5">
                  +{diffResult.summary.addedCells}
                </p>
              </div>
              <div className="p-3 bg-slate-50 border border-slate-200 rounded">
                <span className="text-slate-500">移除单元格</span>
                <p className="text-lg font-bold text-red-700 tabular-nums mt-0.5">
                  -{diffResult.summary.removedCells}
                </p>
              </div>
              <div className="p-3 bg-slate-50 border border-slate-200 rounded">
                <span className="text-slate-500">公式变更</span>
                <p className="text-lg font-bold text-amber-700 tabular-nums mt-0.5">
                  {diffResult.summary.formulaChanged}
                </p>
              </div>
              <div className="p-3 bg-slate-50 border border-slate-200 rounded">
                <span className="text-slate-500">数值变更</span>
                <p className="text-lg font-bold text-slate-900 tabular-nums mt-0.5">
                  {diffResult.summary.valueChanged}
                </p>
              </div>
            </div>

            {diffResult.cellChanges.length === 0 ? (
              <p className="text-xs text-slate-500 py-3">两份工作簿内容完全一致，未检测到差异。</p>
            ) : (
              <div className="overflow-x-auto border border-slate-200 rounded-lg max-h-72">
                <table className="w-full text-xs text-left">
                  <thead className="bg-slate-50 text-slate-500 border-b border-slate-200 sticky top-0">
                    <tr>
                      <th className="py-2 px-3 font-medium">位置</th>
                      <th className="py-2 px-3 font-medium">变更类型</th>
                      <th className="py-2 px-3 font-medium">变更前 ({diffResult.leftName})</th>
                      <th className="py-2 px-3 font-medium">变更后 ({diffResult.rightName})</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 font-mono">
                    {diffResult.cellChanges.map((ch, idx) => (
                      <tr key={idx} className="hover:bg-slate-50">
                        <td className="py-2 px-3 text-slate-900">
                          {ch.sheet}!{ch.ref}
                        </td>
                        <td className="py-2 px-3 font-sans text-slate-700">
                          {ch.changeType === 'formula-changed'
                            ? '公式变更'
                            : ch.changeType === 'value-changed'
                            ? '数值变更'
                            : ch.changeType === 'added'
                            ? '新增'
                            : '删除'}
                        </td>
                        <td className="py-2 px-3 text-red-700">
                          {ch.beforeFormula || ch.beforeValue || '-'}
                        </td>
                        <td className="py-2 px-3 text-emerald-700">
                          {ch.afterFormula || ch.afterValue || '-'}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        )}
      </div>

      {/* 3. Local History Records */}
      <div className="bg-white border border-slate-200 rounded-lg p-6 space-y-4">
        <div className="flex items-center justify-between">
          <h2 className="text-base font-semibold text-slate-900 flex items-center gap-2">
            <History className="w-4 h-4 text-emerald-700" />
            <span>本地保存历史（仅存于本机浏览器存储）</span>
          </h2>
          {history.length > 0 && (
            <button
              type="button"
              onClick={onClearHistory}
              className="text-xs text-red-600 hover:underline"
            >
              清空全部本地记录
            </button>
          )}
        </div>

        {history.length === 0 ? (
          <p className="text-xs text-slate-500">暂无历史分析快照。</p>
        ) : (
          <div className="divide-y divide-slate-100 border border-slate-200 rounded-lg">
            {history.map((rec) => (
              <div
                key={rec.id}
                className="px-4 py-3 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2 hover:bg-slate-50"
              >
                <div>
                  <p className="text-sm font-medium text-slate-900">{rec.name}</p>
                  <p className="text-xs text-slate-500 tabular-nums">
                    {rec.analyzedAt} · {rec.sheetCount} 张表 · {rec.formulaCount} 条公式 · {rec.issueCount} 项体检提示
                  </p>
                </div>
                <div className="flex items-center gap-2 shrink-0">
                  <button
                    type="button"
                    onClick={() => {
                      onLoadHistory(rec.snapshot);
                      onNavigate('overview');
                    }}
                    className="px-3 py-1.5 text-xs font-medium text-emerald-700 bg-emerald-50 rounded hover:bg-emerald-100 transition-colors"
                  >
                    载入回看
                  </button>
                  <button
                    type="button"
                    onClick={() => onDeleteHistory(rec.id)}
                    className="p-1.5 text-slate-400 hover:text-red-600"
                    title="删除该历史记录"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                  </button>
                </div>
              </div>
            ))}
          </div>
        )}
      </div>

      {/* 4. Complete Extended Feature Checklist (扩展功能清单) */}
      <div className="bg-white border border-slate-200 rounded-lg p-6 space-y-4">
        <div className="border-b border-slate-100 pb-3">
          <h2 className="text-base font-semibold text-slate-900 flex items-center gap-2">
            <ListChecks className="w-4 h-4 text-emerald-700" />
            <span>表析工作台 · 完整功能与扩展能力清单</span>
          </h2>
          <p className="text-xs text-slate-500 mt-0.5">
            覆盖原始需求全部 8 大模块，并扩展了安全隐私审计、真实一键修表、需求自动制表及 Windows 离线安装包套件。
          </p>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
          {EXTENDED_FEATURE_MATRIX.map((group) => (
            <div key={group.group} className="space-y-2">
              <h3 className="text-xs font-semibold text-slate-900">{group.group}</h3>
              <ul className="space-y-1.5 text-xs text-slate-600">
                {group.items.map((item) => (
                  <li key={item} className="leading-relaxed">
                    · {item}
                  </li>
                ))}
              </ul>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
};
