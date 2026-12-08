import React, { useState } from 'react';
import {
  Table2,
  Download,
  ArrowRight,
  Wand2,
} from 'lucide-react';
import type { WorkbookAnalysis } from '../types/workbook';
import {
  AUTO_BUILDER_PRESETS,
  generateWorkbookFromRequirement,
} from '../engine/autoBuilder';
import { exportWorkbookToXlsx } from '../engine/exportAndOffline';

interface AutoBuilderViewProps {
  onWorkbookGenerated: (wb: WorkbookAnalysis) => void;
  onNavigate: (tab: string) => void;
}

export const AutoBuilderView: React.FC<AutoBuilderViewProps> = ({
  onWorkbookGenerated,
  onNavigate,
}) => {
  const [requirement, setRequirement] = useState(AUTO_BUILDER_PRESETS[0].prompt);
  const [customFilename, setCustomFilename] = useState('');
  const [previewWb, setPreviewWb] = useState<WorkbookAnalysis>(() =>
    generateWorkbookFromRequirement(AUTO_BUILDER_PRESETS[0].prompt)
  );
  const [activeSheetIdx, setActiveSheetIdx] = useState(0);

  const handleGenerate = () => {
    if (!requirement.trim()) return;
    const wb = generateWorkbookFromRequirement(
      requirement,
      customFilename.trim()
        ? customFilename.trim().endsWith('.xlsx')
          ? customFilename.trim()
          : `${customFilename.trim()}.xlsx`
        : undefined
    );
    setPreviewWb(wb);
    setActiveSheetIdx(0);
  };

  const activeGrid = previewWb.sheetGrids[activeSheetIdx] || previewWb.sheetGrids[0];

  return (
    <div className="space-y-6">
      {/* Requirement Input Card */}
      <div className="bg-white border border-slate-200 rounded-lg p-6 space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-2">
          <div>
            <h2 className="text-base font-semibold text-slate-900 flex items-center gap-2">
              <Wand2 className="w-4 h-4 text-emerald-700" />
              <span>自动制表（给需求做表 · 纯本地智能建模引擎）</span>
            </h2>
            <p className="text-sm text-slate-600 mt-0.5">
              输入您的业务制表需求或选择常用场景，本地自动规划「参数配置 → 明细台账 → 汇总分析 → 经营看板」四层结构并生成真实可用公式。
            </p>
          </div>
          <span className="text-xs text-emerald-700 font-medium whitespace-nowrap">
            零云端依赖 · 即刻生成 .xlsx
          </span>
        </div>

        {/* Preset Scenario Selector */}
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-2.5">
          {AUTO_BUILDER_PRESETS.map((preset) => (
            <button
              type="button"
              key={preset.id}
              onClick={() => {
                setRequirement(preset.prompt);
                const wb = generateWorkbookFromRequirement(preset.prompt);
                setPreviewWb(wb);
                setActiveSheetIdx(0);
              }}
              className="text-left p-3 rounded-lg border border-slate-200 hover:border-emerald-600 hover:bg-emerald-50/40 transition-colors"
            >
              <p className="text-xs font-semibold text-slate-900 truncate">{preset.title}</p>
              <p className="text-xs text-slate-500 mt-1 line-clamp-2">{preset.subtitle}</p>
            </button>
          ))}
        </div>

        <div className="space-y-3 pt-1">
          <textarea
            rows={3}
            value={requirement}
            onChange={(e) => setRequirement(e.target.value)}
            placeholder="例如：帮我做一个仓库进销存表，包含SKU安全库存、出入库流水、自动结存与缺货预警；或：做一个员工薪资考勤表..."
            className="w-full px-3.5 py-2.5 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-600/20 focus:border-emerald-600"
          />
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
            <div className="flex items-center gap-2">
              <label className="text-xs text-slate-500 whitespace-nowrap">导出文件名（可选）</label>
              <input
                type="text"
                value={customFilename}
                onChange={(e) => setCustomFilename(e.target.value)}
                placeholder="如：2026年12月经营台账.xlsx"
                className="px-3 py-1.5 text-xs border border-slate-300 rounded-md w-60 focus:outline-none focus:border-emerald-600"
              />
            </div>
            <button
              type="button"
              onClick={handleGenerate}
              className="px-5 py-2 text-sm font-medium text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 transition-colors whitespace-nowrap"
            >
              按需求生成多表工作簿
            </button>
          </div>
        </div>
      </div>

      {/* Generated Workbook Preview */}
      <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="px-6 py-4 border-b border-slate-200 flex flex-col md:flex-row md:items-center md:justify-between gap-3">
          <div>
            <h3 className="text-sm font-semibold text-slate-900 flex items-center gap-2">
              <Table2 className="w-4 h-4 text-emerald-700" />
              <span>已生成工作簿预览：{previewWb.name}</span>
            </h3>
            <p className="text-xs text-slate-500 mt-0.5 tabular-nums">
              包含 {previewWb.sheets.length} 张工作表 · {previewWb.formulas.length} 条自动关联公式 · {previewWb.functionDictionary.length} 种标准函数
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={() => {
                onWorkbookGenerated(previewWb);
                onNavigate('overview');
              }}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap"
            >
              <span>载入工作台深度解析/教学</span>
              <ArrowRight className="w-3.5 h-3.5" />
            </button>
            <button
              type="button"
              onClick={() => exportWorkbookToXlsx(previewWb)}
              className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-medium text-white bg-slate-900 rounded-lg hover:bg-slate-800 transition-colors whitespace-nowrap"
            >
              <Download className="w-3.5 h-3.5" />
              <span>下载生成的 .xlsx 表格</span>
            </button>
          </div>
        </div>

        {/* Sheet Tabs */}
        <div className="px-6 pt-3 border-b border-slate-200 flex items-center gap-1 overflow-x-auto bg-slate-50/70">
          {previewWb.sheetGrids.map((g, idx) => (
            <button
              type="button"
              key={g.name}
              onClick={() => setActiveSheetIdx(idx)}
              className={`px-3.5 py-2 text-xs font-medium border-b-2 transition-colors whitespace-nowrap ${
                idx === activeSheetIdx
                  ? 'border-emerald-700 text-emerald-800 bg-white rounded-t-md'
                  : 'border-transparent text-slate-600 hover:text-slate-900'
              }`}
            >
              {g.name}
            </button>
          ))}
        </div>

        {/* Grid Table */}
        {activeGrid && (
          <div className="overflow-x-auto">
            <table className="w-full text-xs border-collapse">
              <tbody className="divide-y divide-slate-100">
                {activeGrid.rows.map((row, rIdx) => (
                  <tr key={rIdx} className={rIdx === 0 ? 'bg-slate-50 font-semibold text-slate-900' : 'hover:bg-slate-50'}>
                    <td className="w-10 py-2.5 px-2 text-center font-mono text-slate-400 border-r border-slate-200 tabular-nums">
                      {rIdx + 1}
                    </td>
                    {row.map((cell, cIdx) => (
                      <td
                        key={cIdx}
                        className="py-2.5 px-3 border-r border-slate-100 align-top min-w-[130px]"
                      >
                        <div className="text-slate-800 tabular-nums">
                          {cell.v !== undefined && cell.v !== null ? String(cell.v) : ''}
                        </div>
                        {cell.f && (
                          <div className="font-mono text-[11px] text-emerald-700 mt-0.5 break-all">
                            ={cell.f}
                          </div>
                        )}
                      </td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
};
