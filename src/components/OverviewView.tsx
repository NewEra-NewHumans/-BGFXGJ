import React, { useState } from 'react';
import {
  Layers,
  Grid3X3,
  Lock,
  Bookmark,
  BarChart2,
  CheckSquare,
  Eye,
  EyeOff,
} from 'lucide-react';
import type { SheetRole, WorkbookAnalysis } from '../types/workbook';

interface OverviewViewProps {
  workbook: WorkbookAnalysis;
  onNavigate: (tab: string) => void;
}

const ROLE_LABELS: Record<SheetRole, { label: string; colorClass: string }> = {
  config: { label: '参数配置层', colorClass: 'text-amber-700' },
  input: { label: '原始输入层', colorClass: 'text-sky-700' },
  calculation: { label: '中间计算层', colorClass: 'text-emerald-700' },
  output: { label: '输出看板层', colorClass: 'text-slate-900' },
};

export const OverviewView: React.FC<OverviewViewProps> = ({ workbook, onNavigate }) => {
  const [selectedSheetName, setSelectedSheetName] = useState<string>(
    workbook.sheets[0]?.name || ''
  );
  const [showFormulaText, setShowFormulaText] = useState(true);

  const activeSheet =
    workbook.sheets.find((s) => s.name === selectedSheetName) || workbook.sheets[0];
  const activeGrid =
    workbook.sheetGrids.find((g) => g.name === activeSheet?.name) ||
    workbook.sheetGrids[0];

  const totalNonEmpty = workbook.sheets.reduce((acc, s) => acc + s.nonEmptyCells, 0);
  const totalConditionalFormats = workbook.sheets.reduce(
    (acc, s) => acc + s.conditionalFormats.length,
    0
  );
  const totalValidations = workbook.sheets.reduce(
    (acc, s) => acc + s.dataValidations.length,
    0
  );
  const totalChartsAndPivots = workbook.sheets.reduce(
    (acc, s) => acc + s.charts.length + s.pivotTables.length,
    0
  );

  // Build unique sheet-to-sheet dependencies for the Architecture SVG diagram
  const sheetLinks = Array.from(
    new Map(
      workbook.edges
        .filter((e) => e.isCrossSheet)
        .map((e) => [`${e.fromSheet}->${e.toSheet}`, { from: e.fromSheet, to: e.toSheet }])
    ).values()
  );

  const roleOrder: Record<SheetRole, number> = {
    config: 0,
    input: 1,
    calculation: 2,
    output: 3,
  };
  const orderedSheets = [...workbook.sheets].sort(
    (a, b) => roleOrder[a.role] - roleOrder[b.role]
  );

  // Compute coordinates for architecture diagram
  const nodePositions = new Map<string, { x: number; y: number }>();
  const laneBuckets: Record<number, typeof orderedSheets> = { 0: [], 1: [], 2: [], 3: [] };
  orderedSheets.forEach((s) => laneBuckets[roleOrder[s.role]].push(s));
  Object.entries(laneBuckets).forEach(([laneStr, list]) => {
    const lane = Number(laneStr);
    const x = 40 + lane * 235;
    list.forEach((s, idx) => {
      const y = 44 + idx * 78;
      nodePositions.set(s.name, { x, y });
    });
  });
  const maxLaneRows = Math.max(
    1,
    ...Object.values(laneBuckets).map((l) => l.length)
  );
  const svgHeight = Math.max(180, 54 + maxLaneRows * 78);

  return (
    <div className="space-y-6">
      {/* Top KPI Summary Strip */}
      <div className="grid grid-cols-2 lg:grid-cols-5 gap-4">
        <div className="bg-white border border-slate-200 rounded-lg p-4">
          <p className="text-xs text-slate-500">工作表总数</p>
          <p className="text-2xl font-bold text-slate-900 tabular-nums mt-1">
            {workbook.sheets.length}
          </p>
          <p className="text-xs text-slate-500 mt-1">
            含 {workbook.sheets.filter((s) => s.hidden).length} 张隐藏表
          </p>
        </div>
        <div className="bg-white border border-slate-200 rounded-lg p-4">
          <p className="text-xs text-slate-500">公式总数</p>
          <p className="text-2xl font-bold text-emerald-700 tabular-nums mt-1">
            {workbook.formulas.length}
          </p>
          <p className="text-xs text-slate-500 mt-1">
            使用 {workbook.functionDictionary.length} 种函数
          </p>
        </div>
        <div className="bg-white border border-slate-200 rounded-lg p-4">
          <p className="text-xs text-slate-500">有效单元格</p>
          <p className="text-2xl font-bold text-slate-900 tabular-nums mt-1">
            {totalNonEmpty}
          </p>
          <p className="text-xs text-slate-500 mt-1">
            命名范围 {workbook.namedRanges.length} 个
          </p>
        </div>
        <div className="bg-white border border-slate-200 rounded-lg p-4">
          <p className="text-xs text-slate-500">规则与可视化对象</p>
          <p className="text-2xl font-bold text-slate-900 tabular-nums mt-1">
            {totalConditionalFormats + totalValidations + totalChartsAndPivots}
          </p>
          <p className="text-xs text-slate-500 mt-1">
            条件格式 {totalConditionalFormats} · 验证 {totalValidations} · 图表透视 {totalChartsAndPivots}
          </p>
        </div>
        <div className="bg-white border border-slate-200 rounded-lg p-4 flex flex-col justify-between">
          <div>
            <p className="text-xs text-slate-500">体检异常项</p>
            <p
              className={`text-2xl font-bold tabular-nums mt-1 ${
                workbook.issues.length > 0 ? 'text-amber-700' : 'text-emerald-700'
              }`}
            >
              {workbook.issues.length}
            </p>
          </div>
          <button
            type="button"
            onClick={() => onNavigate('audit')}
            className="text-xs font-medium text-emerald-700 hover:underline text-left mt-1"
          >
            前往体检与一键修复 →
          </button>
        </div>
      </div>

      {/* 1. Whole-Workbook Architecture Diagram (整表结构图) */}
      <div className="bg-white border border-slate-200 rounded-lg p-6 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2">
          <div>
            <h2 className="text-base font-semibold text-slate-900 flex items-center gap-2">
              <Layers className="w-4 h-4 text-emerald-700" />
              <span>整表结构图（工作表分层拓扑与跨表引用关系）</span>
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              自动按工作表角色归类：参数配置 → 原始输入 → 中间计算 → 输出看板，点击节点可切换下方工作表详情
            </p>
          </div>
          <div className="text-xs text-slate-500">
            跨表依赖连线：{sheetLinks.length} 条
          </div>
        </div>

        <div className="overflow-x-auto border border-slate-100 rounded-lg bg-slate-50/70">
          <svg
            viewBox={`0 0 980 ${svgHeight}`}
            className="w-full min-w-[780px] h-auto"
            role="img"
            aria-label="整表工作表结构关系图"
          >
            <defs>
              <marker
                id="arrow-emerald"
                viewBox="0 0 10 10"
                refX="8"
                refY="5"
                markerWidth="6"
                markerHeight="6"
                orient="auto-start-reverse"
              >
                <path d="M 0 1 L 10 5 L 0 9 z" fill="#059669" />
              </marker>
            </defs>

            {/* Column lane headers */}
            {['参数配置层', '原始输入层', '中间计算层', '输出看板层'].map((title, idx) => (
              <text
                key={title}
                x={40 + idx * 235}
                y={24}
                className="fill-slate-500 text-[11px] font-semibold"
              >
                {title}
              </text>
            ))}

            {/* Cross-sheet arrows */}
            {sheetLinks.map((link) => {
              const p1 = nodePositions.get(link.from);
              const p2 = nodePositions.get(link.to);
              if (!p1 || !p2) return null;
              const startX = p1.x + 185;
              const startY = p1.y + 28;
              const endX = p2.x;
              const endY = p2.y + 28;
              const midX = (startX + endX) / 2;
              return (
                <path
                  key={`${link.from}->${link.to}`}
                  d={`M ${startX} ${startY} C ${midX} ${startY}, ${midX} ${endY}, ${endX} ${endY}`}
                  fill="none"
                  stroke="#059669"
                  strokeWidth="1.6"
                  strokeOpacity="0.65"
                  markerEnd="url(#arrow-emerald)"
                />
              );
            })}

            {/* Sheet nodes */}
            {orderedSheets.map((s) => {
              const pos = nodePositions.get(s.name);
              if (!pos) return null;
              const isSelected = s.name === activeSheet?.name;
              return (
                <g
                  key={s.name}
                  transform={`translate(${pos.x}, ${pos.y})`}
                  onClick={() => setSelectedSheetName(s.name)}
                  className="cursor-pointer"
                >
                  <rect
                    width="185"
                    height="56"
                    rx="7"
                    fill={isSelected ? '#ecfdf5' : '#ffffff'}
                    stroke={isSelected ? '#059669' : '#cbd5e1'}
                    strokeWidth={isSelected ? '1.8' : '1'}
                  />
                  <text
                    x="12"
                    y="22"
                    className="fill-slate-900 text-[12px] font-semibold"
                  >
                    {s.name.length > 13 ? s.name.slice(0, 12) + '…' : s.name}
                  </text>
                  <text
                    x="12"
                    y="42"
                    className="fill-slate-500 text-[10px] tabular-nums"
                  >
                    {s.rows}行 × {s.cols}列 · {s.formulaCount}公式
                  </text>
                </g>
              );
            })}
          </svg>
        </div>
      </div>

      {/* 2. All Sheets Inventory Table */}
      <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="px-6 py-4 border-b border-slate-200 flex items-center justify-between">
          <h2 className="text-base font-semibold text-slate-900">
            工作表规格与保护/规则清单
          </h2>
          <span className="text-xs text-slate-500">点击任意行切换预览</span>
        </div>
        <div className="overflow-x-auto">
          <table className="w-full text-sm text-left">
            <thead className="bg-slate-50 text-xs text-slate-500 border-b border-slate-200">
              <tr>
                <th className="py-2.5 px-4 font-medium">工作表名称</th>
                <th className="py-2.5 px-4 font-medium">结构角色</th>
                <th className="py-2.5 px-4 font-medium text-right">行列规模</th>
                <th className="py-2.5 px-4 font-medium text-right">公式数</th>
                <th className="py-2.5 px-4 font-medium">冻结窗格</th>
                <th className="py-2.5 px-4 font-medium">规则与保护</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {workbook.sheets.map((s) => {
                const roleMeta = ROLE_LABELS[s.role];
                const isSelected = s.name === activeSheet?.name;
                return (
                  <tr
                    key={s.name}
                    onClick={() => setSelectedSheetName(s.name)}
                    className={`cursor-pointer transition-colors ${
                      isSelected ? 'bg-emerald-50/50' : 'hover:bg-slate-50'
                    }`}
                  >
                    <td className="py-2.5 px-4 font-medium text-slate-900">
                      <span className="inline-flex items-center gap-1.5">
                        {s.hidden && <EyeOff className="w-3.5 h-3.5 text-slate-400" />}
                        <span>{s.name}</span>
                      </span>
                    </td>
                    <td className={`py-2.5 px-4 text-xs font-medium ${roleMeta.colorClass}`}>
                      {roleMeta.label}
                    </td>
                    <td className="py-2.5 px-4 text-right tabular-nums text-slate-700">
                      {s.rows} × {s.cols}
                    </td>
                    <td className="py-2.5 px-4 text-right tabular-nums text-slate-700">
                      {s.formulaCount}
                    </td>
                    <td className="py-2.5 px-4 text-xs text-slate-600 tabular-nums">
                      {s.freezePane
                        ? `冻结 ${s.freezePane.rowSplit} 行 / ${s.freezePane.colSplit} 列`
                        : '无'}
                    </td>
                    <td className="py-2.5 px-4 text-xs text-slate-600">
                      {[
                        s.conditionalFormats.length > 0
                          ? `条件格式 ${s.conditionalFormats.length}`
                          : null,
                        s.dataValidations.length > 0
                          ? `数据验证 ${s.dataValidations.length}`
                          : null,
                        s.charts.length > 0 ? `图表 ${s.charts.length}` : null,
                        s.pivotTables.length > 0 ? `透视表 ${s.pivotTables.length}` : null,
                        s.protections.length > 0 ? `已保护` : null,
                      ]
                        .filter(Boolean)
                        .join(' · ') || '标准数据表'}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>

      {/* 3. Selected Sheet Deep Dive: Column Types + Metadata + Interactive Grid */}
      {activeSheet && (
        <div className="space-y-6">
          {/* Column Profiles & Metadata Details */}
          <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
            <div className="lg:col-span-2 bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between">
                <h3 className="text-sm font-semibold text-slate-900">
                  「{activeSheet.name}」列结构与数据类型剖析
                </h3>
                <span className="text-xs text-slate-500">
                  共 {activeSheet.columnProfiles.length} 列
                </span>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-xs text-left">
                  <thead className="bg-slate-50 text-slate-500 border-b border-slate-200">
                    <tr>
                      <th className="py-2 px-3 font-medium">列号</th>
                      <th className="py-2 px-3 font-medium">表头字段</th>
                      <th className="py-2 px-3 font-medium">主导数据类型</th>
                      <th className="py-2 px-3 font-medium text-right">唯一值</th>
                      <th className="py-2 px-3 font-medium text-right">公式数</th>
                      <th className="py-2 px-3 font-medium">样本值</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {activeSheet.columnProfiles.map((cp) => (
                      <tr key={cp.colLetter} className="hover:bg-slate-50">
                        <td className="py-2 px-3 font-mono text-slate-500">{cp.colLetter}</td>
                        <td className="py-2 px-3 font-medium text-slate-900">{cp.header}</td>
                        <td className="py-2 px-3 text-slate-700">{cp.dominantType}</td>
                        <td className="py-2 px-3 text-right tabular-nums text-slate-600">
                          {cp.uniqueCount}
                        </td>
                        <td className="py-2 px-3 text-right tabular-nums text-emerald-700 font-medium">
                          {cp.formulaCount}
                        </td>
                        <td className="py-2 px-3 text-slate-500 truncate max-w-[200px]">
                          {cp.sampleValues.join(' / ') || '-'}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>

            {/* Metadata panel: Named ranges, conditional formats, validations, protections */}
            <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
              <h3 className="text-sm font-semibold text-slate-900">
                工作簿规则与保护明细
              </h3>

              <div className="space-y-3 text-xs">
                <div>
                  <p className="font-medium text-slate-700 flex items-center gap-1.5 mb-1">
                    <Bookmark className="w-3.5 h-3.5 text-emerald-700" />
                    <span>命名范围 ({workbook.namedRanges.length})</span>
                  </p>
                  {workbook.namedRanges.length > 0 ? (
                    <ul className="space-y-1 text-slate-600">
                      {workbook.namedRanges.map((nr) => (
                        <li key={nr.name} className="font-mono">
                          {nr.name} → {nr.ref}
                        </li>
                      ))}
                    </ul>
                  ) : (
                    <p className="text-slate-400">未使用命名范围</p>
                  )}
                </div>

                <div className="pt-2 border-t border-slate-100">
                  <p className="font-medium text-slate-700 flex items-center gap-1.5 mb-1">
                    <CheckSquare className="w-3.5 h-3.5 text-emerald-700" />
                    <span>条件格式与数据验证</span>
                  </p>
                  {activeSheet.conditionalFormats.map((cf, i) => (
                    <p key={i} className="text-slate-600">
                      条件格式 [{cf.sqref}]：{cf.type}（{cf.rule}）
                    </p>
                  ))}
                  {activeSheet.dataValidations.map((dv, i) => (
                    <p key={i} className="text-slate-600">
                      数据验证 [{dv.sqref}]：{dv.type}（{dv.formula1}）
                    </p>
                  ))}
                  {activeSheet.conditionalFormats.length === 0 &&
                    activeSheet.dataValidations.length === 0 && (
                      <p className="text-slate-400">当前表无显式条件格式或数据验证</p>
                    )}
                </div>

                <div className="pt-2 border-t border-slate-100">
                  <p className="font-medium text-slate-700 flex items-center gap-1.5 mb-1">
                    <BarChart2 className="w-3.5 h-3.5 text-emerald-700" />
                    <span>图表与数据透视表</span>
                  </p>
                  {activeSheet.charts.map((c, i) => (
                    <p key={i} className="text-slate-600">
                      图表：{c.name} ({c.type})
                    </p>
                  ))}
                  {activeSheet.pivotTables.map((p, i) => (
                    <p key={i} className="text-slate-600">
                      透视表：{p.name} ({p.ref})
                    </p>
                  ))}
                  {activeSheet.charts.length === 0 && activeSheet.pivotTables.length === 0 && (
                    <p className="text-slate-400">当前表无嵌入图表或透视表</p>
                  )}
                </div>

                <div className="pt-2 border-t border-slate-100">
                  <p className="font-medium text-slate-700 flex items-center gap-1.5 mb-1">
                    <Lock className="w-3.5 h-3.5 text-emerald-700" />
                    <span>冻结、保护与宏脚本</span>
                  </p>
                  <p className="text-slate-600">
                    冻结：{activeSheet.freezePane ? `第 ${activeSheet.freezePane.rowSplit} 行` : '未冻结'}
                  </p>
                  <p className="text-slate-600">
                    保护：{activeSheet.protections.join('；') || '未锁定保护'}
                  </p>
                  <p className="text-slate-600">
                    VBA 宏二进制：{workbook.hasVbaMacro ? '检测到 vbaProject.bin 宏模块' : '无'}
                  </p>
                </div>
              </div>
            </div>
          </div>

          {/* Interactive Local Grid Preview */}
          {activeGrid && (
            <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="px-5 py-3.5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
                <div className="flex items-center gap-2">
                  <Grid3X3 className="w-4 h-4 text-emerald-700" />
                  <h3 className="text-sm font-semibold text-slate-900">
                    「{activeGrid.name}」本地数据与公式透视网格
                  </h3>
                  <span className="text-xs text-slate-500">
                    （预览前 {Math.min(activeGrid.rows.length, 40)} 行）
                  </span>
                </div>
                <button
                  type="button"
                  onClick={() => setShowFormulaText((v) => !v)}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-slate-100 rounded-md hover:bg-slate-200 transition-colors whitespace-nowrap"
                >
                  <Eye className="w-3.5 h-3.5" />
                  <span>{showFormulaText ? '显示计算值' : '透视底层公式'}</span>
                </button>
              </div>
              <div className="overflow-x-auto max-h-[380px]">
                <table className="w-full text-xs border-collapse">
                  <thead className="bg-slate-50 sticky top-0 z-10 border-b border-slate-200">
                    <tr>
                      <th className="w-10 py-2 px-2 text-center font-mono text-slate-400 border-r border-slate-200">
                        #
                      </th>
                      {Array.from({ length: Math.max(activeSheet.cols, 1) }).map((_, cIdx) => (
                        <th
                          key={cIdx}
                          className="py-2 px-3 text-left font-mono font-medium text-slate-500 border-r border-slate-200 min-w-[110px]"
                        >
                          {String.fromCharCode(65 + (cIdx % 26))}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {activeGrid.rows.slice(0, 40).map((row, rIdx) => (
                      <tr key={rIdx} className={rIdx === 0 ? 'bg-slate-50/70 font-semibold' : 'hover:bg-slate-50'}>
                        <td className="py-2 px-2 text-center font-mono text-slate-400 border-r border-slate-200 tabular-nums">
                          {rIdx + 1}
                        </td>
                        {Array.from({ length: Math.max(activeSheet.cols, 1) }).map((_, cIdx) => {
                          const cell = row[cIdx];
                          const isFormula = Boolean(cell?.f);
                          const isError =
                            typeof cell?.v === 'string' && cell.v.startsWith('#');
                          const display =
                            showFormulaText && isFormula
                              ? `=${cell?.f}`
                              : cell?.v !== undefined && cell?.v !== null
                              ? String(cell.v)
                              : '';
                          return (
                            <td
                              key={cIdx}
                              title={isFormula ? `公式: =${cell?.f} | 当前值: ${cell?.v}` : display}
                              className={`py-2 px-3 border-r border-slate-100 max-w-[260px] truncate tabular-nums ${
                                isError
                                  ? 'text-red-700 bg-red-50 font-medium'
                                  : isFormula && showFormulaText
                                  ? 'font-mono text-emerald-800 bg-emerald-50/30'
                                  : 'text-slate-700'
                              }`}
                            >
                              {display}
                            </td>
                          );
                        })}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </div>
      )}
    </div>
  );
};
