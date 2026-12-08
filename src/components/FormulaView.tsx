import React, { useMemo, useState } from 'react';
import {
  Search,
  BookOpen,
  GitBranch,
  AlertTriangle,
  Zap,
} from 'lucide-react';
import type { FormulaAnalysis, WorkbookAnalysis } from '../types/workbook';

interface FormulaViewProps {
  workbook: WorkbookAnalysis;
}

export const FormulaView: React.FC<FormulaViewProps> = ({ workbook }) => {
  const [subTab, setSubTab] = useState<'cells' | 'dictionary' | 'graph' | 'risks'>('cells');
  const [search, setSearch] = useState('');
  const [sheetFilter, setSheetFilter] = useState<string>('ALL');
  const [selectedFormula, setSelectedFormula] = useState<FormulaAnalysis | null>(
    workbook.formulas[0] || null
  );

  const filteredFormulas = useMemo(() => {
    return workbook.formulas.filter((f) => {
      if (sheetFilter !== 'ALL' && f.sheet !== sheetFilter) return false;
      if (!search.trim()) return true;
      const q = search.toLowerCase();
      return (
        f.fullRef.toLowerCase().includes(q) ||
        f.formula.toLowerCase().includes(q) ||
        f.plainExplanation.toLowerCase().includes(q)
      );
    });
  }, [workbook.formulas, sheetFilter, search]);

  const volatileFormulas = workbook.formulas.filter((f) => f.isVolatile);
  const slowFormulas = workbook.formulas.filter((f) => f.isSlow);
  const errorFormulas = workbook.formulas.filter((f) => f.hasError);

  return (
    <div className="space-y-6">
      {/* Segmented Navigation Bar */}
      <div className="bg-white border border-slate-200 rounded-lg p-4 flex flex-col md:flex-row md:items-center md:justify-between gap-4">
        <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-100 rounded-lg">
          <button
            type="button"
            onClick={() => setSubTab('cells')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
              subTab === 'cells'
                ? 'bg-white text-slate-900 shadow-sm'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            逐格公式解析 ({workbook.formulas.length})
          </button>
          <button
            type="button"
            onClick={() => setSubTab('dictionary')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
              subTab === 'dictionary'
                ? 'bg-white text-slate-900 shadow-sm'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            函数词典 ({workbook.functionDictionary.length})
          </button>
          <button
            type="button"
            onClick={() => setSubTab('graph')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
              subTab === 'graph'
                ? 'bg-white text-slate-900 shadow-sm'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            单元格依赖图（谁算出谁）
          </button>
          <button
            type="button"
            onClick={() => setSubTab('risks')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
              subTab === 'risks'
                ? 'bg-white text-slate-900 shadow-sm'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            循环 / 报错 / 性能瓶颈 ({errorFormulas.length + slowFormulas.length + workbook.circularChains.length})
          </button>
        </div>

        <div className="flex items-center gap-2">
          <select
            value={sheetFilter}
            onChange={(e) => setSheetFilter(e.target.value)}
            className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white focus:outline-none focus:border-emerald-600"
          >
            <option value="ALL">全部工作表</option>
            {workbook.sheets.map((s) => (
              <option key={s.name} value={s.name}>
                {s.name}
              </option>
            ))}
          </select>
          <div className="relative">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="搜索单元格或函数..."
              className="pl-8 pr-3 py-1.5 text-xs border border-slate-300 rounded-md w-48 focus:outline-none focus:border-emerald-600"
            />
          </div>
        </div>
      </div>

      {/* SubTab 1: Cell-by-Cell Formula Explorer */}
      {subTab === 'cells' && (
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-6 items-start">
          <div className="lg:col-span-7 bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-4 py-3 border-b border-slate-200 flex items-center justify-between">
              <span className="text-sm font-semibold text-slate-900">
                全部公式清单
              </span>
              <span className="text-xs text-slate-500 tabular-nums">
                显示 {filteredFormulas.length} 条
              </span>
            </div>
            {filteredFormulas.length === 0 ? (
              <div className="p-8 text-center text-sm text-slate-500">
                当前工作表或筛选条件下没有找到公式。
              </div>
            ) : (
              <div className="divide-y divide-slate-100 max-h-[540px] overflow-y-auto">
                {filteredFormulas.map((f) => {
                  const active = selectedFormula?.id === f.id;
                  return (
                    <button
                      type="button"
                      key={f.id}
                      onClick={() => setSelectedFormula(f)}
                      className={`w-full text-left px-4 py-3 transition-colors ${
                        active ? 'bg-emerald-50/70' : 'hover:bg-slate-50'
                      }`}
                    >
                      <div className="flex items-center justify-between gap-2">
                        <span className="font-mono text-xs font-semibold text-slate-900">
                          {f.fullRef}
                        </span>
                        <span className="text-xs text-slate-500 tabular-nums">
                          {f.functions.join(' · ') || '四则运算'}
                          {f.hasError ? ` · 报错 ${f.errorValue}` : ''}
                          {f.isVolatile ? ' · 易失' : ''}
                        </span>
                      </div>
                      <p className="font-mono text-xs text-emerald-800 mt-1 truncate">
                        {f.formula}
                      </p>
                      <p className="text-xs text-slate-600 mt-1 line-clamp-2">
                        {f.plainExplanation}
                      </p>
                    </button>
                  );
                })}
              </div>
            )}
          </div>

          {/* Detail Inspector */}
          <div className="lg:col-span-5 bg-white border border-slate-200 rounded-lg p-5 space-y-4">
            {selectedFormula ? (
              <>
                <div className="pb-3 border-b border-slate-100">
                  <div className="flex items-center justify-between">
                    <span className="font-mono text-sm font-bold text-slate-900">
                      {selectedFormula.fullRef}
                    </span>
                    <span className="text-xs text-slate-500 tabular-nums">
                      复杂度评分 {selectedFormula.complexityScore}
                    </span>
                  </div>
                  <pre className="mt-2 p-3 bg-slate-900 text-emerald-300 rounded-md font-mono text-xs overflow-x-auto whitespace-pre-wrap">
                    {selectedFormula.formula}
                  </pre>
                </div>

                <div className="space-y-2">
                  <h4 className="text-xs font-semibold text-slate-900">
                    它在算什么（通俗拆解）
                  </h4>
                  <p className="text-sm text-slate-700 leading-relaxed">
                    {selectedFormula.plainExplanation}
                  </p>
                  <p className="text-xs text-slate-600 bg-slate-50 p-3 rounded-md border border-slate-100 leading-relaxed">
                    {selectedFormula.beginnerExample}
                  </p>
                </div>

                <div className="pt-2 border-t border-slate-100 space-y-2 text-xs">
                  <div>
                    <span className="font-semibold text-slate-700">上游引用（它依赖谁）：</span>
                    <p className="font-mono text-slate-600 mt-1 break-all">
                      {selectedFormula.precedents.slice(0, 12).join('、') || '无外部单元格引用'}
                      {selectedFormula.precedents.length > 12
                        ? ` 等共 ${selectedFormula.precedents.length} 格`
                        : ''}
                    </p>
                  </div>
                  <div>
                    <span className="font-semibold text-slate-700">下游影响（谁引用了它）：</span>
                    <p className="font-mono text-slate-600 mt-1 break-all">
                      {selectedFormula.dependents.join('、') || '末端输出单元格（无其他公式引用它）'}
                    </p>
                  </div>
                  {selectedFormula.slowReasons.length > 0 && (
                    <div className="p-2.5 bg-amber-50 border border-amber-200 rounded-md text-amber-800">
                      性能与稳定性提醒：{selectedFormula.slowReasons.join('；')}
                    </div>
                  )}
                </div>
              </>
            ) : (
              <p className="text-sm text-slate-500">请从左侧选择一条公式查看拆解详情。</p>
            )}
          </div>
        </div>
      )}

      {/* SubTab 2: Function Dictionary */}
      {subTab === 'dictionary' && (
        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="px-6 py-4 border-b border-slate-200 flex items-center justify-between">
            <div className="flex items-center gap-2">
              <BookOpen className="w-4 h-4 text-emerald-700" />
              <h3 className="text-sm font-semibold text-slate-900">
                本表函数词典与使用频次统计
              </h3>
            </div>
            <span className="text-xs text-slate-500">
              共统计 {workbook.functionDictionary.length} 个函数
            </span>
          </div>
          {workbook.functionDictionary.length === 0 ? (
            <div className="p-8 text-center text-sm text-slate-500">
              当前工作簿暂未包含公式函数。
            </div>
          ) : (
            <div className="divide-y divide-slate-100">
              {workbook.functionDictionary.map((fn) => (
                <div key={fn.name} className="p-5 flex flex-col lg:flex-row lg:items-start lg:justify-between gap-4">
                  <div className="space-y-1.5 flex-1">
                    <div className="flex flex-wrap items-center gap-2">
                      <span className="font-mono text-sm font-bold text-slate-900">
                        {fn.name}
                      </span>
                      <span className="text-xs text-slate-500">
                        {fn.category} · 出现 <strong className="text-emerald-700 tabular-nums">{fn.count}</strong> 次 ·{' '}
                        {fn.compatibility === 'google-only'
                          ? 'Google 表格专属'
                          : fn.compatibility === 'excel-only'
                          ? 'Excel 专属'
                          : 'Google / Excel 通用'}
                        {fn.isVolatile ? ' · 易失性函数' : ''}
                      </span>
                    </div>
                    <p className="text-sm text-slate-700">{fn.description}</p>
                    <p className="text-xs font-mono text-slate-500">语法：{fn.syntax}</p>
                    <p className="text-xs text-slate-600">小白提示：{fn.beginnerTip}</p>
                    {fn.isSlowWarning && (
                      <p className="text-xs text-amber-700">性能注意：{fn.isSlowWarning}</p>
                    )}
                  </div>
                  <div className="lg:w-64 shrink-0 text-xs text-slate-500 font-mono">
                    <span className="font-sans text-slate-700 font-medium block mb-1">
                      调用位置示例：
                    </span>
                    {fn.cells.slice(0, 6).join('、')}
                    {fn.cells.length > 6 ? ` 等共 ${fn.cells.length} 处` : ''}
                  </div>
                </div>
              ))}
            </div>
          )}
        </div>
      )}

      {/* SubTab 3: Visual Cell Dependency Graph ("谁算出谁") */}
      {subTab === 'graph' && (
        <div className="bg-white border border-slate-200 rounded-lg p-6 space-y-4">
          <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2">
            <div>
              <h3 className="text-sm font-semibold text-slate-900 flex items-center gap-2">
                <GitBranch className="w-4 h-4 text-emerald-700" />
                <span>单元格依赖关系图谱（谁算出谁）</span>
              </h3>
              <p className="text-xs text-slate-500 mt-0.5">
                点击左侧任意公式单元格，实时高亮它的完整上游输入来源与下游受影响单元格
              </p>
            </div>
            <span className="text-xs text-slate-500 tabular-nums">
              共追踪 {workbook.edges.length} 条依赖边
            </span>
          </div>

          {selectedFormula ? (
            <div className="grid grid-cols-1 lg:grid-cols-12 gap-5 items-stretch">
              <div className="lg:col-span-4 border border-slate-200 rounded-lg overflow-hidden">
                <div className="px-3 py-2 bg-slate-50 border-b border-slate-200 text-xs font-medium text-slate-700">
                  选择聚焦目标单元格
                </div>
                <div className="max-h-[340px] overflow-y-auto divide-y divide-slate-100">
                  {filteredFormulas.slice(0, 50).map((f) => (
                    <button
                      type="button"
                      key={f.id}
                      onClick={() => setSelectedFormula(f)}
                      className={`w-full text-left px-3 py-2 text-xs font-mono transition-colors ${
                        selectedFormula.id === f.id
                          ? 'bg-emerald-50 text-emerald-800 font-semibold'
                          : 'text-slate-700 hover:bg-slate-50'
                      }`}
                    >
                      {f.fullRef}
                    </button>
                  ))}
                </div>
              </div>

              <div className="lg:col-span-8 border border-slate-200 rounded-lg p-4 bg-slate-50/60 overflow-x-auto">
                <DependencyFlowSvg formula={selectedFormula} />
              </div>
            </div>
          ) : (
            <p className="text-sm text-slate-500 py-8 text-center">
              当前工作簿暂无公式依赖关系可绘制。
            </p>
          )}
        </div>
      )}

      {/* SubTab 4: Circular Refs, Errors, Volatiles, Slow Formulas */}
      {subTab === 'risks' && (
        <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
          {/* Circular & Errors */}
          <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-3">
            <h3 className="text-sm font-semibold text-red-700 flex items-center gap-2">
              <AlertTriangle className="w-4 h-4" />
              <span>循环引用与报错公式 ({workbook.circularChains.length + errorFormulas.length})</span>
            </h3>
            {workbook.circularChains.length === 0 && errorFormulas.length === 0 ? (
              <p className="text-xs text-slate-500">未检测到循环引用或公式报错值。</p>
            ) : (
              <div className="space-y-2.5 text-xs">
                {workbook.circularChains.map((c, idx) => (
                  <div key={idx} className="p-3 bg-red-50 border border-red-200 rounded-md">
                    <p className="font-semibold text-red-800">循环引用链 #{idx + 1}</p>
                    <p className="font-mono text-red-700 mt-1">{c.join(' → ')}</p>
                  </div>
                ))}
                {errorFormulas.map((f) => (
                  <div key={f.id} className="p-3 bg-red-50 border border-red-200 rounded-md">
                    <p className="font-mono font-semibold text-red-800">
                      {f.fullRef} · 返回 {f.errorValue || '#ERR'}
                    </p>
                    <p className="font-mono text-red-700 mt-1 break-all">{f.formula}</p>
                  </div>
                ))}
              </div>
            )}
          </div>

          {/* Volatile Functions */}
          <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-3">
            <h3 className="text-sm font-semibold text-amber-700 flex items-center gap-2">
              <Zap className="w-4 h-4" />
              <span>易失性函数 ({volatileFormulas.length})</span>
            </h3>
            <p className="text-xs text-slate-500">
              包含 NOW / TODAY / INDIRECT / OFFSET / RAND 等每次编辑都会全量重算的公式。
            </p>
            {volatileFormulas.length === 0 ? (
              <p className="text-xs text-slate-500">未检测到易失性函数，重算开销可控。</p>
            ) : (
              <div className="space-y-2 text-xs max-h-72 overflow-y-auto">
                {volatileFormulas.map((f) => (
                  <div key={f.id} className="p-2.5 bg-amber-50/70 border border-amber-200 rounded-md">
                    <p className="font-mono font-semibold text-slate-900">{f.fullRef}</p>
                    <p className="font-mono text-amber-900 mt-0.5 break-all">{f.formula}</p>
                  </div>
                ))}
              </div>
            )}
          </div>

          {/* Slow / Bottleneck Formulas */}
          <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-3">
            <h3 className="text-sm font-semibold text-slate-900">
              算得慢与潜在风险公式 ({slowFormulas.length})
            </h3>
            {slowFormulas.length === 0 ? (
              <p className="text-xs text-slate-500">未发现整列乘积或缺少精确匹配参数的慢公式。</p>
            ) : (
              <div className="space-y-2 text-xs max-h-72 overflow-y-auto">
                {slowFormulas.map((f) => (
                  <div key={f.id} className="p-2.5 bg-slate-50 border border-slate-200 rounded-md">
                    <p className="font-mono font-semibold text-slate-900">{f.fullRef}</p>
                    <p className="font-mono text-slate-700 mt-0.5 break-all">{f.formula}</p>
                    <p className="text-amber-700 mt-1">{f.slowReasons.join('；')}</p>
                  </div>
                ))}
              </div>
            )}
          </div>
        </div>
      )}
    </div>
  );
};

const DependencyFlowSvg: React.FC<{ formula: FormulaAnalysis }> = ({ formula }) => {
  const inputs = formula.precedents.slice(0, 7);
  const outputs = formula.dependents.slice(0, 7);
  const rows = Math.max(inputs.length, outputs.length, 1);
  const height = Math.max(220, rows * 46 + 40);
  const centerY = height / 2 - 24;

  return (
    <svg viewBox={`0 0 720 ${height}`} className="w-full min-w-[580px] h-auto">
      <defs>
        <marker
          id="dep-arrow"
          viewBox="0 0 10 10"
          refX="8"
          refY="5"
          markerWidth="6"
          markerHeight="6"
          orient="auto"
        >
          <path d="M 0 1 L 10 5 L 0 9 z" fill="#059669" />
        </marker>
      </defs>

      <text x="16" y="20" className="fill-slate-500 text-[11px] font-semibold">
        上游输入 ({formula.precedents.length})
      </text>
      <text x="275" y="20" className="fill-emerald-700 text-[11px] font-semibold">
        当前计算节点
      </text>
      <text x="530" y="20" className="fill-slate-500 text-[11px] font-semibold">
        下游依赖 ({formula.dependents.length})
      </text>

      {/* Center Node */}
      <g transform={`translate(260, ${centerY})`}>
        <rect
          width="200"
          height="52"
          rx="7"
          fill="#ecfdf5"
          stroke="#059669"
          strokeWidth="1.8"
        />
        <text x="12" y="22" className="fill-slate-900 text-[12px] font-mono font-bold">
          {formula.fullRef}
        </text>
        <text x="12" y="40" className="fill-emerald-800 text-[10px] font-mono">
          {formula.formula.length > 26
            ? formula.formula.slice(0, 25) + '…'
            : formula.formula}
        </text>
      </g>

      {/* Upstream inputs */}
      {inputs.length === 0 ? (
        <text x="16" y={centerY + 30} className="fill-slate-400 text-[11px]">
          无单元格依赖（常量公式）
        </text>
      ) : (
        inputs.map((inp, idx) => {
          const y = 36 + idx * 44;
          return (
            <g key={inp}>
              <path
                d={`M 186 ${y + 16} C 225 ${y + 16}, 225 ${centerY + 26}, 258 ${centerY + 26}`}
                fill="none"
                stroke="#059669"
                strokeWidth="1.3"
                strokeOpacity="0.6"
                markerEnd="url(#dep-arrow)"
              />
              <rect
                x="16"
                y={y}
                width="170"
                height="32"
                rx="5"
                fill="#ffffff"
                stroke="#cbd5e1"
              />
              <text x="26" y={y + 20} className="fill-slate-800 text-[11px] font-mono">
                {inp.length > 21 ? inp.slice(0, 20) + '…' : inp}
              </text>
            </g>
          );
        })
      )}

      {/* Downstream outputs */}
      {outputs.length === 0 ? (
        <text x="530" y={centerY + 30} className="fill-slate-400 text-[11px]">
          已是最终结果输出节点
        </text>
      ) : (
        outputs.map((outRef, idx) => {
          const y = 36 + idx * 44;
          return (
            <g key={outRef}>
              <path
                d={`M 460 ${centerY + 26} C 495 ${centerY + 26}, 495 ${y + 16}, 528 ${y + 16}`}
                fill="none"
                stroke="#059669"
                strokeWidth="1.3"
                strokeOpacity="0.6"
                markerEnd="url(#dep-arrow)"
              />
              <rect
                x="530"
                y={y}
                width="170"
                height="32"
                rx="5"
                fill="#ffffff"
                stroke="#cbd5e1"
              />
              <text x="540" y={y + 20} className="fill-slate-800 text-[11px] font-mono">
                {outRef.length > 21 ? outRef.slice(0, 20) + '…' : outRef}
              </text>
            </g>
          );
        })
      )}
    </svg>
  );
};
