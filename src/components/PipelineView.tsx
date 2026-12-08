import React, { useState } from 'react';
import { Workflow, ArrowRight, MousePointerClick } from 'lucide-react';
import type { WorkbookAnalysis } from '../types/workbook';

interface PipelineViewProps {
  workbook: WorkbookAnalysis;
}

export const PipelineView: React.FC<PipelineViewProps> = ({ workbook }) => {
  const { inputs, calculations, outputs, impactMap } = workbook.pipeline;
  const [selectedInputId, setSelectedInputId] = useState<string>(inputs[0]?.id || '');

  const affectedRefs = selectedInputId ? impactMap[selectedInputId] || [] : [];

  return (
    <div className="space-y-6">
      <div className="bg-white border border-slate-200 rounded-lg p-6 space-y-2">
        <div className="flex items-center gap-2 text-slate-900 font-semibold text-base">
          <Workflow className="w-4 h-4 text-emerald-700" />
          <span>它是怎么运行的：全表数据流向与影响链还原</span>
        </div>
        <p className="text-sm text-slate-600">
          将整份工作簿自动拆解为「输入区 → 计算链 → 输出看板」三段流水线。点击任意输入字段，即可高亮“修改它会联动影响哪些下游结果”。
        </p>
      </div>

      {/* 3-Stage Pipeline Visualization */}
      <div className="grid grid-cols-1 lg:grid-cols-3 gap-6 items-stretch">
        {/* Stage 1: Inputs */}
        <div className="bg-white border border-slate-200 rounded-lg p-5 flex flex-col">
          <div className="pb-3 border-b border-slate-100 flex items-center justify-between">
            <h3 className="text-sm font-semibold text-slate-900">
              1. 输入区（参数与原始数据）
            </h3>
            <span className="text-xs text-slate-500 tabular-nums">{inputs.length} 项</span>
          </div>
          <div className="mt-3 space-y-2 flex-1 max-h-[420px] overflow-y-auto">
            {inputs.length === 0 ? (
              <p className="text-xs text-slate-400 py-4">
                未检测到独立原始输入列（当前表可能为纯计算表或单表）。
              </p>
            ) : (
              inputs.map((inp) => {
                const isSelected = inp.id === selectedInputId;
                const impactCount = (impactMap[inp.id] || []).length;
                return (
                  <button
                    type="button"
                    key={inp.id}
                    onClick={() => setSelectedInputId(inp.id)}
                    className={`w-full text-left p-3 rounded-lg border transition-colors ${
                      isSelected
                        ? 'border-emerald-600 bg-emerald-50/70'
                        : 'border-slate-200 hover:bg-slate-50'
                    }`}
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-xs font-semibold text-slate-900 truncate">
                        {inp.label}
                      </span>
                      <span className="text-xs text-emerald-700 font-mono tabular-nums shrink-0">
                        影响 {impactCount} 处
                      </span>
                    </div>
                    <p className="text-xs text-slate-500 font-mono mt-1">
                      范围：{inp.range} · 示例：{inp.sample}
                    </p>
                  </button>
                );
              })
            )}
          </div>
        </div>

        {/* Stage 2: Calculation Chain */}
        <div className="bg-white border border-slate-200 rounded-lg p-5 flex flex-col">
          <div className="pb-3 border-b border-slate-100 flex items-center justify-between">
            <h3 className="text-sm font-semibold text-slate-900">
              2. 计算链（核心公式加工层）
            </h3>
            <span className="text-xs text-slate-500 tabular-nums">{calculations.length} 层</span>
          </div>
          <div className="mt-3 space-y-3 flex-1">
            {calculations.length === 0 ? (
              <p className="text-xs text-slate-400 py-4">当前表格不包含计算公式。</p>
            ) : (
              calculations.map((calc, idx) => {
                const isHighlighted = affectedRefs.some((r) =>
                  r.startsWith(`${calc.sheet}!`)
                );
                return (
                  <div
                    key={calc.sheet}
                    className={`p-3.5 rounded-lg border transition-colors ${
                      isHighlighted
                        ? 'border-emerald-600 bg-emerald-50/60'
                        : 'border-slate-200 bg-slate-50/50'
                    }`}
                  >
                    <div className="flex items-center justify-between">
                      <span className="text-xs font-semibold text-slate-900">
                        步骤 {idx + 1}：{calc.sheet}
                      </span>
                      <span className="text-xs text-slate-500 tabular-nums">
                        {calc.formulaCount} 条公式
                      </span>
                    </div>
                    <p className="text-xs text-slate-600 mt-1">{calc.summary}</p>
                    {calc.keyFunctions.length > 0 && (
                      <p className="text-xs font-mono text-emerald-800 mt-1.5">
                        核心函数：{calc.keyFunctions.join(' · ')}
                      </p>
                    )}
                  </div>
                );
              })
            )}
          </div>
        </div>

        {/* Stage 3: Outputs & Dashboard */}
        <div className="bg-white border border-slate-200 rounded-lg p-5 flex flex-col">
          <div className="pb-3 border-b border-slate-100 flex items-center justify-between">
            <h3 className="text-sm font-semibold text-slate-900">
              3. 输出 / 看板（最终结果）
            </h3>
            <span className="text-xs text-slate-500 tabular-nums">{outputs.length} 组</span>
          </div>
          <div className="mt-3 space-y-3 flex-1">
            {outputs.length === 0 ? (
              <p className="text-xs text-slate-400 py-4">暂未识别到末端输出看板单元格。</p>
            ) : (
              outputs.map((out) => {
                const isHighlighted = affectedRefs.some((r) =>
                  r.startsWith(`${out.sheet}!`)
                );
                return (
                  <div
                    key={out.id}
                    className={`p-3.5 rounded-lg border transition-colors ${
                      isHighlighted
                        ? 'border-emerald-600 bg-emerald-50/70'
                        : 'border-slate-200'
                    }`}
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-xs font-semibold text-slate-900">
                        {out.label}
                      </span>
                      {isHighlighted && (
                        <span className="text-xs font-medium text-emerald-700 whitespace-nowrap">
                          受所选输入影响
                        </span>
                      )}
                    </div>
                    <p className="text-xs text-slate-600 mt-1 font-mono">
                      关键结果：{out.sampleValue}
                    </p>
                    <p className="text-xs text-slate-500 mt-1 font-mono truncate">
                      输出单元格：{out.keyCells.join('、')}
                    </p>
                  </div>
                );
              })
            )}
          </div>
        </div>
      </div>

      {/* Interactive Impact Simulator Panel */}
      <div className="bg-white border border-slate-200 rounded-lg p-6 space-y-3">
        <div className="flex items-center justify-between gap-2">
          <h3 className="text-sm font-semibold text-slate-900 flex items-center gap-2">
            <MousePointerClick className="w-4 h-4 text-emerald-700" />
            <span>改动影响仿真：修改「{inputs.find((i) => i.id === selectedInputId)?.label || '未选择'}」会影响哪些结果？</span>
          </h3>
          <span className="text-xs text-slate-500 tabular-nums">
            共联动 {affectedRefs.length} 个下游计算结果
          </span>
        </div>

        {affectedRefs.length > 0 ? (
          <div className="flex flex-wrap items-center gap-2 text-xs font-mono text-slate-700 pt-1">
            <span className="px-2.5 py-1 bg-slate-100 rounded border border-slate-200 font-semibold">
              输入源：{selectedInputId}
            </span>
            <ArrowRight className="w-4 h-4 text-emerald-700 shrink-0" />
            {affectedRefs.map((ref) => {
              const fa = workbook.formulas.find((f) => f.fullRef === ref);
              return (
                <div
                  key={ref}
                  className="px-2.5 py-1 bg-emerald-50 border border-emerald-200 rounded text-emerald-900"
                  title={fa?.formula}
                >
                  {ref}
                </div>
              );
            })}
          </div>
        ) : (
          <p className="text-xs text-slate-500">
            当前选中的输入列未直接被现有公式引用（可能是纯展示备注列）。
          </p>
        )}
      </div>
    </div>
  );
};
