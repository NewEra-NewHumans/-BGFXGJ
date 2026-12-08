import React, { useMemo, useState } from 'react';
import {
  Wrench,
  CheckCircle2,
  AlertCircle,
  Download,
  ShieldAlert,
  Sparkles,
} from 'lucide-react';
import type { AuditIssue, IssueSeverity, WorkbookAnalysis } from '../types/workbook';
import { applyAllSafeFixes, applyAuditFix } from '../engine/auditAndRepair';
import { exportWorkbookToXlsx } from '../engine/exportAndOffline';

interface AuditRepairViewProps {
  workbook: WorkbookAnalysis;
  onWorkbookUpdated: (wb: WorkbookAnalysis) => void;
  onNavigate: (tab: string) => void;
}

const SEVERITY_LABEL: Record<IssueSeverity, { text: string; cls: string }> = {
  critical: { text: '严重错误', cls: 'text-red-700' },
  warning: { text: '隐患警告', cls: 'text-amber-700' },
  info: { text: '优化建议', cls: 'text-slate-600' },
};

const CATEGORY_LABEL: Record<AuditIssue['category'], string> = {
  'broken-ref': '断裂/循环引用',
  'error-value': '公式报错/除零',
  'formula-inconsistency': '同列公式不一致',
  'hardcoded-number': '公式硬编码数字',
  'orphan-sheet': '未引用工作表',
  'duplicate-data': '重复数据行',
  performance: '性能与匹配风险',
  'privacy-security': '安全与隐私审计',
  'data-hygiene': '空格与格式清洗',
};

export const AuditRepairView: React.FC<AuditRepairViewProps> = ({
  workbook,
  onWorkbookUpdated,
  onNavigate,
}) => {
  const [severityFilter, setSeverityFilter] = useState<'ALL' | IssueSeverity>('ALL');
  const [fixBanner, setFixBanner] = useState<string | null>(null);

  const fixableCount = workbook.issues.filter((i) => i.autoFixable).length;
  const criticalCount = workbook.issues.filter((i) => i.severity === 'critical').length;
  const warningCount = workbook.issues.filter((i) => i.severity === 'warning').length;

  const filteredIssues = useMemo(() => {
    if (severityFilter === 'ALL') return workbook.issues;
    return workbook.issues.filter((i) => i.severity === severityFilter);
  }, [workbook.issues, severityFilter]);

  const handleFixSingle = (issue: AuditIssue) => {
    const next = applyAuditFix(workbook, issue.id);
    onWorkbookUpdated(next);
    setFixBanner(`已成功修复「${issue.title}」(${issue.target})，并已自动重算工作簿体检报告。`);
  };

  const handleFixAll = () => {
    const { repaired, fixedCount } = applyAllSafeFixes(workbook);
    if (fixedCount > 0) {
      onWorkbookUpdated(repaired);
      setFixBanner(
        `已一键自动修复 ${fixedCount} 项表格错误与规范问题！您现在可以直接下载修复后的 .xlsx 文件，或去「对比与导出」查看修复前后的逐格差异。`
      );
    }
  };

  return (
    <div className="space-y-6">
      {/* Header & Batch Repair Actions */}
      <div className="bg-white border border-slate-200 rounded-lg p-6 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
        <div className="space-y-1">
          <h2 className="text-base font-semibold text-slate-900 flex items-center gap-2">
            <Wrench className="w-4 h-4 text-emerald-700" />
            <span>表格体检报告与一键错误修复</span>
          </h2>
          <p className="text-sm text-slate-600">
            本地扫描断裂引用、#DIV/0! 报错、同列公式不一致、硬编码常数、未引用工作表、重复数据、多余空格及敏感字段。
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2.5 shrink-0">
          <button
            type="button"
            onClick={() => exportWorkbookToXlsx(workbook)}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap"
          >
            <Download className="w-3.5 h-3.5" />
            <span>导出当前 .xlsx</span>
          </button>
          <button
            type="button"
            disabled={fixableCount === 0}
            onClick={handleFixAll}
            className={`inline-flex items-center gap-1.5 px-4 py-2 text-xs font-medium rounded-lg transition-colors whitespace-nowrap ${
              fixableCount > 0
                ? 'text-white bg-emerald-700 hover:bg-emerald-800'
                : 'text-slate-400 bg-slate-100 cursor-not-allowed'
            }`}
          >
            <Sparkles className="w-3.5 h-3.5" />
            <span>一键修复全部可自动修复项 ({fixableCount})</span>
          </button>
        </div>
      </div>

      {fixBanner && (
        <div className="bg-emerald-50 border border-emerald-200 rounded-lg px-4 py-3 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2 text-sm text-emerald-900">
          <span>{fixBanner}</span>
          <div className="flex items-center gap-3 shrink-0 text-xs font-medium">
            <button
              type="button"
              onClick={() => exportWorkbookToXlsx(workbook)}
              className="text-emerald-800 underline hover:text-emerald-950"
            >
              立即下载修复后 .xlsx
            </button>
            <button
              type="button"
              onClick={() => onNavigate('compare')}
              className="text-slate-700 underline hover:text-slate-900"
            >
              查看修复前后对比 →
            </button>
          </div>
        </div>
      )}

      {/* Summary & Filter Controls */}
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
        <div className="flex items-center gap-1 p-1 bg-slate-200/70 rounded-lg w-fit">
          <button
            type="button"
            onClick={() => setSeverityFilter('ALL')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
              severityFilter === 'ALL' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600'
            }`}
          >
            全部 ({workbook.issues.length})
          </button>
          <button
            type="button"
            onClick={() => setSeverityFilter('critical')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
              severityFilter === 'critical' ? 'bg-white text-red-700 shadow-sm' : 'text-slate-600'
            }`}
          >
            严重错误 ({criticalCount})
          </button>
          <button
            type="button"
            onClick={() => setSeverityFilter('warning')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
              severityFilter === 'warning' ? 'bg-white text-amber-700 shadow-sm' : 'text-slate-600'
            }`}
          >
            隐患警告 ({warningCount})
          </button>
          <button
            type="button"
            onClick={() => setSeverityFilter('info')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
              severityFilter === 'info' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600'
            }`}
          >
            优化建议 ({workbook.issues.length - criticalCount - warningCount})
          </button>
        </div>

        <span className="text-xs text-slate-500 tabular-nums">
          可一键自动修复：{fixableCount} 项 · 需人工确认：{workbook.issues.length - fixableCount} 项
        </span>
      </div>

      {/* Issue List */}
      {filteredIssues.length === 0 ? (
        <div className="bg-white border border-slate-200 rounded-lg p-12 text-center space-y-2">
          <CheckCircle2 className="w-10 h-10 text-emerald-700 mx-auto" />
          <h3 className="text-base font-semibold text-slate-900">
            未发现该类别下的表格问题
          </h3>
          <p className="text-sm text-slate-500">
            当前表格结构、公式一致性与容错保护均处于健康状态。
          </p>
        </div>
      ) : (
        <div className="bg-white border border-slate-200 rounded-lg divide-y divide-slate-100">
          {filteredIssues.map((issue) => {
            const sev = SEVERITY_LABEL[issue.severity];
            return (
              <div key={issue.id} className="p-5 flex flex-col lg:flex-row lg:items-start lg:justify-between gap-4">
                <div className="space-y-2 flex-1 min-w-0">
                  <div className="flex flex-wrap items-center gap-2 text-xs">
                    <span className={`font-semibold inline-flex items-center gap-1 ${sev.cls}`}>
                      {issue.severity === 'critical' ? (
                        <AlertCircle className="w-3.5 h-3.5" />
                      ) : (
                        <ShieldAlert className="w-3.5 h-3.5" />
                      )}
                      {sev.text}
                    </span>
                    <span className="text-slate-300">·</span>
                    <span className="text-slate-600">{CATEGORY_LABEL[issue.category]}</span>
                    <span className="text-slate-300">·</span>
                    <span className="font-mono text-slate-700">{issue.target}</span>
                  </div>

                  <h3 className="text-sm font-semibold text-slate-900">{issue.title}</h3>
                  <p className="text-xs text-slate-600 leading-relaxed">{issue.description}</p>
                  <p className="text-xs text-slate-700">
                    <strong>修复建议：</strong>
                    {issue.suggestion}
                  </p>

                  {issue.fixPreview && (
                    <div className="mt-2 grid grid-cols-1 md:grid-cols-2 gap-2 text-xs font-mono">
                      <div className="p-2 bg-red-50/70 border border-red-100 rounded text-red-900 truncate" title={issue.fixPreview.before}>
                        修复前：{issue.fixPreview.before}
                      </div>
                      <div className="p-2 bg-emerald-50/70 border border-emerald-100 rounded text-emerald-900 truncate" title={issue.fixPreview.after}>
                        修复后：{issue.fixPreview.after}
                      </div>
                    </div>
                  )}
                </div>

                <div className="shrink-0 flex items-center">
                  {issue.autoFixable ? (
                    <button
                      type="button"
                      onClick={() => handleFixSingle(issue)}
                      className="px-3.5 py-2 text-xs font-medium text-emerald-800 bg-emerald-50 border border-emerald-200 rounded-lg hover:bg-emerald-100 transition-colors whitespace-nowrap"
                    >
                      一键修复此项
                    </button>
                  ) : (
                    <span className="text-xs text-slate-400 whitespace-nowrap">
                      需人工决策处理
                    </span>
                  )}
                </div>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
};
