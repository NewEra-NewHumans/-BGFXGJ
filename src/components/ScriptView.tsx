import React, { useRef, useState } from 'react';
import {
  FileCode2,
  Upload,
  Zap,
  ShieldCheck,
  ShieldAlert,
  Play,
} from 'lucide-react';
import type { AppsScriptAnalysis, WorkbookAnalysis } from '../types/workbook';
import { analyzeAppsScript, SAMPLE_APPS_SCRIPT } from '../engine/scriptAnalyzer';

interface ScriptViewProps {
  workbook: WorkbookAnalysis;
  onScriptAnalyzed: (analysis: AppsScriptAnalysis) => void;
}

export const ScriptView: React.FC<ScriptViewProps> = ({
  workbook,
  onScriptAnalyzed,
}) => {
  const fileRef = useRef<HTMLInputElement | null>(null);
  const [code, setCode] = useState<string>(
    workbook.appsScript?.rawCode || SAMPLE_APPS_SCRIPT
  );
  const [analysis, setAnalysis] = useState<AppsScriptAnalysis>(() =>
    workbook.appsScript || analyzeAppsScript(SAMPLE_APPS_SCRIPT)
  );

  const runAnalysis = (source: string) => {
    const res = analyzeAppsScript(source);
    setAnalysis(res);
    onScriptAnalyzed(res);
  };

  const handleFileUpload = async (files: FileList | null) => {
    if (!files || files.length === 0) return;
    const text = await files[0].text();
    setCode(text);
    runAnalysis(text);
  };

  return (
    <div className="space-y-6">
      {/* Code Input Header */}
      <div className="bg-white border border-slate-200 rounded-lg p-6 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
          <div>
            <h2 className="text-base font-semibold text-slate-900 flex items-center gap-2">
              <FileCode2 className="w-4 h-4 text-emerald-700" />
              <span>Apps Script 脚本静态分析</span>
            </h2>
            <p className="text-sm text-slate-600 mt-0.5">
              本地静态解析 <code className="text-xs bg-slate-100 px-1 py-0.5 rounded">.gs / .js</code> 脚本，识别每个函数职责、触发器（打开/编辑/定时）、调用的 Workspace 服务与数据外发安全风险。
            </p>
          </div>
          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={() => fileRef.current?.click()}
              className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap"
            >
              <Upload className="w-3.5 h-3.5" />
              <span>导入 .gs / .js 文件</span>
            </button>
            <input
              ref={fileRef}
              type="file"
              accept=".gs,.js,.txt"
              className="hidden"
              onChange={(e) => handleFileUpload(e.target.files)}
            />
            <button
              type="button"
              onClick={() => runAnalysis(code)}
              className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-medium text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 transition-colors whitespace-nowrap"
            >
              <Play className="w-3.5 h-3.5" />
              <span>立即本地解析脚本</span>
            </button>
          </div>
        </div>

        <textarea
          rows={9}
          value={code}
          onChange={(e) => setCode(e.target.value)}
          spellCheck={false}
          placeholder="在此粘贴 Google Apps Script 代码..."
          className="w-full p-3.5 text-xs font-mono bg-slate-950 text-slate-100 rounded-lg border border-slate-800 focus:outline-none focus:ring-2 focus:ring-emerald-600/40"
        />
      </div>

      {/* Analysis Output Grid */}
      <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
        {/* Triggers & Execution Flow */}
        <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
          <h3 className="text-sm font-semibold text-slate-900 flex items-center gap-2">
            <Zap className="w-4 h-4 text-emerald-700" />
            <span>触发器与运行流程</span>
          </h3>
          <div className="space-y-2.5">
            {analysis.triggers.map((tr, i) => (
              <div key={i} className="p-3 bg-slate-50 border border-slate-200 rounded-md">
                <p className="text-xs font-semibold font-mono text-slate-900">{tr.name}</p>
                <p className="text-xs text-slate-600 mt-1">{tr.description}</p>
              </div>
            ))}
          </div>
          <div className="pt-3 border-t border-slate-100 space-y-1.5">
            <p className="text-xs font-semibold text-slate-900">自动还原执行链路</p>
            {analysis.executionFlow.map((step, i) => (
              <p key={i} className="text-xs text-slate-600 leading-relaxed">
                {step}
              </p>
            ))}
          </div>
        </div>

        {/* Workspace Services & Security Audit */}
        <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
          <h3 className="text-sm font-semibold text-slate-900 flex items-center gap-2">
            <ShieldCheck className="w-4 h-4 text-emerald-700" />
            <span>调用服务与权限安全审计</span>
          </h3>
          <div className="space-y-2">
            {analysis.services.length === 0 ? (
              <p className="text-xs text-slate-400">未检测到外部 Workspace API 服务调用。</p>
            ) : (
              analysis.services.map((svc) => (
                <div key={svc.name} className="p-2.5 border border-slate-200 rounded-md">
                  <div className="flex items-center justify-between text-xs">
                    <span className="font-mono font-semibold text-slate-900">{svc.name}</span>
                    <span
                      className={
                        svc.risk === 'high'
                          ? 'text-red-700 font-medium'
                          : svc.risk === 'medium'
                          ? 'text-amber-700 font-medium'
                          : 'text-emerald-700'
                      }
                    >
                      {svc.risk === 'high' ? '高权限' : svc.risk === 'medium' ? '中权限' : '常规'}
                    </span>
                  </div>
                  <p className="text-xs text-slate-600 mt-1">{svc.usage}</p>
                </div>
              ))
            )}
          </div>

          <div className="pt-3 border-t border-slate-100 space-y-2">
            <p className="text-xs font-semibold text-slate-900 flex items-center gap-1.5">
              <ShieldAlert className="w-3.5 h-3.5 text-amber-600" />
              <span>安全体检结论</span>
            </p>
            {analysis.securityFindings.map((sf, idx) => (
              <p
                key={idx}
                className={`text-xs p-2.5 rounded border ${
                  sf.level === 'high'
                    ? 'bg-red-50 border-red-200 text-red-800'
                    : sf.level === 'medium'
                    ? 'bg-amber-50 border-amber-200 text-amber-800'
                    : 'bg-slate-50 border-slate-200 text-slate-700'
                }`}
              >
                {sf.message}
              </p>
            ))}
          </div>
        </div>

        {/* Parsed Functions Breakdown */}
        <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-3">
          <div className="flex items-center justify-between">
            <h3 className="text-sm font-semibold text-slate-900">
              函数逐个拆解 ({analysis.functions.length})
            </h3>
            {analysis.sheetTargets.length > 0 && (
              <span className="text-xs text-slate-500">
                操作表：{analysis.sheetTargets.join('、')}
              </span>
            )}
          </div>
          {analysis.functions.length === 0 ? (
            <p className="text-xs text-slate-400">未识别到标准 function 定义。</p>
          ) : (
            <div className="space-y-2.5 max-h-[420px] overflow-y-auto">
              {analysis.functions.map((fn) => (
                <div key={fn.name} className="p-3 border border-slate-200 rounded-md space-y-1">
                  <div className="flex items-center justify-between text-xs">
                    <span className="font-mono font-bold text-slate-900">
                      {fn.name}({fn.params.join(', ')})
                    </span>
                    <span className="text-slate-400 tabular-nums">
                      L{fn.lineStart}-{fn.lineEnd} · {fn.complexity}
                    </span>
                  </div>
                  <p className="text-xs text-slate-700 leading-relaxed">{fn.summary}</p>
                </div>
              ))}
            </div>
          )}
        </div>
      </div>
    </div>
  );
};
