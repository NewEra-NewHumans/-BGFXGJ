import React, { useRef, useState } from 'react';
import {
  FileSpreadsheet,
  Link2,
  Upload,
  ClipboardPaste,
  ShieldCheck,
  ExternalLink,
  ArrowRight,
  HardDrive,
} from 'lucide-react';
import type { WorkbookAnalysis } from '../types/workbook';
import {
  parseGoogleSheetsUrl,
  parseLocalSpreadsheetFile,
  parsePastedTableText,
} from '../engine/workbookParser';
import { SAMPLE_WORKBOOKS } from '../engine/sampleWorkbooks';

interface ImportHubProps {
  onWorkbookLoaded: (wb: WorkbookAnalysis) => void;
  onNavigate: (tab: string) => void;
}

export const ImportHub: React.FC<ImportHubProps> = ({
  onWorkbookLoaded,
  onNavigate,
}) => {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [googleUrl, setGoogleUrl] = useState('');
  const [urlInfo, setUrlInfo] = useState<ReturnType<typeof parseGoogleSheetsUrl> | null>(null);
  const [pasteText, setPasteText] = useState('');
  const [pasteSheetName, setPasteSheetName] = useState('销售明细表');
  const [isDragging, setIsDragging] = useState(false);
  const [loadingMsg, setLoadingMsg] = useState<string | null>(null);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  const handleFiles = async (files: FileList | null) => {
    if (!files || files.length === 0) return;
    const file = files[0];
    setErrorMsg(null);
    setLoadingMsg(`正在本地内存中解析 ${file.name}...`);
    try {
      const analysis = await parseLocalSpreadsheetFile(file);
      onWorkbookLoaded(analysis);
      onNavigate('overview');
    } catch (err) {
      setErrorMsg(
        `解析失败：${err instanceof Error ? err.message : '请确认文件为有效的 .xlsx / .xlsm / .xls / .ods / .csv 格式'}`
      );
    } finally {
      setLoadingMsg(null);
    }
  };

  const handleParseUrl = () => {
    setErrorMsg(null);
    const parsed = parseGoogleSheetsUrl(googleUrl);
    setUrlInfo(parsed);
    if (!parsed.valid) {
      setErrorMsg('未能识别为有效的 Google 表格链接，请检查是否包含 /spreadsheets/d/表格ID。');
    }
  };

  const handlePasteAnalyze = () => {
    setErrorMsg(null);
    if (!pasteText.trim()) {
      setErrorMsg('请先粘贴表格数据（支持从 Google 表格或 Excel 直接 Ctrl+C 复制粘贴）。');
      return;
    }
    const wb = parsePastedTableText(pasteText, pasteSheetName || '粘贴数据表');
    onWorkbookLoaded(wb);
    onNavigate('overview');
  };

  return (
    <div className="space-y-8">
      {/* Privacy & Offline Commitment Strip */}
      <div className="bg-white border border-slate-200 rounded-lg p-6">
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
          <div className="space-y-1.5">
            <div className="flex items-center gap-2 text-emerald-700 text-sm font-semibold">
              <ShieldCheck className="w-4 h-4 shrink-0" />
              <span>纯本地离线解析模式 · 表格数据绝不上传云端</span>
            </div>
            <h1 className="text-2xl font-bold tracking-tight text-slate-900">
              导入表格或 Google 链接，一键生成全维度分析报告
            </h1>
            <p className="text-sm text-slate-600 max-w-3xl">
              所有文件读取、公式解析、Apps Script 检查、体检修复与自动制表均在您的电脑本地内存直接完成，支持断网运行。
            </p>
          </div>
          <div className="flex items-center gap-3 shrink-0">
            <button
              type="button"
              onClick={() => onNavigate('autobuilder')}
              className="px-4 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
            >
              没有现成表？按需求自动制表
            </button>
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="px-4 py-2 text-sm font-medium text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 transition-colors whitespace-nowrap shrink-0"
            >
              选择本地表格文件
            </button>
          </div>
        </div>
      </div>

      {errorMsg && (
        <div className="bg-red-50 border border-red-200 text-red-800 rounded-lg px-4 py-3 text-sm">
          {errorMsg}
        </div>
      )}

      {loadingMsg && (
        <div className="bg-emerald-50 border border-emerald-200 text-emerald-800 rounded-lg px-4 py-3 text-sm">
          {loadingMsg}
        </div>
      )}

      {/* Primary Import Grid: Local File Drop + Google Link Offline Bridge */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6 items-stretch">
        {/* 1. Local File Dropzone */}
        <div
          onDragOver={(e) => {
            e.preventDefault();
            setIsDragging(true);
          }}
          onDragLeave={() => setIsDragging(false)}
          onDrop={(e) => {
            e.preventDefault();
            setIsDragging(false);
            handleFiles(e.dataTransfer.files);
          }}
          className={`bg-white border rounded-lg p-6 flex flex-col justify-between transition-colors ${
            isDragging ? 'border-emerald-600 bg-emerald-50/40' : 'border-slate-200'
          }`}
        >
          <div className="space-y-3">
            <div className="flex items-center gap-2 text-slate-900 font-semibold text-base">
              <Upload className="w-4 h-4 text-emerald-700 shrink-0" />
              <span>方式一：本地文件拖入分析（推荐 · 零联网）</span>
            </div>
            <p className="text-sm text-slate-600 leading-relaxed">
              支持直接读取 <code className="text-xs bg-slate-100 px-1.5 py-0.5 rounded">.xlsx</code>、
              <code className="text-xs bg-slate-100 px-1.5 py-0.5 rounded">.xlsm</code>、
              <code className="text-xs bg-slate-100 px-1.5 py-0.5 rounded">.xls</code>、
              <code className="text-xs bg-slate-100 px-1.5 py-0.5 rounded">.ods</code>、
              <code className="text-xs bg-slate-100 px-1.5 py-0.5 rounded">.csv</code>。完整保留工作表、公式文本、条件格式、数据验证、冻结窗格与保护区域。
            </p>
          </div>

          <div
            onClick={() => fileInputRef.current?.click()}
            className="mt-5 border border-dashed border-slate-300 rounded-lg py-10 px-4 text-center cursor-pointer hover:border-emerald-600 hover:bg-slate-50/60 transition-colors"
          >
            <FileSpreadsheet className="w-8 h-8 text-emerald-700 mx-auto mb-2.5" />
            <p className="text-sm font-medium text-slate-800">
              点击选择文件，或将表格拖拽到此处
            </p>
            <p className="text-xs text-slate-500 mt-1">
              全程在本地浏览器/Windows 离线内核解析，不会发生任何网络传输
            </p>
            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,.xlsm,.xls,.ods,.csv"
              className="hidden"
              onChange={(e) => handleFiles(e.target.files)}
            />
          </div>
        </div>

        {/* 2. Google Sheets Link Offline Bridge */}
        <div className="bg-white border border-slate-200 rounded-lg p-6 flex flex-col justify-between">
          <div className="space-y-3">
            <div className="flex items-center gap-2 text-slate-900 font-semibold text-base">
              <Link2 className="w-4 h-4 text-emerald-700 shrink-0" />
              <span>方式二：粘贴 Google 表格链接（防云端泄露转存流程）</span>
            </div>
            <p className="text-sm text-slate-600 leading-relaxed">
              为防止第三方服务器读取您的云端表格，本工具<strong>不会</strong>代您向云端抓取数据。粘贴链接后将本地提取表格 ID，生成您的专属浏览器直下载链接，下载为 <code className="text-xs bg-slate-100 px-1.5 py-0.5 rounded">.xlsx</code> 后拖入左侧即可离线深析。
            </p>

            <div className="flex gap-2 pt-1">
              <input
                type="url"
                value={googleUrl}
                onChange={(e) => setGoogleUrl(e.target.value)}
                placeholder="粘贴 https://docs.google.com/spreadsheets/d/..."
                className="flex-1 min-w-0 px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-600/20 focus:border-emerald-600"
              />
              <button
                type="button"
                onClick={handleParseUrl}
                className="px-4 py-2 text-sm font-medium text-white bg-slate-900 rounded-lg hover:bg-slate-800 transition-colors whitespace-nowrap shrink-0"
              >
                本地解析链接
              </button>
            </div>
          </div>

          {urlInfo?.valid ? (
            <div className="mt-4 p-4 bg-slate-50 border border-slate-200 rounded-lg space-y-2.5 text-sm">
              <div className="flex items-center justify-between text-xs text-slate-500">
                <span>已本地识别表格 ID：<code className="text-slate-800">{urlInfo.spreadsheetId}</code></span>
                <span>工作表 GID：{urlInfo.gid}</span>
              </div>
              <div className="flex flex-wrap gap-2">
                <a
                  href={urlInfo.exportXlsxUrl}
                  target="_blank"
                  rel="noreferrer"
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-white bg-emerald-700 rounded-md hover:bg-emerald-800 transition-colors whitespace-nowrap"
                >
                  <span>1. 从本人浏览器直接导出 .xlsx</span>
                  <ExternalLink className="w-3.5 h-3.5" />
                </a>
                <button
                  type="button"
                  onClick={() => fileInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-md hover:bg-slate-100 transition-colors whitespace-nowrap"
                >
                  <span>2. 选入刚下载的 .xlsx 离线分析</span>
                  <ArrowRight className="w-3.5 h-3.5" />
                </button>
              </div>
            </div>
          ) : (
            <div className="mt-4 p-4 bg-slate-50 border border-slate-200 rounded-lg text-xs text-slate-600 space-y-1">
              <p className="font-medium text-slate-700">提示：Google 表格也可以在表格界面直接点击：</p>
              <p>「文件」→「下载」→「Microsoft Excel (.xlsx)」，然后拖入左侧区域，即可保留全部公式与工作表结构。</p>
            </div>
          )}
        </div>
      </div>

      {/* 3. Paste Table Data Directly */}
      <div className="bg-white border border-slate-200 rounded-lg p-6 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
          <div className="flex items-center gap-2 text-slate-900 font-semibold text-base">
            <ClipboardPaste className="w-4 h-4 text-emerald-700 shrink-0" />
            <span>方式三：直接粘贴单元格区域 / CSV（适合快速局部体检）</span>
          </div>
          <div className="flex items-center gap-2">
            <label className="text-xs text-slate-500 whitespace-nowrap">工作表命名</label>
            <input
              type="text"
              value={pasteSheetName}
              onChange={(e) => setPasteSheetName(e.target.value)}
              className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-md w-36 focus:outline-none focus:border-emerald-600"
            />
          </div>
        </div>
        <textarea
          rows={4}
          value={pasteText}
          onChange={(e) => setPasteText(e.target.value)}
          placeholder={'可直接从 Google 表格或 Excel 选中区域按 Ctrl+C 后粘贴到这里（支持 Tab 分隔或逗号分隔，公式请保持 = 开头）...\n例如：\n订单号\t单价\t数量\t金额\nORD-01\t199\t3\t=B2*C2'}
          className="w-full px-3 py-2.5 text-xs font-mono border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-600/20 focus:border-emerald-600"
        />
        <div className="flex justify-end">
          <button
            type="button"
            onClick={handlePasteAnalyze}
            className="px-4 py-2 text-sm font-medium text-white bg-slate-900 rounded-lg hover:bg-slate-800 transition-colors whitespace-nowrap"
          >
            立即本地解析粘贴内容
          </button>
        </div>
      </div>

      {/* 4. Built-in Offline Samples */}
      <div className="space-y-3">
        <div className="flex items-center justify-between">
          <div className="flex items-center gap-2 text-slate-900 font-semibold text-base">
            <HardDrive className="w-4 h-4 text-emerald-700 shrink-0" />
            <span>内置离线示例库（零配置一键体验全部功能）</span>
          </div>
          <span className="text-xs text-slate-500">点击任意示例立即进入分析工作台</span>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
          {SAMPLE_WORKBOOKS.map((sample) => (
            <div
              key={sample.id}
              className="bg-white border border-slate-200 rounded-lg p-5 flex flex-col justify-between gap-4 hover:border-emerald-600/60 transition-colors"
            >
              <div className="space-y-2">
                <h3 className="text-sm font-semibold text-slate-900">{sample.title}</h3>
                <p className="text-xs text-slate-600 leading-relaxed">{sample.description}</p>
              </div>
              <div className="pt-3 border-t border-slate-100 flex items-center justify-between gap-2">
                <span className="text-xs text-slate-500 truncate">{sample.highlights}</span>
                <button
                  type="button"
                  onClick={() => {
                    onWorkbookLoaded(sample.build());
                    onNavigate('overview');
                  }}
                  className="px-3 py-1.5 text-xs font-medium text-emerald-700 bg-emerald-50 rounded-md hover:bg-emerald-100 transition-colors whitespace-nowrap shrink-0"
                >
                  载入分析
                </button>
              </div>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
};
