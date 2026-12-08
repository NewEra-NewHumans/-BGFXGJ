import React, { useEffect, useState } from 'react';
import {
  FileSpreadsheet,
  FolderOpen,
  Layers,
  FunctionSquare,
  Workflow,
  Wrench,
  Wand2,
  FileCode2,
  GraduationCap,
  GitCompare,
  ShieldCheck,
  Menu,
  X,
  Download,
} from 'lucide-react';
import type {
  AppsScriptAnalysis,
  HistoryRecord,
  WorkbookAnalysis,
} from './types/workbook';
import { SAMPLE_WORKBOOKS } from './engine/sampleWorkbooks';
import {
  clearHistoryRecords,
  deleteHistoryRecord,
  loadHistoryRecords,
  saveHistoryRecord,
} from './engine/historyStore';
import { exportWorkbookToXlsx } from './engine/exportAndOffline';
import { ImportHub } from './components/ImportHub';
import { OverviewView } from './components/OverviewView';
import { FormulaView } from './components/FormulaView';
import { PipelineView } from './components/PipelineView';
import { AuditRepairView } from './components/AuditRepairView';
import { AutoBuilderView } from './components/AutoBuilderView';
import { ScriptView } from './components/ScriptView';
import { TutorialToolsView } from './components/TutorialToolsView';
import { CompareExportView } from './components/CompareExportView';

type TabId =
  | 'import'
  | 'overview'
  | 'formulas'
  | 'pipeline'
  | 'audit'
  | 'autobuilder'
  | 'script'
  | 'tutorial'
  | 'compare';

interface NavItem {
  id: TabId;
  label: string;
  icon: React.ComponentType<{ className?: string }>;
}

const NAV_ITEMS: NavItem[] = [
  { id: 'import', label: '导入与离线入口', icon: FolderOpen },
  { id: 'overview', label: '整表结构与元数据', icon: Layers },
  { id: 'formulas', label: '公式与依赖分析', icon: FunctionSquare },
  { id: 'pipeline', label: '它是怎么运行的', icon: Workflow },
  { id: 'audit', label: '体检与错误修复', icon: Wrench },
  { id: 'autobuilder', label: '自动制表（给需求做表）', icon: Wand2 },
  { id: 'script', label: '脚本分析 (Apps Script)', icon: FileCode2 },
  { id: 'tutorial', label: '教学模式与公式工具', icon: GraduationCap },
  { id: 'compare', label: '对比、导出与离线包', icon: GitCompare },
];

export default function App() {
  const [activeTab, setActiveTab] = useState<TabId>('overview');
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);

  const [workbook, setWorkbook] = useState<WorkbookAnalysis>(() =>
    SAMPLE_WORKBOOKS[0].build()
  );
  const [originalWorkbook, setOriginalWorkbook] = useState<WorkbookAnalysis | null>(
    null
  );
  const [history, setHistory] = useState<HistoryRecord[]>(() =>
    loadHistoryRecords()
  );

  useEffect(() => {
    setHistory((prev) => {
      if (prev.length === 0) {
        return saveHistoryRecord(workbook);
      }
      return prev;
    });
  }, []);

  const handleWorkbookLoaded = (wb: WorkbookAnalysis) => {
    setWorkbook(wb);
    setOriginalWorkbook(wb);
    setHistory(saveHistoryRecord(wb));
  };

  const handleWorkbookRepaired = (repaired: WorkbookAnalysis) => {
    setWorkbook(repaired);
    setHistory(saveHistoryRecord(repaired));
  };

  const handleScriptAnalyzed = (scriptAnalysis: AppsScriptAnalysis) => {
    setWorkbook((prev) => ({
      ...prev,
      appsScript: scriptAnalysis,
    }));
  };

  const activeNav = NAV_ITEMS.find((n) => n.id === activeTab) || NAV_ITEMS[0];

  return (
    <div className="min-h-screen flex bg-slate-50 text-slate-900">
      {/* Desktop Left Sidebar */}
      <aside className="hidden lg:flex lg:w-64 lg:flex-col lg:fixed lg:inset-y-0 bg-white border-r border-slate-200 z-30">
        <div className="h-16 px-5 border-b border-slate-200 flex items-center gap-2.5">
          <FileSpreadsheet className="w-5 h-5 text-emerald-700 shrink-0" />
          <span className="text-base font-bold tracking-tight text-slate-900 whitespace-nowrap">
            表析工作台
          </span>
        </div>

        <nav className="flex-1 px-3 py-4 space-y-1 overflow-y-auto">
          {NAV_ITEMS.map((item) => {
            const Icon = item.icon;
            const isActive = activeTab === item.id;
            return (
              <button
                type="button"
                key={item.id}
                onClick={() => setActiveTab(item.id)}
                className={`w-full flex items-center gap-2.5 px-3 py-2.5 rounded-lg text-xs font-medium transition-colors whitespace-nowrap ${
                  isActive
                    ? 'bg-emerald-50 text-emerald-800 font-semibold'
                    : 'text-slate-600 hover:text-slate-900 hover:bg-slate-50'
                }`}
              >
                <Icon
                  className={`w-4 h-4 shrink-0 ${
                    isActive ? 'text-emerald-700' : 'text-slate-400'
                  }`}
                />
                <span className="truncate">{item.label}</span>
              </button>
            );
          })}
        </nav>

        <div className="p-4 border-t border-slate-200 text-xs text-slate-500 space-y-1">
          <div className="flex items-center gap-1.5 text-emerald-800 font-medium">
            <ShieldCheck className="w-3.5 h-3.5 shrink-0" />
            <span>纯本地离线解析</span>
          </div>
          <p className="text-[11px] leading-relaxed text-slate-500">
            表格数据仅在您的设备内存中处理，不上传任何云端服务器。
          </p>
        </div>
      </aside>

      {/* Mobile Drawer Navigation */}
      {mobileMenuOpen && (
        <div className="fixed inset-0 z-50 lg:hidden flex">
          <div
            className="fixed inset-0 bg-slate-900/40"
            onClick={() => setMobileMenuOpen(false)}
          />
          <aside className="relative w-64 max-w-[80vw] bg-white h-full border-r border-slate-200 flex flex-col z-10">
            <div className="h-14 px-4 border-b border-slate-200 flex items-center justify-between">
              <span className="text-base font-bold text-slate-900">表析工作台</span>
              <button
                type="button"
                onClick={() => setMobileMenuOpen(false)}
                className="p-1.5 text-slate-500"
              >
                <X className="w-5 h-5" />
              </button>
            </div>
            <nav className="flex-1 p-3 space-y-1 overflow-y-auto">
              {NAV_ITEMS.map((item) => {
                const Icon = item.icon;
                const isActive = activeTab === item.id;
                return (
                  <button
                    type="button"
                    key={item.id}
                    onClick={() => {
                      setActiveTab(item.id);
                      setMobileMenuOpen(false);
                    }}
                    className={`w-full flex items-center gap-2.5 px-3 py-2.5 rounded-lg text-xs font-medium ${
                      isActive
                        ? 'bg-emerald-50 text-emerald-800 font-semibold'
                        : 'text-slate-600'
                    }`}
                  >
                    <Icon className="w-4 h-4 shrink-0" />
                    <span>{item.label}</span>
                  </button>
                );
              })}
            </nav>
          </aside>
        </div>
      )}

      {/* Main Content Area */}
      <div className="flex-1 lg:pl-64 flex flex-col min-w-0">
        {/* Workspace Top Bar */}
        <header className="sticky top-0 z-20 h-16 bg-white border-b border-slate-200 px-4 sm:px-6 flex items-center justify-between gap-4">
          <div className="flex items-center gap-3 min-w-0">
            <button
              type="button"
              onClick={() => setMobileMenuOpen(true)}
              className="lg:hidden p-2 text-slate-600 hover:text-slate-900 rounded-md"
              aria-label="打开导航菜单"
            >
              <Menu className="w-5 h-5" />
            </button>
            <div className="min-w-0">
              <div className="flex items-center gap-2 text-sm font-semibold text-slate-900 truncate">
                <span className="truncate">{workbook.name}</span>
                <span className="text-slate-300 hidden sm:inline">/</span>
                <span className="text-slate-500 font-normal hidden sm:inline whitespace-nowrap">
                  {activeNav.label}
                </span>
              </div>
              <p className="text-xs text-slate-500 tabular-nums truncate">
                {workbook.sheets.length} 张工作表 · {workbook.formulas.length} 条公式 ·{' '}
                {workbook.issues.length} 项体检提示
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2.5 shrink-0">
            <button
              type="button"
              onClick={() => exportWorkbookToXlsx(workbook)}
              className="hidden sm:inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap"
            >
              <Download className="w-3.5 h-3.5" />
              <span>导出 .xlsx</span>
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('import')}
              className="px-3.5 py-1.5 text-xs font-medium text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 transition-colors whitespace-nowrap shrink-0"
            >
              导入 / 切换表格
            </button>
          </div>
        </header>

        {/* Active View Viewport */}
        <main className="flex-1 p-4 sm:p-6 max-w-[1360px] w-full mx-auto">
          {activeTab === 'import' && (
            <ImportHub
              onWorkbookLoaded={handleWorkbookLoaded}
              onNavigate={(t) => setActiveTab(t as TabId)}
            />
          )}
          {activeTab === 'overview' && (
            <OverviewView
              workbook={workbook}
              onNavigate={(t) => setActiveTab(t as TabId)}
            />
          )}
          {activeTab === 'formulas' && <FormulaView workbook={workbook} />}
          {activeTab === 'pipeline' && <PipelineView workbook={workbook} />}
          {activeTab === 'audit' && (
            <AuditRepairView
              workbook={workbook}
              onWorkbookUpdated={handleWorkbookRepaired}
              onNavigate={(t) => setActiveTab(t as TabId)}
            />
          )}
          {activeTab === 'autobuilder' && (
            <AutoBuilderView
              onWorkbookGenerated={handleWorkbookLoaded}
              onNavigate={(t) => setActiveTab(t as TabId)}
            />
          )}
          {activeTab === 'script' && (
            <ScriptView
              workbook={workbook}
              onScriptAnalyzed={handleScriptAnalyzed}
            />
          )}
          {activeTab === 'tutorial' && <TutorialToolsView workbook={workbook} />}
          {activeTab === 'compare' && (
            <CompareExportView
              workbook={workbook}
              originalWorkbook={originalWorkbook}
              history={history}
              onLoadHistory={handleWorkbookLoaded}
              onDeleteHistory={(id) => setHistory(deleteHistoryRecord(id))}
              onClearHistory={() => setHistory(clearHistoryRecords())}
              onNavigate={(t) => setActiveTab(t as TabId)}
            />
          )}
        </main>
      </div>
    </div>
  );
}
