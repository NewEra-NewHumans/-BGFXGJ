import React, { useMemo, useState } from 'react';
import {
  GraduationCap,
  Sparkles,
  ArrowLeftRight,
  Copy,
  Check,
  CheckSquare,
  Square,
  Download,
} from 'lucide-react';
import type { SheetMetadata, SheetRole, WorkbookAnalysis } from '../types/workbook';
import {
  convertFormulaPlatform,
  generateFormulaFromNaturalLanguage,
} from '../engine/formulaEngine';
import { triggerTextDownload } from '../engine/exportAndOffline';

interface TutorialToolsViewProps {
  workbook: WorkbookAnalysis;
}

const NL_EXAMPLES = [
  '按条件统计某渠道的销售总额',
  '根据工号跨表查找姓名和单价',
  '业绩超过10万提成8%，超过5万提成5%，否则3%',
  '自动去重并按升序排列列表',
  '计算毛利率并防止除零报错',
  '从18位身份证号提取出生日期',
  '计算两个日期之间的工作日天数',
];

const ROLE_ORDER: Record<SheetRole, number> = {
  config: 0,
  input: 1,
  calculation: 2,
  output: 3,
};

const ROLE_ZH: Record<SheetRole, string> = {
  config: '参数配置底表',
  input: '原始数据录入表',
  calculation: '中间计算加工表',
  output: '汇总与经营看板',
};

interface ReplicationStep {
  id: string;
  phase: string;
  title: string;
  detail: string;
  sheetName?: string;
  headersTsv?: string;
  headersList?: Array<{ col: string; header: string; type: string; hasFormula: boolean }>;
  rulesHints?: string[];
  formulas?: Array<{
    ref: string;
    formula: string;
    plainExplanation: string;
    beginnerExample: string;
  }>;
}

function buildReplicationSteps(workbook: WorkbookAnalysis): ReplicationStep[] {
  const orderedSheets = [...workbook.sheets].sort(
    (a, b) => ROLE_ORDER[a.role] - ROLE_ORDER[b.role]
  );

  const steps: ReplicationStep[] = [];

  // Step 1: Create sheet tabs in dependency order
  steps.push({
    id: 'step-create-tabs',
    phase: '准备阶段',
    title: `新建 ${orderedSheets.length} 个工作表标签并排好建表顺序`,
    detail: `打开空白 Excel 或 Google 表格，按“先底表、后计算、再看板”的顺序依次创建工作表：${orderedSheets
      .map((s) => `「${s.name}」(${ROLE_ZH[s.role]})`)
      .join(' → ')}。`,
    rulesHints:
      workbook.namedRanges.length > 0
        ? workbook.namedRanges.map(
            (nr) => `创建命名范围：名称填 ${nr.name}，引用区域设为 ${nr.ref}`
          )
        : undefined,
  });

  // Step 2..N: One detailed build guide per sheet
  orderedSheets.forEach((sheet: SheetMetadata, idx) => {
    const headersList = sheet.columnProfiles.map((cp) => ({
      col: cp.colLetter,
      header: cp.header,
      type: cp.dominantType,
      hasFormula: cp.formulaCount > 0,
    }));
    const headersTsv = headersList.map((h) => h.header).join('\t');

    const rulesHints: string[] = [];
    if (sheet.freezePane) {
      rulesHints.push(
        `冻结窗格：选中第 ${sheet.freezePane.rowSplit + 1} 行，点击「视图 → 冻结 → 冻结首行/至当前行」，向下滚动时表头不会消失。`
      );
    } else {
      rulesHints.push(`建议操作：选中第 1 行表头加粗并开启「冻结首行」，方便后续核对数据。`);
    }
    sheet.dataValidations.forEach((dv) => {
      rulesHints.push(
        `设置下拉防错（${dv.sqref}）：选中区域 →「数据 → 数据验证」，类型选“${dv.type}”，允许范围填 ${dv.formula1}。`
      );
    });
    sheet.conditionalFormats.forEach((cf) => {
      rulesHints.push(
        `设置自动高亮（${cf.sqref}）：选中区域 →「格式 → 条件格式」，规则为“${cf.type}：${cf.rule}”。`
      );
    });
    sheet.charts.forEach((ch) => {
      rulesHints.push(
        `插入可视化图表：选中本表汇总数据区域 →「插入 → 图表」，选择“${ch.type}”（${ch.name}）。`
      );
    });
    sheet.pivotTables.forEach((pv) => {
      rulesHints.push(
        `搭建数据透视表（${pv.ref}）：选中明细源表 →「插入 → 数据透视表」生成 ${pv.name}。`
      );
    });
    if (sheet.protections.length > 0) {
      rulesHints.push(`保护公式防误删：${sheet.protections.join('；')}。`);
    }

    // Deduplicate representative formula patterns in this sheet
    const sheetFormulas = workbook.formulas.filter((f) => f.sheet === sheet.name);
    const repMap = new Map<string, (typeof sheetFormulas)[0]>();
    for (const f of sheetFormulas) {
      const col = f.ref.replace(/\d+$/, '');
      const key = `${col}:${f.functions.join(',')}`;
      if (!repMap.has(key)) repMap.set(key, f);
    }

    const repFormulas = Array.from(repMap.values())
      .slice(0, 8)
      .map((f) => ({
        ref: f.ref,
        formula: f.formula,
        plainExplanation: f.plainExplanation,
        beginnerExample: f.beginnerExample,
      }));

    const manualCols = headersList.filter((h) => !h.hasFormula).map((h) => `${h.col}列(${h.header})`);
    const formulaCols = headersList.filter((h) => h.hasFormula).map((h) => `${h.col}列(${h.header})`);

    steps.push({
      id: `step-sheet-${sheet.name}`,
      phase: `第 ${idx + 1} 张表`,
      title: `搭建「${sheet.name}」（${ROLE_ZH[sheet.role]}）`,
      detail:
        formulaCols.length > 0
          ? `手工录入列：${manualCols.join('、') || '无'}；自动公式列：${formulaCols.join('、')}。先在第 1 行填入表头并录 2~3 行测试数据，再输入公式验证结果。`
          : `本表为纯基础录入/参数表，请先录入第 1 行表头并填入 ${Math.max(sheet.rows - 1, 1)} 行基础记录（如参数阈值或原始流水）。`,
      sheetName: sheet.name,
      headersTsv,
      headersList,
      rulesHints,
      formulas: repFormulas,
    });
  });

  // Final step: Verification
  steps.push({
    id: 'step-verify',
    phase: '收尾校验',
    title: '交叉核对结果并保存为可复用模板',
    detail:
      '随机修改 1 条原始输入数值或参数配置（如改一个单价或扣点比例），观察下游汇总表与看板是否同步自动跳变；确认无 #REF! / #DIV/0! / #N/A 后，清空明细测试行即可作为长期模板复用。',
  });

  return steps;
}

export const TutorialToolsView: React.FC<TutorialToolsViewProps> = ({ workbook }) => {
  const [nlPrompt, setNlPrompt] = useState(NL_EXAMPLES[0]);
  const [nlResult, setNlResult] = useState(() =>
    generateFormulaFromNaturalLanguage(NL_EXAMPLES[0])
  );

  const [convInput, setConvInput] = useState('=ARRAYFORMULA(SPLIT(A2:A10, "-"))');
  const [convDir, setConvDir] = useState<'google-to-excel' | 'excel-to-google'>(
    'google-to-excel'
  );
  const [convResult, setConvResult] = useState(() =>
    convertFormulaPlatform('=ARRAYFORMULA(SPLIT(A2:A10, "-"))', 'google-to-excel')
  );
  const [copiedKey, setCopiedKey] = useState<string | null>(null);
  const [completedSteps, setCompletedSteps] = useState<Record<string, boolean>>({});

  const steps = useMemo(() => buildReplicationSteps(workbook), [workbook]);
  const completedCount = steps.filter((s) => completedSteps[s.id]).length;

  const copyText = (key: string, text: string) => {
    navigator.clipboard?.writeText(text);
    setCopiedKey(key);
    setTimeout(() => setCopiedKey(null), 1500);
  };

  const toggleStep = (id: string) => {
    setCompletedSteps((prev) => ({ ...prev, [id]: !prev[id] }));
  };

  const exportTutorialMarkdown = () => {
    const lines: string[] = [
      `# 从零复刻《${workbook.name}》操作指南`,
      `共 ${steps.length} 个步骤 · 本地自动生成\n`,
    ];
    steps.forEach((st, i) => {
      lines.push(`## 步骤 ${i + 1}（${st.phase}）：${st.title}`);
      lines.push(st.detail);
      if (st.headersList?.length) {
        lines.push(
          `\n**表头结构**：${st.headersList
            .map((h) => `${h.col}1=${h.header}(${h.hasFormula ? '公式列' : h.type})`)
            .join(' | ')}`
        );
      }
      if (st.rulesHints?.length) {
        lines.push(`\n**结构与防错设置**：`);
        st.rulesHints.forEach((r) => lines.push(`- ${r}`));
      }
      if (st.formulas?.length) {
        lines.push(`\n**需要填写的核心公式**：`);
        st.formulas.forEach((f) => {
          lines.push(`- 单元格 \`${f.ref}\`：\`${f.formula}\``);
          lines.push(`  - 解释：${f.plainExplanation}`);
          lines.push(`  - ${f.beginnerExample}`);
        });
      }
      lines.push('');
    });
    triggerTextDownload(
      lines.join('\n'),
      `${workbook.name.replace(/\.[^.]+$/, '')}_复刻教学指南.md`,
      'text/markdown;charset=utf-8'
    );
  };

  return (
    <div className="space-y-6">
      {/* 1. Interactive Step-by-Step Replication Wizard: 从零复刻这张表 */}
      <div className="bg-white border border-slate-200 rounded-lg p-6 space-y-5">
        <div className="border-b border-slate-100 pb-4 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
          <div>
            <h2 className="text-base font-semibold text-slate-900 flex items-center gap-2">
              <GraduationCap className="w-4 h-4 text-emerald-700" />
              <span>手把手教学：从零复刻《{workbook.name}》</span>
            </h2>
            <p className="text-sm text-slate-600 mt-1">
              系统已按“底表 → 录入表 → 计算表 → 看板”拆解出 {steps.length} 个实操步骤，可直接复制每张表的表头与核心公式照着做。
            </p>
          </div>
          <div className="flex items-center gap-3 shrink-0">
            <span className="text-xs text-slate-600 tabular-nums">
              复刻进度：{completedCount} / {steps.length} 步
            </span>
            <button
              type="button"
              onClick={exportTutorialMarkdown}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap"
            >
              <Download className="w-3.5 h-3.5" />
              <span>导出复刻指南 (.md)</span>
            </button>
          </div>
        </div>

        {/* Step-by-step Accordion / Cards */}
        <div className="space-y-4">
          {steps.map((step, idx) => {
            const done = Boolean(completedSteps[step.id]);
            return (
              <div
                key={step.id}
                className={`border rounded-lg p-5 space-y-3.5 transition-colors ${
                  done ? 'border-emerald-200 bg-emerald-50/30' : 'border-slate-200 bg-white'
                }`}
              >
                <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2">
                  <button
                    type="button"
                    onClick={() => toggleStep(step.id)}
                    className="flex items-center gap-2.5 text-left"
                  >
                    {done ? (
                      <CheckSquare className="w-4 h-4 text-emerald-700 shrink-0" />
                    ) : (
                      <Square className="w-4 h-4 text-slate-400 shrink-0" />
                    )}
                    <span className="text-xs font-semibold text-emerald-800 whitespace-nowrap">
                      第 {idx + 1} 步 · {step.phase}
                    </span>
                    <span
                      className={`text-sm font-semibold ${
                        done ? 'line-through text-slate-500' : 'text-slate-900'
                      }`}
                    >
                      {step.title}
                    </span>
                  </button>

                  {step.headersTsv && (
                    <button
                      type="button"
                      onClick={() => copyText(`hdr-${step.id}`, step.headersTsv!)}
                      className="inline-flex items-center gap-1.5 px-2.5 py-1 text-xs font-medium text-slate-700 bg-slate-100 rounded hover:bg-slate-200 transition-colors whitespace-nowrap w-fit"
                    >
                      {copiedKey === `hdr-${step.id}` ? (
                        <>
                          <Check className="w-3.5 h-3.5 text-emerald-700" />
                          <span>已复制表头，去表格 A1 粘贴即可</span>
                        </>
                      ) : (
                        <>
                          <Copy className="w-3.5 h-3.5" />
                          <span>一键复制第 1 行表头</span>
                        </>
                      )}
                    </button>
                  )}
                </div>

                <p className="text-xs text-slate-700 leading-relaxed pl-6">
                  {step.detail}
                </p>

                {/* Column Header Grid */}
                {step.headersList && step.headersList.length > 0 && (
                  <div className="pl-6 overflow-x-auto">
                    <div className="inline-flex gap-1.5 pb-1">
                      {step.headersList.map((h) => (
                        <div
                          key={h.col}
                          className={`px-2.5 py-1.5 rounded border text-xs min-w-[96px] ${
                            h.hasFormula
                              ? 'bg-emerald-50/70 border-emerald-200'
                              : 'bg-slate-50 border-slate-200'
                          }`}
                        >
                          <div className="font-mono text-[11px] text-slate-400">
                            {h.col}1
                          </div>
                          <div className="font-semibold text-slate-900 truncate max-w-[140px]">
                            {h.header}
                          </div>
                          <div className="text-[11px] text-slate-500">
                            {h.hasFormula ? '公式自动计算' : `录入 · ${h.type}`}
                          </div>
                        </div>
                      ))}
                    </div>
                  </div>
                )}

                {/* Rules & Setup Hints */}
                {step.rulesHints && step.rulesHints.length > 0 && (
                  <div className="pl-6 space-y-1 text-xs text-slate-600">
                    {step.rulesHints.map((hint, i) => (
                      <p key={i}>· {hint}</p>
                    ))}
                  </div>
                )}

                {/* Representative Formulas to Enter */}
                {step.formulas && step.formulas.length > 0 && (
                  <div className="pl-6 space-y-2 pt-1">
                    <p className="text-xs font-semibold text-slate-800">
                      按位置填入以下核心公式（填入首行后向下拖拽填充整列）：
                    </p>
                    <div className="divide-y divide-slate-100 border border-slate-200 rounded-lg bg-slate-50/50">
                      {step.formulas.map((f, fIdx) => (
                        <div key={f.ref + fIdx} className="p-3 space-y-1.5 text-xs">
                          <div className="flex flex-wrap items-center justify-between gap-2">
                            <span className="font-mono font-semibold text-slate-900">
                              选中 {step.sheetName}!{f.ref} 输入：
                            </span>
                            <div className="flex items-center gap-2 max-w-full">
                              <code className="font-mono text-emerald-800 bg-white px-2 py-1 rounded border border-slate-200 break-all">
                                {f.formula}
                              </code>
                              <button
                                type="button"
                                onClick={() =>
                                  copyText(`f-${step.id}-${f.ref}`, f.formula)
                                }
                                className="p-1 text-slate-500 hover:text-slate-900 shrink-0"
                                title="复制该公式"
                              >
                                {copiedKey === `f-${step.id}-${f.ref}` ? (
                                  <Check className="w-3.5 h-3.5 text-emerald-700" />
                                ) : (
                                  <Copy className="w-3.5 h-3.5" />
                                )}
                              </button>
                            </div>
                          </div>
                          <p className="text-slate-700">{f.plainExplanation}</p>
                          <p className="text-slate-500">{f.beginnerExample}</p>
                        </div>
                      ))}
                    </div>
                  </div>
                )}
              </div>
            );
          })}
        </div>
      </div>

      {/* 2. Two Productivity Utilities: NL -> Formula + Excel <-> Google Converter */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6 items-stretch">
        {/* Natural Language -> Formula */}
        <div className="bg-white border border-slate-200 rounded-lg p-6 space-y-4 flex flex-col justify-between">
          <div className="space-y-3">
            <h3 className="text-sm font-semibold text-slate-900 flex items-center gap-2">
              <Sparkles className="w-4 h-4 text-emerald-700" />
              <span>自然语言生成公式（离线零联网）</span>
            </h3>
            <div className="flex flex-wrap gap-1.5">
              {NL_EXAMPLES.map((ex) => (
                <button
                  type="button"
                  key={ex}
                  onClick={() => {
                    setNlPrompt(ex);
                    setNlResult(generateFormulaFromNaturalLanguage(ex));
                  }}
                  className="px-2.5 py-1 text-xs text-slate-600 bg-slate-100 rounded hover:bg-slate-200 transition-colors"
                >
                  {ex}
                </button>
              ))}
            </div>
            <div className="flex gap-2">
              <input
                type="text"
                value={nlPrompt}
                onChange={(e) => setNlPrompt(e.target.value)}
                placeholder="用大白话描述你想算什么..."
                className="flex-1 min-w-0 px-3 py-2 text-xs border border-slate-300 rounded-lg focus:outline-none focus:border-emerald-600"
              />
              <button
                type="button"
                onClick={() => setNlResult(generateFormulaFromNaturalLanguage(nlPrompt))}
                className="px-4 py-2 text-xs font-medium text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 transition-colors whitespace-nowrap"
              >
                生成公式
              </button>
            </div>
          </div>

          <div className="p-4 bg-slate-50 border border-slate-200 rounded-lg space-y-2.5 text-xs">
            <p className="font-semibold text-slate-900">{nlResult.title}</p>
            <div className="space-y-1.5">
              <div className="flex items-center justify-between gap-2 bg-white p-2 rounded border border-slate-200">
                <span className="text-slate-500 shrink-0">Google 表格：</span>
                <code className="font-mono text-emerald-800 truncate flex-1">
                  {nlResult.googleFormula}
                </code>
                <button
                  type="button"
                  onClick={() => copyText('nl-g', nlResult.googleFormula)}
                  className="text-slate-500 hover:text-slate-900 shrink-0"
                  title="复制公式"
                >
                  {copiedKey === 'nl-g' ? <Check className="w-3.5 h-3.5 text-emerald-700" /> : <Copy className="w-3.5 h-3.5" />}
                </button>
              </div>
              <div className="flex items-center justify-between gap-2 bg-white p-2 rounded border border-slate-200">
                <span className="text-slate-500 shrink-0">Excel 通用：</span>
                <code className="font-mono text-slate-900 truncate flex-1">
                  {nlResult.excelFormula}
                </code>
                <button
                  type="button"
                  onClick={() => copyText('nl-e', nlResult.excelFormula)}
                  className="text-slate-500 hover:text-slate-900 shrink-0"
                  title="复制公式"
                >
                  {copiedKey === 'nl-e' ? <Check className="w-3.5 h-3.5 text-emerald-700" /> : <Copy className="w-3.5 h-3.5" />}
                </button>
              </div>
            </div>
            <p className="text-slate-700">{nlResult.explanation}</p>
            <p className="text-slate-500">{nlResult.example}</p>
          </div>
        </div>

        {/* Excel <-> Google Sheets Formula Converter */}
        <div className="bg-white border border-slate-200 rounded-lg p-6 space-y-4 flex flex-col justify-between">
          <div className="space-y-3">
            <div className="flex items-center justify-between gap-2">
              <h3 className="text-sm font-semibold text-slate-900 flex items-center gap-2">
                <ArrowLeftRight className="w-4 h-4 text-emerald-700" />
                <span>Excel 与 Google 表格公式互转</span>
              </h3>
              <div className="flex items-center gap-1 p-0.5 bg-slate-100 rounded-md text-xs">
                <button
                  type="button"
                  onClick={() => {
                    setConvDir('google-to-excel');
                    setConvResult(convertFormulaPlatform(convInput, 'google-to-excel'));
                  }}
                  className={`px-2.5 py-1 rounded ${
                    convDir === 'google-to-excel' ? 'bg-white text-slate-900 shadow-sm font-medium' : 'text-slate-600'
                  }`}
                >
                  Google → Excel
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setConvDir('excel-to-google');
                    setConvResult(convertFormulaPlatform(convInput, 'excel-to-google'));
                  }}
                  className={`px-2.5 py-1 rounded ${
                    convDir === 'excel-to-google' ? 'bg-white text-slate-900 shadow-sm font-medium' : 'text-slate-600'
                  }`}
                >
                  Excel → Google
                </button>
              </div>
            </div>

            <textarea
              rows={2}
              value={convInput}
              onChange={(e) => setConvInput(e.target.value)}
              placeholder="粘贴要转换的公式，如 =ARRAYFORMULA(SPLIT(A2:A10, &quot;-&quot;))"
              className="w-full px-3 py-2 text-xs font-mono border border-slate-300 rounded-lg focus:outline-none focus:border-emerald-600"
            />
            <div className="flex justify-end">
              <button
                type="button"
                onClick={() => setConvResult(convertFormulaPlatform(convInput, convDir))}
                className="px-4 py-1.5 text-xs font-medium text-white bg-slate-900 rounded-lg hover:bg-slate-800 transition-colors"
              >
                立即转换语法
              </button>
            </div>
          </div>

          <div className="p-4 bg-slate-50 border border-slate-200 rounded-lg space-y-2.5 text-xs">
            <div className="flex items-center justify-between gap-2 bg-white p-2.5 rounded border border-slate-200">
              <code className="font-mono text-emerald-800 break-all flex-1">
                {convResult.converted}
              </code>
              <button
                type="button"
                onClick={() => copyText('conv', convResult.converted)}
                className="text-slate-500 hover:text-slate-900 shrink-0"
              >
                {copiedKey === 'conv' ? <Check className="w-3.5 h-3.5 text-emerald-700" /> : <Copy className="w-3.5 h-3.5" />}
              </button>
            </div>
            <ul className="space-y-1 text-slate-600">
              {convResult.notes.map((n, i) => (
                <li key={i} className={convResult.hasManualWarning ? 'text-amber-800' : ''}>
                  · {n}
                </li>
              ))}
            </ul>
          </div>
        </div>
      </div>
    </div>
  );
};
