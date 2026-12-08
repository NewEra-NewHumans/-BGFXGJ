import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import type {
  AppsScriptAnalysis,
  ChartInfo,
  ColumnProfile,
  ConditionalFormatRule,
  DataValidationRule,
  NamedRangeInfo,
  ParsedCell,
  PipelineStage,
  PivotTableInfo,
  SheetMetadata,
  SheetRawGrid,
  SheetRole,
  WorkbookAnalysis,
} from '../types/workbook';
import { analyzeAllFormulas, numberToCol } from './formulaEngine';
import { runWorkbookAudit } from './auditAndRepair';

interface XmlSheetExtras {
  conditionalFormats: ConditionalFormatRule[];
  dataValidations: DataValidationRule[];
  protections: string[];
  freezePane?: { rowSplit: number; colSplit: number };
  charts: ChartInfo[];
  pivotTables: PivotTableInfo[];
}

/** Extract rich XML-level metadata from .xlsx / .xlsm ZIP archives locally */
async function extractXlsxXmlExtras(
  buffer: ArrayBuffer,
  sheetNames: string[]
): Promise<{
  bySheet: Record<string, XmlSheetExtras>;
  hasVbaMacro: boolean;
}> {
  const bySheet: Record<string, XmlSheetExtras> = {};
  for (const name of sheetNames) {
    bySheet[name] = {
      conditionalFormats: [],
      dataValidations: [],
      protections: [],
      charts: [],
      pivotTables: [],
    };
  }

  let hasVbaMacro = false;
  try {
    const zip = await JSZip.loadAsync(buffer);
    hasVbaMacro = Boolean(zip.file('xl/vbaProject.bin'));

    // Map sheet index -> sheetName using workbook.xml order
    const sheetFiles = Object.keys(zip.files)
      .filter((p) => /^xl\/worksheets\/sheet\d+\.xml$/i.test(p))
      .sort((a, b) => {
        const na = parseInt(a.match(/sheet(\d+)\.xml/i)?.[1] || '0', 10);
        const nb = parseInt(b.match(/sheet(\d+)\.xml/i)?.[1] || '0', 10);
        return na - nb;
      });

    for (let i = 0; i < sheetFiles.length && i < sheetNames.length; i++) {
      const sheetName = sheetNames[i];
      const xml = await zip.file(sheetFiles[i])?.async('text');
      if (!xml) continue;
      const extras = bySheet[sheetName];

      // 1. Freeze panes: <pane ... xSplit="1" ySplit="1" state="frozen"/>
      const paneMatch = xml.match(/<pane\b[^>]*state="frozen"[^>]*\/?>/i);
      if (paneMatch) {
        const xMatch = paneMatch[0].match(/xSplit="(\d+)"/i);
        const yMatch = paneMatch[0].match(/ySplit="(\d+)"/i);
        extras.freezePane = {
          colSplit: xMatch ? parseInt(xMatch[1], 10) : 0,
          rowSplit: yMatch ? parseInt(yMatch[1], 10) : 0,
        };
      }

      // 2. Sheet protection: <sheetProtection .../>
      if (/<sheetProtection\b/i.test(xml)) {
        extras.protections.push('已启用工作表保护锁定');
      }
      const protectedRanges = xml.match(/<protectedRange\b[^>]*>/gi) || [];
      for (const pr of protectedRanges) {
        const nameM = pr.match(/name="([^"]+)"/i);
        const sqM = pr.match(/sqref="([^"]+)"/i);
        extras.protections.push(
          `保护区域 ${nameM?.[1] || ''} (${sqM?.[1] || '指定区域'})`.trim()
        );
      }

      // 3. Conditional formatting
      const cfBlocks = xml.match(/<conditionalFormatting\b[^>]*>[\s\S]*?<\/conditionalFormatting>/gi) || [];
      for (const block of cfBlocks) {
        const sqMatch = block.match(/sqref="([^"]+)"/i);
        const typeMatch = block.match(/<cfRule\b[^>]*type="([^"]+)"/i);
        const opMatch = block.match(/operator="([^"]+)"/i);
        const fMatch = block.match(/<formula>([^<]+)<\/formula>/i);
        extras.conditionalFormats.push({
          sqref: sqMatch?.[1] || '区域未指定',
          type: translateCfType(typeMatch?.[1] || 'expression'),
          rule: fMatch?.[1] || opMatch?.[1] || '条件高亮规则',
        });
      }

      // 4. Data validations
      const dvBlocks = xml.match(/<dataValidation\b[^>]*?(?:\/>|>[\s\S]*?<\/dataValidation>)/gi) || [];
      for (const dv of dvBlocks) {
        const sqMatch = dv.match(/sqref="([^"]+)"/i);
        const typeMatch = dv.match(/type="([^"]+)"/i);
        const f1Match = dv.match(/<formula1>([^<]+)<\/formula1>/i);
        const allowBlank = /allowBlank="1"/i.test(dv);
        extras.dataValidations.push({
          sqref: sqMatch?.[1] || '-',
          type: translateValidationType(typeMatch?.[1] || 'list'),
          formula1: f1Match?.[1] || '限制输入范围',
          allowBlank,
        });
      }

      // 5. Check rels for drawings (charts) & pivotTables
      const relPath = sheetFiles[i].replace('xl/worksheets/', 'xl/worksheets/_rels/') + '.rels';
      const relXml = await zip.file(relPath)?.async('text');
      if (relXml) {
        const pivotMatches = relXml.match(/Target="[^"]*pivotTable\d+\.xml"/gi) || [];
        pivotMatches.forEach((pm, idx) => {
          extras.pivotTables.push({
            name: `数据透视表 ${idx + 1}`,
            ref: pm.match(/pivotTable\d+/i)?.[0] || '透视表',
          });
        });
        if (/drawing\d+\.xml/i.test(relXml)) {
          const chartFiles = Object.keys(zip.files).filter((p) =>
            /^xl\/charts\/chart\d+\.xml$/i.test(p)
          );
          if (chartFiles.length > 0 && i === 0) {
            // Attach chart inventory
            for (const cf of chartFiles.slice(0, 6)) {
              const cXml = await zip.file(cf)?.async('text');
              const type = /barChart/i.test(cXml || '')
                ? '柱状/条形图'
                : /lineChart/i.test(cXml || '')
                ? '折线图'
                : /pieChart/i.test(cXml || '')
                ? '饼图/环形图'
                : '组合图表';
              extras.charts.push({
                name: cf.split('/').pop() || '图表',
                type,
              });
            }
          } else if (/drawing/i.test(relXml)) {
            extras.charts.push({
              name: `${sheetName} 嵌入图形/图表`,
              type: '工作表图形对象',
            });
          }
        }
      }
    }
  } catch {
    // Non-zip formats (.xls, .csv, .ods) gracefully skip OOXML inspection
  }

  return { bySheet, hasVbaMacro };
}

function translateCfType(t: string): string {
  const map: Record<string, string> = {
    cellIs: '单元格数值规则',
    expression: '自定义公式高亮',
    colorScale: '色阶渐变',
    dataBar: '数据条',
    iconSet: '图标集',
    containsText: '包含特定文本',
    duplicateValues: '重复值高亮',
  };
  return map[t] || t;
}

function translateValidationType(t: string): string {
  const map: Record<string, string> = {
    list: '下拉列表选择',
    whole: '整数范围校验',
    decimal: '小数范围校验',
    date: '日期范围校验',
    textLength: '文本长度限制',
    custom: '自定义公式校验',
  };
  return map[t] || t;
}

/** Build the Pipeline ("它是怎么运行的") from parsed sheets and formulas */
export function buildExecutionPipeline(
  sheets: SheetMetadata[],
  cellsBySheet: Record<string, Record<string, ParsedCell>>,
  formulas: WorkbookAnalysis['formulas'],
  edges: WorkbookAnalysis['edges']
): PipelineStage {
  const inputs: PipelineStage['inputs'] = [];
  const calculations: PipelineStage['calculations'] = [];
  const outputs: PipelineStage['outputs'] = [];
  const impactMap: Record<string, string[]> = {};

  // Build transitive impact map from cell -> downstream formula cells
  const directDependents = new Map<string, string[]>();
  for (const e of edges) {
    if (!directDependents.has(e.from)) directDependents.set(e.from, []);
    directDependents.get(e.from)!.push(e.to);
  }

  function collectDownstream(start: string, limit = 40): string[] {
    const visited = new Set<string>();
    const queue = [start];
    while (queue.length > 0 && visited.size < limit) {
      const cur = queue.shift()!;
      const nexts = directDependents.get(cur) || [];
      for (const nx of nexts) {
        if (!visited.has(nx)) {
          visited.add(nx);
          queue.push(nx);
        }
      }
    }
    return Array.from(visited);
  }

  for (const sheet of sheets) {
    const sheetCells = cellsBySheet[sheet.name] || {};
    const sheetFormulas = formulas.filter((f) => f.sheet === sheet.name);

    if (sheet.role === 'input' || sheet.role === 'config') {
      // Pick up to 4 representative input columns/cells that actually feed formulas
      const headers = sheet.columnProfiles.slice(0, 5);
      for (const col of headers) {
        const cellRef = `${sheet.name}!${col.colLetter}2`;
        const downstream = collectDownstream(cellRef);
        // Also aggregate any cell in this column referenced by formulas
        const colDownstream = new Set<string>(downstream);
        for (const [fromRef, deps] of directDependents.entries()) {
          if (fromRef.startsWith(`${sheet.name}!${col.colLetter}`)) {
            deps.forEach((d) => colDownstream.add(d));
          }
        }
        const inputId = `${sheet.name}!${col.colLetter}`;
        impactMap[inputId] = Array.from(colDownstream);
        inputs.push({
          id: inputId,
          sheet: sheet.name,
          range: `${col.colLetter}2:${col.colLetter}${Math.max(2, sheet.rows)}`,
          label: `${sheet.name} · ${col.header || col.colLetter + '列'}`,
          sample: col.sampleValues[0] || '基础录入项',
        });
      }
    }

    if (sheet.formulaCount > 0) {
      const fnCounts = new Map<string, number>();
      for (const f of sheetFormulas) {
        for (const fn of f.functions) {
          fnCounts.set(fn, (fnCounts.get(fn) || 0) + 1);
        }
      }
      const keyFunctions = Array.from(fnCounts.entries())
        .sort((a, b) => b[1] - a[1])
        .slice(0, 5)
        .map(([fn]) => fn);

      calculations.push({
        sheet: sheet.name,
        summary:
          sheet.role === 'output'
            ? `最终聚合与指标看板层（共 ${sheet.formulaCount} 条输出公式）`
            : `加工计算与逻辑映射层（共 ${sheet.formulaCount} 条公式）`,
        formulaCount: sheet.formulaCount,
        keyFunctions,
      });
    }

    if (sheet.role === 'output' || (sheet.role === 'calculation' && sheet.charts.length > 0)) {
      const topOutputs = sheetFormulas
        .filter((f) => f.dependents.length === 0 || f.crossSheetPrecedents.length > 0)
        .slice(0, 6);
      if (topOutputs.length > 0) {
        outputs.push({
          id: sheet.name,
          sheet: sheet.name,
          label: `${sheet.name} 关键结果输出`,
          keyCells: topOutputs.map((o) => o.fullRef),
          sampleValue:
            topOutputs
              .slice(0, 2)
              .map((o) => `${o.ref}=${sheetCells[o.ref]?.formatted || o.formula}`)
              .join('；') || '指标输出',
        });
      }
    }
  }

  // Fallback if workbook has only 1 sheet or no classified output sheet
  if (outputs.length === 0 && formulas.length > 0) {
    const terminalFormulas = formulas
      .filter((f) => f.dependents.length === 0)
      .slice(0, 6);
    if (terminalFormulas.length > 0) {
      const targetSheet = terminalFormulas[0].sheet;
      const sheetCells = cellsBySheet[targetSheet] || {};
      outputs.push({
        id: targetSheet,
        sheet: targetSheet,
        label: `${targetSheet} 最终计算结果`,
        keyCells: terminalFormulas.map((f) => f.fullRef),
        sampleValue: terminalFormulas
          .slice(0, 2)
          .map((o) => `${o.ref}=${sheetCells[o.ref]?.formatted || o.formula}`)
          .join('；'),
      });
    }
  }

  return { inputs, calculations, outputs, impactMap };
}

/** Classify each sheet's architectural role */
function classifySheetRole(
  name: string,
  formulaCount: number,
  nonEmptyCells: number,
  crossRefsOut: number,
  crossRefsIn: number,
  hasChartsOrPivots: boolean
): { role: SheetRole; reason: string } {
  const lower = name.toLowerCase();
  if (/参数|配置|设置|字典|税率|config|setting|param|dict/i.test(lower)) {
    return { role: 'config', reason: '名称与结构特征为全局参数配置/字典表' };
  }
  if (hasChartsOrPivots || /看板|仪表|报表|总表|汇总|dashboard|summary|report|kpi/i.test(lower)) {
    return {
      role: 'output',
      reason: hasChartsOrPivots ? '包含图表/透视表，承担最终展示输出' : '汇总展示类工作表，输出最终业务指标',
    };
  }
  const formulaRatio = nonEmptyCells > 0 ? formulaCount / nonEmptyCells : 0;
  if (formulaCount === 0 || (formulaRatio < 0.08 && crossRefsIn > 0)) {
    return { role: 'input', reason: '几乎全为原始手工/导入数据，向下游公式提供输入源' };
  }
  if (crossRefsOut > 0 && crossRefsIn === 0) {
    return { role: 'output', reason: '引用上游工作表汇总结果，自身未被其他表引用' };
  }
  return { role: 'calculation', reason: `含 ${formulaCount} 条计算公式，负责中间加工与逻辑处理` };
}

/** Core parser: convert SheetRawGrid[] + optional XML extras + optional Apps Script into full WorkbookAnalysis */
export function buildWorkbookAnalysisFromGrids(params: {
  id?: string;
  name: string;
  sourceType: WorkbookAnalysis['sourceType'];
  sourceUrl?: string;
  fileSizeBytes?: number;
  sheetGrids: SheetRawGrid[];
  namedRanges?: NamedRangeInfo[];
  hiddenSheets?: Set<string>;
  xmlExtrasBySheet?: Record<string, XmlSheetExtras>;
  hasVbaMacro?: boolean;
  appsScript?: AppsScriptAnalysis;
}): WorkbookAnalysis {
  const {
    id = `wb_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
    name,
    sourceType,
    sourceUrl,
    fileSizeBytes,
    sheetGrids,
    namedRanges = [],
    hiddenSheets = new Set(),
    xmlExtrasBySheet = {},
    hasVbaMacro = false,
    appsScript,
  } = params;

  const sheetNames = sheetGrids.map((g) => g.name);
  const cellsBySheet: Record<string, Record<string, ParsedCell>> = {};
  const basicStatsBySheet: Record<
    string,
    { rows: number; cols: number; nonEmpty: number; formulaCount: number; errorCount: number; columnProfiles: ColumnProfile[] }
  > = {};

  for (const grid of sheetGrids) {
    const sheetCells: Record<string, ParsedCell> = {};
    let maxRow = grid.rows.length;
    let maxCol = 0;
    let nonEmpty = 0;
    let formulaCount = 0;
    let errorCount = 0;

    grid.rows.forEach((rowArr, rIdx) => {
      if (rowArr.length > maxCol) maxCol = rowArr.length;
      rowArr.forEach((cellObj, cIdx) => {
        if (!cellObj) return;
        const hasVal = cellObj.v !== undefined && cellObj.v !== null && cellObj.v !== '';
        const hasFormula = Boolean(cellObj.f);
        if (!hasVal && !hasFormula) return;

        const row = rIdx + 1;
        const col = cIdx + 1;
        const ref = `${numberToCol(col)}${row}`;
        nonEmpty++;

        const valStr = hasVal ? String(cellObj.v) : '';
        const isErr =
          cellObj.t === 'e' ||
          /^#(REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|ERROR!)/i.test(valStr);

        if (hasFormula) formulaCount++;
        if (isErr) errorCount++;

        let type: ParsedCell['type'] = 'empty';
        if (isErr) type = 'error';
        else if (hasFormula) type = 'formula';
        else if (typeof cellObj.v === 'number') type = 'number';
        else if (typeof cellObj.v === 'boolean') type = 'boolean';
        else if (typeof cellObj.v === 'string') {
          type = /^\d{4}[-/]\d{1,2}[-/]\d{1,2}/.test(cellObj.v) ? 'date' : 'string';
        }

        sheetCells[ref] = {
          ref,
          sheet: grid.name,
          row,
          col,
          value: cellObj.v ?? null,
          formatted: hasVal ? String(cellObj.v) : hasFormula ? `=${cellObj.f}` : '',
          formula: cellObj.f ? (cellObj.f.startsWith('=') ? cellObj.f : `=${cellObj.f}`) : undefined,
          type,
          errorType: isErr ? valStr : undefined,
        };
      });
    });

    // Build column profiles
    const columnProfiles: ColumnProfile[] = [];
    for (let c = 1; c <= Math.min(maxCol, 30); c++) {
      const colLetter = numberToCol(c);
      const headerCell = sheetCells[`${colLetter}1`];
      const header = headerCell?.formatted || `列 ${colLetter}`;
      const typeCounts = new Map<string, number>();
      const uniques = new Set<string>();
      let emptyCount = 0;
      let colFormulas = 0;
      const samples: string[] = [];

      for (let r = 2; r <= maxRow; r++) {
        const cell = sheetCells[`${colLetter}${r}`];
        if (!cell) {
          emptyCount++;
          continue;
        }
        if (cell.formula) colFormulas++;
        const t =
          cell.type === 'number'
            ? '数值'
            : cell.type === 'date'
            ? '日期'
            : cell.type === 'boolean'
            ? '布尔'
            : cell.type === 'formula'
            ? '公式'
            : cell.type === 'error'
            ? '错误值'
            : '文本';
        typeCounts.set(t, (typeCounts.get(t) || 0) + 1);
        uniques.add(cell.formatted);
        if (samples.length < 3 && cell.formatted) {
          samples.push(cell.formatted);
        }
      }

      const dominantType =
        Array.from(typeCounts.entries()).sort((a, b) => b[1] - a[1])[0]?.[0] || '空列';

      columnProfiles.push({
        colIndex: c,
        colLetter,
        header,
        dominantType,
        uniqueCount: uniques.size,
        emptyCount,
        formulaCount: colFormulas,
        sampleValues: samples,
      });
    }

    cellsBySheet[grid.name] = sheetCells;
    basicStatsBySheet[grid.name] = {
      rows: maxRow,
      cols: maxCol,
      nonEmpty,
      formulaCount,
      errorCount,
      columnProfiles,
    };
  }

  // Analyze all formulas & edges
  const { formulas, functionDictionary, edges, circularChains } = analyzeAllFormulas(
    cellsBySheet,
    sheetNames
  );

  // Count cross-sheet incoming/outgoing edges per sheet
  const sheetInCount = new Map<string, number>();
  const sheetOutCount = new Map<string, number>();
  for (const e of edges) {
    if (e.isCrossSheet) {
      sheetOutCount.set(e.toSheet, (sheetOutCount.get(e.toSheet) || 0) + 1);
      sheetInCount.set(e.fromSheet, (sheetInCount.get(e.fromSheet) || 0) + 1);
    }
  }

  const sheets: SheetMetadata[] = sheetGrids.map((g) => {
    const st = basicStatsBySheet[g.name];
    const xml = xmlExtrasBySheet[g.name];
    const hasChartsOrPivots =
      Boolean(xml && (xml.charts.length > 0 || xml.pivotTables.length > 0));
    const { role, reason } = classifySheetRole(
      g.name,
      st.formulaCount,
      st.nonEmpty,
      sheetOutCount.get(g.name) || 0,
      sheetInCount.get(g.name) || 0,
      hasChartsOrPivots
    );

    return {
      name: g.name,
      rows: st.rows,
      cols: st.cols,
      nonEmptyCells: st.nonEmpty,
      formulaCount: st.formulaCount,
      errorCount: st.errorCount,
      role,
      roleReason: reason,
      hidden: hiddenSheets.has(g.name),
      freezePane: g.freezePane || xml?.freezePane,
      protections: xml?.protections || [],
      conditionalFormats: xml?.conditionalFormats || [],
      dataValidations: xml?.dataValidations || [],
      charts: xml?.charts || [],
      pivotTables: xml?.pivotTables || [],
      columnProfiles: st.columnProfiles,
    };
  });

  const pipeline = buildExecutionPipeline(sheets, cellsBySheet, formulas, edges);

  const partialAnalysis: WorkbookAnalysis = {
    id,
    name,
    sourceType,
    sourceUrl,
    analyzedAt: new Date().toLocaleString('zh-CN'),
    fileSizeBytes,
    hasVbaMacro,
    sheets,
    cellsBySheet,
    sheetGrids,
    namedRanges,
    formulas,
    functionDictionary,
    edges,
    circularChains,
    pipeline,
    issues: [],
    appsScript,
  };

  partialAnalysis.issues = runWorkbookAudit(partialAnalysis);
  return partialAnalysis;
}

/** Parse a local File (.xlsx, .xlsm, .xls, .ods, .csv) 100% locally in browser memory */
export async function parseLocalSpreadsheetFile(file: File): Promise<WorkbookAnalysis> {
  const buffer = await file.arrayBuffer();
  const wb = XLSX.read(buffer, {
    type: 'array',
    cellFormula: true,
    cellDates: false,
    cellNF: true,
    cellStyles: true,
  });

  const sheetGrids: SheetRawGrid[] = [];
  const hiddenSheets = new Set<string>();

  wb.Workbook?.Sheets?.forEach((sMeta, idx) => {
    if (sMeta.Hidden && sMeta.Hidden > 0 && wb.SheetNames[idx]) {
      hiddenSheets.add(wb.SheetNames[idx]);
    }
  });

  const namedRanges: NamedRangeInfo[] = (wb.Workbook?.Names || []).map((n) => ({
    name: n.Name,
    ref: n.Ref,
    comment: n.Comment,
  }));

  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    const refRange = ws['!ref'] ? XLSX.utils.decode_range(ws['!ref']) : { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };
    const rows: SheetRawGrid['rows'] = [];
    const maxR = Math.min(refRange.e.r, 1500);
    const maxC = Math.min(refRange.e.c, 60);

    for (let r = 0; r <= maxR; r++) {
      const rowArr: SheetRawGrid['rows'][number] = [];
      for (let c = 0; c <= maxC; c++) {
        const addr = XLSX.utils.encode_cell({ r, c });
        const cell = ws[addr];
        if (!cell) {
          rowArr.push({});
        } else {
          rowArr.push({
            v: cell.t === 'e' ? cell.w || `#ERR(${cell.v})` : (cell.v as string | number | boolean | undefined),
            f: cell.f,
            t: cell.t,
          });
        }
      }
      rows.push(rowArr);
    }

    sheetGrids.push({
      name: sheetName,
      rows,
    });
  }

  const { bySheet, hasVbaMacro } = await extractXlsxXmlExtras(buffer, wb.SheetNames);

  return buildWorkbookAnalysisFromGrids({
    name: file.name,
    sourceType: 'file',
    fileSizeBytes: file.size,
    sheetGrids,
    namedRanges,
    hiddenSheets,
    xmlExtrasBySheet: bySheet,
    hasVbaMacro,
  });
}

/** Parse pasted TSV / CSV text directly into a local workbook analysis */
export function parsePastedTableText(
  rawText: string,
  sheetTitle = '粘贴数据表'
): WorkbookAnalysis {
  const lines = rawText
    .replace(/\r\n/g, '\n')
    .split('\n')
    .filter((l) => l.trim().length > 0);
  const delimiter = lines[0]?.includes('\t') ? '\t' : ',';

  const rows: SheetRawGrid['rows'] = lines.map((line) =>
    line.split(delimiter).map((raw) => {
      const trimmed = raw.trim();
      if (trimmed.startsWith('=')) {
        return { f: trimmed.slice(1), v: trimmed };
      }
      if (trimmed !== '' && !isNaN(Number(trimmed))) {
        return { v: Number(trimmed), t: 'n' };
      }
      return { v: trimmed, t: 's' };
    })
  );

  return buildWorkbookAnalysisFromGrids({
    name: `${sheetTitle}.xlsx`,
    sourceType: 'paste',
    sheetGrids: [{ name: sheetTitle, rows }],
  });
}

/** Extract Google Sheets ID and GID locally from URL without making any network call */
export function parseGoogleSheetsUrl(url: string): {
  valid: boolean;
  spreadsheetId?: string;
  gid?: string;
  exportXlsxUrl?: string;
  exportCsvUrl?: string;
} {
  const trimmed = url.trim();
  const idMatch = trimmed.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  if (!idMatch) {
    return { valid: false };
  }
  const spreadsheetId = idMatch[1];
  const gidMatch = trimmed.match(/[?#&]gid=(\d+)/);
  const gid = gidMatch?.[1] || '0';

  return {
    valid: true,
    spreadsheetId,
    gid,
    exportXlsxUrl: `https://docs.google.com/spreadsheets/d/${spreadsheetId}/export?format=xlsx`,
    exportCsvUrl: `https://docs.google.com/spreadsheets/d/${spreadsheetId}/export?format=csv&gid=${gid}`,
  };
}
