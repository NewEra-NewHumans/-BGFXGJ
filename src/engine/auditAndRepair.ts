import type {
  AuditIssue,
  SheetRawGrid,
  WorkbookAnalysis,
} from '../types/workbook';
import { colToNumber, numberToCol } from './formulaEngine';
import { buildWorkbookAnalysisFromGrids } from './workbookParser';

/** Normalize a formula into a structural pattern by replacing row digits to detect column inconsistency */
function normalizeFormulaPattern(formula: string): string {
  return formula
    .replace(/"([^"]|"")*"/g, '"STR"')
    .replace(/([A-Z]{1,3})(\d+)/gi, (_, col) => `${col.toUpperCase()}{R}`)
    .toUpperCase();
}

/** Run comprehensive local audit ("体检报告") across formulas, structure, data hygiene, and privacy */
export function runWorkbookAudit(wb: WorkbookAnalysis): AuditIssue[] {
  const issues: AuditIssue[] = [];
  let seq = 1;
  const nextId = () => `issue_${seq++}`;

  // 1. Circular references
  for (const chain of wb.circularChains) {
    issues.push({
      id: nextId(),
      severity: 'critical',
      category: 'broken-ref',
      title: '检测到循环引用链',
      sheet: chain[0]?.split('!')[0] || wb.sheets[0]?.name || '',
      target: chain.join(' → '),
      description: `单元格之间存在闭环相互依赖：${chain.join(' → ')}，会导致重算死循环或数值异常。`,
      suggestion: '拆解中间计算步骤，或将其中一处汇总改为独立统计行，打破闭环引用。',
      autoFixable: false,
    });
  }

  // 2. Broken #REF! & Formula Error Values
  for (const fa of wb.formulas) {
    if (/#REF!/i.test(fa.formula) || fa.errorValue === '#REF!') {
      issues.push({
        id: nextId(),
        severity: 'critical',
        category: 'broken-ref',
        title: '公式存在断裂引用 (#REF!)',
        sheet: fa.sheet,
        target: fa.fullRef,
        description: `单元格公式 ${fa.formula} 引用了已被删除的工作表或行列，返回 #REF! 错误。`,
        suggestion: '重新指向有效的数据列或表名，或删除废弃公式引用。',
        autoFixable: false,
      });
    } else if (fa.hasError && fa.errorValue) {
      const isDivZero = fa.errorValue.includes('#DIV/0!') || /\/[A-Z]+\d+/i.test(fa.formula);
      const canWrapIfError = !/IFERROR\s*\(/i.test(fa.formula) && !/#REF!/i.test(fa.formula);
      issues.push({
        id: nextId(),
        severity: 'critical',
        category: 'error-value',
        title: `公式返回错误值 (${fa.errorValue})`,
        sheet: fa.sheet,
        target: fa.fullRef,
        description: `单元格 ${fa.fullRef} 的公式 ${fa.formula} 当前计算报错 ${fa.errorValue}${isDivZero ? '（常见原因为分母为空或 0，或查找未匹配）' : ''}。`,
        suggestion: '使用 IFERROR(原公式, 0) 或 IF(分母=0, 0, ...) 进行容错保护，防止错误向下游看板传播。',
        autoFixable: canWrapIfError,
        fixActionType: canWrapIfError ? 'wrap-iferror' : undefined,
        fixPreview: canWrapIfError
          ? {
              before: fa.formula,
              after: `=IFERROR(${fa.formula.slice(1)}, 0)`,
            }
          : undefined,
      });
    }

    // Division without IFERROR/IF guard check (proactive)
    if (
      !fa.hasError &&
      /\/[A-Z]{1,3}\d+/i.test(fa.formula) &&
      !/IFERROR|IFNA|IF\s*\(/i.test(fa.formula)
    ) {
      issues.push({
        id: nextId(),
        severity: 'warning',
        category: 'error-value',
        title: '除法公式缺少除零容错保护',
        sheet: fa.sheet,
        target: fa.fullRef,
        description: `公式 ${fa.formula} 直接除以单元格，一旦分母为空或 0 将产生 #DIV/0! 并传染汇总表。`,
        suggestion: '外包一层 IFERROR(..., 0) 提高稳定性。',
        autoFixable: true,
        fixActionType: 'wrap-iferror',
        fixPreview: {
          before: fa.formula,
          after: `=IFERROR(${fa.formula.slice(1)}, 0)`,
        },
      });
    }

    // 3. VLOOKUP missing 4th exact-match arg
    const vlookupMatch = fa.formula.match(/VLOOKUP\(([^()]+)\)/i);
    if (vlookupMatch) {
      const args = vlookupMatch[1].split(',');
      if (args.length === 3) {
        const fixedFormula = fa.formula.replace(
          /VLOOKUP\(([^()]+)\)/i,
          (_, inner) => `VLOOKUP(${inner.trim()}, FALSE)`
        );
        issues.push({
          id: nextId(),
          severity: 'warning',
          category: 'performance',
          title: 'VLOOKUP 未指定精确匹配参数',
          sheet: fa.sheet,
          target: fa.fullRef,
          description: `公式 ${fa.formula} 省略了第 4 参数，表格将默认按“近似匹配”查找，在数据未升序排列时会静默返回错误结果！`,
          suggestion: '补充第 4 参数 FALSE（精确匹配），或升级为 XLOOKUP。',
          autoFixable: true,
          fixActionType: 'fix-vlookup-exact',
          fixPreview: {
            before: fa.formula,
            after: fixedFormula,
          },
        });
      }
    }

    // 4. Hardcoded magic numbers inside formulas
    if (fa.hardcodedNumbers.length > 0) {
      issues.push({
        id: nextId(),
        severity: 'info',
        category: 'hardcoded-number',
        title: '公式中硬编码了业务常数',
        sheet: fa.sheet,
        target: fa.fullRef,
        description: `公式 ${fa.formula} 直接写死了数字 ${fa.hardcodedNumbers.join('、')}，日后调整税率/提成比例时必须逐格修改，极易漏改。`,
        suggestion: '将这些常数提取到「参数配置」工作表的独立单元格，再通过绝对引用（如 参数配置!$B$2）调用。',
        autoFixable: true,
        fixActionType: 'extract-hardcoded-param',
        fixPreview: {
          before: fa.formula,
          after: `将常数 ${fa.hardcodedNumbers[0]} 抽离至「参数配置」并改为引用`,
        },
      });
    }
  }

  // 5. Same-column formula inconsistency
  for (const sheet of wb.sheets) {
    const sheetFormulas = wb.formulas.filter((f) => f.sheet === sheet.name);
    const byCol = new Map<string, typeof sheetFormulas>();
    for (const f of sheetFormulas) {
      const col = f.ref.replace(/\d+$/, '');
      if (!byCol.has(col)) byCol.set(col, []);
      byCol.get(col)!.push(f);
    }

    const cells = wb.cellsBySheet[sheet.name] || {};
    for (const [col, colFormulas] of byCol.entries()) {
      if (colFormulas.length < 3) continue;
      // Find dominant pattern
      const patCount = new Map<string, { count: number; sample: (typeof colFormulas)[0] }>();
      for (const cf of colFormulas) {
        const pat = normalizeFormulaPattern(cf.formula);
        const cur = patCount.get(pat);
        if (cur) cur.count++;
        else patCount.set(pat, { count: 1, sample: cf });
      }
      const sorted = Array.from(patCount.entries()).sort((a, b) => b[1].count - a[1].count);
      const dominantPat = sorted[0][0];
      const dominantSample = sorted[0][1].sample;

      // Check outlier formulas OR hardcoded values inside the formula column rows
      const rows = colFormulas.map((f) => parseInt(f.ref.replace(/^[A-Z]+/, ''), 10));
      const minR = Math.min(...rows);
      const maxR = Math.max(...rows);

      for (let r = minR; r <= maxR; r++) {
        const ref = `${col}${r}`;
        const cell = cells[ref];
        if (!cell) continue;
        const expectedFormula = dominantSample.formula.replace(
          new RegExp(`([A-Z]{1,3})${dominantSample.ref.replace(/^[A-Z]+/, '')}\\b`, 'gi'),
          (_, c) => `${c}${r}`
        );

        if (!cell.formula) {
          issues.push({
            id: nextId(),
            severity: 'warning',
            category: 'formula-inconsistency',
            title: `同列公式断裂（${col}列第${r}行被写死为静态值）`,
            sheet: sheet.name,
            target: `${sheet.name}!${ref}`,
            description: `${col} 列其余行均使用公式计算，但 ${ref} 直接填入了静态值“${cell.formatted}”，导致上游数据修改时该行不会联动更新。`,
            suggestion: `恢复为与同列一致的公式模式。`,
            autoFixable: true,
            fixActionType: 'sync-column-formula',
            fixPreview: {
              before: `静态值: ${cell.formatted}`,
              after: expectedFormula,
            },
          });
        } else if (normalizeFormulaPattern(cell.formula) !== dominantPat) {
          issues.push({
            id: nextId(),
            severity: 'warning',
            category: 'formula-inconsistency',
            title: `同一列公式逻辑不一致`,
            sheet: sheet.name,
            target: `${sheet.name}!${ref}`,
            description: `单元格 ${ref} 的公式 ${cell.formula} 与 ${col} 列主流公式（如 ${dominantSample.formula}）结构不一致。`,
            suggestion: '统一整列公式逻辑，避免局部统计口径偏差。',
            autoFixable: true,
            fixActionType: 'sync-column-formula',
            fixPreview: {
              before: cell.formula,
              after: expectedFormula,
            },
          });
        }
      }
    }
  }

  // 6. Unreferenced / orphan sheets
  const referencedSheets = new Set<string>();
  for (const e of wb.edges) {
    if (e.isCrossSheet) {
      referencedSheets.add(e.fromSheet);
      referencedSheets.add(e.toSheet);
    }
  }
  if (wb.sheets.length > 1) {
    for (const s of wb.sheets) {
      if (!referencedSheets.has(s.name) && s.formulaCount === 0 && s.role !== 'output') {
        issues.push({
          id: nextId(),
          severity: 'info',
          category: 'orphan-sheet',
          title: '未被任何公式引用的孤立工作表',
          sheet: s.name,
          target: s.name,
          description: `工作表「${s.name}」既没有引用其他表，也没有被任何跨表公式引用，可能是历史草稿或冗余备份。`,
          suggestion: '确认是否仍需保留；若为旧版草稿建议归档清理，减少工作簿体积。',
          autoFixable: false,
        });
      }
    }
  }

  // 7. Duplicate rows & trailing whitespace hygiene
  for (const grid of wb.sheetGrids) {
    if (grid.rows.length < 3) continue;
    const seen = new Map<string, number>();
    let dupCount = 0;
    let spaceCount = 0;

    grid.rows.forEach((row, rIdx) => {
      if (rIdx === 0) return; // skip header
      const vals = row.map((c) => {
        const s = c?.v !== undefined && c?.v !== null ? String(c.v) : '';
        if (typeof c?.v === 'string' && c.v !== c.v.trim() && c.v.trim().length > 0) {
          spaceCount++;
        }
        return s.trim();
      });
      const nonEmpty = vals.some((v) => v.length > 0);
      if (!nonEmpty) return;
      const sig = vals.join('||');
      if (seen.has(sig)) {
        dupCount++;
      } else {
        seen.set(sig, rIdx + 1);
      }
    });

    if (dupCount > 0) {
      issues.push({
        id: nextId(),
        severity: 'warning',
        category: 'duplicate-data',
        title: `发现 ${dupCount} 行完全重复的数据记录`,
        sheet: grid.name,
        target: grid.name,
        description: `工作表「${grid.name}」存在 ${dupCount} 行内容完全重复的记录，会导致 SUM/COUNT 汇总虚高。`,
        suggestion: '一键剔除重复行，仅保留首次出现的记录。',
        autoFixable: true,
        fixActionType: 'deduplicate-rows',
        fixPreview: {
          before: `共 ${grid.rows.length - 1} 条数据行（含 ${dupCount} 条重复）`,
          after: `去重后保留 ${grid.rows.length - 1 - dupCount} 条唯一数据行`,
        },
      });
    }

    if (spaceCount > 0) {
      issues.push({
        id: nextId(),
        severity: 'info',
        category: 'data-hygiene',
        title: `存在 ${spaceCount} 个含首尾多余空格的单元格`,
        sheet: grid.name,
        target: grid.name,
        description: `「${grid.name}」中有 ${spaceCount} 个文本单元格前后包含不可见空格，极易导致 VLOOKUP / SUMIF 匹配失败。`,
        suggestion: '一键清洗所有单元格首尾空格（等价于批量执行 TRIM）。',
        autoFixable: true,
        fixActionType: 'trim-whitespace',
        fixPreview: {
          before: `${spaceCount} 个单元格含多余前后空格`,
          after: '全部单元格首尾空格已清除',
        },
      });
    }
  }

  // 8. Privacy & Security Audit (Extended Feature: detect external links & PII)
  for (const fa of wb.formulas) {
    if (/IMPORTRANGE|IMPORTXML|IMPORTHTML|HYPERLINK/i.test(fa.formula)) {
      issues.push({
        id: nextId(),
        severity: 'warning',
        category: 'privacy-security',
        title: '存在外部网络/跨文件引用函数',
        sheet: fa.sheet,
        target: fa.fullRef,
        description: `公式 ${fa.formula} 包含外部链接或远程拉取函数，离线环境下无法刷新，且可能存在外部数据泄露或断链风险。`,
        suggestion: '在离线归档前将外部拉取结果固化为本地数据表。',
        autoFixable: false,
      });
    }
  }

  for (const sheet of wb.sheets) {
    const piiCols = sheet.columnProfiles.filter((cp) =>
      /手机|电话|身份证|银行卡|邮箱|email|phone|id_card|密码|薪资/i.test(cp.header)
    );
    if (piiCols.length > 0) {
      issues.push({
        id: nextId(),
        severity: 'info',
        category: 'privacy-security',
        title: '检测到含敏感个人隐私字段（已本地隔离）',
        sheet: sheet.name,
        target: piiCols.map((p) => `${p.colLetter}列(${p.header})`).join('、'),
        description: `工作表包含敏感字段：${piiCols.map((p) => p.header).join('、')}。当前所有解析均在您电脑本地内存完成，未上传任何云端服务器。`,
        suggestion: '对外分享分析报告前，建议对身份证号与手机号列进行脱敏处理。',
        autoFixable: false,
      });
    }
  }

  return issues;
}

/** Clone grids safely */
function cloneGrids(grids: SheetRawGrid[]): SheetRawGrid[] {
  return grids.map((g) => ({
    ...g,
    rows: g.rows.map((r) => r.map((c) => ({ ...c }))),
  }));
}

/** Apply a single auto-fixable AuditIssue directly onto the workbook and re-analyze */
export function applyAuditFix(
  wb: WorkbookAnalysis,
  issueId: string
): WorkbookAnalysis {
  const issue = wb.issues.find((i) => i.id === issueId);
  if (!issue || !issue.autoFixable || !issue.fixActionType) return wb;

  const grids = cloneGrids(wb.sheetGrids);
  applyFixMutationToGrids(grids, issue);

  return buildWorkbookAnalysisFromGrids({
    id: wb.id,
    name: wb.name.includes('已修复') ? wb.name : wb.name.replace(/(\.[^.]+)?$/, '_已修复$1'),
    sourceType: wb.sourceType,
    sourceUrl: wb.sourceUrl,
    fileSizeBytes: wb.fileSizeBytes,
    sheetGrids: grids,
    namedRanges: wb.namedRanges,
    hasVbaMacro: wb.hasVbaMacro,
    appsScript: wb.appsScript,
  });
}

/** Apply all safe auto-fixable issues in one click */
export function applyAllSafeFixes(wb: WorkbookAnalysis): {
  repaired: WorkbookAnalysis;
  fixedCount: number;
} {
  const fixable = wb.issues.filter((i) => i.autoFixable && i.fixActionType);
  if (fixable.length === 0) return { repaired: wb, fixedCount: 0 };

  const grids = cloneGrids(wb.sheetGrids);
  for (const issue of fixable) {
    applyFixMutationToGrids(grids, issue);
  }

  const repaired = buildWorkbookAnalysisFromGrids({
    id: wb.id,
    name: wb.name.includes('已修复') ? wb.name : wb.name.replace(/(\.[^.]+)?$/, '_已修复$1'),
    sourceType: wb.sourceType,
    sourceUrl: wb.sourceUrl,
    fileSizeBytes: wb.fileSizeBytes,
    sheetGrids: grids,
    namedRanges: wb.namedRanges,
    hasVbaMacro: wb.hasVbaMacro,
    appsScript: wb.appsScript,
  });

  return { repaired, fixedCount: fixable.length };
}

function applyFixMutationToGrids(grids: SheetRawGrid[], issue: AuditIssue) {
  const grid = grids.find((g) => g.name === issue.sheet);
  if (!grid) return;

  if (issue.fixActionType === 'trim-whitespace') {
    for (const row of grid.rows) {
      for (const cell of row) {
        if (cell && typeof cell.v === 'string') {
          cell.v = cell.v.trim();
        }
      }
    }
    return;
  }

  if (issue.fixActionType === 'deduplicate-rows') {
    const seen = new Set<string>();
    const filtered: SheetRawGrid['rows'] = [];
    grid.rows.forEach((row, idx) => {
      if (idx === 0) {
        filtered.push(row);
        return;
      }
      const sig = row
        .map((c) => (c?.v !== undefined && c?.v !== null ? String(c.v).trim() : ''))
        .join('||');
      if (!sig.replace(/\|/g, '')) {
        filtered.push(row);
        return;
      }
      if (!seen.has(sig)) {
        seen.add(sig);
        filtered.push(row);
      }
    });
    grid.rows = filtered;
    return;
  }

  // Cell-targeted fixes
  const cellRef = issue.target.includes('!') ? issue.target.split('!')[1] : issue.target;
  const m = cellRef.match(/^([A-Z]{1,3})(\d+)$/i);
  if (!m) return;
  const colIdx = colToNumber(m[1]) - 1;
  const rowIdx = parseInt(m[2], 10) - 1;
  if (!grid.rows[rowIdx]) return;
  while (grid.rows[rowIdx].length <= colIdx) grid.rows[rowIdx].push({});
  const cell = grid.rows[rowIdx][colIdx];

  if (issue.fixActionType === 'wrap-iferror' && cell.f) {
    const body = cell.f.startsWith('=') ? cell.f.slice(1) : cell.f;
    if (!/^IFERROR\s*\(/i.test(body)) {
      cell.f = `IFERROR(${body}, 0)`;
      if (typeof cell.v === 'string' && cell.v.startsWith('#')) {
        cell.v = 0;
        cell.t = 'n';
      }
    }
  } else if (issue.fixActionType === 'fix-vlookup-exact' && cell.f) {
    cell.f = cell.f.replace(
      /VLOOKUP\(([^()]+)\)/i,
      (_, inner) => `VLOOKUP(${inner.trim()}, FALSE)`
    );
  } else if (issue.fixActionType === 'sync-column-formula' && issue.fixPreview?.after) {
    const after = issue.fixPreview.after;
    cell.f = after.startsWith('=') ? after.slice(1) : after;
    cell.v = `=${cell.f}`;
  } else if (issue.fixActionType === 'extract-hardcoded-param' && cell.f) {
    // Ensure 参数配置 sheet exists, place constant there, and link formula
    let configGrid = grids.find((g) => g.name === '参数配置');
    if (!configGrid) {
      configGrid = {
        name: '参数配置',
        rows: [
          [{ v: '参数名称', t: 's' }, { v: '参数值', t: 's' }, { v: '来源说明', t: 's' }],
        ],
      };
      grids.unshift(configGrid);
    }
    const nums = cell.f.match(/(?<![A-Za-z0-9_.])\d+(?:\.\d+)?/g) || [];
    const targetNum = nums.find((n) => !['0', '1', '2', '3', '4', '5', '10', '100'].includes(n));
    if (targetNum) {
      const paramRowNum = configGrid.rows.length + 1;
      configGrid.rows.push([
        { v: `${issue.sheet}_${cellRef}_系数`, t: 's' },
        { v: Number(targetNum), t: 'n' },
        { v: `由 ${issue.sheet}!${cellRef} 自动抽离`, t: 's' },
      ]);
      const colLetter = numberToCol(2);
      cell.f = cell.f.replace(targetNum, `参数配置!$${colLetter}$${paramRowNum}`);
    }
  }
}
