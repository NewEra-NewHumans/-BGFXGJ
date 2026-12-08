export type CellValueType =
  | 'number'
  | 'string'
  | 'boolean'
  | 'date'
  | 'formula'
  | 'error'
  | 'empty';

export interface ParsedCell {
  ref: string;
  sheet: string;
  row: number; // 1-indexed
  col: number; // 1-indexed
  value: string | number | boolean | null;
  formatted: string;
  formula?: string;
  type: CellValueType;
  errorType?: string;
}

export interface ColumnProfile {
  colIndex: number;
  colLetter: string;
  header: string;
  dominantType: string;
  uniqueCount: number;
  emptyCount: number;
  formulaCount: number;
  sampleValues: string[];
}

export interface ConditionalFormatRule {
  sqref: string;
  type: string;
  rule: string;
}

export interface DataValidationRule {
  sqref: string;
  type: string;
  formula1: string;
  allowBlank: boolean;
}

export interface ChartInfo {
  name: string;
  type: string;
  source?: string;
}

export interface PivotTableInfo {
  name: string;
  ref: string;
  source?: string;
}

export type SheetRole = 'input' | 'config' | 'calculation' | 'output';

export interface SheetMetadata {
  name: string;
  rows: number;
  cols: number;
  nonEmptyCells: number;
  formulaCount: number;
  errorCount: number;
  role: SheetRole;
  roleReason: string;
  hidden: boolean;
  freezePane?: { rowSplit: number; colSplit: number };
  protections: string[];
  conditionalFormats: ConditionalFormatRule[];
  dataValidations: DataValidationRule[];
  charts: ChartInfo[];
  pivotTables: PivotTableInfo[];
  columnProfiles: ColumnProfile[];
}

export interface NamedRangeInfo {
  name: string;
  ref: string;
  sheet?: string;
  comment?: string;
}

export interface FormulaAnalysis {
  id: string;
  sheet: string;
  ref: string;
  fullRef: string;
  formula: string;
  functions: string[];
  precedents: string[]; // fullRefs like Sheet1!A2
  crossSheetPrecedents: string[];
  dependents: string[];
  plainExplanation: string;
  beginnerExample: string;
  complexityScore: number;
  isVolatile: boolean;
  isSlow: boolean;
  slowReasons: string[];
  hasError: boolean;
  errorValue?: string;
  hardcodedNumbers: string[];
}

export interface FunctionDictionaryEntry {
  name: string;
  count: number;
  category: string;
  description: string;
  syntax: string;
  beginnerTip: string;
  isVolatile: boolean;
  isSlowWarning?: string;
  compatibility: 'both' | 'google-only' | 'excel-only';
  cells: string[];
}

export interface DependencyEdge {
  from: string; // precedent fullRef
  to: string; // dependent fullRef
  fromSheet: string;
  toSheet: string;
  isCrossSheet: boolean;
}

export interface PipelineStage {
  inputs: Array<{
    id: string;
    sheet: string;
    range: string;
    label: string;
    sample: string;
  }>;
  calculations: Array<{
    sheet: string;
    summary: string;
    formulaCount: number;
    keyFunctions: string[];
  }>;
  outputs: Array<{
    id: string;
    sheet: string;
    label: string;
    keyCells: string[];
    sampleValue: string;
  }>;
  impactMap: Record<string, string[]>; // inputSheet or cellRef -> affected downstream fullRefs
}

export type IssueSeverity = 'critical' | 'warning' | 'info';

export type IssueCategory =
  | 'broken-ref'
  | 'error-value'
  | 'formula-inconsistency'
  | 'hardcoded-number'
  | 'orphan-sheet'
  | 'duplicate-data'
  | 'performance'
  | 'privacy-security'
  | 'data-hygiene';

export interface AuditIssue {
  id: string;
  severity: IssueSeverity;
  category: IssueCategory;
  title: string;
  sheet: string;
  target: string;
  description: string;
  suggestion: string;
  autoFixable: boolean;
  fixActionType?:
    | 'wrap-iferror'
    | 'fix-vlookup-exact'
    | 'sync-column-formula'
    | 'deduplicate-rows'
    | 'trim-whitespace'
    | 'extract-hardcoded-param';
  fixPreview?: {
    before: string;
    after: string;
  };
  fixed?: boolean;
}

export interface ScriptFunctionInfo {
  name: string;
  params: string[];
  lineStart: number;
  lineEnd: number;
  summary: string;
  complexity: '简单' | '中等' | '复杂';
  calls: string[];
}

export interface ScriptTriggerInfo {
  name: string;
  type: 'simple' | 'installable' | 'web' | 'manual';
  description: string;
}

export interface ScriptServiceInfo {
  name: string;
  risk: 'low' | 'medium' | 'high';
  usage: string;
}

export interface AppsScriptAnalysis {
  rawCode: string;
  functions: ScriptFunctionInfo[];
  triggers: ScriptTriggerInfo[];
  services: ScriptServiceInfo[];
  sheetTargets: string[];
  executionFlow: string[];
  securityFindings: Array<{ level: 'high' | 'medium' | 'low'; message: string }>;
}

export interface SheetRawGrid {
  name: string;
  rows: Array<Array<{ v?: string | number | boolean | null; f?: string; t?: string }>>;
  colWidths?: number[];
  freezePane?: { rowSplit: number; colSplit: number };
}

export interface WorkbookAnalysis {
  id: string;
  name: string;
  sourceType: 'file' | 'google-link' | 'paste' | 'sample' | 'generated';
  sourceUrl?: string;
  analyzedAt: string;
  fileSizeBytes?: number;
  hasVbaMacro: boolean;
  sheets: SheetMetadata[];
  cellsBySheet: Record<string, Record<string, ParsedCell>>;
  sheetGrids: SheetRawGrid[];
  namedRanges: NamedRangeInfo[];
  formulas: FormulaAnalysis[];
  functionDictionary: FunctionDictionaryEntry[];
  edges: DependencyEdge[];
  circularChains: string[][];
  pipeline: PipelineStage;
  issues: AuditIssue[];
  appsScript?: AppsScriptAnalysis;
}

export interface HistoryRecord {
  id: string;
  name: string;
  analyzedAt: string;
  sourceType: WorkbookAnalysis['sourceType'];
  sheetCount: number;
  formulaCount: number;
  issueCount: number;
  snapshot: WorkbookAnalysis;
}

export interface DiffChange {
  sheet: string;
  ref: string;
  changeType: 'added' | 'removed' | 'formula-changed' | 'value-changed';
  beforeValue?: string;
  afterValue?: string;
  beforeFormula?: string;
  afterFormula?: string;
}

export interface WorkbookDiffResult {
  leftName: string;
  rightName: string;
  addedSheets: string[];
  removedSheets: string[];
  commonSheets: string[];
  cellChanges: DiffChange[];
  summary: {
    addedCells: number;
    removedCells: number;
    formulaChanged: number;
    valueChanged: number;
  };
}
