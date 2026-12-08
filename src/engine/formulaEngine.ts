import type {
  DependencyEdge,
  FormulaAnalysis,
  FunctionDictionaryEntry,
} from '../types/workbook';

export interface FunctionMeta {
  category: string;
  description: string;
  syntax: string;
  beginnerTip: string;
  isVolatile?: boolean;
  isSlowWarning?: string;
  compatibility: 'both' | 'google-only' | 'excel-only';
}

export const FUNCTION_DICT: Record<string, FunctionMeta> = {
  SUM: {
    category: '数学与汇总',
    description: '对指定单元格或区域内的所有数字求和',
    syntax: 'SUM(数值1, [数值2, ...])',
    beginnerTip: '最基础的加总函数，会自动忽略区域里的纯文本。',
    compatibility: 'both',
  },
  SUMIF: {
    category: '条件汇总',
    description: '按单一条件对满足要求的单元格求和',
    syntax: 'SUMIF(条件区域, 条件, [求和区域])',
    beginnerTip: '相当于“先筛选某一项，再把对应金额加起来”。',
    compatibility: 'both',
  },
  SUMIFS: {
    category: '条件汇总',
    description: '同时满足多个条件时对目标区域求和',
    syntax: 'SUMIFS(求和区域, 条件区域1, 条件1, ...)',
    beginnerTip: '注意参数顺序与 SUMIF 相反：SUMIFS 把“求和区域”放在第一位。',
    compatibility: 'both',
  },
  AVERAGE: {
    category: '统计分析',
    description: '计算算术平均值',
    syntax: 'AVERAGE(数值1, [数值2, ...])',
    beginnerTip: '空单元格不参与平均，但数值 0 会拉低平均值。',
    compatibility: 'both',
  },
  AVERAGEIF: {
    category: '条件汇总',
    description: '按条件计算满足要求数据的平均值',
    syntax: 'AVERAGEIF(条件区域, 条件, [求平均区域])',
    compatibility: 'both',
    beginnerTip: '适合求某个部门或某类商品的客单价均值。',
  },
  COUNT: {
    category: '统计分析',
    description: '统计区域内包含数字的单元格数量',
    syntax: 'COUNT(值1, [值2, ...])',
    beginnerTip: '只认数字和日期，如果要统计非空文本请改用 COUNTA。',
    compatibility: 'both',
  },
  COUNTA: {
    category: '统计分析',
    description: '统计区域内所有非空单元格数量',
    syntax: 'COUNTA(值1, [值2, ...])',
    beginnerTip: '常用来统计一共有多少条有效记录。',
    compatibility: 'both',
  },
  COUNTIF: {
    category: '条件汇总',
    description: '按单一条件统计符合要求的单元格个数',
    syntax: 'COUNTIF(区域, 条件)',
    beginnerTip: '搭配 `COUNTIF(A:A, A2)>1` 可快速检查重复项。',
    compatibility: 'both',
  },
  COUNTIFS: {
    category: '条件汇总',
    description: '统计同时满足多个条件的单元格数量',
    syntax: 'COUNTIFS(区域1, 条件1, 区域2, 条件2, ...)',
    beginnerTip: '支持多列联合查重与多维人数统计。',
    compatibility: 'both',
  },
  IF: {
    category: '逻辑判断',
    description: '根据条件真假返回两个不同结果之一',
    syntax: 'IF(条件, 成立时返回值, 不成立时返回值)',
    beginnerTip: '就像“如果达标就发奖金，否则为 0”。多层嵌套建议改用 IFS。',
    compatibility: 'both',
  },
  IFS: {
    category: '逻辑判断',
    description: '按顺序检查多个条件并返回第一个匹配结果',
    syntax: 'IFS(条件1, 结果1, 条件2, 结果2, ...)',
    beginnerTip: '比多层 IF(...) 嵌套清晰得多，最后可加 TRUE 作为兜底分支。',
    compatibility: 'both',
  },
  IFERROR: {
    category: '容错处理',
    description: '当公式出现报错时返回自定义兜底值（如 0 或空字符串）',
    syntax: 'IFERROR(原公式, 出错时返回值)',
    beginnerTip: '能防止 #DIV/0! 或 #N/A 污染整张汇总看板，但调试时要注意别掩盖真实 Bug。',
    compatibility: 'both',
  },
  IFNA: {
    category: '容错处理',
    description: '仅捕获 #N/A 未找到错误并返回兜底值，保留其他报错以便排查',
    syntax: 'IFNA(原公式, 未找到时返回值)',
    beginnerTip: '比 IFERROR 更安全，适合包裹 VLOOKUP / XLOOKUP。',
    compatibility: 'both',
  },
  AND: {
    category: '逻辑判断',
    description: '所有参数都为真时返回 TRUE，否则返回 FALSE',
    syntax: 'AND(条件1, 条件2, ...)',
    beginnerTip: '常放在 IF 的第一个参数里表示“同时满足”。',
    compatibility: 'both',
  },
  OR: {
    category: '逻辑判断',
    description: '只要有一个参数为真就返回 TRUE',
    syntax: 'OR(条件1, 条件2, ...)',
    beginnerTip: '适合表达“满足任意一个条件即可”。',
    compatibility: 'both',
  },
  VLOOKUP: {
    category: '查找引用',
    description: '在表格区域首列查找指定值，并返回同行右侧第 N 列的内容',
    syntax: 'VLOOKUP(查找值, 查找区域, 返回列序号, [是否模糊匹配])',
    beginnerTip: '第4个参数务必填 FALSE 或 0（精确匹配），否则未排序数据会查错！',
    isSlowWarning: '整列查找或未锁定精确匹配时易拖慢大表且产生错位匹配',
    compatibility: 'both',
  },
  HLOOKUP: {
    category: '查找引用',
    description: '在区域首行按横向查找并返回指定行数据',
    syntax: 'HLOOKUP(查找值, 区域, 行号, [精确匹配])',
    beginnerTip: 'VLOOKUP 的横向版，第4个参数同样建议填 FALSE。',
    compatibility: 'both',
  },
  XLOOKUP: {
    category: '查找引用',
    description: '新一代双向查找函数，支持向左查、内置未找到兜底和精确匹配默认',
    syntax: 'XLOOKUP(查找值, 查找列, 返回列, [未找到值], [匹配模式])',
    beginnerTip: '全面替代 VLOOKUP + IFERROR，且插入列不会导致列号错乱。',
    compatibility: 'both',
  },
  INDEX: {
    category: '查找引用',
    description: '按行号和列号从区域中精确取出对应单元格的值',
    syntax: 'INDEX(区域, 行号, [列号])',
    beginnerTip: '常与 MATCH 搭档组成 INDEX+MATCH，比 VLOOKUP 更稳健。',
    compatibility: 'both',
  },
  MATCH: {
    category: '查找引用',
    description: '查找某个值在单行或单列中的相对位置编号',
    syntax: 'MATCH(查找值, 查找区域, [匹配类型])',
    beginnerTip: '第3个参数填 0 代表精确查找位置。',
    compatibility: 'both',
  },
  ROUND: {
    category: '数学与汇总',
    description: '按指定小数位数四舍五入',
    syntax: 'ROUND(数值, 小数位数)',
    beginnerTip: '财务金额计算建议用 ROUND 包裹，避免浮点精度微小误差累计。',
    compatibility: 'both',
  },
  ROUNDUP: {
    category: '数学与汇总',
    description: '向上舍入到指定小数位（只要有零头就进位）',
    syntax: 'ROUNDUP(数值, 位数)',
    beginnerTip: '常用于物流计重、工时向上取整。',
    compatibility: 'both',
  },
  ROUNDDOWN: {
    category: '数学与汇总',
    description: '向下舍入（直接截断多余小数）',
    syntax: 'ROUNDDOWN(数值, 位数)',
    beginnerTip: '常用于积分取整、工龄整年计算。',
    compatibility: 'both',
  },
  MAX: {
    category: '统计分析',
    description: '返回区域中的最大值',
    syntax: 'MAX(区域)',
    beginnerTip: '搭配 `MAX(0, 数值)` 可以把负数自动截断为 0。',
    compatibility: 'both',
  },
  MIN: {
    category: '统计分析',
    description: '返回区域中的最小值',
    syntax: 'MIN(区域)',
    beginnerTip: '常用于设置封顶上限，例如 `MIN(提成, 5000)`。',
    compatibility: 'both',
  },
  SUMPRODUCT: {
    category: '数学与汇总',
    description: '将多个数组对应元素相乘后再求和（常用于加权计算或多条件计数）',
    syntax: 'SUMPRODUCT(数组1, [数组2, ...])',
    beginnerTip: '算总金额 `单价列 × 数量列` 时无需辅助列，一条公式搞定。',
    isSlowWarning: '若引用整列（如 A:A*B:B）会执行百万级乘加运算，显著拖慢表格',
    compatibility: 'both',
  },
  INDIRECT: {
    category: '查找引用',
    description: '把文本字符串动态转换成真实的单元格或区域引用',
    syntax: 'INDIRECT("工作表!A1")',
    beginnerTip: '非常灵活，但属于易失性函数，每次改动任何单元格都会强制重算。',
    isVolatile: true,
    isSlowWarning: '易失性函数：任何单元格变动都会触发全链路重算，且文本引用无法被自动追踪重命名',
    compatibility: 'both',
  },
  OFFSET: {
    category: '查找引用',
    description: '以指定单元格为起点，按行列偏移量返回动态区域',
    syntax: 'OFFSET(起点, 行偏移, 列偏移, [高度], [宽度])',
    beginnerTip: '老式动态图表常用，但属于易失性函数，现代表格推荐改用 INDEX 或 FILTER。',
    isVolatile: true,
    isSlowWarning: '易失性函数：极易造成大表卡顿',
    compatibility: 'both',
  },
  TODAY: {
    category: '日期与时间',
    description: '返回系统当前日期',
    syntax: 'TODAY()',
    beginnerTip: '不需要参数；属于易失性函数，每次打开或编辑都会更新为今天。',
    isVolatile: true,
    compatibility: 'both',
  },
  NOW: {
    category: '日期与时间',
    description: '返回当前日期和精确时间',
    syntax: 'NOW()',
    beginnerTip: '同样是易失性函数，不要把它当成“数据录入固定时间戳”（固定时间戳需用脚本）。',
    isVolatile: true,
    compatibility: 'both',
  },
  DATEDIF: {
    category: '日期与时间',
    description: '计算两个日期之间相隔的整年、整月或整天数',
    syntax: 'DATEDIF(开始日期, 结束日期, "Y"/"M"/"D")',
    beginnerTip: '"Y" 算整年（工龄/年龄），"M" 算整月，"D" 算天数。',
    compatibility: 'both',
  },
  NETWORKDAYS: {
    category: '日期与时间',
    description: '计算两个日期之间的工作日天数（自动跳过周末和指定节假日）',
    syntax: 'NETWORKDAYS(开始日期, 结束日期, [节假日区域])',
    beginnerTip: '考勤天数、项目排期必备函数。',
    compatibility: 'both',
  },
  EOMONTH: {
    category: '日期与时间',
    description: '返回指定日期前/后若干个月的最后一天',
    syntax: 'EOMONTH(开始日期, 月数)',
    beginnerTip: '月数填 0 返回本月最后一天，适合做月度账期归属。',
    compatibility: 'both',
  },
  YEAR: {
    category: '日期与时间',
    description: '从日期中提取年份数字',
    syntax: 'YEAR(日期)',
    beginnerTip: '常与 MONTH 搭配做年月分组。',
    compatibility: 'both',
  },
  MONTH: {
    category: '日期与时间',
    description: '从日期中提取月份数字（1~12）',
    syntax: 'MONTH(日期)',
    beginnerTip: '配合 SUMIFS 可按月份统计。',
    compatibility: 'both',
  },
  LEFT: {
    category: '文本处理',
    description: '从文本左侧开始截取指定长度的字符',
    syntax: 'LEFT(文本, 字符数)',
    beginnerTip: '常用来截取省份代码、产品前缀。',
    compatibility: 'both',
  },
  RIGHT: {
    category: '文本处理',
    description: '从文本右侧截取指定长度字符',
    syntax: 'RIGHT(文本, 字符数)',
    beginnerTip: '常用来取手机号后四位或文件后缀。',
    compatibility: 'both',
  },
  MID: {
    category: '文本处理',
    description: '从文本中间指定位置开始截取固定长度字符',
    syntax: 'MID(文本, 起始位置, 长度)',
    beginnerTip: '例如从18位身份证提取出生日期：`MID(A2, 7, 8)`。',
    compatibility: 'both',
  },
  TRIM: {
    category: '文本处理',
    description: '清除文本前后的多余空格',
    syntax: 'TRIM(文本)',
    beginnerTip: 'VLOOKUP 查不到数据时，80% 是单元格前后藏着空格，用 TRIM 清洗即可。',
    compatibility: 'both',
  },
  SUBSTITUTE: {
    category: '文本处理',
    description: '将文本中的指定旧字符替换为新字符',
    syntax: 'SUBSTITUTE(文本, 旧文本, 新文本)',
    beginnerTip: '适合批量清理特殊符号、单位文字（如去掉“元”字）。',
    compatibility: 'both',
  },
  TEXTJOIN: {
    category: '文本处理',
    description: '用指定分隔符把多个单元格内容拼接起来（可自动跳过空值）',
    syntax: 'TEXTJOIN(分隔符, 是否忽略空值, 区域)',
    beginnerTip: '比 & 符号连接更省心，空单元格不会多出多余逗号。',
    compatibility: 'both',
  },
  FILTER: {
    category: '动态数组',
    description: '按条件动态筛选并返回一整块匹配的数据行',
    syntax: 'FILTER(数据区域, 条件1, [无结果提示])',
    beginnerTip: 'Google 表格与新版 Excel 365 均支持的现代神器，结果会自动溢出展开。',
    compatibility: 'both',
  },
  UNIQUE: {
    category: '动态数组',
    description: '从区域中自动去重并提取唯一值列表',
    syntax: 'UNIQUE(区域)',
    beginnerTip: '做下拉菜单选项或汇总表维度清单时直接一行搞定。',
    compatibility: 'both',
  },
  SORT: {
    category: '动态数组',
    description: '按指定列对动态区域进行排序',
    syntax: 'SORT(区域, 排序列序号, 是否升序)',
    beginnerTip: '常套在 FILTER 或 UNIQUE 外面，实现自动排序榜单。',
    compatibility: 'both',
  },
  ARRAYFORMULA: {
    category: 'Google 表格专属',
    description: '让普通单格公式一次性应用到整列区域，新增行自动计算无需下拉填充',
    syntax: 'ARRAYFORMULA(数组公式表达式)',
    beginnerTip: 'Google 表格的核心神技！转到 Excel 365 时通常直接去掉外壳即可溢出，或改写为动态数组。',
    compatibility: 'google-only',
  },
  QUERY: {
    category: 'Google 表格专属',
    description: '使用类似 SQL 的语句对表格进行筛选、分组聚合、排序和透视',
    syntax: 'QUERY(数据区域, "select A, sum(B) group by A", 标题行数)',
    beginnerTip: 'Google 表格最强函数，相当于内置轻量数据库；转 Excel 需拆解为 FILTER + SUMIFS 或数据透视表。',
    compatibility: 'google-only',
  },
  IMPORTRANGE: {
    category: 'Google 表格专属',
    description: '从另一个独立的 Google 表格文件中实时跨文件拉取数据',
    syntax: 'IMPORTRANGE("表格URL或ID", "工作表!A1:D100")',
    beginnerTip: '属于外部网络依赖函数，离线本地打开会失效；建议在本地化时先同步落地再分析。',
    isSlowWarning: '跨文件实时拉取会增加重算延迟，且存在外部数据依赖风险',
    compatibility: 'google-only',
  },
  SPARKLINE: {
    category: 'Google 表格专属',
    description: '在单个单元格内部绘制迷你折线图、柱状图或进度条',
    syntax: 'SPARKLINE(数据区域, {"charttype","bar"})',
    beginnerTip: '看板美化的好帮手，但在 Excel 中不是原生公式函数，需改用 Excel 条件格式数据条或迷你图工具。',
    compatibility: 'google-only',
  },
  REGEXMATCH: {
    category: 'Google 表格专属',
    description: '用正则表达式判断文本是否符合特定规则',
    syntax: 'REGEXMATCH(文本, "正则表达式")',
    beginnerTip: '校验手机号、邮箱、订单号格式极强；Excel 365 最新版对应函数为 REGEXTEST。',
    compatibility: 'google-only',
  },
  REGEXEXTRACT: {
    category: 'Google 表格专属',
    description: '用正则表达式从杂乱文本中精准提取子串（如提取金额数字）',
    syntax: 'REGEXEXTRACT(文本, "正则表达式")',
    beginnerTip: 'Excel 旧版需组合 MID/FIND，Excel 365 最新版已支持同名函数。',
    compatibility: 'google-only',
  },
  SPLIT: {
    category: 'Google 表格专属',
    description: '按分隔符把一个单元格的文本横向拆分成多列',
    syntax: 'SPLIT(文本, 分隔符)',
    beginnerTip: 'Google 表格用 SPLIT，Excel 365 对应函数是 TEXTSPLIT。',
    compatibility: 'google-only',
  },
  JOIN: {
    category: 'Google 表格专属',
    description: '用分隔符将一列或一行合并为单个文本',
    syntax: 'JOIN(分隔符, 区域)',
    beginnerTip: '迁移到 Excel 时建议改用通用性更高的 TEXTJOIN(分隔符, TRUE, 区域)。',
    compatibility: 'google-only',
  },
  TEXTSPLIT: {
    category: 'Excel 专属',
    description: '按列或行分隔符将文本拆分为多行或多列',
    syntax: 'TEXTSPLIT(文本, 列分隔符, [行分隔符])',
    beginnerTip: '迁移到 Google 表格时可直接替换为 SPLIT。',
    compatibility: 'excel-only',
  },
  RAND: {
    category: '数学与汇总',
    description: '生成 0 到 1 之间的随机小数',
    syntax: 'RAND()',
    beginnerTip: '易失性函数，每次编辑表格数值都会重新跳动。',
    isVolatile: true,
    compatibility: 'both',
  },
  RANDBETWEEN: {
    category: '数学与汇总',
    description: '生成指定整数范围内的随机整数',
    syntax: 'RANDBETWEEN(最小值, 最大值)',
    beginnerTip: '易失性函数，生成模拟数据后记得“复制 -> 仅粘贴数值”固定下来。',
    isVolatile: true,
    compatibility: 'both',
  },
};

export function colToNumber(col: string): number {
  let num = 0;
  const upper = col.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    num = num * 26 + (upper.charCodeAt(i) - 64);
  }
  return num;
}

export function numberToCol(num: number): string {
  let col = '';
  let n = num;
  while (n > 0) {
    const rem = (n - 1) % 26;
    col = String.fromCharCode(65 + rem) + col;
    n = Math.floor((n - 1) / 26);
  }
  return col;
}

/** Expand a bounded range like A2:A10 into cell refs (capped at 60 cells for graph/perf safety) */
export function expandRangeToRefs(
  sheet: string,
  rangeStr: string,
  cap = 60
): string[] {
  const clean = rangeStr.replace(/\$/g, '').trim();
  const parts = clean.split(':');
  if (parts.length === 1) {
    if (/^[A-Z]{1,3}\d+$/i.test(clean)) {
      return [`${sheet}!${clean.toUpperCase()}`];
    }
    return [];
  }
  if (parts.length === 2) {
    const m1 = parts[0].match(/^([A-Z]{1,3})(\d+)$/i);
    const m2 = parts[1].match(/^([A-Z]{1,3})(\d+)$/i);
    if (!m1 || !m2) {
      // Full-column reference like A:A or B:D
      return [`${sheet}!${clean.toUpperCase()}`];
    }
    const c1 = colToNumber(m1[1]);
    const r1 = parseInt(m1[2], 10);
    const c2 = colToNumber(m2[1]);
    const r2 = parseInt(m2[2], 10);
    const minC = Math.min(c1, c2);
    const maxC = Math.max(c1, c2);
    const minR = Math.min(r1, r2);
    const maxR = Math.max(r1, r2);
    const total = (maxC - minC + 1) * (maxR - minR + 1);
    if (total > cap) {
      // Return corners + range token so graph stays fast
      return [`${sheet}!${m1[1].toUpperCase()}${minR}`, `${sheet}!${m2[1].toUpperCase()}${maxR}`];
    }
    const out: string[] = [];
    for (let c = minC; c <= maxC; c++) {
      for (let r = minR; r <= maxR; r++) {
        out.push(`${sheet}!${numberToCol(c)}${r}`);
      }
    }
    return out;
  }
  return [];
}

/** Extract all function names used in a formula */
export function extractFunctions(formula: string): string[] {
  const cleaned = stripStrings(formula);
  const matches = cleaned.match(/\b([A-Z][A-Z0-9_.]{0,24})\s*\(/gi) || [];
  const unique = new Set<string>();
  for (const m of matches) {
    const fn = m.replace(/\s*\($/, '').toUpperCase();
    unique.add(fn);
  }
  return Array.from(unique);
}

function stripStrings(formula: string): string {
  return formula.replace(/"([^"]|"")*"/g, '""');
}

/** Extract cell & cross-sheet references from a formula */
export function extractReferences(
  formula: string,
  currentSheet: string,
  allSheetNames: string[]
): { precedents: string[]; crossSheetPrecedents: string[]; rawTokens: string[] } {
  const cleaned = stripStrings(formula);
  const precedents = new Set<string>();
  const crossSheet = new Set<string>();
  const rawTokens: string[] = [];

  // 1. Match cross-sheet refs: 'Sheet Name'!A1:B5 or SheetName!A1:B5
  const crossRegex =
    /(?:'([^']+)'|([A-Za-z0-9_\u4e00-\u9fa5]+))!(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3})/gi;
  let strippedForLocal = cleaned;

  let match: RegExpExecArray | null;
  while ((match = crossRegex.exec(cleaned)) !== null) {
    const targetSheetRaw = (match[1] || match[2] || '').trim();
    const matchedSheet =
      allSheetNames.find((s) => s.toLowerCase() === targetSheetRaw.toLowerCase()) ||
      targetSheetRaw;
    const rangeToken = match[3].replace(/\$/g, '');
    rawTokens.push(`${matchedSheet}!${rangeToken}`);
    const expanded = expandRangeToRefs(matchedSheet, rangeToken);
    for (const ref of expanded) {
      precedents.add(ref);
      if (matchedSheet !== currentSheet) {
        crossSheet.add(ref);
      }
    }
  }
  strippedForLocal = cleaned.replace(crossRegex, ' ');

  // 2. Match local cell/range refs: A1:B10 or $C$5
  const localRegex = /\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}/gi;
  while ((match = localRegex.exec(strippedForLocal)) !== null) {
    const token = match[0].replace(/\$/g, '');
    // Ignore tokens that look like function names or error literals
    if (/^[A-Z]+\d*$/i.test(token) && !/\d/.test(token)) continue;
    rawTokens.push(token);
    const expanded = expandRangeToRefs(currentSheet, token);
    for (const ref of expanded) {
      precedents.add(ref);
    }
  }

  return {
    precedents: Array.from(precedents),
    crossSheetPrecedents: Array.from(crossSheet),
    rawTokens,
  };
}

/** Detect hardcoded magic numbers inside formulas (excluding 0, 1, -1, 100, and column index args) */
export function extractHardcodedNumbers(formula: string): string[] {
  const cleaned = stripStrings(formula)
    // remove cell references like A1, B12, C3
    .replace(/\$?[A-Z]{1,3}\$?\d+/gi, ' ')
    // remove function names with digits like LOG10
    .replace(/\b[A-Z]+\d+\b/gi, ' ');
  const nums = cleaned.match(/(?<![A-Za-z0-9_.])\d+(?:\.\d+)?/g) || [];
  const ignored = new Set(['0', '1', '2', '3', '4', '5', '10', '12', '100', '365']);
  const suspicious = nums.filter((n) => !ignored.has(n));
  return Array.from(new Set(suspicious));
}

/** Generate plain-Chinese explanation & beginner example for any formula */
export function explainFormulaInChinese(
  formula: string,
  functions: string[],
  rawTokens: string[],
  sheetName: string,
  cellRef: string
): { plainExplanation: string; beginnerExample: string } {
  const f = formula.startsWith('=') ? formula.slice(1) : formula;
  const parts: string[] = [];

  if (functions.length === 0) {
    if (/[+\-*/]/.test(f)) {
      parts.push(`在「${sheetName}」的 ${cellRef} 中执行四则算术运算（引用了 ${rawTokens.join('、') || '常量数值'}）`);
    } else if (rawTokens.length > 0) {
      parts.push(`直接引用并同步 ${rawTokens.join('、')} 的数值`);
    } else {
      parts.push(`返回固定表达式结果：${f}`);
    }
  } else {
    for (const fn of functions) {
      const meta = FUNCTION_DICT[fn];
      if (meta) {
        parts.push(`${fn}（${meta.description}）`);
      } else {
        parts.push(`调用 ${fn} 函数处理数据`);
      }
    }
  }

  // Specific structural hints
  let example = '';
  const upper = f.toUpperCase();
  if (upper.includes('SUMIFS(')) {
    example =
      '小白举例：假设要算“华东区 + 3月份”的总销售额，SUMIFS 会先挑出同时满足这两个条件的所有订单，再把它们的金额相加。';
  } else if (upper.includes('SUMIF(')) {
    example =
      '小白举例：就像点名统计——凡是类别等于指定名称的行，就把对应金额加到一起。';
  } else if (upper.includes('VLOOKUP(')) {
    example =
      '小白举例：拿着“商品编码”去另一张价目表的第1列里对号入座，找到后把同一行右边第 N 列的单价带回来。';
  } else if (upper.includes('XLOOKUP(')) {
    example =
      '小白举例：用工号去花名册的工号列精确定位，然后把对应行里的姓名取过来；找不到时还能显示“未录入”。';
  } else if (upper.includes('IFERROR(')) {
    example =
      '小白举例：先正常往下算，万一碰到分母为 0（#DIV/0!）或查不到数据（#N/A），就自动显示 0 或空白，不让表格出现刺眼的报错。';
  } else if (upper.includes('IF(') || upper.includes('IFS(')) {
    example =
      '小白举例：做一道选择题——比如“销售额 >= 10000 吗？是就按 8% 算提成，不是就按 5% 算”。';
  } else if (upper.includes('QUERY(')) {
    example =
      '小白举例：把整块明细表当成数据库，一句“select 部门, sum(金额) group by 部门”就能直接吐出各部门汇总表。';
  } else if (upper.includes('ARRAYFORMULA(')) {
    example =
      '小白举例：以前需要手动往下拖拽 1000 行的公式，现在套上 ARRAYFORMULA 写在表头下一行，整列自动批量算完。';
  } else if (upper.includes('SUM(')) {
    example =
      `小白举例：把 ${rawTokens[0] || '选定区域'} 里的所有数字全部累加求和，例如 100 + 250 + 150 = 500。`;
  } else if (/[*/]/.test(f)) {
    example =
      `小白举例：按行计算数量与单价/比率的乘除结果（如 10 件 × 45 元 = 450 元，或 毛利 / 销售额 = 毛利率）。`;
  } else {
    example = `小白举例：读取 ${rawTokens.slice(0, 3).join('、') || '相邻单元格'} 的实时数值，并自动输出计算结果。`;
  }

  const refSummary =
    rawTokens.length > 0 ? `；涉及引用：${rawTokens.slice(0, 6).join('、')}${rawTokens.length > 6 ? ' 等' : ''}` : '';

  return {
    plainExplanation: `组合使用了 ${parts.join(' → ')}${refSummary}。`,
    beginnerExample: example,
  };
}

/** Build full formula analyses, function dictionary, dependency edges, and circular reference chains */
export function analyzeAllFormulas(
  cellsBySheet: Record<string, Record<string, { ref: string; formula?: string; value: unknown; errorType?: string }>>,
  sheetNames: string[]
): {
  formulas: FormulaAnalysis[];
  functionDictionary: FunctionDictionaryEntry[];
  edges: DependencyEdge[];
  circularChains: string[][];
} {
  const formulas: FormulaAnalysis[] = [];
  const edges: DependencyEdge[] = [];
  const adj = new Map<string, string[]>(); // precedent -> dependents
  const revAdj = new Map<string, string[]>(); // dependent -> precedents
  const fnUsage = new Map<string, Set<string>>();

  for (const sheet of sheetNames) {
    const sheetCells = cellsBySheet[sheet] || {};
    for (const [ref, cell] of Object.entries(sheetCells)) {
      if (!cell.formula) continue;
      const fullRef = `${sheet}!${ref}`;
      const fns = extractFunctions(cell.formula);
      const { precedents, crossSheetPrecedents, rawTokens } = extractReferences(
        cell.formula,
        sheet,
        sheetNames
      );
      const hardcodedNumbers = extractHardcodedNumbers(cell.formula);

      for (const fn of fns) {
        if (!fnUsage.has(fn)) fnUsage.set(fn, new Set());
        fnUsage.get(fn)!.add(fullRef);
      }

      const slowReasons: string[] = [];
      let isVolatile = false;
      for (const fn of fns) {
        const meta = FUNCTION_DICT[fn];
        if (meta?.isVolatile) {
          isVolatile = true;
          slowReasons.push(`含易失性函数 ${fn}`);
        }
        if (meta?.isSlowWarning) {
          slowReasons.push(`${fn}: ${meta.isSlowWarning}`);
        }
      }

      // Check full-column scan inside formulas (e.g. A:A)
      if (/\$?[A-Z]{1,3}:\$?[A-Z]{1,3}(?![0-9])/i.test(cell.formula) && fns.some((f) => ['SUMPRODUCT', 'FILTER', 'QUERY', 'VLOOKUP'].includes(f))) {
        slowReasons.push('包含整列区域引用（如 A:A），大表重算耗时会上升');
      }

      // Check VLOOKUP missing 4th argument
      const vlookupMatch = cell.formula.match(/VLOOKUP\(([^()]+)\)/i);
      if (vlookupMatch) {
        const argCount = vlookupMatch[1].split(',').length;
        if (argCount < 4) {
          slowReasons.push('VLOOKUP 缺少第 4 参数（FALSE/0），默认模糊匹配易查错');
        }
      }

      const { plainExplanation, beginnerExample } = explainFormulaInChinese(
        cell.formula,
        fns,
        rawTokens,
        sheet,
        ref
      );

      const errorVal =
        cell.errorType ||
        (typeof cell.value === 'string' && /^#(REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|ERROR!)/i.test(cell.value)
          ? cell.value
          : undefined);

      const hasError = Boolean(errorVal) || /#REF!/i.test(cell.formula);

      for (const prec of precedents) {
        const [precSheet] = prec.split('!');
        edges.push({
          from: prec,
          to: fullRef,
          fromSheet: precSheet,
          toSheet: sheet,
          isCrossSheet: precSheet !== sheet,
        });
        if (!adj.has(prec)) adj.set(prec, []);
        adj.get(prec)!.push(fullRef);
        if (!revAdj.has(fullRef)) revAdj.set(fullRef, []);
        revAdj.get(fullRef)!.push(prec);
      }

      const complexityScore =
        fns.length * 2 +
        crossSheetPrecedents.length * 3 +
        Math.min(precedents.length, 10) +
        (isVolatile ? 3 : 0);

      formulas.push({
        id: fullRef,
        sheet,
        ref,
        fullRef,
        formula: cell.formula.startsWith('=') ? cell.formula : `=${cell.formula}`,
        functions: fns,
        precedents,
        crossSheetPrecedents,
        dependents: [],
        plainExplanation,
        beginnerExample,
        complexityScore,
        isVolatile,
        isSlow: slowReasons.length > 0,
        slowReasons: Array.from(new Set(slowReasons)),
        hasError,
        errorValue: errorVal,
        hardcodedNumbers,
      });
    }
  }

  // Populate downstream dependents
  for (const fa of formulas) {
    fa.dependents = Array.from(new Set(adj.get(fa.fullRef) || []));
  }

  // Build Function Dictionary
  const functionDictionary: FunctionDictionaryEntry[] = Array.from(fnUsage.entries())
    .map(([name, cellsSet]) => {
      const meta = FUNCTION_DICT[name];
      return {
        name,
        count: cellsSet.size,
        category: meta?.category || '其他/自定义函数',
        description: meta?.description || '表格公式函数或自定义命名函数',
        syntax: meta?.syntax || `${name}(...)`,
        beginnerTip: meta?.beginnerTip || '点击下方使用单元格可查看它在表中的具体写法。',
        isVolatile: Boolean(meta?.isVolatile),
        isSlowWarning: meta?.isSlowWarning,
        compatibility: meta?.compatibility || 'both',
        cells: Array.from(cellsSet),
      };
    })
    .sort((a, b) => b.count - a.count);

  // Detect circular references among formula cells using DFS
  const circularChains: string[][] = [];
  const formulaSet = new Set(formulas.map((f) => f.fullRef));
  const state = new Map<string, 0 | 1 | 2>(); // 0 unvisited, 1 visiting, 2 done
  const stack: string[] = [];

  function dfs(node: string) {
    state.set(node, 1);
    stack.push(node);
    const nexts = (revAdj.get(node) || []).filter((n) => formulaSet.has(n));
    for (const nxt of nexts) {
      const st = state.get(nxt) || 0;
      if (st === 1) {
        const idx = stack.indexOf(nxt);
        if (idx !== -1 && circularChains.length < 10) {
          circularChains.push([...stack.slice(idx), nxt]);
        }
      } else if (st === 0) {
        dfs(nxt);
      }
    }
    stack.pop();
    state.set(node, 2);
  }

  for (const f of formulas) {
    if (!state.has(f.fullRef)) {
      dfs(f.fullRef);
    }
  }

  return {
    formulas,
    functionDictionary,
    edges,
    circularChains,
  };
}

/** Local offline Natural Language -> Formula Generator (Zero Cloud Upload) */
export function generateFormulaFromNaturalLanguage(
  prompt: string,
  targetPlatform: 'both' | 'google' | 'excel' = 'both'
): {
  title: string;
  googleFormula: string;
  excelFormula: string;
  explanation: string;
  example: string;
  variablesHint: string;
} {
  const q = prompt.trim();
  const lower = q.toLowerCase();

  if (/去重|唯一值|不重复/.test(q) && /排序|降序|升序/.test(q)) {
    return {
      title: '自动去重并排序列表',
      googleFormula: '=SORT(UNIQUE(A2:A100), 1, TRUE)',
      excelFormula: '=SORT(UNIQUE(A2:A100), 1, 1)',
      explanation: '先用 UNIQUE 提取去重后的唯一值，再套用 SORT 按第 1 列自动排序（第 3 参数改为 FALSE / -1 即为降序）。',
      example: '若 A2:A6 为 [华东, 华南, 华东, 华北]，结果自动输出：[华北, 华东, 华南]。',
      variablesHint: '将 A2:A100 替换为你的实际数据列；降序时 Google 填 FALSE，Excel 填 -1。',
    };
  }

  if (/多条件.*(求和|汇总|合计|总额)|按.*(统计|汇总).*金额|sumifs/i.test(q)) {
    return {
      title: '多条件分类求和（SUMIFS）',
      googleFormula: '=SUMIFS(C2:C500, A2:A500, "华东区", B2:B500, ">=2026-01-01")',
      excelFormula: '=SUMIFS(C2:C500, A2:A500, "华东区", B2:B500, ">=2026-01-01")',
      explanation: '第 1 参数固定放要求和的金额列（C2:C500），后面成对填写“条件列, 条件”。',
      example: '统计“A列等于华东区”且“B列日期在2026年之后”的 C 列销售额总和。',
      variablesHint: '把引号条件换成单元格引用（如 E2）即可实现下拉自动汇总。',
    };
  }

  if (/查找|匹配|跨表|工号|姓名|单价|vlookup|xlookup/i.test(q)) {
    return {
      title: '精确查找并返回对应字段（推荐 XLOOKUP / 兼容 VLOOKUP）',
      googleFormula: '=IFNA(XLOOKUP(A2, 参数表!A:A, 参数表!B:B), "未找到")',
      excelFormula: '=IFNA(VLOOKUP(A2, 参数表!$A:$B, 2, FALSE), "未找到")',
      explanation: '按 A2 的编号去「参数表」精确查找对应行的名称或单价，找不到时温和显示“未找到”而不报 #N/A。',
      example: '输入工号 E1008，自动带出对应员工姓名或岗位薪资。',
      variablesHint: '旧版 Excel（2019及以前）请使用 VLOOKUP 版本并务必保留第 4 参数 FALSE。',
    };
  }

  if (/提成|阶梯|如果|大于|达标|评级|等级|if/i.test(q)) {
    return {
      title: '多档位阶梯判断（IFS）',
      googleFormula: '=IFS(B2>=100000, B2*0.08, B2>=50000, B2*0.05, TRUE, B2*0.03)',
      excelFormula: '=IFS(B2>=100000, B2*0.08, B2>=50000, B2*0.05, TRUE, B2*0.03)',
      explanation: '从高到低依次判断业绩 B2：≥10万按 8%，≥5万按 5%，其余（TRUE 兜底）按 3% 计算提成。',
      example: '业绩 120,000 元自动返回 9,600 元；业绩 30,000 元返回 900 元。',
      variablesHint: '建议把 0.08 / 0.05 等比例放在「参数配置」表单元格中再引用，避免公式里写死数字。',
    };
  }

  if (/身份证|出生|生日|年龄|提取/.test(q)) {
    return {
      title: '从 18 位身份证提取出生日期',
      googleFormula: '=DATE(MID(A2,7,4), MID(A2,11,2), MID(A2,13,2))',
      excelFormula: '=DATE(MID(A2,7,4), MID(A2,11,2), MID(A2,13,2))',
      explanation: '用 MID 分别截取第 7~10 位（年）、11~12 位（月）、13~14 位（日），再用 DATE 拼成标准可计算的日期。',
      example: '输入 31010119950816231X，自动输出标准日期 1995-08-16。',
      variablesHint: '若要直接算年龄，可再套一层 `=DATEDIF(上式, TODAY(), "Y")`。',
    };
  }

  if (/工作日|天数|考勤|工期|日期差/.test(q)) {
    return {
      title: '计算两日期间的实际工作日天数',
      googleFormula: '=NETWORKDAYS(A2, B2, 节假日!A2:A20)',
      excelFormula: '=NETWORKDAYS(A2, B2, 节假日!$A$2:$A$20)',
      explanation: '自动计算 A2（开始）到 B2（结束）之间扣除周六周日与法定节假日后的有效工作天数。',
      example: '2026-12-01 至 2026-12-07 跨 1 个周末，自动返回 5 天。',
      variablesHint: '如果没有节假日清单，可省略第 3 参数：`=NETWORKDAYS(A2, B2)`。',
    };
  }

  if (/毛利率|利润率|占比|环比|同比|除以|除零/.test(q)) {
    return {
      title: '带除零保护的比率 / 增长率计算',
      googleFormula: '=IFERROR(ROUND((B2-C2)/B2, 4), 0)',
      excelFormula: '=IFERROR(ROUND((B2-C2)/B2, 4), 0)',
      explanation: '计算 `(收入 B2 - 成本 C2) / 收入 B2`，保留 4 位小数（即百分比两位小数），并用 IFERROR 防止 B2 为 0 时报错。',
      example: '收入 1000、成本 650 时输出 0.35（显示为 35.00%）；收入为 0 时安全返回 0。',
      variablesHint: '记得把单元格数字格式设为“百分比（0.00%）”。',
    };
  }

  if (/重复|查重/.test(q)) {
    return {
      title: '自动标记重复记录',
      googleFormula: '=IF(COUNTIF(A$2:A$1000, A2)>1, "重复", "正常")',
      excelFormula: '=IF(COUNTIF($A$2:$A$1000, A2)>1, "重复", "正常")',
      explanation: '统计当前值 A2 在整列中出现的次数，大于 1 次即标记为“重复”。',
      example: '如果订单号 ORD-009 在 A 列出现两次，这两行都会显示“重复”。',
      variablesHint: '若只希望“第 2 次及以后”才提示重复，把范围改成动态半锁：`COUNTIF($A$2:A2, A2)>1`。',
    };
  }

  if (/筛选|过滤|filter|query/i.test(q)) {
    return {
      title: '按条件动态提取明细行',
      googleFormula: '=QUERY(A1:E500, "select * where C = \'已完成\' order by D desc", 1)',
      excelFormula: '=SORT(FILTER(A2:E500, C2:C500="已完成", "暂无匹配"), 4, -1)',
      explanation: '自动把 C 列状态为“已完成”的所有行动态抽取到新表，并按第 4 列金额降序排列。',
      example: '无需手工复制粘贴，源表新增一条“已完成”记录，汇总表立刻自动多出一行。',
      variablesHint: targetPlatform === 'excel' ? 'Excel 请使用 FILTER+SORT 组合' : 'Google 表格既支持 QUERY 也支持 FILTER+SORT。',
    };
  }

  return {
    title: '智能条件汇总与容错通用公式',
    googleFormula: '=IFERROR(SUMIFS(D2:D500, A2:A500, F2), 0)',
    excelFormula: '=IFERROR(SUMIFS(D2:D500, A2:A500, F2), 0)',
    explanation: `根据您的描述“${q}”，为您生成带 IFERROR 容错的条件汇总模板：按 F2 条件对 D 列汇总并防错。`,
    example: '若 F2 为目标分类名，公式将自动加总所有符合该分类的 D 列数值，无数据时返回 0。',
    variablesHint: '可在上方描述中加入“查找 / 提成 / 去重 / 工作日 / 身份证 / 同比”等关键词获取更精准公式。',
  };
}

/** Bidirectional Excel <-> Google Sheets Formula Converter */
export function convertFormulaPlatform(
  formula: string,
  direction: 'google-to-excel' | 'excel-to-google'
): {
  converted: string;
  notes: string[];
  hasManualWarning: boolean;
} {
  let out = formula.trim();
  if (!out.startsWith('=')) out = '=' + out;
  const notes: string[] = [];
  let hasManualWarning = false;

  if (direction === 'google-to-excel') {
    // 1. Remove ARRAYFORMULA wrapper
    if (/ARRAYFORMULA\s*\(/i.test(out)) {
      out = out.replace(/=ARRAYFORMULA\s*\(([\s\S]*)\)$/i, '=$1');
      notes.push('已移除 ARRAYFORMULA(...) 外壳：Excel 365 原生支持动态数组溢出；若是旧版 Excel 2019，请改用逐行下拉填充。');
    }
    // 2. SPLIT -> TEXTSPLIT
    if (/\bSPLIT\s*\(/i.test(out)) {
      out = out.replace(/\bSPLIT\s*\(/gi, 'TEXTSPLIT(');
      notes.push('已将 Google SPLIT(...) 转换为 Excel 365 函数 TEXTSPLIT(...)。');
    }
    // 3. JOIN -> TEXTJOIN
    const joinMatch = out.match(/\bJOIN\s*\(\s*([^,]+)\s*,\s*([^)]+)\)/i);
    if (joinMatch) {
      out = out.replace(/\bJOIN\s*\(\s*([^,]+)\s*,\s*([^)]+)\)/gi, 'TEXTJOIN($1, TRUE, $2)');
      notes.push('已将 Google JOIN(分隔符, 区域) 转换为通用函数 TEXTJOIN(分隔符, TRUE, 区域)。');
    }
    // 4. REGEXMATCH -> REGEXTEST (Excel 365)
    if (/\bREGEXMATCH\s*\(/i.test(out)) {
      out = out.replace(/\bREGEXMATCH\s*\(/gi, 'REGEXTEST(');
      notes.push('已将 REGEXMATCH 转换为 Excel 365 最新 REGEXTEST（仅 Microsoft 365 新版支持）。');
    }
    // 5. QUERY warning + FILTER conversion hint
    if (/\bQUERY\s*\(/i.test(out)) {
      hasManualWarning = true;
      notes.push('检测到 Google 专属 QUERY(...)：Excel 没有直接等价 SQL 函数，建议改写为 FILTER(...) + SUMIFS(...) 或数据透视表。');
    }
    // 6. IMPORTRANGE warning
    if (/\bIMPORTRANGE\s*\(/i.test(out)) {
      hasManualWarning = true;
      notes.push('检测到 IMPORTRANGE(...)：Excel 无法直接通过 URL 拉取 Google 表格，建议改用 Power Query 或本地多表合并。');
    }
    // 7. SPARKLINE warning
    if (/\bSPARKLINE\s*\(/i.test(out)) {
      hasManualWarning = true;
      notes.push('检测到 SPARKLINE(...)：Excel 中需改用“插入 -> 迷你图”或条件格式数据条实现。');
    }
    // 8. Google semicolons inside inline array literals {1; 2} -> {1;2} ok, but {A2:A10, B2:B10} -> HSTACK
    if (/\{[^}]*,[^}]*\}/.test(out)) {
      notes.push('检测到 Google 花括号横向数组 `{A, B}`：在 Excel 365 中建议改用 `HSTACK(A, B)`，纵向堆叠 `{A; B}` 改用 `VSTACK(A, B)`。');
      hasManualWarning = true;
    }
  } else {
    // Excel -> Google Sheets
    if (/\bTEXTSPLIT\s*\(/i.test(out)) {
      out = out.replace(/\bTEXTSPLIT\s*\(/gi, 'SPLIT(');
      notes.push('已将 Excel TEXTSPLIT(...) 转换为 Google 表格 SPLIT(...)。');
    }
    if (/\bREGEXTEST\s*\(/i.test(out)) {
      out = out.replace(/\bREGEXTEST\s*\(/gi, 'REGEXMATCH(');
      notes.push('已将 Excel REGEXTEST(...) 转换为 Google 表格 REGEXMATCH(...)。');
    }
    if (/\bHSTACK\s*\(/i.test(out)) {
      out = out.replace(/\bHSTACK\s*\(([^)]+)\)/gi, '{$1}');
      notes.push('已将 Excel HSTACK(...) 转换为 Google 花括号横向数组 `{...}`。');
    }
    if (/\bVSTACK\s*\(/i.test(out)) {
      out = out.replace(/\bVSTACK\s*\(([^)]+)\)/gi, (_, inner) => `{${inner.replace(/,/g, ';')}}`);
      notes.push('已将 Excel VSTACK(...) 转换为 Google 花括号纵向数组 `{...; ...}`。');
    }
    // Suggest ARRAYFORMULA if range operations appear without ARRAYFORMULA
    if (/[A-Z]+\d+:[A-Z]+\d+\s*[*+\-/]\s*[A-Z]+\d+:[A-Z]+\d+/i.test(out) && !/ARRAYFORMULA/i.test(out)) {
      out = `=ARRAYFORMULA(${out.slice(1)})`;
      notes.push('检测到整块区域直接乘除运算：在 Google 表格中已自动外包 ARRAYFORMULA(...) 以保证正常整列溢出。');
    }
    if (/\bXLOOKUP\s*\(/i.test(out)) {
      notes.push('Google 表格已支持 XLOOKUP，可直接兼容运行。');
    }
  }

  if (notes.length === 0) {
    notes.push('该公式采用双方通用标准语法，可直接无缝迁移运行！');
  }

  return { converted: out, notes, hasManualWarning };
}
