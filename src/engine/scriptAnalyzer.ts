import type {
  AppsScriptAnalysis,
  ScriptFunctionInfo,
  ScriptServiceInfo,
  ScriptTriggerInfo,
} from '../types/workbook';

const SERVICE_DESCRIPTIONS: Record<
  string,
  { desc: string; risk: 'low' | 'medium' | 'high' }
> = {
  SpreadsheetApp: {
    desc: '读写当前或指定 Google 表格的工作表、单元格、格式与菜单弹窗',
    risk: 'low',
  },
  DriveApp: {
    desc: '读取、创建、移动或共享 Google 云端硬盘文件与文件夹',
    risk: 'medium',
  },
  GmailApp: {
    desc: '读取收件箱邮件或代表用户自动发送 Gmail 邮件',
    risk: 'high',
  },
  MailApp: {
    desc: '自动发送通知邮件',
    risk: 'medium',
  },
  UrlFetchApp: {
    desc: '向外部互联网 API / Webhook 发起 HTTP 请求（存在数据外发风险）',
    risk: 'high',
  },
  PropertiesService: {
    desc: '在脚本/文档/用户属性中持久化保存小型键值配置（如 Token 或开关）',
    risk: 'low',
  },
  LockService: {
    desc: '并发互斥锁，防止多人同时触发脚本写坏同一行数据',
    risk: 'low',
  },
  HtmlService: {
    desc: '构建自定义侧边栏或模态弹窗 HTML 界面',
    risk: 'low',
  },
  CalendarApp: {
    desc: '读取或自动创建 Google 日历日程事件',
    risk: 'medium',
  },
  Utilities: {
    desc: '日期格式化、休眠等待、Base64/MD5 编码、CSV 解析等工具库',
    risk: 'low',
  },
  ScriptApp: {
    desc: '动态注册定时/事件触发器或获取脚本 OAuth 授权令牌',
    risk: 'medium',
  },
  Browser: {
    desc: '弹出简易提示框或输入框（MsgBox）',
    risk: 'low',
  },
};

function summarizeFunctionBody(name: string, body: string): string {
  const actions: string[] = [];
  if (name === 'onOpen') actions.push('在打开表格时自动创建顶部自定义菜单');
  if (name === 'onEdit') actions.push('监听单元格编辑事件并自动写入联动值/时间戳');
  if (/getSheetByName|getActiveSheet/.test(body)) actions.push('定位目标工作表');
  if (/getRange|getValues|getValue/.test(body)) actions.push('批量读取单元格数据');
  if (/setValue|setValues|appendRow/.test(body)) actions.push('向表格回写计算结果或追加新行');
  if (/sendEmail/.test(body)) actions.push('发送邮件告警或汇总日报');
  if (/UrlFetchApp\.fetch/.test(body)) actions.push('向外部接口请求或推送数据');
  if (/createMenu|addItem|addToUi/.test(body)) actions.push('向界面注入快捷操作按钮');
  if (/clearContent|deleteRow/.test(body)) actions.push('清理旧数据或删除行');
  if (/newTrigger/.test(body)) actions.push('编程方式创建定时/编辑触发器');

  if (actions.length === 0) {
    return '执行辅助计算、字段格式化或条件判断逻辑';
  }
  return actions.join(' → ');
}

/** Local static AST-like parser for Google Apps Script (.gs / .js) */
export function analyzeAppsScript(rawCode: string): AppsScriptAnalysis {
  const lines = rawCode.replace(/\r\n/g, '\n').split('\n');
  const functions: ScriptFunctionInfo[] = [];

  // Parse top-level / named functions with brace matching
  const fnRegex = /^\s*(?:async\s+)?function\s+([A-Za-z_$][A-Za-z0-9_$]*)\s*\(([^)]*)\)\s*\{/;
  for (let i = 0; i < lines.length; i++) {
    const m = lines[i].match(fnRegex);
    if (!m) continue;
    const name = m[1];
    const params = m[2]
      .split(',')
      .map((p) => p.trim())
      .filter(Boolean);

    let depth = 0;
    let endLine = i;
    for (let j = i; j < lines.length; j++) {
      for (const ch of lines[j]) {
        if (ch === '{') depth++;
        else if (ch === '}') depth--;
      }
      if (depth <= 0 && j >= i) {
        endLine = j;
        break;
      }
    }

    const body = lines.slice(i, endLine + 1).join('\n');
    const lineLen = endLine - i + 1;
    const complexity: ScriptFunctionInfo['complexity'] =
      lineLen > 45 ? '复杂' : lineLen > 18 ? '中等' : '简单';

    // Detect called functions inside body
    const calls = new Set<string>();
    const callMatches = body.match(/\b([A-Za-z_$][A-Za-z0-9_$]*)\s*\(/g) || [];
    for (const cm of callMatches) {
      const fn = cm.replace(/\s*\($/, '');
      if (fn !== name && !['if', 'for', 'while', 'switch', 'catch', 'function'].includes(fn)) {
        calls.add(fn);
      }
    }

    functions.push({
      name,
      params,
      lineStart: i + 1,
      lineEnd: endLine + 1,
      summary: summarizeFunctionBody(name, body),
      complexity,
      calls: Array.from(calls).slice(0, 8),
    });
  }

  // Detect triggers
  const triggers: ScriptTriggerInfo[] = [];
  const fnNames = new Set(functions.map((f) => f.name));
  if (fnNames.has('onOpen')) {
    triggers.push({
      name: 'onOpen(e)',
      type: 'simple',
      description: '简单触发器：每次用户打开表格时自动触发（常用于加载顶部菜单栏）。',
    });
  }
  if (fnNames.has('onEdit')) {
    triggers.push({
      name: 'onEdit(e)',
      type: 'simple',
      description: '简单触发器：每次手动修改任意单元格时立即触发（注意不能调用需外部授权的发邮件/联网服务）。',
    });
  }
  if (fnNames.has('onInstall')) {
    triggers.push({
      name: 'onInstall(e)',
      type: 'simple',
      description: '插件安装完成时自动执行初始化。',
    });
  }
  if (fnNames.has('doGet') || fnNames.has('doPost')) {
    triggers.push({
      name: fnNames.has('doGet') ? 'doGet(e)' : 'doPost(e)',
      type: 'web',
      description: 'Web App / Webhook 入口：当外部 HTTP GET/POST 请求访问发布链接时触发。',
    });
  }

  const triggerMatches = rawCode.match(/ScriptApp\.newTrigger\(['"]([^'"]+)['"]\)[\s\S]{0,160}?;/g) || [];
  for (const tm of triggerMatches) {
    const target = tm.match(/newTrigger\(['"]([^'"]+)['"]\)/)?.[1] || '未知函数';
    const isTime = /timeBased|everyDays|everyHours|everyMinutes|atHour/i.test(tm);
    const isEdit = /onEdit/i.test(tm);
    triggers.push({
      name: `可安装触发器 → ${target}()`,
      type: 'installable',
      description: isTime
        ? `定时触发器：按周期自动在后台运行 ${target}()。`
        : isEdit
        ? `可安装编辑触发器：编辑时以授权身份运行 ${target}()。`
        : `通过 ScriptApp 注册的后台事件触发器。`,
    });
  }

  if (triggers.length === 0 && functions.length > 0) {
    triggers.push({
      name: '手动 / 按钮点击触发',
      type: 'manual',
      description: '未检测到 onOpen/onEdit 或 ScriptApp 定时器，需在菜单、绘图按钮或脚本编辑器手动运行。',
    });
  }

  // Detect services
  const services: ScriptServiceInfo[] = [];
  for (const [svc, meta] of Object.entries(SERVICE_DESCRIPTIONS)) {
    if (new RegExp(`\\b${svc}\\b`).test(rawCode)) {
      services.push({
        name: svc,
        risk: meta.risk,
        usage: meta.desc,
      });
    }
  }

  // Extract referenced sheet names
  const sheetTargets = new Set<string>();
  const sheetMatches = rawCode.match(/getSheetByName\s*\(\s*['"]([^'"]+)['"]\s*\)/g) || [];
  for (const sm of sheetMatches) {
    const m = sm.match(/['"]([^'"]+)['"]/);
    if (m) sheetTargets.add(m[1]);
  }

  // Build execution flow narrative
  const executionFlow: string[] = [];
  if (triggers.length > 0) {
    executionFlow.push(`1. 触发入口：${triggers.map((t) => t.name).join('、')}`);
  }
  if (sheetTargets.size > 0) {
    executionFlow.push(`2. 锁定工作表：读取或操作「${Array.from(sheetTargets).join('」「')}」`);
  } else {
    executionFlow.push('2. 锁定工作表：操作当前激活表格（getActiveSpreadsheet / getActiveSheet）');
  }
  if (/getValues|getValue/.test(rawCode)) {
    executionFlow.push('3. 数据读取：将单元格区域批量读入内存数组进行循环校验或聚合');
  }
  if (/setValues|setValue|appendRow/.test(rawCode)) {
    executionFlow.push('4. 结果回写：将处理后的新值写入指定单元格或追加至流水表末尾');
  }
  if (/sendEmail|UrlFetchApp/.test(rawCode)) {
    executionFlow.push('5. 外部联动：执行邮件发送或外部 API 通信');
  }

  // Security & privacy findings
  const securityFindings: AppsScriptAnalysis['securityFindings'] = [];
  if (/UrlFetchApp\.fetch/i.test(rawCode)) {
    const urls = rawCode.match(/https?:\/\/[^\s'"]+/g) || [];
    securityFindings.push({
      level: 'high',
      message: `脚本包含 UrlFetchApp 外部网络请求${urls.length ? `（目标：${urls.slice(0, 2).join(', ')}）` : ''}，可能会将表格数据发送到外部服务器！`,
    });
  }
  if (/GmailApp|MailApp/.test(rawCode)) {
    securityFindings.push({
      level: 'medium',
      message: '脚本具有发邮件权限，运行前需确认收件人列表是否固定且安全。',
    });
  }
  if (/(api_?key|secret|token|password)\s*[:=]\s*['"][^'"]{8,}['"]/i.test(rawCode)) {
    securityFindings.push({
      level: 'high',
      message: '检测到疑似硬编码的密钥或 Token 字符串，建议迁移至 PropertiesService 安全存储。',
    });
  }
  if (/setValue\s*\(/.test(rawCode) && /for\s*\(/.test(rawCode) && !/setValues\s*\(/.test(rawCode)) {
    securityFindings.push({
      level: 'low',
      message: '性能建议：检测到在循环内逐格调用 setValue()，改用数组收集后一次性 setValues() 可提速 10 倍以上。',
    });
  }
  if (securityFindings.length === 0) {
    securityFindings.push({
      level: 'low',
      message: '未发现外部网络外发或硬编码密钥，脚本仅在本地表格文档内运行。',
    });
  }

  return {
    rawCode,
    functions,
    triggers,
    services,
    sheetTargets: Array.from(sheetTargets),
    executionFlow,
    securityFindings,
  };
}

export const SAMPLE_APPS_SCRIPT = `/**
 * 打开表格时注入自动化运营菜单
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('经营自动化工具')
    .addItem('一键刷新月度毛利汇总', 'syncMonthlyProfitSummary')
    .addItem('检查异常订单并高亮', 'flagAbnormalOrders')
    .addToUi();
}

/**
 * 监听订单明细表编辑：自动写入更新时间并计算锁锁保护
 */
function onEdit(e) {
  const sheet = e.range.getSheet();
  if (sheet.getName() !== '订单明细') return;
  const row = e.range.getRow();
  if (row > 1 && e.range.getColumn() <= 5) {
    sheet.getRange(row, 8).setValue(new Date());
  }
}

/**
 * 批量读取订单明细，聚合各渠道利润并写入经营看板
 */
function syncMonthlyProfitSummary() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const orderSheet = ss.getSheetByName('订单明细');
    const summarySheet = ss.getSheetByName('渠道汇总');
    const values = orderSheet.getDataRange().getValues();
    const totals = {};
    for (let i = 1; i < values.length; i++) {
      const channel = values[i][2];
      const amount = Number(values[i][5]) || 0;
      totals[channel] = (totals[channel] || 0) + amount;
    }
    const rows = Object.entries(totals).map(([k, v]) => [k, v]);
    if (rows.length > 0) {
      summarySheet.getRange(2, 1, rows.length, 2).setValues(rows);
    }
  } finally {
    lock.releaseLock();
  }
}

/**
 * 注册每天早上 8 点定时巡检任务
 */
function setupDailyTrigger() {
  ScriptApp.newTrigger('syncMonthlyProfitSummary')
    .timeBased()
    .everyDays(1)
    .atHour(8)
    .create();
}`;
