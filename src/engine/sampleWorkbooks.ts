import type { SheetRawGrid, WorkbookAnalysis } from '../types/workbook';
import { analyzeAppsScript, SAMPLE_APPS_SCRIPT } from './scriptAnalyzer';
import { buildWorkbookAnalysisFromGrids } from './workbookParser';

export interface SampleWorkbookDescriptor {
  id: string;
  title: string;
  description: string;
  highlights: string;
  build: () => WorkbookAnalysis;
}

export const SAMPLE_WORKBOOKS: SampleWorkbookDescriptor[] = [
  {
    id: 'sample-ecommerce-audit',
    title: '电商毛利与渠道核算表（含典型错误待修复）',
    description: '模拟真实业务中的跨表引用、Google/Excel 公式混用、#DIV/0! 报错、同列公式断裂、VLOOKUP 缺参及重复行问题。',
    highlights: '4 张工作表 · 28 条公式 · 含 Apps Script · 含 8+ 可一键修复项',
    build: buildEcommerceSampleWithErrors,
  },
  {
    id: 'sample-commission-clean',
    title: '多门店销售业绩与阶梯提成看板',
    description: '结构规范的四层架构表（参数配置 → 门店明细 → 业绩汇总 → 经营看板），适合体验“它是怎么运行的”与教学复刻。',
    highlights: '4 张工作表 · 18 条公式 · 规范架构示范',
    build: buildCleanSalesSample,
  },
  {
    id: 'sample-hr-google',
    title: 'HR 考勤统计与动态筛选表（Google 专属函数示范）',
    description: '包含 QUERY、ARRAYFORMULA、REGEXMATCH、SPLIT 等 Google 表格专属函数，适合测试公式互转与脚本分析。',
    highlights: '3 张工作表 · 含 Google 专属函数 · 适合互转测试',
    build: buildGoogleFunctionsSample,
  },
];

function buildEcommerceSampleWithErrors(): WorkbookAnalysis {
  const grids: SheetRawGrid[] = [
    {
      name: '商品参数表',
      freezePane: { rowSplit: 1, colSplit: 0 },
      rows: [
        [{ v: 'SKU编码', t: 's' }, { v: '商品名称', t: 's' }, { v: '采购成本', t: 's' }, { v: '安全库存', t: 's' }],
        [{ v: 'SKU-01', t: 's' }, { v: '便携咖啡机', t: 's' }, { v: 145, t: 'n' }, { v: 50, t: 'n' }],
        [{ v: 'SKU-02', t: 's' }, { v: '静音空气炸锅', t: 's' }, { v: 210, t: 'n' }, { v: 30, t: 'n' }],
        [{ v: 'SKU-03', t: 's' }, { v: '智能恒温水壶', t: 's' }, { v: 88, t: 'n' }, { v: 80, t: 'n' }],
      ],
    },
    {
      name: '订单明细',
      freezePane: { rowSplit: 1, colSplit: 0 },
      rows: [
        [
          { v: '订单号', t: 's' },
          { v: 'SKU编码', t: 's' },
          { v: '渠道', t: 's' },
          { v: '销量', t: 's' },
          { v: '成交单价', t: 's' },
          { v: '销售额', t: 's' },
          { v: '单件成本', t: 's' },
          { v: '平台费(硬编码)', t: 's' },
          { v: '毛利率', t: 's' },
        ],
        [
          { v: 'ORD-1001', t: 's' },
          { v: 'SKU-01 ', t: 's' }, // trailing space!
          { v: '天猫旗舰店', t: 's' },
          { v: 10, t: 'n' },
          { v: 299, t: 'n' },
          { f: 'D2*E2', v: 2990, t: 'n' },
          { f: 'VLOOKUP(B2, 商品参数表!$A$2:$D$4, 3)', v: 145, t: 'n' }, // missing FALSE
          { f: 'F2*0.065', v: 194.35, t: 'n' }, // hardcoded 0.065
          { f: '(F2-D2*G2-H2)/F2', v: 0.45, t: 'n' }, // no IFERROR
        ],
        [
          { v: 'ORD-1002', t: 's' },
          { v: 'SKU-02', t: 's' },
          { v: '抖音直播间', t: 's' },
          { v: 5, t: 'n' },
          { v: 399, t: 'n' },
          { f: 'D3*E3', v: 1995, t: 'n' },
          { f: 'VLOOKUP(B3, 商品参数表!$A$2:$D$4, 3)', v: 210, t: 'n' },
          { f: 'F3*0.065', v: 129.68, t: 'n' },
          { f: '(F3-D3*G3-H3)/F3', v: 0.408, t: 'n' },
        ],
        [
          { v: 'ORD-1003', t: 's' },
          { v: 'SKU-03', t: 's' },
          { v: '抖音直播间', t: 's' },
          { v: 0, t: 'n' },
          { v: 189, t: 'n' },
          { f: 'D4*E4', v: 0, t: 'n' },
          { f: 'VLOOKUP(B4, 商品参数表!$A$2:$D$4, 3)', v: 88, t: 'n' },
          { f: 'F4*0.065', v: 0, t: 'n' },
          { f: '(F4-D4*G4-H4)/F4', v: '#DIV/0!', t: 'e' }, // #DIV/0! error
        ],
        [
          { v: 'ORD-1004', t: 's' },
          { v: 'SKU-01', t: 's' },
          { v: '京东自营', t: 's' },
          { v: 8, t: 'n' },
          { v: 299, t: 'n' },
          { v: 2392, t: 'n' }, // hardcoded static value breaking F column formula!
          { f: 'VLOOKUP(B5, 商品参数表!$A$2:$D$4, 3)', v: 145, t: 'n' },
          { f: 'F5*0.065', v: 155.48, t: 'n' },
          { f: '(F5-D5*G5-H5)/F5', v: 0.45, t: 'n' },
        ],
        [
          { v: 'ORD-1004', t: 's' }, // exact duplicate row
          { v: 'SKU-01', t: 's' },
          { v: '京东自营', t: 's' },
          { v: 8, t: 'n' },
          { v: 299, t: 'n' },
          { v: 2392, t: 'n' },
          { f: 'VLOOKUP(B5, 商品参数表!$A$2:$D$4, 3)', v: 145, t: 'n' },
          { f: 'F5*0.065', v: 155.48, t: 'n' },
          { f: '(F5-D5*G5-H5)/F5', v: 0.45, t: 'n' },
        ],
      ],
    },
    {
      name: '渠道汇总',
      freezePane: { rowSplit: 1, colSplit: 0 },
      rows: [
        [{ v: '渠道', t: 's' }, { v: '订单数', t: 's' }, { v: '销售额合计', t: 's' }, { v: '平均毛利率', t: 's' }],
        [
          { v: '天猫旗舰店', t: 's' },
          { f: 'COUNTIF(订单明细!C:C, A2)', v: 1, t: 'n' },
          { f: 'SUMIFS(订单明细!F:F, 订单明细!C:C, A2)', v: 2990, t: 'n' },
          { f: 'AVERAGEIF(订单明细!C:C, A2, 订单明细!I:I)', v: 0.45, t: 'n' },
        ],
        [
          { v: '抖音直播间', t: 's' },
          { f: 'COUNTIF(订单明细!C:C, A3)', v: 2, t: 'n' },
          { f: 'SUMIFS(订单明细!F:F, 订单明细!C:C, A3)', v: 1995, t: 'n' },
          { f: 'AVERAGEIF(订单明细!C:C, A3, 订单明细!I:I)', v: '#DIV/0!', t: 'e' },
        ],
        [
          { v: '京东自营', t: 's' },
          { f: 'COUNTIF(订单明细!C:C, A4)', v: 2, t: 'n' },
          { f: 'SUMIFS(订单明细!F:F, 订单明细!C:C, A4)', v: 4784, t: 'n' },
          { f: 'AVERAGEIF(订单明细!C:C, A4, 订单明细!I:I)', v: 0.45, t: 'n' },
        ],
      ],
    },
    {
      name: '旧版草稿备份',
      rows: [
        [{ v: '日期', t: 's' }, { v: '临时记录', t: 's' }],
        [{ v: '2026-10-01', t: 's' }, { v: '废弃草稿数据', t: 's' }],
      ],
    },
  ];

  const wb = buildWorkbookAnalysisFromGrids({
    id: 'sample-ecommerce-audit',
    name: '电商毛利与渠道核算表_示例.xlsx',
    sourceType: 'sample',
    sheetGrids: grids,
    namedRanges: [
      { name: 'SKU_Table', ref: '商品参数表!$A$2:$D$4', sheet: '商品参数表', comment: '商品成本字典' },
    ],
    appsScript: analyzeAppsScript(SAMPLE_APPS_SCRIPT),
  });

  // Annotate metadata extras to showcase full overview features
  const detailSheet = wb.sheets.find((s) => s.name === '订单明细');
  if (detailSheet) {
    detailSheet.conditionalFormats.push({
      sqref: 'I2:I6',
      type: '单元格数值规则',
      rule: '毛利率 < 0.25 标红预警',
    });
    detailSheet.dataValidations.push({
      sqref: 'C2:C100',
      type: '下拉列表选择',
      formula1: '"天猫旗舰店,抖音直播间,京东自营"',
      allowBlank: false,
    });
  }
  const summarySheet = wb.sheets.find((s) => s.name === '渠道汇总');
  if (summarySheet) {
    summarySheet.charts.push({ name: '各渠道销售额对比柱状图', type: '柱状/条形图' });
    summarySheet.protections.push('汇总公式区域仅管理员可编辑');
  }

  return wb;
}

function buildCleanSalesSample(): WorkbookAnalysis {
  const grids: SheetRawGrid[] = [
    {
      name: '提成参数配置',
      freezePane: { rowSplit: 1, colSplit: 0 },
      rows: [
        [{ v: '业绩档位', t: 's' }, { v: '门槛金额', t: 's' }, { v: '提成比例', t: 's' }],
        [{ v: '金牌档', t: 's' }, { v: 100000, t: 'n' }, { v: 0.08, t: 'n' }],
        [{ v: '标准档', t: 's' }, { v: 50000, t: 'n' }, { v: 0.05, t: 'n' }],
        [{ v: '基础档', t: 's' }, { v: 0, t: 'n' }, { v: 0.03, t: 'n' }],
      ],
    },
    {
      name: '门店签约流水',
      freezePane: { rowSplit: 1, colSplit: 0 },
      rows: [
        [{ v: '日期', t: 's' }, { v: '门店', t: 's' }, { v: '销售顾问', t: 's' }, { v: '成交额', t: 's' }],
        [{ v: '2026-12-01', t: 's' }, { v: '上海静安店', t: 's' }, { v: '王芳', t: 's' }, { v: 64000, t: 'n' }],
        [{ v: '2026-12-02', t: 's' }, { v: '上海静安店', t: 's' }, { v: '王芳', t: 's' }, { v: 52000, t: 'n' }],
        [{ v: '2026-12-04', t: 's' }, { v: '杭州西湖店', t: 's' }, { v: '赵强', t: 's' }, { v: 78000, t: 'n' }],
        [{ v: '2026-12-05', t: 's' }, { v: '深圳南山店', t: 's' }, { v: '刘洋', t: 's' }, { v: 41000, t: 'n' }],
      ],
    },
    {
      name: '顾问提成结算',
      freezePane: { rowSplit: 1, colSplit: 0 },
      rows: [
        [{ v: '销售顾问', t: 's' }, { v: '签约笔数', t: 's' }, { v: '累计业绩', t: 's' }, { v: '适用比例', t: 's' }, { v: '应发提成', t: 's' }],
        [
          { v: '王芳', t: 's' },
          { f: 'COUNTIF(门店签约流水!C:C, A2)', v: 2, t: 'n' },
          { f: 'SUMIFS(门店签约流水!D:D, 门店签约流水!C:C, A2)', v: 116000, t: 'n' },
          { f: 'IFS(C2>=提成参数配置!$B$2, 提成参数配置!$C$2, C2>=提成参数配置!$B$3, 提成参数配置!$C$3, TRUE, 提成参数配置!$C$4)', v: 0.08, t: 'n' },
          { f: 'ROUND(C2*D2, 2)', v: 9280, t: 'n' },
        ],
        [
          { v: '赵强', t: 's' },
          { f: 'COUNTIF(门店签约流水!C:C, A3)', v: 1, t: 'n' },
          { f: 'SUMIFS(门店签约流水!D:D, 门店签约流水!C:C, A3)', v: 78000, t: 'n' },
          { f: 'IFS(C3>=提成参数配置!$B$2, 提成参数配置!$C$2, C3>=提成参数配置!$B$3, 提成参数配置!$C$3, TRUE, 提成参数配置!$C$4)', v: 0.05, t: 'n' },
          { f: 'ROUND(C3*D3, 2)', v: 3900, t: 'n' },
        ],
        [
          { v: '刘洋', t: 's' },
          { f: 'COUNTIF(门店签约流水!C:C, A4)', v: 1, t: 'n' },
          { f: 'SUMIFS(门店签约流水!D:D, 门店签约流水!C:C, A4)', v: 41000, t: 'n' },
          { f: 'IFS(C4>=提成参数配置!$B$2, 提成参数配置!$C$2, C4>=提成参数配置!$B$3, 提成参数配置!$C$3, TRUE, 提成参数配置!$C$4)', v: 0.03, t: 'n' },
          { f: 'ROUND(C4*D4, 2)', v: 1230, t: 'n' },
        ],
      ],
    },
    {
      name: '经营看板',
      rows: [
        [{ v: '指标名称', t: 's' }, { v: '实时数值', t: 's' }],
        [{ v: '总签约额', t: 's' }, { f: 'SUM(顾问提成结算!C2:C4)', v: 235000, t: 'n' }],
        [{ v: '总提成支出', t: 's' }, { f: 'SUM(顾问提成结算!E2:E4)', v: 14410, t: 'n' }],
        [{ v: '整体提成率', t: 's' }, { f: 'IFERROR(ROUND(B3/B2, 4), 0)', v: 0.0613, t: 'n' }],
      ],
    },
  ];
  return buildWorkbookAnalysisFromGrids({
    id: 'sample-commission-clean',
    name: '多门店销售业绩与提成看板.xlsx',
    sourceType: 'sample',
    sheetGrids: grids,
  });
}

function buildGoogleFunctionsSample(): WorkbookAnalysis {
  const grids: SheetRawGrid[] = [
    {
      name: '员工打卡原始表',
      freezePane: { rowSplit: 1, colSplit: 0 },
      rows: [
        [{ v: '员工标签', t: 's' }, { v: '部门', t: 's' }, { v: '出勤天数', t: 's' }, { v: '加班小时', t: 's' }, { v: '邮箱校验', t: 's' }],
        [
          { v: 'E101-陈思-正式', t: 's' },
          { v: '数据部', t: 's' },
          { v: 21, t: 'n' },
          { v: 12, t: 'n' },
          { f: 'REGEXMATCH("chensi@corp.com", "^[\\w.-]+@[\\w.-]+\\.[a-zA-Z]{2,}$")', v: true, t: 'b' },
        ],
        [
          { v: 'E102-吴磊-正式', t: 's' },
          { v: '设计部', t: 's' },
          { v: 20, t: 'n' },
          { v: 6, t: 'n' },
          { f: 'REGEXMATCH("wulei@corp.com", "^[\\w.-]+@[\\w.-]+\\.[a-zA-Z]{2,}$")', v: true, t: 'b' },
        ],
      ],
    },
    {
      name: '自动拆分与数组计算',
      rows: [
        [{ v: '拆分工号姓名', t: 's' }, { v: '整列加班折算津贴', t: 's' }, { v: '考勤健康条', t: 's' }],
        [
          { f: 'SPLIT(员工打卡原始表!A2, "-")', v: 'E101', t: 's' },
          { f: 'ARRAYFORMULA(员工打卡原始表!D2:D3*50)', v: 600, t: 'n' },
          { f: 'SPARKLINE(员工打卡原始表!C2, {"charttype","bar";"max",22})', v: '迷你柱图', t: 's' },
        ],
      ],
    },
    {
      name: 'SQL透视汇总',
      rows: [
        [{ v: 'QUERY动态汇总输出', t: 's' }],
        [{ f: 'QUERY(员工打卡原始表!A1:D3, "select B, sum(C), sum(D) group by B", 1)', v: '数据部 | 21 | 12', t: 's' }],
      ],
    },
  ];
  return buildWorkbookAnalysisFromGrids({
    id: 'sample-hr-google',
    name: 'HR考勤与Google专属函数示例.xlsx',
    sourceType: 'sample',
    sheetGrids: grids,
  });
}
