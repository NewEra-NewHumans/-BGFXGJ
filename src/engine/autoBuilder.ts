import type { SheetRawGrid, WorkbookAnalysis } from '../types/workbook';
import { buildWorkbookAnalysisFromGrids } from './workbookParser';

export interface AutoBuilderPreset {
  id: string;
  title: string;
  subtitle: string;
  prompt: string;
}

export const AUTO_BUILDER_PRESETS: AutoBuilderPreset[] = [
  {
    id: 'ecommerce-profit',
    title: '电商月度利润与毛利核算表',
    subtitle: '含参数配置、订单流水、渠道汇总与经营看板',
    prompt: '做一个电商月度利润核算表，包含参数配置（平台扣点、运费基数）、订单明细（渠道、商品、数量、单价、成本）、按渠道汇总销售额和毛利率，以及经营看板KPI。',
  },
  {
    id: 'sales-commission',
    title: '销售团队业绩与阶梯提成表',
    subtitle: '含目标参数、签约明细、个人提成与达标率看板',
    prompt: '做一个销售业绩提成表，包含提成比例参数、签约订单明细、按销售人员汇总回款额与自动阶梯提成（>=10万提8%，>=5万提5%，否则3%），以及团队排行看板。',
  },
  {
    id: 'hr-payroll',
    title: 'HR考勤与月度薪资核算表',
    subtitle: '含社保公积金参数、员工花名册、考勤扣款与实发工资',
    prompt: '做一个HR薪资核算表，包含五险一金比例参数、员工考勤与绩效明细、自动计算应发工资、社保扣款、缺勤扣款与实发工资汇总。',
  },
  {
    id: 'inventory-ledger',
    title: '进销存出入库与安全库存预警表',
    subtitle: '含SKU主档、出入库流水、实时结存与补货预警',
    prompt: '做一个仓库进销存台账，包含SKU商品主档与安全库存阈值、出入库明细流水、自动统计累计入库/出库/当前库存结存并给出补货预警。',
  },
  {
    id: 'personal-budget',
    title: '个人/家庭月度收支与储蓄目标表',
    subtitle: '含预算分类、每日记账流水、分类超支预警与结余',
    prompt: '做一个个人月度收支记账表，包含预算限额配置、日常收支流水、按类别自动统计已花金额与剩余预算、计算储蓄率。',
  },
];

/** Local deterministic Requirement-to-Spreadsheet Builder (Zero Cloud Upload) */
export function generateWorkbookFromRequirement(
  requirementText: string,
  customTitle?: string
): WorkbookAnalysis {
  const q = requirementText.trim();

  if (/考勤|薪资|工资|社保|hr|员工/i.test(q)) {
    return buildHrPayrollWorkbook(customTitle || '自动制表_HR薪资核算系统.xlsx');
  }
  if (/库存|进销存|出入库|仓库|sku|补货/i.test(q)) {
    return buildInventoryWorkbook(customTitle || '自动制表_进销存与库存预警表.xlsx');
  }
  if (/提成|销售|业绩|签约|回款/i.test(q)) {
    return buildSalesCommissionWorkbook(customTitle || '自动制表_销售业绩与阶梯提成表.xlsx');
  }
  if (/个人|家庭|记账|预算|储蓄|开销/i.test(q)) {
    return buildPersonalBudgetWorkbook(customTitle || '自动制表_月度收支与预算表.xlsx');
  }
  return buildEcommerceProfitWorkbook(customTitle || '自动制表_电商月度利润核算表.xlsx');
}

function buildEcommerceProfitWorkbook(name: string): WorkbookAnalysis {
  const grids: SheetRawGrid[] = [
    {
      name: '参数配置',
      freezePane: { rowSplit: 1, colSplit: 0 },
      rows: [
        [{ v: '参数名称', t: 's' }, { v: '参数值', t: 's' }, { v: '业务说明', t: 's' }],
        [{ v: '平台综合扣点率', t: 's' }, { v: 0.05, t: 'n' }, { v: '含交易手续费与技术服务费', t: 's' }],
        [{ v: '单均物流补贴成本', t: 's' }, { v: 8, t: 'n' }, { v: '每笔订单固定包材与快递分摊（元）', t: 's' }],
        [{ v: '目标毛利率警戒线', t: 's' }, { v: 0.25, t: 'n' }, { v: '低于 25% 触发低毛利提示', t: 's' }],
      ],
    },
    {
      name: '订单明细',
      freezePane: { rowSplit: 1, colSplit: 0 },
      rows: [
        [
          { v: '订单日期', t: 's' },
          { v: '渠道名称', t: 's' },
          { v: '商品名称', t: 's' },
          { v: '销售数量', t: 's' },
          { v: '成交单价', t: 's' },
          { v: '单件采购成本', t: 's' },
          { v: '订单销售额', t: 's' },
          { v: '平台扣点与物流费', t: 's' },
          { v: '订单毛利额', t: 's' },
        ],
        [
          { v: '2026-12-01', t: 's' },
          { v: '天猫旗舰店', t: 's' },
          { v: '人体工学支架', t: 's' },
          { v: 12, t: 'n' },
          { v: 199, t: 'n' },
          { v: 92, t: 'n' },
          { f: 'D2*E2', v: 2388, t: 'n' },
          { f: 'G2*参数配置!$B$2+参数配置!$B$3', v: 127.4, t: 'n' },
          { f: 'G2-D2*F2-H2', v: 1156.6, t: 'n' },
        ],
        [
          { v: '2026-12-02', t: 's' },
          { v: '抖音直播间', t: 's' },
          { v: '降噪无线耳机', t: 's' },
          { v: 25, t: 'n' },
          { v: 299, t: 'n' },
          { v: 165, t: 'n' },
          { f: 'D3*E3', v: 7475, t: 'n' },
          { f: 'G3*参数配置!$B$2+参数配置!$B$3', v: 381.75, t: 'n' },
          { f: 'G3-D3*F3-H3', v: 2968.25, t: 'n' },
        ],
        [
          { v: '2026-12-03', t: 's' },
          { v: '京东自营', t: 's' },
          { v: '机械键盘87键', t: 's' },
          { v: 18, t: 'n' },
          { v: 359, t: 'n' },
          { v: 180, t: 'n' },
          { f: 'D4*E4', v: 6462, t: 'n' },
          { f: 'G4*参数配置!$B$2+参数配置!$B$3', v: 331.1, t: 'n' },
          { f: 'G4-D4*F4-H4', v: 2890.9, t: 'n' },
        ],
        [
          { v: '2026-12-04', t: 's' },
          { v: '天猫旗舰店', t: 's' },
          { v: '降噪无线耳机', t: 's' },
          { v: 15, t: 'n' },
          { v: 299, t: 'n' },
          { v: 165, t: 'n' },
          { f: 'D5*E5', v: 4485, t: 'n' },
          { f: 'G5*参数配置!$B$2+参数配置!$B$3', v: 232.25, t: 'n' },
          { f: 'G5-D5*F5-H5', v: 1777.75, t: 'n' },
        ],
        [
          { v: '2026-12-05', t: 's' },
          { v: '拼多多旗舰店', t: 's' },
          { v: '人体工学支架', t: 's' },
          { v: 30, t: 'n' },
          { v: 169, t: 'n' },
          { v: 92, t: 'n' },
          { f: 'D6*E6', v: 5070, t: 'n' },
          { f: 'G6*参数配置!$B$2+参数配置!$B$3', v: 261.5, t: 'n' },
          { f: 'G6-D6*F6-H6', v: 2048.5, t: 'n' },
        ],
      ],
    },
    {
      name: '渠道汇总',
      freezePane: { rowSplit: 1, colSplit: 0 },
      rows: [
        [
          { v: '渠道名称', t: 's' },
          { v: '订单笔数', t: 's' },
          { v: '累计销售额', t: 's' },
          { v: '累计毛利额', t: 's' },
          { v: '渠道毛利率', t: 's' },
          { v: '健康度评价', t: 's' },
        ],
        [
          { v: '天猫旗舰店', t: 's' },
          { f: 'COUNTIF(订单明细!B:B, A2)', v: 2, t: 'n' },
          { f: 'SUMIFS(订单明细!G:G, 订单明细!B:B, A2)', v: 6873, t: 'n' },
          { f: 'SUMIFS(订单明细!I:I, 订单明细!B:B, A2)', v: 2934.35, t: 'n' },
          { f: 'IFERROR(ROUND(D2/C2, 4), 0)', v: 0.4269, t: 'n' },
          { f: 'IF(E2>=参数配置!$B$4, "毛利达标", "需优化成本")', v: '毛利达标', t: 's' },
        ],
        [
          { v: '抖音直播间', t: 's' },
          { f: 'COUNTIF(订单明细!B:B, A3)', v: 1, t: 'n' },
          { f: 'SUMIFS(订单明细!G:G, 订单明细!B:B, A3)', v: 7475, t: 'n' },
          { f: 'SUMIFS(订单明细!I:I, 订单明细!B:B, A3)', v: 2968.25, t: 'n' },
          { f: 'IFERROR(ROUND(D3/C3, 4), 0)', v: 0.3971, t: 'n' },
          { f: 'IF(E3>=参数配置!$B$4, "毛利达标", "需优化成本")', v: '毛利达标', t: 's' },
        ],
        [
          { v: '京东自营', t: 's' },
          { f: 'COUNTIF(订单明细!B:B, A4)', v: 1, t: 'n' },
          { f: 'SUMIFS(订单明细!G:G, 订单明细!B:B, A4)', v: 6462, t: 'n' },
          { f: 'SUMIFS(订单明细!I:I, 订单明细!B:B, A4)', v: 2890.9, t: 'n' },
          { f: 'IFERROR(ROUND(D4/C4, 4), 0)', v: 0.4474, t: 'n' },
          { f: 'IF(E4>=参数配置!$B$4, "毛利达标", "需优化成本")', v: '毛利达标', t: 's' },
        ],
        [
          { v: '拼多多旗舰店', t: 's' },
          { f: 'COUNTIF(订单明细!B:B, A5)', v: 1, t: 'n' },
          { f: 'SUMIFS(订单明细!G:G, 订单明细!B:B, A5)', v: 5070, t: 'n' },
          { f: 'SUMIFS(订单明细!I:I, 订单明细!B:B, A5)', v: 2048.5, t: 'n' },
          { f: 'IFERROR(ROUND(D5/C5, 4), 0)', v: 0.404, t: 'n' },
          { f: 'IF(E5>=参数配置!$B$4, "毛利达标", "需优化成本")', v: '毛利达标', t: 's' },
        ],
      ],
    },
    {
      name: '经营看板',
      freezePane: { rowSplit: 1, colSplit: 0 },
      rows: [
        [{ v: '核心经营指标', t: 's' }, { v: '实时数值', t: 's' }, { v: '指标说明', t: 's' }],
        [{ v: '总销售额（元）', t: 's' }, { f: 'SUM(渠道汇总!C2:C5)', v: 25880, t: 'n' }, { v: '全部渠道订单金额总和', t: 's' }],
        [{ v: '总毛利额（元）', t: 's' }, { f: 'SUM(渠道汇总!D2:D5)', v: 10842, t: 'n' }, { v: '扣除商品成本及平台物流费后的净毛利', t: 's' }],
        [{ v: '整体综合毛利率', t: 's' }, { f: 'IFERROR(ROUND(B3/B2, 4), 0)', v: 0.4189, t: 'n' }, { v: '总毛利额 / 总销售额', t: 's' }],
        [{ v: '总成交笔数', t: 's' }, { f: 'SUM(渠道汇总!B2:B5)', v: 5, t: 'n' }, { v: '有效订单数', t: 's' }],
      ],
    },
  ];

  return buildWorkbookAnalysisFromGrids({
    name,
    sourceType: 'generated',
    sheetGrids: grids,
  });
}

function buildSalesCommissionWorkbook(name: string): WorkbookAnalysis {
  const grids: SheetRawGrid[] = [
    {
      name: '提成参数配置',
      freezePane: { rowSplit: 1, colSplit: 0 },
      rows: [
        [{ v: '档位名称', t: 's' }, { v: '业绩门槛（元）', t: 's' }, { v: '提成比例', t: 's' }],
        [{ v: '一档（精英）', t: 's' }, { v: 100000, t: 'n' }, { v: 0.08, t: 'n' }],
        [{ v: '二档（达标）', t: 's' }, { v: 50000, t: 'n' }, { v: 0.05, t: 'n' }],
        [{ v: '基础档', t: 's' }, { v: 0, t: 'n' }, { v: 0.03, t: 'n' }],
      ],
    },
    {
      name: '签约明细',
      freezePane: { rowSplit: 1, colSplit: 0 },
      rows: [
        [{ v: '签约日期', t: 's' }, { v: '销售姓名', t: 's' }, { v: '客户名称', t: 's' }, { v: '合同金额', t: 's' }, { v: '已回款金额', t: 's' }],
        [{ v: '2026-12-01', t: 's' }, { v: '张伟', t: 's' }, { v: '星辰科技', t: 's' }, { v: 68000, t: 'n' }, { v: 68000, t: 'n' }],
        [{ v: '2026-12-03', t: 's' }, { v: '李敏', t: 's' }, { v: '蓝海物流', t: 's' }, { v: 120000, t: 'n' }, { v: 96000, t: 'n' }],
        [{ v: '2026-12-05', t: 's' }, { v: '张伟', t: 's' }, { v: '智联制造', t: 's' }, { v: 45000, t: 'n' }, { v: 45000, t: 'n' }],
        [{ v: '2026-12-08', t: 's' }, { v: '陈磊', t: 's' }, { v: '云峰医疗', t: 's' }, { v: 38000, t: 'n' }, { v: 38000, t: 'n' }],
      ],
    },
    {
      name: '业绩提成汇总',
      freezePane: { rowSplit: 1, colSplit: 0 },
      rows: [
        [{ v: '销售姓名', t: 's' }, { v: '签约单数', t: 's' }, { v: '累计回款额', t: 's' }, { v: '适用提成率', t: 's' }, { v: '应发提成（元）', t: 's' }],
        [
          { v: '张伟', t: 's' },
          { f: 'COUNTIF(签约明细!B:B, A2)', v: 2, t: 'n' },
          { f: 'SUMIFS(签约明细!E:E, 签约明细!B:B, A2)', v: 113000, t: 'n' },
          { f: 'IFS(C2>=提成参数配置!$B$2, 提成参数配置!$C$2, C2>=提成参数配置!$B$3, 提成参数配置!$C$3, TRUE, 提成参数配置!$C$4)', v: 0.08, t: 'n' },
          { f: 'ROUND(C2*D2, 2)', v: 9040, t: 'n' },
        ],
        [
          { v: '李敏', t: 's' },
          { f: 'COUNTIF(签约明细!B:B, A3)', v: 1, t: 'n' },
          { f: 'SUMIFS(签约明细!E:E, 签约明细!B:B, A3)', v: 96000, t: 'n' },
          { f: 'IFS(C3>=提成参数配置!$B$2, 提成参数配置!$C$2, C3>=提成参数配置!$B$3, 提成参数配置!$C$3, TRUE, 提成参数配置!$C$4)', v: 0.05, t: 'n' },
          { f: 'ROUND(C3*D3, 2)', v: 4800, t: 'n' },
        ],
        [
          { v: '陈磊', t: 's' },
          { f: 'COUNTIF(签约明细!B:B, A4)', v: 1, t: 'n' },
          { f: 'SUMIFS(签约明细!E:E, 签约明细!B:B, A4)', v: 38000, t: 'n' },
          { f: 'IFS(C4>=提成参数配置!$B$2, 提成参数配置!$C$2, C4>=提成参数配置!$B$3, 提成参数配置!$C$3, TRUE, 提成参数配置!$C$4)', v: 0.03, t: 'n' },
          { f: 'ROUND(C4*D4, 2)', v: 1140, t: 'n' },
        ],
      ],
    },
    {
      name: '销售看板',
      rows: [
        [{ v: '团队核心指标', t: 's' }, { v: '汇总值', t: 's' }],
        [{ v: '团队总回款额', t: 's' }, { f: 'SUM(业绩提成汇总!C2:C4)', v: 247000, t: 'n' }],
        [{ v: '团队总应发提成', t: 's' }, { f: 'SUM(业绩提成汇总!E2:E4)', v: 14980, t: 'n' }],
        [{ v: '综合提成费率', t: 's' }, { f: 'IFERROR(ROUND(B3/B2, 4), 0)', v: 0.0606, t: 'n' }],
      ],
    },
  ];
  return buildWorkbookAnalysisFromGrids({ name, sourceType: 'generated', sheetGrids: grids });
}

function buildHrPayrollWorkbook(name: string): WorkbookAnalysis {
  const grids: SheetRawGrid[] = [
    {
      name: '社保参数配置',
      rows: [
        [{ v: '项目', t: 's' }, { v: '个人扣缴比例', t: 's' }],
        [{ v: '养老+医疗+失业个人合计', t: 's' }, { v: 0.105, t: 'n' }],
        [{ v: '住房公积金个人比例', t: 's' }, { v: 0.07, t: 'n' }],
        [{ v: '月度计薪标准天数', t: 's' }, { v: 21.75, t: 'n' }],
      ],
    },
    {
      name: '考勤与薪资明细',
      freezePane: { rowSplit: 1, colSplit: 0 },
      rows: [
        [
          { v: '工号', t: 's' },
          { v: '姓名', t: 's' },
          { v: '部门', t: 's' },
          { v: '基本工资', t: 's' },
          { v: '绩效奖金', t: 's' },
          { v: '缺勤天数', t: 's' },
          { v: '缺勤扣款', t: 's' },
          { v: '应发工资', t: 's' },
          { v: '五险一金个人扣款', t: 's' },
          { v: '实发工资', t: 's' },
        ],
        [
          { v: 'E001', t: 's' },
          { v: '林雪', t: 's' },
          { v: '产品部', t: 's' },
          { v: 18000, t: 'n' },
          { v: 3000, t: 'n' },
          { v: 0, t: 'n' },
          { f: 'ROUND(D2/社保参数配置!$B$4*F2, 2)', v: 0, t: 'n' },
          { f: 'D2+E2-G2', v: 21000, t: 'n' },
          { f: 'ROUND(D2*(社保参数配置!$B$2+社保参数配置!$B$3), 2)', v: 3150, t: 'n' },
          { f: 'H2-I2', v: 17850, t: 'n' },
        ],
        [
          { v: 'E002', t: 's' },
          { v: '周涛', t: 's' },
          { v: '研发部', t: 's' },
          { v: 22000, t: 'n' },
          { v: 4000, t: 'n' },
          { v: 1, t: 'n' },
          { f: 'ROUND(D3/社保参数配置!$B$4*F3, 2)', v: 1011.49, t: 'n' },
          { f: 'D3+E3-G3', v: 24988.51, t: 'n' },
          { f: 'ROUND(D3*(社保参数配置!$B$2+社保参数配置!$B$3), 2)', v: 3850, t: 'n' },
          { f: 'H3-I3', v: 21138.51, t: 'n' },
        ],
      ],
    },
    {
      name: '部门人力成本汇总',
      rows: [
        [{ v: '部门', t: 's' }, { v: '人数', t: 's' }, { v: '部门应发总额', t: 's' }, { v: '部门实发总额', t: 's' }],
        [
          { v: '产品部', t: 's' },
          { f: 'COUNTIF(考勤与薪资明细!C:C, A2)', v: 1, t: 'n' },
          { f: 'SUMIFS(考勤与薪资明细!H:H, 考勤与薪资明细!C:C, A2)', v: 21000, t: 'n' },
          { f: 'SUMIFS(考勤与薪资明细!J:J, 考勤与薪资明细!C:C, A2)', v: 17850, t: 'n' },
        ],
        [
          { v: '研发部', t: 's' },
          { f: 'COUNTIF(考勤与薪资明细!C:C, A3)', v: 1, t: 'n' },
          { f: 'SUMIFS(考勤与薪资明细!H:H, 考勤与薪资明细!C:C, A3)', v: 24988.51, t: 'n' },
          { f: 'SUMIFS(考勤与薪资明细!J:J, 考勤与薪资明细!C:C, A3)', v: 21138.51, t: 'n' },
        ],
      ],
    },
  ];
  return buildWorkbookAnalysisFromGrids({ name, sourceType: 'generated', sheetGrids: grids });
}

function buildInventoryWorkbook(name: string): WorkbookAnalysis {
  const grids: SheetRawGrid[] = [
    {
      name: 'SKU主档与安全库存',
      freezePane: { rowSplit: 1, colSplit: 0 },
      rows: [
        [{ v: 'SKU编码', t: 's' }, { v: '商品名称', t: 's' }, { v: '期初库存', t: 's' }, { v: '安全库存线', t: 's' }],
        [{ v: 'SKU-101', t: 's' }, { v: '蓝牙机械键盘', t: 's' }, { v: 120, t: 'n' }, { v: 50, t: 'n' }],
        [{ v: 'SKU-102', t: 's' }, { v: '人体工学鼠标', t: 's' }, { v: 80, t: 'n' }, { v: 40, t: 'n' }],
      ],
    },
    {
      name: '出入库流水',
      freezePane: { rowSplit: 1, colSplit: 0 },
      rows: [
        [{ v: '日期', t: 's' }, { v: 'SKU编码', t: 's' }, { v: '类型', t: 's' }, { v: '数量', t: 's' }],
        [{ v: '2026-12-01', t: 's' }, { v: 'SKU-101', t: 's' }, { v: '入库', t: 's' }, { v: 60, t: 'n' }],
        [{ v: '2026-12-02', t: 's' }, { v: 'SKU-101', t: 's' }, { v: '出库', t: 's' }, { v: 95, t: 'n' }],
        [{ v: '2026-12-03', t: 's' }, { v: 'SKU-102', t: 's' }, { v: '出库', t: 's' }, { v: 55, t: 'n' }],
      ],
    },
    {
      name: '实时库存看板',
      rows: [
        [{ v: 'SKU编码', t: 's' }, { v: '商品名称', t: 's' }, { v: '累计入库', t: 's' }, { v: '累计出库', t: 's' }, { v: '当前结存', t: 's' }, { v: '补货预警', t: 's' }],
        [
          { v: 'SKU-101', t: 's' },
          { f: 'VLOOKUP(A2, SKU主档与安全库存!$A:$D, 2, FALSE)', v: '蓝牙机械键盘', t: 's' },
          { f: 'SUMIFS(出入库流水!D:D, 出入库流水!B:B, A2, 出入库流水!C:C, "入库")', v: 60, t: 'n' },
          { f: 'SUMIFS(出入库流水!D:D, 出入库流水!B:B, A2, 出入库流水!C:C, "出库")', v: 95, t: 'n' },
          { f: 'VLOOKUP(A2, SKU主档与安全库存!$A:$D, 3, FALSE)+C2-D2', v: 85, t: 'n' },
          { f: 'IF(E2<VLOOKUP(A2, SKU主档与安全库存!$A:$D, 4, FALSE), "需紧急补货", "库存充足")', v: '库存充足', t: 's' },
        ],
        [
          { v: 'SKU-102', t: 's' },
          { f: 'VLOOKUP(A3, SKU主档与安全库存!$A:$D, 2, FALSE)', v: '人体工学鼠标', t: 's' },
          { f: 'SUMIFS(出入库流水!D:D, 出入库流水!B:B, A3, 出入库流水!C:C, "入库")', v: 0, t: 'n' },
          { f: 'SUMIFS(出入库流水!D:D, 出入库流水!B:B, A3, 出入库流水!C:C, "出库")', v: 55, t: 'n' },
          { f: 'VLOOKUP(A3, SKU主档与安全库存!$A:$D, 3, FALSE)+C3-D3', v: 25, t: 'n' },
          { f: 'IF(E3<VLOOKUP(A3, SKU主档与安全库存!$A:$D, 4, FALSE), "需紧急补货", "库存充足")', v: '需紧急补货', t: 's' },
        ],
      ],
    },
  ];
  return buildWorkbookAnalysisFromGrids({ name, sourceType: 'generated', sheetGrids: grids });
}

function buildPersonalBudgetWorkbook(name: string): WorkbookAnalysis {
  const grids: SheetRawGrid[] = [
    {
      name: '月度预算配置',
      rows: [
        [{ v: '支出类别', t: 's' }, { v: '月度预算上限', t: 's' }],
        [{ v: '餐饮美食', t: 's' }, { v: 2500, t: 'n' }],
        [{ v: '交通出行', t: 's' }, { v: 800, t: 'n' }],
        [{ v: '居住物业', t: 's' }, { v: 4000, t: 'n' }],
      ],
    },
    {
      name: '每日记账流水',
      freezePane: { rowSplit: 1, colSplit: 0 },
      rows: [
        [{ v: '日期', t: 's' }, { v: '收支类型', t: 's' }, { v: '分类', t: 's' }, { v: '金额', t: 's' }, { v: '备注', t: 's' }],
        [{ v: '2026-12-01', t: 's' }, { v: '收入', t: 's' }, { v: '工资薪金', t: 's' }, { v: 16000, t: 'n' }, { v: '12月工资', t: 's' }],
        [{ v: '2026-12-02', t: 's' }, { v: '支出', t: 's' }, { v: '居住物业', t: 's' }, { v: 3800, t: 'n' }, { v: '房租水电', t: 's' }],
        [{ v: '2026-12-03', t: 's' }, { v: '支出', t: 's' }, { v: '餐饮美食', t: 's' }, { v: 320, t: 'n' }, { v: '超市采购', t: 's' }],
      ],
    },
    {
      name: '预算执行看板',
      rows: [
        [{ v: '支出类别', t: 's' }, { v: '预算上限', t: 's' }, { v: '已支出', t: 's' }, { v: '剩余预算', t: 's' }, { v: '执行状态', t: 's' }],
        [
          { v: '餐饮美食', t: 's' },
          { f: 'VLOOKUP(A2, 月度预算配置!$A:$B, 2, FALSE)', v: 2500, t: 'n' },
          { f: 'SUMIFS(每日记账流水!D:D, 每日记账流水!C:C, A2, 每日记账流水!B:B, "支出")', v: 320, t: 'n' },
          { f: 'B2-C2', v: 2180, t: 'n' },
          { f: 'IF(D2<0, "已超支", "预算内")', v: '预算内', t: 's' },
        ],
        [
          { v: '居住物业', t: 's' },
          { f: 'VLOOKUP(A3, 月度预算配置!$A:$B, 2, FALSE)', v: 4000, t: 'n' },
          { f: 'SUMIFS(每日记账流水!D:D, 每日记账流水!C:C, A3, 每日记账流水!B:B, "支出")', v: 3800, t: 'n' },
          { f: 'B3-C3', v: 200, t: 'n' },
          { f: 'IF(D3<0, "已超支", "预算内")', v: '预算内', t: 's' },
        ],
      ],
    },
  ];
  return buildWorkbookAnalysisFromGrids({ name, sourceType: 'generated', sheetGrids: grids });
}
