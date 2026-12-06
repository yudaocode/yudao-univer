import { allocateBaseFormulaTableName, generateRandomId, Tools } from '@univerjs/core';
import {
  type BaseFilterConjunction,
  type IBaseFilterRule,
  type IBaseGroupRule,
  type IBaseSortRule,
  type IBaseTable,
  type IBaseUnitData,
  UNIVER_BASE_SCHEMA,
  UNIVER_BASE_SCHEMA_VERSION,
} from '../types/base-data';

export function createSampleProjectBaseData(options?: {
  id?: string;
  name?: string;
}): IBaseUnitData {
  const unitId = options?.id || `base-${generateRandomId(6)}`;
  const unitName = options?.name || '企业研发项目与冲刺协同库';

  const projectsTable: IBaseTable = {
    id: 'tbl_projects',
    name: '研发项目与里程碑管理',
    description: '跟踪核心产品线立项预算、阶段里程碑与跨团队任务汇总',
    primaryFieldId: 'fld_proj_name',
    fieldOrder: [
      'fld_proj_name',
      'fld_proj_code',
      'fld_proj_stage',
      'fld_proj_tags',
      'fld_proj_lead',
      'fld_proj_priority',
      'fld_proj_budget',
      'fld_proj_progress',
      'fld_proj_start',
      'fld_proj_end',
      'fld_proj_tasks',
      'fld_proj_task_count',
      'fld_proj_total_hours',
      'fld_proj_unit_budget',
      'fld_proj_task_modules',
      'fld_proj_milestone_ok',
      'fld_proj_barcode',
      'fld_proj_url',
      'fld_proj_action',
      'fld_proj_created',
      'fld_proj_updated',
    ],
    fields: {
      fld_proj_name: {
        id: 'fld_proj_name',
        name: '项目名称',
        type: 'text',
        isPrimary: true,
        width: 220,
        required: true,
      },
      fld_proj_code: {
        id: 'fld_proj_code',
        name: '立项序号',
        type: 'autoNumber',
        width: 96,
      },
      fld_proj_stage: {
        id: 'fld_proj_stage',
        name: '阶段状态',
        type: 'singleSelect',
        width: 130,
        config: {
          options: [
            { id: 'opt_stage_plan', name: '立项评审', color: '#64748b' },
            { id: 'opt_stage_dev', name: '研发推进', color: '#2563eb' },
            { id: 'opt_stage_qa', name: '联调测试', color: '#d97706' },
            { id: 'opt_stage_live', name: '已上线', color: '#059669' },
            { id: 'opt_stage_risk', name: '风险关注', color: '#dc2626' },
          ],
        },
      },
      fld_proj_tags: {
        id: 'fld_proj_tags',
        name: '技术域标签',
        type: 'multiSelect',
        width: 180,
        config: {
          options: [
            { id: 'tag_core', name: '核心底座', color: '#2563eb' },
            { id: 'tag_ai', name: '智能引擎', color: '#7c3aed' },
            { id: 'tag_sec', name: '安全合规', color: '#059669' },
            { id: 'tag_cloud', name: '云原生部署', color: '#0891b2' },
          ],
        },
      },
      fld_proj_lead: {
        id: 'fld_proj_lead',
        name: '项目负责人',
        type: 'person',
        width: 140,
      },
      fld_proj_priority: {
        id: 'fld_proj_priority',
        name: '战略星级',
        type: 'rating',
        width: 120,
        config: { maxRating: 5 },
      },
      fld_proj_budget: {
        id: 'fld_proj_budget',
        name: '立项预算',
        type: 'currency',
        width: 140,
        config: { currencySymbol: '¥', precision: 2 },
      },
      fld_proj_progress: {
        id: 'fld_proj_progress',
        name: '里程碑达成率',
        type: 'percent',
        width: 130,
        config: { precision: 0 },
      },
      fld_proj_start: {
        id: 'fld_proj_start',
        name: '计划启动日',
        type: 'date',
        width: 130,
        config: { dateFormat: 'YYYY-MM-DD' },
      },
      fld_proj_end: {
        id: 'fld_proj_end',
        name: '计划上线日',
        type: 'date',
        width: 130,
        config: { dateFormat: 'YYYY-MM-DD' },
      },
      fld_proj_tasks: {
        id: 'fld_proj_tasks',
        name: '关联冲刺任务',
        type: 'link',
        width: 210,
        config: {
          linkedTableId: 'tbl_tasks',
          symmetricFieldId: 'fld_task_project',
          allowMultiple: true,
        },
      },
      fld_proj_task_count: {
        id: 'fld_proj_task_count',
        name: '任务总数',
        type: 'count',
        width: 105,
        config: { linkFieldId: 'fld_proj_tasks' },
      },
      fld_proj_total_hours: {
        id: 'fld_proj_total_hours',
        name: '累计工时汇总',
        type: 'rollup',
        width: 135,
        config: {
          linkFieldId: 'fld_proj_tasks',
          lookupFieldId: 'fld_task_hours',
          rollupFunction: 'sum',
          precision: 1,
        },
      },
      fld_proj_unit_budget: {
        id: 'fld_proj_unit_budget',
        name: '单工时预算产出',
        type: 'formula',
        width: 145,
        config: {
          formula: 'ROUND({立项预算} / IF({累计工时汇总} > 0, {累计工时汇总}, 1), 2)',
          precision: 2,
        },
      },
      fld_proj_task_modules: {
        id: 'fld_proj_task_modules',
        name: '关联任务状态透视',
        type: 'lookup',
        width: 180,
        config: {
          linkFieldId: 'fld_proj_tasks',
          lookupFieldId: 'fld_task_status',
        },
      },
      fld_proj_milestone_ok: {
        id: 'fld_proj_milestone_ok',
        name: '评审通过',
        type: 'checkbox',
        width: 96,
      },
      fld_proj_barcode: {
        id: 'fld_proj_barcode',
        name: '资产归档条码',
        type: 'barcode',
        width: 155,
        config: { barcodeFormat: 'CODE128' },
      },
      fld_proj_url: {
        id: 'fld_proj_url',
        name: '架构文档链接',
        type: 'url',
        width: 180,
      },
      fld_proj_action: {
        id: 'fld_proj_action',
        name: '流水线触发',
        type: 'button',
        width: 120,
        config: {
          buttonLabel: '同步进度',
          buttonStyle: 'primary',
          buttonActionType: 'toast',
        },
      },
      fld_proj_created: {
        id: 'fld_proj_created',
        name: '创建时间',
        type: 'createdTime',
        width: 150,
      },
      fld_proj_updated: {
        id: 'fld_proj_updated',
        name: '最后更新时间',
        type: 'lastModifiedTime',
        width: 150,
      },
    },
    recordOrder: ['rec_proj_1', 'rec_proj_2', 'rec_proj_3'],
    records: {
      rec_proj_1: {
        id: 'rec_proj_1',
        autoNumber: 1,
        createdTime: '2026-03-01 09:00',
        lastModifiedTime: '2026-03-18 14:30',
        createdBy: '林知远',
        lastModifiedBy: '林知远',
        cells: {
          fld_proj_name: '多维关系表计算引擎 V2',
          fld_proj_stage: '研发推进',
          fld_proj_tags: ['核心底座', '智能引擎'],
          fld_proj_lead: [{ id: 'usr_1', name: '林知远', department: '基础架构组', avatarColor: '#2563eb' }],
          fld_proj_priority: 5,
          fld_proj_budget: 480000,
          fld_proj_progress: 72,
          fld_proj_start: '2026-03-01',
          fld_proj_end: '2026-03-28',
          fld_proj_tasks: ['rec_task_1', 'rec_task_2', 'rec_task_3'],
          fld_proj_milestone_ok: true,
          fld_proj_barcode: 'PRJ-2026-001',
          fld_proj_url: 'https://docs.example.com/bases-engine-v2',
        },
      },
      rec_proj_2: {
        id: 'rec_proj_2',
        autoNumber: 2,
        createdTime: '2026-03-03 10:20',
        lastModifiedTime: '2026-03-19 11:15',
        createdBy: '苏瑾言',
        lastModifiedBy: '苏瑾言',
        cells: {
          fld_proj_name: '企业级数据门户与可视化大屏',
          fld_proj_stage: '联调测试',
          fld_proj_tags: ['云原生部署', '智能引擎'],
          fld_proj_lead: [{ id: 'usr_2', name: '苏瑾言', department: '体验工程组', avatarColor: '#7c3aed' }],
          fld_proj_priority: 4,
          fld_proj_budget: 320000,
          fld_proj_progress: 85,
          fld_proj_start: '2026-03-05',
          fld_proj_end: '2026-03-25',
          fld_proj_tasks: ['rec_task_4'],
          fld_proj_milestone_ok: true,
          fld_proj_barcode: 'PRJ-2026-002',
          fld_proj_url: 'https://docs.example.com/portal-dashboard',
        },
      },
      rec_proj_3: {
        id: 'rec_proj_3',
        autoNumber: 3,
        createdTime: '2026-03-08 15:00',
        lastModifiedTime: '2026-03-20 17:45',
        createdBy: '周怀瑾',
        lastModifiedBy: '周怀瑾',
        cells: {
          fld_proj_name: '细粒度权限审计与自动化流',
          fld_proj_stage: '已上线',
          fld_proj_tags: ['安全合规', '核心底座'],
          fld_proj_lead: [{ id: 'usr_3', name: '周怀瑾', department: '安全平台组', avatarColor: '#059669' }],
          fld_proj_priority: 5,
          fld_proj_budget: 260000,
          fld_proj_progress: 100,
          fld_proj_start: '2026-02-20',
          fld_proj_end: '2026-03-15',
          fld_proj_tasks: ['rec_task_5'],
          fld_proj_milestone_ok: true,
          fld_proj_barcode: 'PRJ-2026-003',
          fld_proj_url: 'https://docs.example.com/security-audit',
        },
      },
    },
    viewOrder: ['vw_proj_grid', 'vw_proj_kanban', 'vw_proj_gantt', 'vw_proj_gallery'],
    views: {
      vw_proj_grid: {
        id: 'vw_proj_grid',
        name: '全部项目台账',
        type: 'grid',
        colorRules: [
          {
            id: 'clr_proj_live',
            fieldId: 'fld_proj_stage',
            operator: 'is',
            value: '已上线',
            color: '#ecfdf5',
            label: '已上线高亮',
          },
        ],
        summaryConfig: {
          fld_proj_name: 'count',
          fld_proj_budget: 'sum',
          fld_proj_progress: 'avg',
          fld_proj_total_hours: 'sum',
        },
      },
      vw_proj_kanban: {
        id: 'vw_proj_kanban',
        name: '阶段看板',
        type: 'kanban',
        kanbanGroupFieldId: 'fld_proj_stage',
        kanbanSumFieldId: 'fld_proj_budget',
      },
      vw_proj_gantt: {
        id: 'vw_proj_gantt',
        name: '里程碑甘特图',
        type: 'gantt',
        ganttStartDateFieldId: 'fld_proj_start',
        ganttEndDateFieldId: 'fld_proj_end',
        ganttProgressFieldId: 'fld_proj_progress',
        ganttZoom: 'day',
      },
      vw_proj_gallery: {
        id: 'vw_proj_gallery',
        name: '项目画廊',
        type: 'gallery',
      },
    },
    activeViewId: 'vw_proj_grid',
    nextAutoNumber: 4,
  };

  const tasksTable: IBaseTable = {
    id: 'tbl_tasks',
    name: '冲刺任务明细',
    description: '管理研发迭代任务排期、前后置依赖关系、工时核算与表单收集',
    primaryFieldId: 'fld_task_title',
    fieldOrder: [
      'fld_task_title',
      'fld_task_no',
      'fld_task_status',
      'fld_task_module',
      'fld_task_assignee',
      'fld_task_project',
      'fld_task_proj_stage',
      'fld_task_start',
      'fld_task_end',
      'fld_task_duration',
      'fld_task_deps',
      'fld_task_progress',
      'fld_task_hours',
      'fld_task_rate',
      'fld_task_cost',
      'fld_task_eval',
      'fld_task_rating',
      'fld_task_verified',
      'fld_task_email',
      'fld_task_phone',
      'fld_task_attachment',
      'fld_task_barcode',
      'fld_task_created_by',
      'fld_task_modified_by',
    ],
    fields: {
      fld_task_title: {
        id: 'fld_task_title',
        name: '任务标题',
        type: 'text',
        isPrimary: true,
        width: 230,
        required: true,
      },
      fld_task_no: {
        id: 'fld_task_no',
        name: '任务编号',
        type: 'autoNumber',
        width: 92,
      },
      fld_task_status: {
        id: 'fld_task_status',
        name: '任务状态',
        type: 'singleSelect',
        width: 125,
        required: true,
        config: {
          options: [
            { id: 'st_todo', name: '待排期', color: '#64748b' },
            { id: 'st_doing', name: '进行中', color: '#2563eb' },
            { id: 'st_review', name: '代码评审', color: '#d97706' },
            { id: 'st_done', name: '已完成', color: '#059669' },
            { id: 'st_blocked', name: '阻塞挂起', color: '#dc2626' },
          ],
        },
      },
      fld_task_module: {
        id: 'fld_task_module',
        name: '所属模块',
        type: 'multiSelect',
        width: 165,
        config: {
          options: [
            { id: 'mod_engine', name: '公式计算内核', color: '#2563eb' },
            { id: 'mod_views', name: '多维视图渲染', color: '#7c3aed' },
            { id: 'mod_io', name: '数据导入导出', color: '#0891b2' },
            { id: 'mod_qa', name: '自动化验证', color: '#059669' },
          ],
        },
      },
      fld_task_assignee: {
        id: 'fld_task_assignee',
        name: '执行人',
        type: 'person',
        width: 130,
      },
      fld_task_project: {
        id: 'fld_task_project',
        name: '所属项目',
        type: 'link',
        width: 195,
        config: {
          linkedTableId: 'tbl_projects',
          symmetricFieldId: 'fld_proj_tasks',
          allowMultiple: false,
        },
      },
      fld_task_proj_stage: {
        id: 'fld_task_proj_stage',
        name: '项目阶段透视',
        type: 'lookup',
        width: 135,
        config: {
          linkFieldId: 'fld_task_project',
          lookupFieldId: 'fld_proj_stage',
        },
      },
      fld_task_start: {
        id: 'fld_task_start',
        name: '开始日期',
        type: 'date',
        width: 125,
        config: { dateFormat: 'YYYY-MM-DD' },
      },
      fld_task_end: {
        id: 'fld_task_end',
        name: '截止日期',
        type: 'date',
        width: 125,
        config: { dateFormat: 'YYYY-MM-DD' },
      },
      fld_task_duration: {
        id: 'fld_task_duration',
        name: '预估耗时',
        type: 'duration',
        width: 105,
        config: { durationFormat: 'h:mm' },
      },
      fld_task_deps: {
        id: 'fld_task_deps',
        name: '前置依赖任务',
        type: 'link',
        width: 190,
        config: {
          linkedTableId: 'tbl_tasks',
          allowMultiple: true,
        },
      },
      fld_task_progress: {
        id: 'fld_task_progress',
        name: '完成进度',
        type: 'percent',
        width: 110,
        config: { precision: 0 },
      },
      fld_task_hours: {
        id: 'fld_task_hours',
        name: '预估工时',
        type: 'number',
        width: 105,
        config: { precision: 1 },
      },
      fld_task_rate: {
        id: 'fld_task_rate',
        name: '单价成本',
        type: 'currency',
        width: 120,
        config: { currencySymbol: '¥', precision: 0 },
      },
      fld_task_cost: {
        id: 'fld_task_cost',
        name: '核算研发费用',
        type: 'formula',
        width: 135,
        config: {
          formula: '{单价成本} * {预估工时}',
          precision: 2,
        },
      },
      fld_task_eval: {
        id: 'fld_task_eval',
        name: '交付评定',
        type: 'formula',
        width: 115,
        config: {
          formula: 'IF({任务状态} = "已完成", "达标", "进行中")',
        },
      },
      fld_task_rating: {
        id: 'fld_task_rating',
        name: '复杂度星级',
        type: 'rating',
        width: 120,
        config: { maxRating: 5 },
      },
      fld_task_verified: {
        id: 'fld_task_verified',
        name: '质量验收',
        type: 'checkbox',
        width: 96,
      },
      fld_task_email: {
        id: 'fld_task_email',
        name: '协作邮箱',
        type: 'email',
        width: 175,
      },
      fld_task_phone: {
        id: 'fld_task_phone',
        name: '值班电话',
        type: 'phone',
        width: 135,
      },
      fld_task_attachment: {
        id: 'fld_task_attachment',
        name: '交付物附件',
        type: 'attachment',
        width: 175,
      },
      fld_task_barcode: {
        id: 'fld_task_barcode',
        name: '工单追踪码',
        type: 'barcode',
        width: 150,
        config: { barcodeFormat: 'CODE128' },
      },
      fld_task_created_by: {
        id: 'fld_task_created_by',
        name: '创建人',
        type: 'createdBy',
        width: 110,
      },
      fld_task_modified_by: {
        id: 'fld_task_modified_by',
        name: '最后修改人',
        type: 'lastModifiedBy',
        width: 110,
      },
    },
    recordOrder: ['rec_task_1', 'rec_task_2', 'rec_task_3', 'rec_task_4', 'rec_task_5'],
    records: {
      rec_task_1: {
        id: 'rec_task_1',
        autoNumber: 1,
        createdTime: '2026-03-02 09:30',
        lastModifiedTime: '2026-03-10 18:00',
        createdBy: '林知远',
        lastModifiedBy: '林知远',
        cells: {
          fld_task_title: '双向关联字段与汇总透视内核',
          fld_task_status: '已完成',
          fld_task_module: ['公式计算内核'],
          fld_task_assignee: [{ id: 'usr_1', name: '林知远', avatarColor: '#2563eb' }],
          fld_task_project: ['rec_proj_1'],
          fld_task_start: '2026-03-02',
          fld_task_end: '2026-03-08',
          fld_task_duration: 57600,
          fld_task_deps: [],
          fld_task_progress: 100,
          fld_task_hours: 32,
          fld_task_rate: 450,
          fld_task_rating: 5,
          fld_task_verified: true,
          fld_task_email: 'zhiyuan.lin@example.com',
          fld_task_phone: '138-0013-8001',
          fld_task_attachment: [{ id: 'att_1', name: '关系模型架构设计.pdf', size: 428000 }],
          fld_task_barcode: 'TSK-2026-101',
        },
      },
      rec_task_2: {
        id: 'rec_task_2',
        autoNumber: 2,
        createdTime: '2026-03-08 10:00',
        lastModifiedTime: '2026-03-16 19:20',
        createdBy: '陈嘉树',
        lastModifiedBy: '陈嘉树',
        cells: {
          fld_task_title: '甘特图依赖连线与看板拖拽交互',
          fld_task_status: '进行中',
          fld_task_module: ['多维视图渲染'],
          fld_task_assignee: [{ id: 'usr_4', name: '陈嘉树', avatarColor: '#d97706' }],
          fld_task_project: ['rec_proj_1'],
          fld_task_start: '2026-03-09',
          fld_task_end: '2026-03-18',
          fld_task_duration: 86400,
          fld_task_deps: ['rec_task_1'],
          fld_task_progress: 75,
          fld_task_hours: 40,
          fld_task_rate: 420,
          fld_task_rating: 4,
          fld_task_verified: false,
          fld_task_email: 'jiashu.chen@example.com',
          fld_task_phone: '138-0013-8002',
          fld_task_attachment: [{ id: 'att_2', name: '视图交互走查清单.xlsx', size: 128000 }],
          fld_task_barcode: 'TSK-2026-102',
        },
      },
      rec_task_3: {
        id: 'rec_task_3',
        autoNumber: 3,
        createdTime: '2026-03-15 11:00',
        lastModifiedTime: '2026-03-19 16:00',
        createdBy: '林知远',
        lastModifiedBy: '林知远',
        cells: {
          fld_task_title: '核心引擎架构冻结里程碑',
          fld_task_status: '代码评审',
          fld_task_module: ['公式计算内核', '自动化验证'],
          fld_task_assignee: [{ id: 'usr_1', name: '林知远', avatarColor: '#2563eb' }],
          fld_task_project: ['rec_proj_1'],
          fld_task_start: '2026-03-20',
          fld_task_end: '2026-03-20',
          fld_task_duration: 14400,
          fld_task_deps: ['rec_task_2'],
          fld_task_progress: 90,
          fld_task_hours: 12,
          fld_task_rate: 450,
          fld_task_rating: 5,
          fld_task_verified: false,
          fld_task_email: 'zhiyuan.lin@example.com',
          fld_task_phone: '138-0013-8001',
          fld_task_attachment: [],
          fld_task_barcode: 'TSK-2026-103',
        },
      },
      rec_task_4: {
        id: 'rec_task_4',
        autoNumber: 4,
        createdTime: '2026-03-06 14:00',
        lastModifiedTime: '2026-03-18 15:10',
        createdBy: '苏瑾言',
        lastModifiedBy: '苏瑾言',
        cells: {
          fld_task_title: '多图表实时统计仪表盘组件',
          fld_task_status: '进行中',
          fld_task_module: ['多维视图渲染', '数据导入导出'],
          fld_task_assignee: [{ id: 'usr_2', name: '苏瑾言', avatarColor: '#7c3aed' }],
          fld_task_project: ['rec_proj_2'],
          fld_task_start: '2026-03-12',
          fld_task_end: '2026-03-24',
          fld_task_duration: 64800,
          fld_task_deps: ['rec_task_1'],
          fld_task_progress: 80,
          fld_task_hours: 28,
          fld_task_rate: 430,
          fld_task_rating: 4,
          fld_task_verified: false,
          fld_task_email: 'jinyan.su@example.com',
          fld_task_phone: '138-0013-8003',
          fld_task_attachment: [{ id: 'att_3', name: '仪表盘视觉规范.png', size: 256000 }],
          fld_task_barcode: 'TSK-2026-104',
        },
      },
      rec_task_5: {
        id: 'rec_task_5',
        autoNumber: 5,
        createdTime: '2026-02-22 09:15',
        lastModifiedTime: '2026-03-14 17:30',
        createdBy: '周怀瑾',
        lastModifiedBy: '周怀瑾',
        cells: {
          fld_task_title: '多工作表 XLSX 与 CSV 双向编解码器',
          fld_task_status: '已完成',
          fld_task_module: ['数据导入导出', '自动化验证'],
          fld_task_assignee: [{ id: 'usr_3', name: '周怀瑾', avatarColor: '#059669' }],
          fld_task_project: ['rec_proj_3'],
          fld_task_start: '2026-03-04',
          fld_task_end: '2026-03-14',
          fld_task_duration: 43200,
          fld_task_deps: [],
          fld_task_progress: 100,
          fld_task_hours: 24,
          fld_task_rate: 440,
          fld_task_rating: 5,
          fld_task_verified: true,
          fld_task_email: 'huaijin.zhou@example.com',
          fld_task_phone: '138-0013-8004',
          fld_task_attachment: [{ id: 'att_4', name: '编解码性能报告.md', size: 64000 }],
          fld_task_barcode: 'TSK-2026-105',
        },
      },
    },
    viewOrder: [
      'vw_task_grid',
      'vw_task_list',
      'vw_task_kanban',
      'vw_task_calendar',
      'vw_task_gallery',
      'vw_task_gantt',
      'vw_task_timeline',
      'vw_task_form',
      'vw_task_pivot',
    ],
    views: {
      vw_task_grid: {
        id: 'vw_task_grid',
        name: '表格视图',
        type: 'grid',
        colorRules: [
          {
            id: 'clr_task_done',
            fieldId: 'fld_task_status',
            operator: 'is',
            value: '已完成',
            color: '#ecfdf5',
            label: '已完成任务底色',
          },
        ],
        summaryConfig: {
          fld_task_title: 'count',
          fld_task_hours: 'sum',
          fld_task_cost: 'sum',
          fld_task_progress: 'avg',
        },
      },
      vw_task_list: {
        id: 'vw_task_list',
        name: '列表视图',
        type: 'list',
        listParentFieldId: 'fld_task_deps',
      },
      vw_task_kanban: {
        id: 'vw_task_kanban',
        name: '看板视图',
        type: 'kanban',
        kanbanGroupFieldId: 'fld_task_status',
        kanbanSumFieldId: 'fld_task_hours',
        cardVisibleFieldIds: [
          'fld_task_module',
          'fld_task_assignee',
          'fld_task_end',
          'fld_task_hours',
          'fld_task_rating',
        ],
      },
      vw_task_calendar: {
        id: 'vw_task_calendar',
        name: '日历视图',
        type: 'calendar',
        calendarDateFieldId: 'fld_task_end',
        calendarColorFieldId: 'fld_task_status',
      },
      vw_task_gallery: {
        id: 'vw_task_gallery',
        name: '画廊视图',
        type: 'gallery',
        cardVisibleFieldIds: [
          'fld_task_status',
          'fld_task_module',
          'fld_task_assignee',
          'fld_task_project',
          'fld_task_end',
          'fld_task_cost',
          'fld_task_rating',
        ],
      },
      vw_task_gantt: {
        id: 'vw_task_gantt',
        name: '甘特图',
        type: 'gantt',
        ganttStartDateFieldId: 'fld_task_start',
        ganttEndDateFieldId: 'fld_task_end',
        ganttProgressFieldId: 'fld_task_progress',
        ganttDependencyFieldId: 'fld_task_deps',
        ganttZoom: 'day',
      },
      vw_task_timeline: {
        id: 'vw_task_timeline',
        name: '时间轴',
        type: 'timeline',
        ganttStartDateFieldId: 'fld_task_start',
        ganttEndDateFieldId: 'fld_task_end',
        ganttProgressFieldId: 'fld_task_progress',
        ganttDependencyFieldId: 'fld_task_deps',
        ganttZoom: 'week',
      },
      vw_task_form: {
        id: 'vw_task_form',
        name: '表单收集',
        type: 'form',
        formConfig: {
          title: '研发冲刺需求与缺陷提报单',
          description: '请填写完整的任务标题、所属模块与计划交付时间，提交后将自动进入冲刺任务池。',
          submitButtonText: '提交冲刺任务',
          successMessage: '您的研发任务已成功录入多维数据表！',
          fields: [
            { fieldId: 'fld_task_title', visible: true, required: true, label: '需求/任务名称' },
            { fieldId: 'fld_task_status', visible: true, required: true, label: '初始状态' },
            { fieldId: 'fld_task_module', visible: true, required: false, label: '归属技术模块' },
            { fieldId: 'fld_task_start', visible: true, required: false, label: '期望启动日期' },
            { fieldId: 'fld_task_end', visible: true, required: true, label: '期望截止日期' },
            { fieldId: 'fld_task_hours', visible: true, required: false, label: '预估工时 (小时)' },
            { fieldId: 'fld_task_rating', visible: true, required: false, label: '紧急程度星级' },
            { fieldId: 'fld_task_email', visible: true, required: false, label: '提报人邮箱' },
          ],
        },
      },
      vw_task_pivot: {
        id: 'vw_task_pivot',
        name: '透视分析',
        type: 'pivot',
        pivotConfig: {
          rowFieldIds: ['fld_task_status'],
          columnFieldIds: ['fld_task_proj_stage'],
          valueSpecs: [
            {
              fieldId: 'fld_task_hours',
              aggregation: 'sum',
              label: '预估工时汇总',
              showValuesAs: 'normal',
            },
          ],
          displayMode: 'chart-and-table',
          chartType: 'column',
          showGrandTotals: true,
        },
      },
    },
    activeViewId: 'vw_task_grid',
    nextAutoNumber: 6,
    recordComments: {
      rec_task_1: [
        {
          id: 'cmt_sample_1',
          recordId: 'rec_task_1',
          tableId: 'tbl_tasks',
          author: '林知远',
          authorId: 'usr_1',
          text: '@苏瑾言 双向关联字段压测已全部通过，请协助复核仪表盘汇总口径。',
          mentions: ['苏瑾言'],
          resolved: false,
          createdAt: '2026-03-10 18:15:00',
          replies: [
            {
              id: 'rpl_sample_1',
              author: '苏瑾言',
              authorId: 'usr_2',
              text: '已复核一致，透视表与仪表盘数值完全对齐。',
              createdAt: '2026-03-10 18:42:00',
            },
          ],
        },
      ],
    },
  };

  const presetTimestamp = Date.UTC(2026, 2, 20, 9, 0, 0);
  return {
    schema: UNIVER_BASE_SCHEMA,
    schemaVersion: UNIVER_BASE_SCHEMA_VERSION,
    id: unitId,
    name: unitName,
    rev: 1,
    createdAt: presetTimestamp,
    updatedAt: presetTimestamp,
    activeTableId: 'tbl_tasks',
    activeViewId: 'vw_task_grid',
    activeDashboardId: 'dash_rd_overview',
    workspaceMode: 'table',
    tableOrder: ['tbl_projects', 'tbl_tasks'],
    tables: {
      tbl_projects: projectsTable,
      tbl_tasks: tasksTable,
    },
    dashboards: [
      {
        id: 'dash_rd_overview',
        name: '研发效能与预算全景看板',
        widgets: [
          {
            id: 'wdg_kpi_budget',
            title: '立项总预算规模',
            type: 'kpi',
            tableId: 'tbl_projects',
            valueFieldId: 'fld_proj_budget',
            aggregation: 'sum',
            color: '#2563eb',
            subtitle: '覆盖全量在研与已上线重点项目',
          },
          {
            id: 'wdg_kpi_hours',
            title: '冲刺累计投入工时',
            type: 'kpi',
            tableId: 'tbl_tasks',
            valueFieldId: 'fld_task_hours',
            aggregation: 'sum',
            color: '#059669',
            subtitle: '实时聚合各迭代任务预估工时',
          },
          {
            id: 'wdg_bar_status',
            title: '各状态任务工时分布',
            type: 'bar',
            tableId: 'tbl_tasks',
            groupByFieldId: 'fld_task_status',
            valueFieldId: 'fld_task_hours',
            aggregation: 'sum',
            color: '#2563eb',
          },
          {
            id: 'wdg_doughnut_module',
            title: '技术模块任务占比',
            type: 'doughnut',
            tableId: 'tbl_tasks',
            groupByFieldId: 'fld_task_module',
            aggregation: 'count',
          },
          {
            id: 'wdg_line_cost',
            title: '各项目立项预算对比趋势',
            type: 'line',
            tableId: 'tbl_projects',
            groupByFieldId: 'fld_proj_name',
            valueFieldId: 'fld_proj_budget',
            aggregation: 'sum',
            color: '#7c3aed',
          },
          {
            id: 'wdg_pie_stage',
            title: '项目阶段状态构成',
            type: 'pie',
            tableId: 'tbl_projects',
            groupByFieldId: 'fld_proj_stage',
            aggregation: 'count',
          },
        ],
      },
    ],
    automations: [
      {
        id: 'auto_mark_verified',
        name: '任务完成自动归档通知',
        tableId: 'tbl_tasks',
        enabled: true,
        trigger: 'fieldMatches',
        triggerFieldId: 'fld_task_status',
        triggerValue: '已完成',
        action: 'notify',
        actionConfig: { channel: '研发协同群' },
      },
    ],
    collaborators: [
      { id: 'usr_1', name: '林知远', email: 'zhiyuan.lin@example.com', department: '基础架构组', avatarColor: '#2563eb' },
      { id: 'usr_2', name: '苏瑾言', email: 'jinyan.su@example.com', department: '体验工程组', avatarColor: '#7c3aed' },
      { id: 'usr_3', name: '周怀瑾', email: 'huaijin.zhou@example.com', department: '安全平台组', avatarColor: '#059669' },
      { id: 'usr_4', name: '陈嘉树', email: 'jiashu.chen@example.com', department: '前端架构组', avatarColor: '#d97706' },
    ],
  };
}

export function createSampleCrmBaseData(options?: {
  id?: string;
  name?: string;
}): IBaseUnitData {
  const unitId = options?.id || `base-crm-${generateRandomId(6)}`;
  const unitName = options?.name || '政企客户与商机回款管理';

  const accountsTable: IBaseTable = {
    id: 'tbl_accounts',
    name: '重点客户档案',
    description: '管理政企核心客户行业分级、关联商机数量与累计签约总额',
    primaryFieldId: 'fld_acc_name',
    fieldOrder: [
      'fld_acc_name',
      'fld_acc_tier',
      'fld_acc_industry',
      'fld_acc_owner',
      'fld_acc_deals',
      'fld_acc_deal_count',
      'fld_acc_total_amount',
      'fld_acc_rating',
      'fld_acc_website',
    ],
    fields: {
      fld_acc_name: { id: 'fld_acc_name', name: '客户企业名称', type: 'text', isPrimary: true, width: 220 },
      fld_acc_tier: {
        id: 'fld_acc_tier',
        name: '客户等级',
        type: 'singleSelect',
        width: 120,
        config: {
          options: [
            { id: 'tier_ka', name: '战略KA', color: '#2563eb' },
            { id: 'tier_a', name: '重点A级', color: '#059669' },
            { id: 'tier_b', name: '成长B级', color: '#d97706' },
          ],
        },
      },
      fld_acc_industry: {
        id: 'fld_acc_industry',
        name: '所属行业',
        type: 'singleSelect',
        width: 130,
        config: {
          options: [
            { id: 'ind_fin', name: '智慧金融', color: '#4f46e5' },
            { id: 'ind_mfg', name: '高端制造', color: '#0891b2' },
            { id: 'ind_energy', name: '绿色能源', color: '#059669' },
          ],
        },
      },
      fld_acc_owner: { id: 'fld_acc_owner', name: '客户总监', type: 'person', width: 130 },
      fld_acc_deals: {
        id: 'fld_acc_deals',
        name: '关联商机单',
        type: 'link',
        width: 200,
        config: {
          linkedTableId: 'tbl_deals',
          symmetricFieldId: 'fld_deal_account',
          allowMultiple: true,
        },
      },
      fld_acc_deal_count: {
        id: 'fld_acc_deal_count',
        name: '商机总数',
        type: 'count',
        width: 100,
        config: { linkFieldId: 'fld_acc_deals' },
      },
      fld_acc_total_amount: {
        id: 'fld_acc_total_amount',
        name: '累计商机金额',
        type: 'rollup',
        width: 145,
        config: {
          linkFieldId: 'fld_acc_deals',
          lookupFieldId: 'fld_deal_amount',
          rollupFunction: 'sum',
          precision: 2,
        },
      },
      fld_acc_rating: { id: 'fld_acc_rating', name: '合作意向度', type: 'rating', width: 120, config: { maxRating: 5 } },
      fld_acc_website: { id: 'fld_acc_website', name: '集团官网', type: 'url', width: 180 },
    },
    recordOrder: ['rec_acc_1', 'rec_acc_2'],
    records: {
      rec_acc_1: {
        id: 'rec_acc_1',
        autoNumber: 1,
        createdTime: '2026-02-10 09:00',
        lastModifiedTime: '2026-03-15 10:00',
        cells: {
          fld_acc_name: '远航数字银行股份有限公司',
          fld_acc_tier: '战略KA',
          fld_acc_industry: '智慧金融',
          fld_acc_owner: [{ id: 'usr_s1', name: '陆清和', avatarColor: '#2563eb' }],
          fld_acc_deals: ['rec_deal_1', 'rec_deal_2'],
          fld_acc_rating: 5,
          fld_acc_website: 'https://bank.example.com',
        },
      },
      rec_acc_2: {
        id: 'rec_acc_2',
        autoNumber: 2,
        createdTime: '2026-02-18 11:30',
        lastModifiedTime: '2026-03-16 14:20',
        cells: {
          fld_acc_name: '华曜新能源装备集团',
          fld_acc_tier: '重点A级',
          fld_acc_industry: '绿色能源',
          fld_acc_owner: [{ id: 'usr_s2', name: '许知夏', avatarColor: '#059669' }],
          fld_acc_deals: ['rec_deal_3'],
          fld_acc_rating: 4,
          fld_acc_website: 'https://energy.example.com',
        },
      },
    },
    viewOrder: ['vw_acc_grid', 'vw_acc_kanban'],
    views: {
      vw_acc_grid: { id: 'vw_acc_grid', name: '客户全景台账', type: 'grid' },
      vw_acc_kanban: {
        id: 'vw_acc_kanban',
        name: '客户分级看板',
        type: 'kanban',
        kanbanGroupFieldId: 'fld_acc_tier',
        kanbanSumFieldId: 'fld_acc_total_amount',
      },
    },
    activeViewId: 'vw_acc_grid',
    nextAutoNumber: 3,
  };

  const dealsTable: IBaseTable = {
    id: 'tbl_deals',
    name: '商机合同明细',
    description: '跟踪销售漏斗阶段、赢单率及加权预计营收核算',
    primaryFieldId: 'fld_deal_title',
    fieldOrder: [
      'fld_deal_title',
      'fld_deal_stage',
      'fld_deal_account',
      'fld_deal_industry_lookup',
      'fld_deal_amount',
      'fld_deal_win_rate',
      'fld_deal_weighted',
      'fld_deal_close_date',
      'fld_deal_signed',
    ],
    fields: {
      fld_deal_title: { id: 'fld_deal_title', name: '商机项目名称', type: 'text', isPrimary: true, width: 230 },
      fld_deal_stage: {
        id: 'fld_deal_stage',
        name: '销售阶段',
        type: 'singleSelect',
        width: 130,
        config: {
          options: [
            { id: 'dl_lead', name: '需求调研', color: '#64748b' },
            { id: 'dl_poc', name: '方案验证', color: '#2563eb' },
            { id: 'dl_bid', name: '商务谈判', color: '#d97706' },
            { id: 'dl_won', name: '赢单签约', color: '#059669' },
          ],
        },
      },
      fld_deal_account: {
        id: 'fld_deal_account',
        name: '所属客户',
        type: 'link',
        width: 190,
        config: {
          linkedTableId: 'tbl_accounts',
          symmetricFieldId: 'fld_acc_deals',
          allowMultiple: false,
        },
      },
      fld_deal_industry_lookup: {
        id: 'fld_deal_industry_lookup',
        name: '客户行业透视',
        type: 'lookup',
        width: 130,
        config: {
          linkFieldId: 'fld_deal_account',
          lookupFieldId: 'fld_acc_industry',
        },
      },
      fld_deal_amount: {
        id: 'fld_deal_amount',
        name: '合同报价金额',
        type: 'currency',
        width: 145,
        config: { currencySymbol: '¥', precision: 2 },
      },
      fld_deal_win_rate: {
        id: 'fld_deal_win_rate',
        name: '预计赢单率',
        type: 'percent',
        width: 115,
        config: { precision: 0 },
      },
      fld_deal_weighted: {
        id: 'fld_deal_weighted',
        name: '加权预计营收',
        type: 'formula',
        width: 145,
        config: {
          formula: 'ROUND({合同报价金额} * {预计赢单率} / 100, 2)',
          precision: 2,
        },
      },
      fld_deal_close_date: {
        id: 'fld_deal_close_date',
        name: '预计签约日',
        type: 'date',
        width: 130,
      },
      fld_deal_signed: {
        id: 'fld_deal_signed',
        name: '已归档合同',
        type: 'checkbox',
        width: 100,
      },
    },
    recordOrder: ['rec_deal_1', 'rec_deal_2', 'rec_deal_3'],
    records: {
      rec_deal_1: {
        id: 'rec_deal_1',
        autoNumber: 1,
        createdTime: '2026-02-15 10:00',
        lastModifiedTime: '2026-03-12 16:00',
        cells: {
          fld_deal_title: '远航银行总行协同办公平台一期',
          fld_deal_stage: '赢单签约',
          fld_deal_account: ['rec_acc_1'],
          fld_deal_amount: 1200000,
          fld_deal_win_rate: 100,
          fld_deal_close_date: '2026-03-12',
          fld_deal_signed: true,
        },
      },
      rec_deal_2: {
        id: 'rec_deal_2',
        autoNumber: 2,
        createdTime: '2026-03-01 14:00',
        lastModifiedTime: '2026-03-18 11:30',
        cells: {
          fld_deal_title: '远航银行信贷多维报表二期扩容',
          fld_deal_stage: '商务谈判',
          fld_deal_account: ['rec_acc_1'],
          fld_deal_amount: 680000,
          fld_deal_win_rate: 75,
          fld_deal_close_date: '2026-03-28',
          fld_deal_signed: false,
        },
      },
      rec_deal_3: {
        id: 'rec_deal_3',
        autoNumber: 3,
        createdTime: '2026-03-04 09:40',
        lastModifiedTime: '2026-03-19 15:00',
        cells: {
          fld_deal_title: '华曜集团供应链排产数据库建设',
          fld_deal_stage: '方案验证',
          fld_deal_account: ['rec_acc_2'],
          fld_deal_amount: 850000,
          fld_deal_win_rate: 60,
          fld_deal_close_date: '2026-04-06',
          fld_deal_signed: false,
        },
      },
    },
    viewOrder: ['vw_deal_grid', 'vw_deal_kanban', 'vw_deal_calendar', 'vw_deal_form'],
    views: {
      vw_deal_grid: { id: 'vw_deal_grid', name: '商机明细表', type: 'grid' },
      vw_deal_kanban: {
        id: 'vw_deal_kanban',
        name: '销售漏斗看板',
        type: 'kanban',
        kanbanGroupFieldId: 'fld_deal_stage',
        kanbanSumFieldId: 'fld_deal_amount',
      },
      vw_deal_calendar: {
        id: 'vw_deal_calendar',
        name: '签约排期日历',
        type: 'calendar',
        calendarDateFieldId: 'fld_deal_close_date',
      },
      vw_deal_form: {
        id: 'vw_deal_form',
        name: '商机线索登记表',
        type: 'form',
        formConfig: {
          title: '新商机线索提报单',
          description: '市场与售前团队登记政企商机线索后实时同步至销售漏斗。',
          submitButtonText: '登记商机',
          fields: [
            { fieldId: 'fld_deal_title', visible: true, required: true },
            { fieldId: 'fld_deal_stage', visible: true, required: true },
            { fieldId: 'fld_deal_amount', visible: true, required: true },
            { fieldId: 'fld_deal_win_rate', visible: true, required: false },
            { fieldId: 'fld_deal_close_date', visible: true, required: false },
          ],
        },
      },
    },
    activeViewId: 'vw_deal_grid',
    nextAutoNumber: 4,
  };

  const crmTimestamp = Date.UTC(2026, 2, 20, 9, 0, 0);
  return {
    schema: UNIVER_BASE_SCHEMA,
    schemaVersion: UNIVER_BASE_SCHEMA_VERSION,
    id: unitId,
    name: unitName,
    rev: 1,
    createdAt: crmTimestamp,
    updatedAt: crmTimestamp,
    activeTableId: 'tbl_deals',
    activeViewId: 'vw_deal_grid',
    activeDashboardId: 'dash_crm_overview',
    workspaceMode: 'table',
    tableOrder: ['tbl_accounts', 'tbl_deals'],
    tables: {
      tbl_accounts: accountsTable,
      tbl_deals: dealsTable,
    },
    dashboards: [
      {
        id: 'dash_crm_overview',
        name: '商机漏斗与营收预测仪表盘',
        widgets: [
          {
            id: 'wdg_crm_total',
            title: '商机报价总额',
            type: 'kpi',
            tableId: 'tbl_deals',
            valueFieldId: 'fld_deal_amount',
            aggregation: 'sum',
            color: '#2563eb',
          },
          {
            id: 'wdg_crm_weighted',
            title: '加权预计总营收',
            type: 'kpi',
            tableId: 'tbl_deals',
            valueFieldId: 'fld_deal_weighted',
            aggregation: 'sum',
            color: '#059669',
          },
          {
            id: 'wdg_crm_funnel',
            title: '各销售阶段商机金额',
            type: 'bar',
            tableId: 'tbl_deals',
            groupByFieldId: 'fld_deal_stage',
            valueFieldId: 'fld_deal_amount',
            aggregation: 'sum',
          },
          {
            id: 'wdg_crm_tier',
            title: '客户等级构成',
            type: 'doughnut',
            tableId: 'tbl_accounts',
            groupByFieldId: 'fld_acc_tier',
            aggregation: 'count',
          },
        ],
      },
    ],
  };
}

export function createDefaultBaseUnitData(partial?: Partial<IBaseUnitData>): IBaseUnitData {
  const nowMs = Date.now();
  if (!partial || partial.tables === undefined) {
    const sample = createSampleProjectBaseData({
      id: partial?.id,
      name: partial?.name,
    });
    const usedFormulaNames: string[] = [];
    for (const tbl of Object.values(sample.tables)) {
      tbl.formulaName = allocateBaseFormulaTableName(tbl.name, usedFormulaNames, tbl.formulaName);
      usedFormulaNames.push(tbl.formulaName);
      for (const [idx, rid] of tbl.recordOrder.entries()) {
        const rec = tbl.records[rid];
        if (!rec) continue;
        rec.values = rec.cells;
        if (!rec.orderKey) {
          rec.orderKey = String((idx + 1) * 10).padStart(6, '0');
        }
        if (rec.createdAt === undefined) {
          rec.createdAt = Date.parse(rec.createdTime.replace(' ', 'T')) || sample.createdAt;
        }
        if (rec.updatedAt === undefined) {
          rec.updatedAt = Date.parse(rec.lastModifiedTime.replace(' ', 'T')) || sample.updatedAt;
        }
        if (rec.updatedBy === undefined && rec.lastModifiedBy) {
          rec.updatedBy = rec.lastModifiedBy;
        }
      }
    }
    return {
      ...sample,
      ...(partial?.schemaVersion !== undefined ? { schemaVersion: partial.schemaVersion } : {}),
      ...(partial?.rev !== undefined ? { rev: partial.rev } : {}),
      ...(partial?.createdAt !== undefined ? { createdAt: partial.createdAt } : {}),
      ...(partial?.updatedAt !== undefined ? { updatedAt: partial.updatedAt } : {}),
      ...(partial?.createdBy !== undefined ? { createdBy: partial.createdBy } : {}),
      ...(partial?.appVersion !== undefined ? { appVersion: partial.appVersion } : {}),
      ...(partial?.locale !== undefined ? { locale: partial.locale } : {}),
      ...(partial?.resources !== undefined ? { resources: Tools.deepClone(partial.resources) } : {}),
      ...(partial?.activeTableId && sample.tables[partial.activeTableId]
        ? { activeTableId: partial.activeTableId }
        : {}),
      ...(partial?.workspaceMode ? { workspaceMode: partial.workspaceMode } : {}),
      ...(partial?.dashboards ? { dashboards: Tools.deepClone(partial.dashboards) } : {}),
      ...(partial?.automations ? { automations: Tools.deepClone(partial.automations) } : {}),
      ...(partial?.automationLogs ? { automationLogs: Tools.deepClone(partial.automationLogs) } : {}),
      ...(partial?.queuedWebhooks ? { queuedWebhooks: Tools.deepClone(partial.queuedWebhooks) } : {}),
      ...(partial?.accessRules ? { accessRules: Tools.deepClone(partial.accessRules) } : {}),
      ...(partial?.permissions ? { permissions: Tools.deepClone(partial.permissions) } : {}),
      ...(partial?.externalReferences
        ? { externalReferences: Tools.deepClone(partial.externalReferences) }
        : {}),
      ...(partial?.metadata ? { metadata: Tools.deepClone(partial.metadata) } : {}),
    };
  }

  const tables = Tools.deepClone(partial.tables);
  const tableOrder =
    partial.tableOrder !== undefined
      ? partial.tableOrder.filter((id) => Boolean(tables[id]))
      : Object.keys(tables);

  const usedFormulaNames: string[] = [];
  const isoNow = new Date(partial.createdAt ?? nowMs).toISOString().replace('T', ' ').slice(0, 19);

  for (const tid of Object.keys(tables)) {
    if (!tableOrder.includes(tid)) tableOrder.push(tid);
    const tbl = tables[tid];
    tbl.formulaName = allocateBaseFormulaTableName(
      tbl.name || tid,
      usedFormulaNames,
      tbl.formulaName
    );
    usedFormulaNames.push(tbl.formulaName);

    if (!tbl.fields) tbl.fields = {};
    if (!tbl.fieldOrder?.length) tbl.fieldOrder = Object.keys(tbl.fields);
    if (!tbl.primaryFieldId) tbl.primaryFieldId = tbl.fieldOrder[0] ?? '';
    if (tbl.primaryFieldId && tbl.fields[tbl.primaryFieldId] && tbl.fields[tbl.primaryFieldId].isPrimary === undefined) {
      tbl.fields[tbl.primaryFieldId].isPrimary = true;
    }

    if (!tbl.records) tbl.records = {};
    if (!tbl.recordOrder) tbl.recordOrder = Object.keys(tbl.records);

    tbl.recordOrder.forEach((rid, idx) => {
      const rec = tbl.records[rid];
      if (!rec) return;
      if (!rec.cells && rec.values) {
        rec.cells = Tools.deepClone(rec.values);
      } else if (!rec.cells) {
        rec.cells = {};
      }
      rec.values = rec.cells;
      if (!rec.orderKey) {
        rec.orderKey = String((idx + 1) * 10).padStart(6, '0');
      }
      if (!rec.createdTime) {
        rec.createdTime = rec.createdAt
          ? new Date(rec.createdAt).toISOString().replace('T', ' ').slice(0, 19)
          : isoNow;
      }
      if (!rec.lastModifiedTime) {
        rec.lastModifiedTime = rec.updatedAt
          ? new Date(rec.updatedAt).toISOString().replace('T', ' ').slice(0, 19)
          : rec.createdTime;
      }
      if (rec.createdAt === undefined) {
        rec.createdAt = Date.parse(rec.createdTime.replace(' ', 'T')) || (partial.createdAt ?? nowMs);
      }
      if (rec.updatedAt === undefined) {
        rec.updatedAt = Date.parse(rec.lastModifiedTime.replace(' ', 'T')) || rec.createdAt;
      }
      if (rec.updatedBy !== undefined && rec.lastModifiedBy === undefined) {
        rec.lastModifiedBy = rec.updatedBy;
      } else if (rec.lastModifiedBy !== undefined && rec.updatedBy === undefined) {
        rec.updatedBy = rec.lastModifiedBy;
      }
    });

    if (!tbl.views || Object.keys(tbl.views).length === 0) {
      const vid = `vw_${generateRandomId(6)}`;
      tbl.views = { [vid]: { id: vid, tableId: tid, name: 'Grid', type: 'grid', config: {} } };
      tbl.viewOrder = [vid];
      tbl.activeViewId = vid;
    } else {
      if (!tbl.viewOrder?.length) tbl.viewOrder = Object.keys(tbl.views);
      for (const vw of Object.values(tbl.views)) {
        if (!vw.tableId) vw.tableId = tid;
        if (!vw.config) vw.config = {};
        if (vw.filter && !vw.filters) {
          const conds = vw.filter.conditions ?? vw.filter.filters ?? [];
          vw.filterConjunction = (vw.filter.conjunction ?? 'and') as BaseFilterConjunction;
          vw.filters = conds.map((c, idx) => ({
            id: `flt_${idx}_${generateRandomId(4)}`,
            fieldId: c.fieldId,
            operator: c.operator,
            value: c.operand !== undefined ? c.operand : c.value,
            operand: c.operand !== undefined ? c.operand : c.value,
          })) as IBaseFilterRule[];
        }
        if (vw.sort && !vw.sorts) {
          vw.sorts = vw.sort.map((s, idx) => ({
            id: s.id || `srt_${idx}_${generateRandomId(4)}`,
            fieldId: s.fieldId,
            direction: s.direction,
          })) as IBaseSortRule[];
        }
        if (vw.group && !vw.groups) {
          vw.groups = Tools.deepClone(vw.group) as IBaseGroupRule[];
        }
        if (vw.fieldSettings && !vw.hiddenFieldIds) {
          vw.hiddenFieldIds = Object.entries(vw.fieldSettings)
            .filter(([, setting]) => Boolean(setting?.hidden))
            .map(([fid]) => fid);
        }
      }
      if (!tbl.activeViewId || !tbl.views[tbl.activeViewId]) {
        tbl.activeViewId = tbl.viewOrder[0];
      }
    }
    if (!tbl.nextAutoNumber) {
      tbl.nextAutoNumber = tbl.recordOrder.length + 1;
    }
  }

  const activeTableId =
    partial.activeTableId && tables[partial.activeTableId]
      ? partial.activeTableId
      : (tableOrder[0] ?? '');
  const activeTable = activeTableId ? tables[activeTableId] : undefined;
  const activeViewId =
    partial.activeViewId && activeTable?.views[partial.activeViewId]
      ? partial.activeViewId
      : (activeTable?.activeViewId ?? '');

  const createdAt = partial.createdAt ?? nowMs;
  const updatedAt = partial.updatedAt ?? createdAt;

  return {
    schema: UNIVER_BASE_SCHEMA,
    schemaVersion: partial.schemaVersion ?? UNIVER_BASE_SCHEMA_VERSION,
    id: partial.id || `base-${generateRandomId(6)}`,
    name: partial.name || '未命名多维数据表',
    rev: partial.rev ?? 1,
    ...(partial.appVersion !== undefined ? { appVersion: partial.appVersion } : {}),
    ...(partial.locale !== undefined ? { locale: partial.locale } : {}),
    createdAt,
    updatedAt,
    ...(partial.createdBy !== undefined ? { createdBy: partial.createdBy } : {}),
    ...(partial.resources !== undefined ? { resources: Tools.deepClone(partial.resources) } : {}),
    activeTableId,
    activeViewId,
    activeDashboardId: partial.activeDashboardId ?? partial.dashboards?.[0]?.id,
    workspaceMode: partial.workspaceMode ?? 'table',
    tableOrder,
    tables,
    dashboards: partial.dashboards ? Tools.deepClone(partial.dashboards) : [],
    automations: partial.automations ? Tools.deepClone(partial.automations) : [],
    automationLogs: partial.automationLogs ? Tools.deepClone(partial.automationLogs) : [],
    queuedWebhooks: partial.queuedWebhooks ? Tools.deepClone(partial.queuedWebhooks) : [],
    collaborators: partial.collaborators ? Tools.deepClone(partial.collaborators) : [],
    accessRules: partial.accessRules ? Tools.deepClone(partial.accessRules) : [],
    ...(partial.permissions ? { permissions: Tools.deepClone(partial.permissions) } : {}),
    ...(partial.externalReferences
      ? { externalReferences: Tools.deepClone(partial.externalReferences) }
      : {}),
    metadata: partial.metadata ? Tools.deepClone(partial.metadata) : {},
  };
}
