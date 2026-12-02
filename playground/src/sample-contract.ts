import type { IDocumentData } from '@univerjs/core';
import { buildStructuredDocData, type IDocTemplateMetadata } from '@yudaocode/univer-docs';

export const PURE_DOC_UNIT: IDocumentData = buildStructuredDocData({
  id: 'doc-pure-memo',
  title: '企业数字化办公平台升级方案',
  paragraphs: [
    {
      paragraphStyle: { horizontalAlign: 2 },
      segments: [
        {
          text: '企业数字化办公平台建设立项说明',
          style: { fs: 18, bl: 1, cl: { rgb: '#0f172a' } },
        },
      ],
    },
    { segments: [''] },
    {
      segments: [
        { text: '一、项目背景', style: { fs: 13, bl: 1, cl: { rgb: '#1e293b' } } },
      ],
    },
    {
      segments: [
        '当前默认处于纯净通用 Word 编辑模式（结构化 SDT 控件与业务数据集绑定均默认关闭），界面与原生 Univer Docs 完全一致，支持富文本排版、多级标题、列表、表格及标准 .docx 文档导入导出。',
      ],
    },
    { segments: [''] },
    {
      segments: [
        { text: '二、按需增强能力', style: { fs: 13, bl: 1, cl: { rgb: '#1e293b' } } },
      ],
    },
    {
      segments: [
        '当业务系统需要电子合同签署、医院电子病历（EMR）或政务公文套打时，可在顶栏开启「结构化控件 (SDT)」与「数据集绑定」，无缝获得类似 Canvas-Editor 的局部防删填空、下拉字典、日历选择、复选框及一键套打能力。',
      ],
    },
  ],
});

export const STRUCTURED_CONTRACT_DOC_UNIT: IDocumentData = buildStructuredDocData({
  id: 'doc-enterprise-contract',
  title: '企业软件采购与技术服务合同',
  paragraphs: [
    {
      paragraphStyle: { horizontalAlign: 2 },
      segments: [
        {
          text: '企业软件采购与技术服务合同',
          style: { fs: 18, bl: 1, cl: { rgb: '#0f172a' } },
        },
      ],
    },
    { segments: [''] },
    {
      segments: [
        { text: '合同编号：', style: { bl: 1 } },
        {
          sdt: {
            id: 'sdt-contract-no',
            kind: 'text',
            alias: '合同编号',
            tag: 'contractNo',
            bindingPath: 'contract.no',
            lock: 'sdtLocked',
            required: true,
          },
          value: 'HT-20261130-088',
        },
        '      ',
        { text: '签订日期：', style: { bl: 1 } },
        {
          sdt: {
            id: 'sdt-sign-date',
            kind: 'date',
            alias: '签订日期',
            tag: 'signDate',
            bindingPath: 'contract.signDate',
            dateFormat: 'YYYY年MM月DD日',
            lock: 'sdtLocked',
            required: true,
          },
          value: '2026-11-30',
        },
      ],
    },
    {
      segments: [
        { text: '甲方（采购方）：', style: { bl: 1 } },
        {
          sdt: {
            id: 'sdt-party-a',
            kind: 'text',
            alias: '甲方企业全称',
            tag: 'partyAName',
            bindingPath: 'partyA.name',
            placeholder: '【请点击填写甲方全称（必填）】',
            lock: 'sdtLocked',
            required: true,
          },
          // Left empty on purpose to demonstrate live required validation & 1-click dataset fill!
          value: '',
        },
      ],
    },
    {
      segments: [
        { text: '乙方（供应方·只读锁定）：', style: { bl: 1 } },
        {
          sdt: {
            id: 'sdt-party-b',
            kind: 'text',
            alias: '乙方主体名称',
            tag: 'partyBName',
            lock: 'sdtContentLocked',
          },
          value: '上海芋道开源科技有限公司',
        },
      ],
    },
    { segments: [''] },
    {
      segments: [
        { text: '第一条 采购标的与交付范围', style: { fs: 12.5, bl: 1, cl: { rgb: '#1e293b' } } },
      ],
    },
    {
      segments: [
        '甲方向乙方采购企业级在线文档与智能套打套件授权，交付模块包含 PDF 套打设计器、Word 结构化合同引擎及 Excel 报表导入导出服务。项目交付地点：',
        {
          sdt: {
            id: 'sdt-delivery-city',
            kind: 'text',
            alias: '交付城市',
            tag: 'deliveryCity',
            bindingPath: 'contract.city',
            lock: 'sdtLocked',
          },
          value: '上海市浦东新区',
        },
        '。',
      ],
    },
    { segments: [''] },
    {
      segments: [
        { text: '第二条 合同金额与付款方式', style: { fs: 12.5, bl: 1, cl: { rgb: '#1e293b' } } },
      ],
    },
    {
      segments: [
        '1. 本合同软件授权及服务费总额为人民币 ',
        {
          sdt: {
            id: 'sdt-total-amount',
            kind: 'text',
            alias: '合同总金额',
            tag: 'totalAmount',
            bindingPath: 'payment.totalAmount',
            lock: 'sdtLocked',
            required: true,
          },
          value: '¥ 168,000.00（壹拾陆万捌仟元整）',
        },
        '。',
      ],
    },
    {
      segments: [
        '2. 双方约定采用以下结算方式（点击下拉项可直接切换）：',
        {
          sdt: {
            id: 'sdt-pay-method',
            kind: 'dropDownList',
            alias: '付款方式',
            tag: 'paymentMethod',
            bindingPath: 'payment.method',
            lock: 'sdtLocked',
            listItems: [
              { displayText: '▾ 银行电汇（合同生效后30日内付清）', value: 'wire_30' },
              { displayText: '▾ 分期付款（首付50% + 终验50%）', value: 'split_50_50' },
              { displayText: '▾ 银行承兑汇票结算', value: 'bank_draft' },
            ],
          },
          value: 'split_50_50',
        },
      ],
    },
    {
      segments: [
        '3. 附加服务与税务确认（点击复选框可直接勾选/取消）：  ',
        {
          sdt: {
            id: 'sdt-tax-included',
            kind: 'checkbox',
            alias: '开具13%增值税专用发票',
            tag: 'taxInvoice13',
            bindingPath: 'options.taxInvoice',
            lock: 'sdtLocked',
          },
          value: true,
        },
        '    ',
        {
          sdt: {
            id: 'sdt-onsite-service',
            kind: 'checkbox',
            alias: '包含原厂工程师驻场支持',
            tag: 'onsiteSupport',
            bindingPath: 'options.onsiteSupport',
            lock: 'sdtLocked',
          },
          value: false,
        },
      ],
    },
    { segments: [''] },
    {
      segments: [
        { text: '第三条 违约责任与争议解决', style: { fs: 12.5, bl: 1, cl: { rgb: '#1e293b' } } },
      ],
    },
    {
      segments: [
        '本合同一式肆份，甲乙双方各执贰份，自双方盖章之日起生效。凡因执行本合同所发生的争议，双方应友好协商解决；协商不成的，提交甲方所在地人民法院诉讼解决。',
      ],
    },
  ],
});

export const SAMPLE_CONTRACT_METADATA: IDocTemplateMetadata = {
  datasets: [
    {
      id: 'ds-contract',
      name: '合同主信息 (contract)',
      fields: [
        { key: 'contract.no', label: '合同编号', kind: 'text' },
        { key: 'contract.signDate', label: '签订日期', kind: 'date' },
        { key: 'contract.city', label: '交付城市', kind: 'text' },
      ],
    },
    {
      id: 'ds-party',
      name: '客户与签约主体 (partyA)',
      fields: [
        { key: 'partyA.name', label: '甲方企业全称', kind: 'text' },
        { key: 'partyA.contact', label: '甲方联系人', kind: 'text' },
        { key: 'partyA.phone', label: '联系电话', kind: 'text' },
      ],
    },
    {
      id: 'ds-payment',
      name: '结算与附加条款 (payment / options)',
      fields: [
        { key: 'payment.totalAmount', label: '合同总金额', kind: 'text' },
        {
          key: 'payment.method',
          label: '付款方式',
          kind: 'dropDownList',
          options: [
            { displayText: '▾ 银行电汇（合同生效后30日内付清）', value: 'wire_30' },
            { displayText: '▾ 分期付款（首付50% + 终验50%）', value: 'split_50_50' },
            { displayText: '▾ 银行承兑汇票结算', value: 'bank_draft' },
          ],
        },
        { key: 'options.taxInvoice', label: '13%增值税专票', kind: 'checkbox' },
        { key: 'options.onsiteSupport', label: '原厂驻场支持', kind: 'checkbox' },
      ],
    },
  ],
  sampleData: {
    contract: {
      no: 'HT-20261130-999',
      signDate: '2026-12-01',
      city: '深圳市南山区科技园',
    },
    partyA: {
      name: '华南智慧医疗集团股份有限公司',
      contact: '张总监',
      phone: '0755-88886666',
    },
    payment: {
      totalAmount: '¥ 298,000.00（贰拾玖万捌仟元整）',
      method: 'wire_30',
    },
    options: {
      taxInvoice: true,
      onsiteSupport: true,
    },
  },
};
