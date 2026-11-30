import { generateRandomId } from '@univerjs/core';
import { createDefaultPdfUnitData } from '../models/pdf-unit-model';
import {
  type IPdfDatasetSchema,
  type IPdfPageElement,
  type IPdfPageSize,
  type IPdfUnitData,
  mmToPt,
  PDF_PAGE_PRESETS,
  type PdfBarcodeFormat,
  PdfElementType,
  ptToMm,
} from '../types/pdf-data';

export interface IPdfOcrFieldInput {
  label: string;
  value?: string;
  /** Optional bounding box in millimeters `[leftMm, topMm, widthMm, heightMm]` */
  bboxMm?: [number, number, number, number];
}

/**
 * Pluggable AI Copilot SPI for PDF Receipt / Waybill / Voucher Template Generation & OCR Layout Reconstruction.
 */
export interface IPdfAiCopilotAdapter {
  name?: string;
  /** Generates a millimeter-aligned `IPdfUnitData` template from a natural language prompt */
  generateTemplateFromPrompt?: (prompt: string) => Promise<IPdfUnitData>;
  /** Reconstructs an editable `IPdfUnitData` template from OCR-detected field boxes */
  recognizeReceiptLayout?: (fields: IPdfOcrFieldInput[]) => Promise<IPdfUnitData>;
}

function detectPageSizeFromPrompt(prompt: string): {
  pageSize: IPdfPageSize;
  widthMm: number;
  heightMm: number;
} {
  const lower = prompt.toLowerCase();
  const dimMatch = prompt.match(/(\d+(?:\.\d+)?)\s*[xX×*]\s*(\d+(?:\.\d+)?)\s*(?:mm|毫米)?/i);
  if (dimMatch) {
    const wMm = Math.max(40, Math.min(600, parseFloat(dimMatch[1])));
    const hMm = Math.max(40, Math.min(800, parseFloat(dimMatch[2])));
    if (Math.abs(wMm - 240) <= 2 && Math.abs(hMm - 140) <= 2) {
      return { pageSize: { ...PDF_PAGE_PRESETS.INVOICE_240_140 }, widthMm: 240, heightMm: 140 };
    }
    if (Math.abs(wMm - 240) <= 2 && Math.abs(hMm - 93) <= 2) {
      return { pageSize: { ...PDF_PAGE_PRESETS.INVOICE_240_93 }, widthMm: 240, heightMm: 93 };
    }
    if (Math.abs(wMm - 210) <= 2 && Math.abs(hMm - 297) <= 2) {
      return { pageSize: { ...PDF_PAGE_PRESETS.A4 }, widthMm: 210, heightMm: 297 };
    }
    return {
      pageSize: { width: mmToPt(wMm), height: mmToPt(hMm), preset: 'CUSTOM' },
      widthMm: wMm,
      heightMm: hMm,
    };
  }

  if (/80\s*(?:mm|毫米)|热敏|收银小票|pos/i.test(prompt)) {
    return { pageSize: { ...PDF_PAGE_PRESETS.RECEIPT_80MM }, widthMm: 80, heightMm: 200 };
  }
  if (/a5/i.test(lower)) {
    return { pageSize: { ...PDF_PAGE_PRESETS.A5 }, widthMm: 148, heightMm: 210 };
  }
  if (/a4.*横|landscape/i.test(lower)) {
    return { pageSize: { ...PDF_PAGE_PRESETS.A4_LANDSCAPE }, widthMm: 297, heightMm: 210 };
  }
  if (/三联|等分|套打|出库|入库|送货单|采购单|发票/i.test(prompt)) {
    return { pageSize: { ...PDF_PAGE_PRESETS.INVOICE_240_140 }, widthMm: 240, heightMm: 140 };
  }
  if (/电子面单|顺丰|快递|物流面单|waybill/i.test(prompt)) {
    return {
      pageSize: { width: mmToPt(100), height: mmToPt(180), preset: 'CUSTOM' },
      widthMm: 100,
      heightMm: 180,
    };
  }

  return { pageSize: { ...PDF_PAGE_PRESETS.A4 }, widthMm: 210, heightMm: 297 };
}

function detectBarcodeFormatFromPrompt(prompt: string): PdfBarcodeFormat {
  if (/datamatrix|data\s*matrix|追溯码|ecc\s*200/i.test(prompt)) return 'DATAMATRIX';
  if (/pdf\s*417/i.test(prompt)) return 'PDF417';
  if (/gs1/i.test(prompt)) return 'GS1_128';
  if (/ean\s*13/i.test(prompt)) return 'EAN13';
  if (/itf\s*14/i.test(prompt)) return 'ITF14';
  return 'CODE128';
}

function inferDocumentTitle(prompt: string): string {
  const cleaned = prompt.trim();
  if (/顺丰.*采购出库|面单.*出库/.test(cleaned)) return '电子面单 · 采购出库套打单';
  if (/顺丰|电子面单|快递面单|waybill/i.test(cleaned)) return '智慧物流电子面单';
  if (/采购出库|出库/.test(cleaned)) return '采购出库套打凭证';
  if (/入库/.test(cleaned)) return '仓库入库验收单';
  if (/发票|invoice/i.test(cleaned)) return '企业结算单据凭证';
  if (/热敏|小票|receipt/i.test(cleaned)) return '门店收银热敏小票';
  return '智能票据套打模板';
}

/**
 * Built-in Smart Millimeter Layout Engine:
 * Parses natural-language receipt / waybill / needle-printer voucher prompts and produces a
 * millimeter-aligned `IPdfUnitData` containing header `TEXT`, `DATAMATRIX` / `CODE128` `BARCODE`,
 * dynamic `TABLE`, `CHECKBOX`, and official `STAMP` seal with sample dataset bindings.
 */
export function generatePdfTemplateByPrompt(prompt: string): IPdfUnitData {
  const effectivePrompt = (prompt || '').trim() || '240×140mm 三联采购出库套打模板';
  const { pageSize, widthMm, heightMm } = detectPageSizeFromPrompt(effectivePrompt);
  const barcodeFormat = detectBarcodeFormatFromPrompt(effectivePrompt);
  const title = inferDocumentTitle(effectivePrompt);
  const isOverlayMode = /套打|三联|针式|底图/i.test(effectivePrompt);
  const isWaybill = /面单|顺丰|快递|运单|waybill/i.test(effectivePrompt);

  const pageId = `page-${generateRandomId(6)}`;
  const elements: Record<string, IPdfPageElement> = {};
  const elementOrder: string[] = [];

  const pushEl = (el: IPdfPageElement) => {
    elements[el.id] = el;
    elementOrder.push(el.id);
  };

  const marginMm = widthMm <= 90 ? 4 : 8;
  const contentWidthMm = Math.max(40, widthMm - marginMm * 2);
  const isSquare2d = barcodeFormat === 'DATAMATRIX';
  const barcodeW = isSquare2d ? Math.min(24, contentWidthMm * 0.22) : Math.min(52, contentWidthMm * 0.36);
  const barcodeH = isSquare2d ? barcodeW : 16;

  // 1. Header Title
  const headerW = Math.max(30, contentWidthMm - barcodeW - 4);
  pushEl({
    id: `el-title-${generateRandomId(5)}`,
    type: PdfElementType.TEXT,
    name: '单据主标题',
    content: title,
    style: {
      fontSize: widthMm <= 105 ? 12.5 : 15,
      fontWeight: 'bold',
      color: '#0f172a',
      textAlign: widthMm <= 105 ? 'left' : 'center',
      verticalAlign: 'middle',
    },
    transform: {
      left: mmToPt(marginMm),
      top: mmToPt(marginMm),
      width: mmToPt(headerW),
      height: mmToPt(9),
    },
  });

  // 2. Primary Industrial Barcode (DataMatrix / PDF417 / GS1-128 / Code128) in top-right zone
  const defaultBcPayload =
    barcodeFormat === 'DATAMATRIX'
      ? 'DM-SF202611300088-TRACE'
      : barcodeFormat === 'GS1_128'
        ? '(01)06901234567892(17)261231(10)LOT2026'
        : 'SF202611300088';

  pushEl({
    id: `el-barcode-${generateRandomId(5)}`,
    type: PdfElementType.BARCODE,
    name: barcodeFormat === 'DATAMATRIX' ? 'DataMatrix 追溯码' : '单据条码',
    bindingField: 'order.traceCode',
    content: '${order.traceCode}',
    barcodeFormat,
    displayValue: barcodeFormat !== 'DATAMATRIX' && barcodeFormat !== 'PDF417',
    foregroundColor: '#111827',
    backgroundColor: '#ffffff',
    transform: {
      left: mmToPt(widthMm - marginMm - barcodeW),
      top: mmToPt(marginMm),
      width: mmToPt(barcodeW),
      height: mmToPt(barcodeH),
    },
  });

  // If both waybill & 2D barcode requested on wide paper, also place a linear waybill CODE128
  if (isWaybill && isSquare2d && widthMm >= 160) {
    pushEl({
      id: `el-waybill-bc-${generateRandomId(5)}`,
      type: PdfElementType.BARCODE,
      name: '运单条形码',
      bindingField: 'order.waybillNo',
      content: 'SF168820269901',
      barcodeFormat: 'CODE128',
      displayValue: true,
      transform: {
        left: mmToPt(widthMm - marginMm - barcodeW - 50),
        top: mmToPt(marginMm),
        width: mmToPt(46),
        height: mmToPt(14),
      },
    });
  }

  // 3. Key-Value Metadata Header Fields
  const metaTopMm = marginMm + 11;
  const colHalfW = Math.max(30, (headerW - 4) / 2);

  pushEl({
    id: `el-order-no-${generateRandomId(5)}`,
    type: PdfElementType.TEXT,
    name: '单据编号',
    fieldKey: 'orderNo',
    bindingField: 'order.orderNo',
    content: '单据编号：${order.orderNo}',
    style: { fontSize: 9.5, color: '#1e293b', verticalAlign: 'middle' },
    transform: {
      left: mmToPt(marginMm),
      top: mmToPt(metaTopMm),
      width: mmToPt(widthMm <= 110 ? headerW : colHalfW),
      height: mmToPt(6.5),
    },
  });

  if (widthMm > 110) {
    pushEl({
      id: `el-order-date-${generateRandomId(5)}`,
      type: PdfElementType.TEXT,
      name: '开单日期',
      bindingField: 'order.orderDate',
      content: '开单日期：${order.orderDate}',
      style: { fontSize: 9.5, color: '#1e293b', verticalAlign: 'middle' },
      transform: {
        left: mmToPt(marginMm + colHalfW + 4),
        top: mmToPt(metaTopMm),
        width: mmToPt(colHalfW),
        height: mmToPt(6.5),
      },
    });
  }

  pushEl({
    id: `el-addr-${generateRandomId(5)}`,
    type: PdfElementType.TEXT,
    name: '收货方与地址',
    fieldKey: 'receiverAddress',
    bindingField: 'order.receiverAddress',
    content: '收货地址：${order.receiverAddress}',
    autoFitFontSize: true,
    minFontSize: 6.5,
    style: { fontSize: 9.5, color: '#334155', verticalAlign: 'middle' },
    transform: {
      left: mmToPt(marginMm),
      top: mmToPt(metaTopMm + 7.5),
      width: mmToPt(contentWidthMm),
      height: mmToPt(7),
    },
  });

  // 4. Itemized Detail Table (`TABLE`)
  const tableTopMm = Math.max(metaTopMm + 16, marginMm + barcodeH + 3);
  const footerReserveMm = Math.min(30, Math.max(20, heightMm * 0.22));
  const tableHeightMm = Math.max(28, heightMm - tableTopMm - footerReserveMm - marginMm);

  pushEl({
    id: `el-table-${generateRandomId(5)}`,
    type: PdfElementType.TABLE,
    name: '单据明细表',
    bindingField: 'items',
    columns:
      widthMm <= 105
        ? [
            { id: 'c1', header: '品名规格', field: 'itemName', widthRatio: 2.4, align: 'left' },
            { id: 'c2', header: '数量', field: 'qty', widthRatio: 0.9, align: 'center' },
            { id: 'c3', header: '金额', field: 'amount', widthRatio: 1.2, align: 'right' },
          ]
        : [
            { id: 'c1', header: '序号', field: 'seq', widthRatio: 0.7, align: 'center' },
            { id: 'c2', header: '物料编码', field: 'sku', widthRatio: 1.5, align: 'left' },
            { id: 'c3', header: '商品/物料名称', field: 'itemName', widthRatio: 2.6, align: 'left' },
            { id: 'c4', header: '规格单位', field: 'spec', widthRatio: 1.2, align: 'center' },
            { id: 'c5', header: '数量', field: 'qty', widthRatio: 0.9, align: 'right' },
            { id: 'c6', header: '小计金额', field: 'amount', widthRatio: 1.3, align: 'right' },
          ],
    rows:
      widthMm <= 105
        ? [
            ['工业传感器模组 A1', '10', '¥2,800.00'],
            ['高密追溯标签卷', '5', '¥450.00'],
          ]
        : [
            ['1', 'MAT-2026-01', '工业级边缘网关控制器', '台 / 标准版', '4', '¥6,400.00'],
            ['2', 'MAT-2026-02', '高密防伪追溯条码碳带', '卷 / 110mm', '20', '¥1,200.00'],
            ['3', 'MAT-2026-03', '车间无线扫码采集终端', '把 / 工业级', '2', '¥3,160.00'],
          ],
    headerHeight: 22,
    rowHeight: 20,
    borderColor: '#cbd5e1',
    borderWidth: 0.75,
    stripedColor: '#f8fafc',
    transform: {
      left: mmToPt(marginMm),
      top: mmToPt(tableTopMm),
      width: mmToPt(contentWidthMm),
      height: mmToPt(tableHeightMm),
    },
  });

  // 5. Interactive Sign-off Checkbox (`CHECKBOX`) + Total Summary (`TEXT`)
  const footerTopMm = Math.min(heightMm - marginMm - 18, tableTopMm + tableHeightMm + 3);
  pushEl({
    id: `el-check-${generateRandomId(5)}`,
    type: PdfElementType.CHECKBOX,
    name: '签收核验复选框',
    fieldKey: 'signedConfirm',
    bindingField: 'order.signedConfirm',
    label: '已核对实物数量与外观完好并签收',
    checked: true,
    transform: {
      left: mmToPt(marginMm),
      top: mmToPt(footerTopMm),
      width: mmToPt(Math.min(72, contentWidthMm * 0.6)),
      height: mmToPt(8),
    },
  });

  pushEl({
    id: `el-total-${generateRandomId(5)}`,
    type: PdfElementType.TEXT,
    name: '合计金额',
    bindingField: 'order.totalAmount',
    content: '合计金额：${order.totalAmount}    第 {{page}} / {{totalPages}} 页',
    style: { fontSize: 9.5, fontWeight: 'bold', color: '#0f172a', verticalAlign: 'middle' },
    transform: {
      left: mmToPt(marginMm),
      top: mmToPt(footerTopMm + 9),
      width: mmToPt(Math.min(95, contentWidthMm * 0.68)),
      height: mmToPt(7),
    },
  });

  // 6. Official Red Verification Stamp (`STAMP`)
  const stampW = Math.min(34, contentWidthMm * 0.28);
  const stampH = Math.min(22, footerReserveMm + 2);
  pushEl({
    id: `el-stamp-${generateRandomId(5)}`,
    type: PdfElementType.STAMP,
    name: '签收红章',
    stampShape: 'oval',
    primaryText: /顺丰|面单/.test(effectivePrompt) ? '电子面单验视章' : '芋道仓储出库专用章',
    secondaryText: '签收核验有效',
    color: '#dc2626',
    opacity: 0.88,
    transform: {
      left: mmToPt(widthMm - marginMm - stampW),
      top: mmToPt(Math.max(marginMm, heightMm - marginMm - stampH)),
      width: mmToPt(stampW),
      height: mmToPt(stampH),
    },
  });

  const datasetSchema: IPdfDatasetSchema = {
    code: 'ai_receipt_ds',
    name: `${title}数据集`,
    fields: [
      { key: 'order.orderNo', label: '单据编号', type: 'text', sampleValue: 'OUT-20261130-088' },
      { key: 'order.orderDate', label: '开单日期', type: 'text', sampleValue: '2026-11-30' },
      { key: 'order.traceCode', label: '追溯码', type: 'barcode', sampleValue: defaultBcPayload },
      {
        key: 'order.receiverAddress',
        label: '收货地址',
        type: 'text',
        sampleValue: '上海市浦东新区张江高科技园区科苑路88号芋道智能制造中心A栋',
      },
      { key: 'order.totalAmount', label: '合计金额', type: 'text', sampleValue: '¥10,760.00' },
      {
        key: 'items',
        label: '单据明细表',
        type: 'table',
        columns: [
          { field: 'seq', header: '序号', align: 'center', widthRatio: 0.7 },
          { field: 'sku', header: '物料编码', align: 'left', widthRatio: 1.5 },
          { field: 'itemName', header: '商品/物料名称', align: 'left', widthRatio: 2.6 },
          { field: 'spec', header: '规格单位', align: 'center', widthRatio: 1.2 },
          { field: 'qty', header: '数量', align: 'right', widthRatio: 0.9 },
          { field: 'amount', header: '小计金额', align: 'right', widthRatio: 1.3 },
        ],
      },
    ],
  };

  return createDefaultPdfUnitData({
    name: `${title} (${Math.round(widthMm)}×${Math.round(heightMm)}mm)`,
    document: {
      pageSize,
      margins: [mmToPt(marginMm), mmToPt(marginMm), mmToPt(marginMm), mmToPt(marginMm)],
      pages: {
        [pageId]: {
          id: pageId,
          title: '第 1 联 · 存根/客户联',
          backgroundColor: '#ffffff',
        },
      },
      pageOrder: [pageId],
    },
    editState: {
      elementsByPage: { [pageId]: elements },
      elementOrderByPage: { [pageId]: elementOrder },
    },
    metadata: {
      excludeBasePdfOnExport: isOverlayMode,
      datasets: [datasetSchema],
      sampleData: {
        order: {
          orderNo: 'OUT-20261130-088',
          orderDate: '2026-11-30',
          traceCode: defaultBcPayload,
          waybillNo: 'SF168820269901',
          receiverAddress: '上海市浦东新区张江高科技园区科苑路88号芋道智能制造中心A栋',
          totalAmount: '¥10,760.00',
          signedConfirm: true,
        },
        items: [
          {
            seq: '1',
            sku: 'MAT-2026-01',
            itemName: '工业级边缘网关控制器',
            spec: '台 / 标准版',
            qty: '4',
            amount: '¥6,400.00',
          },
          {
            seq: '2',
            sku: 'MAT-2026-02',
            itemName: '高密防伪追溯条码碳带',
            spec: '卷 / 110mm',
            qty: '20',
            amount: '¥1,200.00',
          },
          {
            seq: '3',
            sku: 'MAT-2026-03',
            itemName: '车间无线扫码采集终端',
            spec: '把 / 工业级',
            qty: '2',
            amount: '¥3,160.00',
          },
        ],
      },
    },
  });
}

/**
 * Reconstructs a millimeter-aligned `IPdfUnitData` template from OCR-recognized receipt/ticket fields.
 */
export function buildPdfTemplateFromOcrFields(
  fields: IPdfOcrFieldInput[],
  options?: { name?: string; widthMm?: number; heightMm?: number }
): IPdfUnitData {
  let maxRightMm = options?.widthMm ?? 210;
  let maxBottomMm = options?.heightMm ?? 140;

  for (const f of fields) {
    if (f.bboxMm) {
      maxRightMm = Math.max(maxRightMm, f.bboxMm[0] + f.bboxMm[2] + 8);
      maxBottomMm = Math.max(maxBottomMm, f.bboxMm[1] + f.bboxMm[3] + 8);
    }
  }

  const pageSize: IPdfPageSize = {
    width: mmToPt(maxRightMm),
    height: mmToPt(maxBottomMm),
    preset:
      Math.abs(maxRightMm - 240) <= 2 && Math.abs(maxBottomMm - 140) <= 2
        ? 'INVOICE_240_140'
        : 'CUSTOM',
  };

  const pageId = `page-${generateRandomId(6)}`;
  const elements: Record<string, IPdfPageElement> = {};
  const elementOrder: string[] = [];
  const sampleData: Record<string, unknown> = {};

  fields.forEach((f, idx) => {
    const cleanKey =
      f.label
        .trim()
        .replace(/[^a-zA-Z0-9\u4e00-\u9fa5]+/g, '_')
        .replace(/^_+|_+$/g, '') || `field_${idx + 1}`;
    const [leftMm, topMm, widthMm, heightMm] = f.bboxMm ?? [
      10 + (idx % 2) * 95,
      12 + Math.floor(idx / 2) * 12,
      88,
      8,
    ];
    const id = `el-ocr-${generateRandomId(5)}`;
    const val = f.value ?? '';
    sampleData[cleanKey] = val;

    if (/条码|追溯码|运单号|barcode|datamatrix/i.test(f.label)) {
      const fmt: PdfBarcodeFormat = /datamatrix|追溯/i.test(f.label) ? 'DATAMATRIX' : 'CODE128';
      elements[id] = {
        id,
        type: PdfElementType.BARCODE,
        name: f.label,
        bindingField: cleanKey,
        content: val || 'SN2026113001',
        barcodeFormat: fmt,
        displayValue: fmt === 'CODE128',
        transform: {
          left: mmToPt(leftMm),
          top: mmToPt(topMm),
          width: mmToPt(widthMm),
          height: mmToPt(Math.max(12, heightMm)),
        },
      };
    } else if (/勾选|确认|保价|签收复选|checkbox/i.test(f.label)) {
      elements[id] = {
        id,
        type: PdfElementType.CHECKBOX,
        name: f.label,
        fieldKey: cleanKey,
        bindingField: cleanKey,
        label: f.label,
        checked: val === 'true' || val === '1' || val === '是' || val === '',
        transform: {
          left: mmToPt(leftMm),
          top: mmToPt(topMm),
          width: mmToPt(widthMm),
          height: mmToPt(heightMm),
        },
      };
    } else {
      elements[id] = {
        id,
        type: PdfElementType.TEXT,
        name: f.label,
        fieldKey: cleanKey,
        bindingField: cleanKey,
        content: val ? `${f.label}：${val}` : `${f.label}：\${${cleanKey}}`,
        autoFitFontSize: true,
        style: {
          fontSize: Math.min(13, Math.max(8.5, Math.round(ptToMm(mmToPt(heightMm)) * 1.15))),
          color: '#1e293b',
          verticalAlign: 'middle',
        },
        transform: {
          left: mmToPt(leftMm),
          top: mmToPt(topMm),
          width: mmToPt(widthMm),
          height: mmToPt(heightMm),
        },
      };
    }
    elementOrder.push(id);
  });

  return createDefaultPdfUnitData({
    name: options?.name ?? 'OCR 智能识别票据模板',
    document: {
      pageSize,
      pages: {
        [pageId]: {
          id: pageId,
          title: 'Page 1',
          backgroundColor: '#ffffff',
        },
      },
      pageOrder: [pageId],
    },
    editState: {
      elementsByPage: { [pageId]: elements },
      elementOrderByPage: { [pageId]: elementOrder },
    },
    metadata: {
      sampleData,
    },
  });
}
