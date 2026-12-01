import {
  fromPdfmeTemplate,
  type IPdfmeSchemaItem,
  type IPdfmeTemplate,
} from '../adapters/pdfme-adapter';
import {
  getTrueTypeMappedCodePoints,
  inspectTrueTypeFont,
} from '../exporter/pdf-font-subsetter';
import {
  type IPdfPageElement,
  type IPdfUnitData,
  mmToPt,
  PdfElementType,
  ptToMm,
} from '../types/pdf-data';
import {
  mayBeJson,
  visitTemplateVariables,
} from '../utils/pdf-schema-enhancements';

export type PdfPaperPresetName =
  | 'A0'
  | 'A1'
  | 'A2'
  | 'A3'
  | 'A4'
  | 'A5'
  | 'A6'
  | 'B4'
  | 'B5'
  | 'LETTER'
  | 'LEGAL'
  | 'TABLOID'
  | 'LEDGER'
  | 'EXECUTIVE'
  | 'INVOICE_240_140'
  | 'WAYBILL_100_180';

export const PAGE_SIZE_PRESETS_MM: Record<PdfPaperPresetName, { width: number; height: number }> = {
  A0: { width: 841, height: 1189 },
  A1: { width: 594, height: 841 },
  A2: { width: 420, height: 594 },
  A3: { width: 297, height: 420 },
  A4: { width: 210, height: 297 },
  A5: { width: 148, height: 210 },
  A6: { width: 105, height: 148 },
  B4: { width: 250, height: 353 },
  B5: { width: 176, height: 250 },
  LETTER: { width: 215.9, height: 279.4 },
  LEGAL: { width: 215.9, height: 355.6 },
  TABLOID: { width: 279.4, height: 431.8 },
  LEDGER: { width: 431.8, height: 279.4 },
  EXECUTIVE: { width: 184.15, height: 266.7 },
  INVOICE_240_140: { width: 240, height: 140 },
  WAYBILL_100_180: { width: 100, height: 180 },
};

export interface IDetectedPaperPreset {
  preset: PdfPaperPresetName;
  orientation: 'portrait' | 'landscape';
  widthMm: number;
  heightMm: number;
}

/**
 * Detects a standard ISO/ANSI/Invoice paper preset from millimeter dimensions `(widthMm, heightMm)`
 * or `{ width, height }` within `toleranceMm` (default `1.5mm`).
 */
export function detectPaperSizePreset(
  widthOrSize: number | { width: number; height: number },
  heightMm?: number,
  toleranceMm = 1.5
): IDetectedPaperPreset | null {
  const w = typeof widthOrSize === 'number' ? widthOrSize : widthOrSize.width;
  const h = typeof widthOrSize === 'number' ? (heightMm ?? 0) : widthOrSize.height;
  if (!Number.isFinite(w) || !Number.isFinite(h) || w <= 0 || h <= 0) {
    return null;
  }

  for (const [key, spec] of Object.entries(PAGE_SIZE_PRESETS_MM) as Array<
    [PdfPaperPresetName, { width: number; height: number }]
  >) {
    if (Math.abs(w - spec.width) <= toleranceMm && Math.abs(h - spec.height) <= toleranceMm) {
      return {
        preset: key,
        orientation: w > h ? 'landscape' : 'portrait',
        widthMm: spec.width,
        heightMm: spec.height,
      };
    }
    if (Math.abs(w - spec.height) <= toleranceMm && Math.abs(h - spec.width) <= toleranceMm) {
      return {
        preset: key,
        orientation: w > h ? 'landscape' : 'portrait',
        widthMm: spec.height,
        heightMm: spec.width,
      };
    }
  }
  return null;
}

/**
 * Resolves a paper preset name (e.g. `'A4'`, `'Letter'`, `'A4_LANDSCAPE'`) or explicit millimeter/point size
 * into `{ width, height, preset, orientation }` in millimeters.
 */
export function resolvePageSizeMm(
  input:
    | PdfPaperPresetName
    | string
    | { width: number; height: number }
    | { widthPt: number; heightPt: number },
  orientation?: 'portrait' | 'landscape'
): {
  width: number;
  height: number;
  widthPt: number;
  heightPt: number;
  preset: PdfPaperPresetName | null;
  orientation: 'portrait' | 'landscape';
} {
  let wMm = 210;
  let hMm = 297;
  let detectedPreset: PdfPaperPresetName | null = null;
  let requestedOrientation = orientation;

  if (typeof input === 'string') {
    let token = input.trim().toUpperCase().replace(/[\s-]+/g, '_');
    if (token.endsWith('_LANDSCAPE')) {
      token = token.slice(0, -'_LANDSCAPE'.length);
      requestedOrientation = requestedOrientation ?? 'landscape';
    } else if (token.endsWith('_PORTRAIT')) {
      token = token.slice(0, -'_PORTRAIT'.length);
      requestedOrientation = requestedOrientation ?? 'portrait';
    }
    const found = PAGE_SIZE_PRESETS_MM[token as PdfPaperPresetName];
    if (!found) {
      throw new Error(`[UniverPdfs] Unknown paper size preset "${input}".`);
    }
    detectedPreset = token as PdfPaperPresetName;
    wMm = found.width;
    hMm = found.height;
  } else if (input && typeof input === 'object' && 'widthPt' in input && 'heightPt' in input) {
    wMm = ptToMm(input.widthPt);
    hMm = ptToMm(input.heightPt);
    detectedPreset = detectPaperSizePreset(wMm, hMm)?.preset ?? null;
  } else if (input && typeof input === 'object' && 'width' in input && 'height' in input) {
    wMm = input.width;
    hMm = input.height;
    detectedPreset = detectPaperSizePreset(wMm, hMm)?.preset ?? null;
  }

  if (requestedOrientation === 'landscape' && wMm < hMm) {
    [wMm, hMm] = [hMm, wMm];
  } else if (requestedOrientation === 'portrait' && wMm > hMm) {
    [wMm, hMm] = [hMm, wMm];
  }

  const finalOrientation: 'portrait' | 'landscape' = wMm > hMm ? 'landscape' : 'portrait';
  return {
    width: Math.round(wMm * 100) / 100,
    height: Math.round(hMm * 100) / 100,
    widthPt: mmToPt(wMm),
    heightPt: mmToPt(hMm),
    preset: detectedPreset,
    orientation: finalOrientation,
  };
}

export type PdfCjkScriptBlock =
  | 'han'
  | 'hiragana'
  | 'katakana'
  | 'hangul'
  | 'bopomofo'
  | 'cjkPunctuation'
  | 'fullwidth';

export interface ICjkDetectionSummary {
  hasCJK: boolean;
  totalCJKChars: number;
  uniqueChars: string[];
  scripts: PdfCjkScriptBlock[];
  countsByScript: Record<PdfCjkScriptBlock, number>;
  sampleChars: string[];
}

function classifyCjkCodePoint(cp: number): PdfCjkScriptBlock | null {
  // 1. Han Ideographs (Unified + Ext A..G + Compatibility + Kangxi/Radicals)
  if (
    (cp >= 0x4e00 && cp <= 0x9fff) ||
    (cp >= 0x3400 && cp <= 0x4dbf) ||
    (cp >= 0xf900 && cp <= 0xfaff) ||
    (cp >= 0x2e80 && cp <= 0x2fdf) ||
    (cp >= 0x20000 && cp <= 0x3134f)
  ) {
    return 'han';
  }
  // 2. Hiragana
  if (cp >= 0x3040 && cp <= 0x309f) {
    return 'hiragana';
  }
  // 3. Katakana (Standard + Phonetic Extensions + Halfwidth Katakana)
  if (
    (cp >= 0x30a0 && cp <= 0x30ff) ||
    (cp >= 0x31f0 && cp <= 0x31ff) ||
    (cp >= 0xff65 && cp <= 0xff9f)
  ) {
    return 'katakana';
  }
  // 4. Hangul (Syllables + Jamo + Compatibility Jamo + Jamo Extended)
  if (
    (cp >= 0xac00 && cp <= 0xd7af) ||
    (cp >= 0x1100 && cp <= 0x11ff) ||
    (cp >= 0x3130 && cp <= 0x318f) ||
    (cp >= 0xa960 && cp <= 0xa97f) ||
    (cp >= 0xd7b0 && cp <= 0xd7ff)
  ) {
    return 'hangul';
  }
  // 5. Bopomofo (Standard + Extended)
  if ((cp >= 0x3100 && cp <= 0x312f) || (cp >= 0x31a0 && cp <= 0x31bf)) {
    return 'bopomofo';
  }
  // 6. CJK Symbols & Punctuation, Enclosed CJK, CJK Compatibility, Vertical/Small Forms
  if (
    (cp >= 0x3000 && cp <= 0x303f) ||
    (cp >= 0x3200 && cp <= 0x33ff) ||
    (cp >= 0xfe10 && cp <= 0xfe1f) ||
    (cp >= 0xfe30 && cp <= 0xfe6f)
  ) {
    return 'cjkPunctuation';
  }
  // 7. Halfwidth & Fullwidth Forms (excluding halfwidth katakana already matched above)
  if ((cp >= 0xff01 && cp <= 0xff64) || (cp >= 0xffa0 && cp <= 0xffef)) {
    return 'fullwidth';
  }
  return null;
}

/**
 * Detects CJK characters across all 7 Unicode CJK blocks
 * (`han | hiragana | katakana | hangul | bopomofo | cjkPunctuation | fullwidth`).
 */
export function detectCJKCharacters(text: string): ICjkDetectionSummary {
  const countsByScript: Record<PdfCjkScriptBlock, number> = {
    han: 0,
    hiragana: 0,
    katakana: 0,
    hangul: 0,
    bopomofo: 0,
    cjkPunctuation: 0,
    fullwidth: 0,
  };
  const uniqueSet = new Set<string>();
  let totalCJKChars = 0;

  for (const ch of String(text ?? '')) {
    const cp = ch.codePointAt(0);
    if (cp === undefined) continue;
    const block = classifyCjkCodePoint(cp);
    if (block) {
      countsByScript[block]++;
      totalCJKChars++;
      uniqueSet.add(ch);
    }
  }

  const scripts = (Object.keys(countsByScript) as PdfCjkScriptBlock[]).filter(
    (k) => countsByScript[k] > 0
  );
  const uniqueChars = Array.from(uniqueSet);
  return {
    hasCJK: totalCJKChars > 0,
    totalCJKChars,
    uniqueChars,
    scripts,
    countsByScript,
    sampleChars: uniqueChars.slice(0, 16),
  };
}

function isPdfmeTemplateLike(val: unknown): val is IPdfmeTemplate {
  return Boolean(
    val &&
      typeof val === 'object' &&
      'schemas' in (val as Record<string, unknown>) &&
      Array.isArray((val as IPdfmeTemplate).schemas)
  );
}

function toNormalizedUnitForDoctor(unitOrTemplate: IPdfUnitData | IPdfmeTemplate): IPdfUnitData {
  if (isPdfmeTemplateLike(unitOrTemplate)) {
    return fromPdfmeTemplate(unitOrTemplate);
  }
  return unitOrTemplate;
}

export interface ITemplateCjkReport {
  hasCJK: boolean;
  scripts: PdfCjkScriptBlock[];
  uniqueChars: string[];
  affectedFields: Array<{
    pageIndex: number;
    fieldName: string;
    scripts: PdfCjkScriptBlock[];
    sampleChars: string[];
  }>;
}

/**
 * Scans an `IPdfUnitData` unit or `IPdfmeTemplate` for CJK characters across all elements,
 * table headers/cells, list items, static schemas, headers/footers, and watermarks.
 */
export function detectCJKInPdfTemplate(
  unitOrTemplate: IPdfUnitData | IPdfmeTemplate
): ITemplateCjkReport {
  const unit = toNormalizedUnitForDoctor(unitOrTemplate);
  const allScripts = new Set<PdfCjkScriptBlock>();
  const allUnique = new Set<string>();
  const affectedFields: ITemplateCjkReport['affectedFields'] = [];

  const inspectStrings = (pageIndex: number, fieldName: string, texts: Array<string | undefined>) => {
    const combined = texts.filter(Boolean).join('\n');
    if (!combined) return;
    const det = detectCJKCharacters(combined);
    if (det.hasCJK) {
      det.scripts.forEach((s) => allScripts.add(s));
      det.uniqueChars.forEach((c) => allUnique.add(c));
      affectedFields.push({
        pageIndex,
        fieldName,
        scripts: det.scripts,
        sampleChars: det.sampleChars,
      });
    }
  };

  const inspectElement = (pageIndex: number, el: IPdfPageElement) => {
    const label = el.name || el.formFieldName || el.fieldKey || el.bindingField || el.id;
    const bucket: Array<string | undefined> = [el.name];
    if (el.type === PdfElementType.TEXT) {
      bucket.push(el.content);
      if (el.richSpans) {
        for (const sp of el.richSpans) bucket.push(sp.text);
      }
    } else if (el.type === PdfElementType.LIST) {
      bucket.push(...(el.items ?? []));
    } else if (el.type === PdfElementType.TABLE) {
      for (const col of el.columns ?? []) bucket.push(col.header);
      for (const row of el.rows ?? []) {
        for (const cell of row ?? []) {
          if (cell !== undefined && cell !== null) bucket.push(String(cell));
        }
      }
    } else if (el.type === PdfElementType.CHECKBOX) {
      bucket.push(el.label);
    } else if (el.type === PdfElementType.RADIO_GROUP || el.type === PdfElementType.SELECT) {
      bucket.push(el.value, ...(el.options ?? []));
    } else if (el.type === PdfElementType.STAMP) {
      bucket.push(el.primaryText, el.secondaryText);
    } else if (el.type === PdfElementType.DATE_TIME) {
      bucket.push(el.value, el.format);
    } else if (el.type === PdfElementType.SIGNATURE) {
      bucket.push(el.label, el.signerName);
    }
    inspectStrings(pageIndex, label, bucket);
  };

  unit.document.pageOrder.forEach((pageId, pIdx) => {
    const map = unit.editState.elementsByPage[pageId] ?? {};
    const order = unit.editState.elementOrderByPage[pageId] ?? Object.keys(map);
    for (const id of order) {
      const el = map[id];
      if (el) inspectElement(pIdx, el);
    }
  });

  const staticEls =
    unit.document.metadata?.staticSchemaElements ?? unit.metadata?.staticSchemaElements ?? [];
  for (const sEl of staticEls) {
    inspectElement(-1, sEl);
  }

  const hf = unit.metadata?.headerFooterConfig;
  if (hf) {
    inspectStrings(-1, '__headerFooter__', [
      hf.headerLeft,
      hf.headerCenter,
      hf.headerRight,
      hf.footerLeft,
      hf.footerCenter,
      hf.footerRight,
    ]);
  }
  const wm = unit.metadata?.watermarkConfig?.text ?? unit.metadata?.watermarkText;
  if (wm) {
    inspectStrings(-1, '__watermark__', [wm]);
  }

  return {
    hasCJK: allUnique.size > 0,
    scripts: Array.from(allScripts),
    uniqueChars: Array.from(allUnique),
    affectedFields,
  };
}

export interface IInputsCjkReport {
  hasCJK: boolean;
  scripts: PdfCjkScriptBlock[];
  uniqueChars: string[];
  affectedKeys: Array<{
    recordIndex: number;
    key: string;
    scripts: PdfCjkScriptBlock[];
    sampleChars: string[];
  }>;
}

/**
 * Scans runtime input records (`Record<string, unknown>` or `Array<Record<string, unknown>>`) for CJK characters.
 */
export function detectCJKInPdfInputs(
  inputs: Record<string, unknown> | Array<Record<string, unknown>>
): IInputsCjkReport {
  const records = Array.isArray(inputs) ? inputs : [inputs ?? {}];
  const allScripts = new Set<PdfCjkScriptBlock>();
  const allUnique = new Set<string>();
  const affectedKeys: IInputsCjkReport['affectedKeys'] = [];

  const collectText = (v: unknown): string => {
    if (v === undefined || v === null) return '';
    if (typeof v === 'string') return v;
    if (typeof v === 'number' || typeof v === 'boolean') return String(v);
    if (Array.isArray(v)) return v.map(collectText).join('\n');
    if (typeof v === 'object') return Object.values(v as Record<string, unknown>).map(collectText).join('\n');
    return '';
  };

  records.forEach((rec, recordIndex) => {
    if (!rec || typeof rec !== 'object') return;
    for (const [key, val] of Object.entries(rec)) {
      const det = detectCJKCharacters(collectText(val));
      if (det.hasCJK) {
        det.scripts.forEach((s) => allScripts.add(s));
        det.uniqueChars.forEach((c) => allUnique.add(c));
        affectedKeys.push({
          recordIndex,
          key,
          scripts: det.scripts,
          sampleChars: det.sampleChars,
        });
      }
    }
  });

  return {
    hasCJK: allUnique.size > 0,
    scripts: Array.from(allScripts),
    uniqueChars: Array.from(allUnique),
    affectedKeys,
  };
}

export interface IPdfSchemaDiagnosticIssue {
  severity: 'error' | 'warning';
  code:
    | 'INVALID_TEMPLATE_ROOT'
    | 'MISSING_BASE_PDF'
    | 'INVALID_PAGE_SIZE'
    | 'UNKNOWN_ELEMENT_TYPE'
    | 'DUPLICATE_FIELD_NAME'
    | 'MISSING_FIELD_NAME'
    | 'INVALID_DIMENSIONS'
    | 'NEGATIVE_POSITION'
    | 'OUT_OF_BOUNDS';
  message: string;
  pageIndex?: number;
  fieldName?: string;
  suggestion?: string;
}

export interface IValidatePdfTemplateSchemaOptions {
  strict?: boolean;
  customElementTypes?: string[];
  boundsToleranceMm?: number;
}

export interface IPdfTemplateSchemaValidationResult {
  valid: boolean;
  errors: IPdfSchemaDiagnosticIssue[];
  warnings: IPdfSchemaDiagnosticIssue[];
  issues: IPdfSchemaDiagnosticIssue[];
  pageCount: number;
  fieldCount: number;
}

const KNOWN_PDFME_SCHEMA_TYPES = [
  'text',
  'multiVariableText',
  'image',
  'svg',
  'table',
  'line',
  'rectangle',
  'ellipse',
  'polygon',
  'dateTime',
  'date',
  'time',
  'select',
  'checkbox',
  'radioGroup',
  'signature',
  'qrcode',
  'ean13',
  'ean8',
  'code39',
  'code128',
  'nw7',
  'codabar',
  'itf14',
  'upca',
  'upce',
  'gs1datamatrix',
  'pdf417',
  'japanpost',
  'datamatrix',
  'gs1-128',
  'circle',
  'list',
];

const KNOWN_UNIVER_ELEMENT_TYPES = Object.values(PdfElementType) as string[];

function levenshteinDistance(a: string, b: string): number {
  const s = a.toLowerCase();
  const t = b.toLowerCase();
  const m = s.length;
  const n = t.length;
  const dp: number[][] = Array.from({ length: m + 1 }, () => new Array<number>(n + 1).fill(0));
  for (let i = 0; i <= m; i++) dp[i][0] = i;
  for (let j = 0; j <= n; j++) dp[0][j] = j;
  for (let i = 1; i <= m; i++) {
    for (let j = 1; j <= n; j++) {
      const cost = s[i - 1] === t[j - 1] ? 0 : 1;
      dp[i][j] = Math.min(dp[i - 1][j] + 1, dp[i][j - 1] + 1, dp[i - 1][j - 1] + cost);
    }
  }
  return dp[m][n];
}

function suggestClosestType(rawType: string, candidates: string[]): string | undefined {
  if (!rawType) return undefined;
  let best: string | undefined;
  let bestDist = Infinity;
  for (const cand of candidates) {
    const d = levenshteinDistance(rawType, cand);
    if (d < bestDist) {
      bestDist = d;
      best = cand;
    }
  }
  const threshold = Math.max(2, Math.ceil(rawType.length * 0.45));
  return bestDist <= threshold ? best : undefined;
}

/**
 * Validates a Univer `IPdfUnitData` snapshot or `pdfme` `IPdfmeTemplate` schema for structural soundness,
 * unknown element types (with Levenshtein closest-type suggestion), duplicate field names, negative coordinates,
 * non-positive dimensions, and out-of-bounds placement.
 */
export function validatePdfTemplateSchema(
  unitOrTemplate: unknown,
  options?: IValidatePdfTemplateSchemaOptions
): IPdfTemplateSchemaValidationResult {
  const issues: IPdfSchemaDiagnosticIssue[] = [];
  const strict = Boolean(options?.strict);
  const tolMm = options?.boundsToleranceMm ?? 0.5;
  const customSet = new Set((options?.customElementTypes ?? []).map((t) => t.trim()));

  if (!unitOrTemplate || typeof unitOrTemplate !== 'object') {
    issues.push({
      severity: 'error',
      code: 'INVALID_TEMPLATE_ROOT',
      message: 'Template root must be a non-null object.',
    });
    return {
      valid: false,
      errors: issues,
      warnings: [],
      issues,
      pageCount: 0,
      fieldCount: 0,
    };
  }

  // Case 1: pdfme-shaped template (`schemas` array)
  if ('schemas' in (unitOrTemplate as Record<string, unknown>)) {
    const tpl = unitOrTemplate as Partial<IPdfmeTemplate>;
    if (!Array.isArray(tpl.schemas)) {
      issues.push({
        severity: 'error',
        code: 'INVALID_TEMPLATE_ROOT',
        message: '`template.schemas` must be an array of page schema arrays.',
      });
      return { valid: false, errors: issues, warnings: [], issues, pageCount: 0, fieldCount: 0 };
    }

    let pageWidthMm = 210;
    let pageHeightMm = 297;
    if (!tpl.basePdf) {
      issues.push({
        severity: 'error',
        code: 'MISSING_BASE_PDF',
        message: '`template.basePdf` is required.',
      });
    } else if (typeof tpl.basePdf === 'object' && !(tpl.basePdf instanceof Uint8Array) && !(tpl.basePdf instanceof ArrayBuffer)) {
      const bp = tpl.basePdf as { width?: number; height?: number };
      if (typeof bp.width !== 'number' || typeof bp.height !== 'number' || bp.width <= 0 || bp.height <= 0) {
        issues.push({
          severity: 'error',
          code: 'INVALID_PAGE_SIZE',
          message: '`basePdf` width and height must be positive numbers in millimeters.',
        });
      } else {
        pageWidthMm = bp.width;
        pageHeightMm = bp.height;
      }
    }

    const allowedPdfmeTypes = [...KNOWN_PDFME_SCHEMA_TYPES, ...Array.from(customSet)];
    const allowedSet = new Set(allowedPdfmeTypes);
    const allowedLowerMap = new Map(allowedPdfmeTypes.map((t) => [t.toLowerCase(), t]));
    const globalNames = new Set<string>();
    let fieldCount = 0;

    tpl.schemas.forEach((pageSchema, pageIndex) => {
      const entries: Array<IPdfmeSchemaItem & { name: string }> = Array.isArray(pageSchema)
        ? (pageSchema as Array<IPdfmeSchemaItem & { name: string }>)
        : Object.entries(pageSchema ?? {}).map(([k, v]) => ({ ...(v as IPdfmeSchemaItem), name: (v as IPdfmeSchemaItem)?.name || k }));

      const pageNames = new Set<string>();
      for (const item of entries) {
        fieldCount++;
        const name = (item?.name ?? '').trim();
        if (!name) {
          issues.push({
            severity: 'error',
            code: 'MISSING_FIELD_NAME',
            message: `Element on page ${pageIndex + 1} is missing a non-empty \`name\`.`,
            pageIndex,
          });
        } else {
          if (pageNames.has(name) || globalNames.has(name)) {
            issues.push({
              severity: 'error',
              code: 'DUPLICATE_FIELD_NAME',
              message: `Duplicate field name "${name}" detected on page ${pageIndex + 1}.`,
              pageIndex,
              fieldName: name,
            });
          }
          pageNames.add(name);
          globalNames.add(name);
        }

        const rawType = String(item?.type ?? '');
        if (!allowedSet.has(rawType) && !allowedLowerMap.has(rawType.toLowerCase())) {
          const suggestion = suggestClosestType(rawType, allowedPdfmeTypes);
          issues.push({
            severity: 'error',
            code: 'UNKNOWN_ELEMENT_TYPE',
            message: suggestion
              ? `Unknown schema type "${rawType}" for field "${name || '(unnamed)'}". Did you mean "${suggestion}"?`
              : `Unknown schema type "${rawType}" for field "${name || '(unnamed)'}".`,
            pageIndex,
            fieldName: name || undefined,
            suggestion,
          });
        } else if (!allowedSet.has(rawType) && allowedLowerMap.has(rawType.toLowerCase())) {
          const exact = allowedLowerMap.get(rawType.toLowerCase())!;
          if (strict) {
            issues.push({
              severity: 'error',
              code: 'UNKNOWN_ELEMENT_TYPE',
              message: `Schema type "${rawType}" has non-canonical casing. Did you mean "${exact}"?`,
              pageIndex,
              fieldName: name || undefined,
              suggestion: exact,
            });
          }
        }

        const posX = item?.position?.x ?? 0;
        const posY = item?.position?.y ?? 0;
        const w = item?.width ?? 0;
        const h = item?.height ?? 0;
        const isLine = rawType.toLowerCase() === 'line';

        if (w <= 0 || h < 0 || (!isLine && h <= 0)) {
          issues.push({
            severity: 'error',
            code: 'INVALID_DIMENSIONS',
            message: `Field "${name || rawType}" has non-positive dimensions (${w} x ${h} mm).`,
            pageIndex,
            fieldName: name || undefined,
          });
        }
        if (posX < -tolMm || posY < -tolMm) {
          issues.push({
            severity: 'error',
            code: 'NEGATIVE_POSITION',
            message: `Field "${name || rawType}" has negative coordinates (${posX}, ${posY} mm).`,
            pageIndex,
            fieldName: name || undefined,
          });
        } else if (posX + w > pageWidthMm + tolMm || posY + h > pageHeightMm + tolMm) {
          issues.push({
            severity: strict ? 'error' : 'warning',
            code: 'OUT_OF_BOUNDS',
            message: `Field "${name || rawType}" (${posX + w} x ${posY + h} mm) exceeds page bounds (${pageWidthMm} x ${pageHeightMm} mm).`,
            pageIndex,
            fieldName: name || undefined,
          });
        }
      }
    });

    const errors = issues.filter((i) => i.severity === 'error');
    const warnings = issues.filter((i) => i.severity === 'warning');
    return {
      valid: errors.length === 0,
      errors,
      warnings,
      issues,
      pageCount: tpl.schemas.length,
      fieldCount,
    };
  }

  // Case 2: Univer `IPdfUnitData` snapshot
  const unit = unitOrTemplate as Partial<IPdfUnitData>;
  if (!unit.document || !Array.isArray(unit.document.pageOrder) || !unit.editState) {
    issues.push({
      severity: 'error',
      code: 'INVALID_TEMPLATE_ROOT',
      message: 'Univer PDF unit must contain `document.pageOrder` and `editState`.',
    });
    return { valid: false, errors: issues, warnings: [], issues, pageCount: 0, fieldCount: 0 };
  }

  const docPageSize = unit.document.pageSize;
  if (!docPageSize || docPageSize.width <= 0 || docPageSize.height <= 0) {
    issues.push({
      severity: 'error',
      code: 'INVALID_PAGE_SIZE',
      message: '`document.pageSize` must have positive width and height in points.',
    });
  }

  const allowedUniverTypes = [...KNOWN_UNIVER_ELEMENT_TYPES, ...KNOWN_PDFME_SCHEMA_TYPES, ...Array.from(customSet)];
  const allowedUniverSet = new Set(allowedUniverTypes);
  const tolPt = mmToPt(tolMm);
  const seenNames = new Set<string>();
  let fieldCount = 0;

  unit.document.pageOrder.forEach((pageId, pageIndex) => {
    const pageMeta = unit.document?.pages?.[pageId];
    const pSize = pageMeta?.pageSize ?? docPageSize ?? { width: 595.28, height: 841.89 };
    const map = unit.editState?.elementsByPage?.[pageId] ?? {};
    const order = unit.editState?.elementOrderByPage?.[pageId] ?? Object.keys(map);

    for (const elementId of order) {
      const el = map[elementId];
      if (!el) continue;
      fieldCount++;
      const fieldName = (el.name || el.formFieldName || el.fieldKey || '').trim();
      if (fieldName) {
        if (seenNames.has(fieldName)) {
          issues.push({
            severity: strict ? 'error' : 'warning',
            code: 'DUPLICATE_FIELD_NAME',
            message: `Duplicate field name "${fieldName}" on page ${pageIndex + 1}.`,
            pageIndex,
            fieldName,
          });
        }
        seenNames.add(fieldName);
      }

      const rawType = String(el.type ?? '');
      if (!allowedUniverSet.has(rawType)) {
        const suggestion = suggestClosestType(rawType, KNOWN_UNIVER_ELEMENT_TYPES);
        issues.push({
          severity: 'error',
          code: 'UNKNOWN_ELEMENT_TYPE',
          message: suggestion
            ? `Unknown element type "${rawType}". Did you mean "${suggestion}"?`
            : `Unknown element type "${rawType}".`,
          pageIndex,
          fieldName: fieldName || el.id,
          suggestion,
        });
      }

      const { left, top, width, height } = el.transform ?? { left: 0, top: 0, width: 0, height: 0 };
      const isLine = el.type === PdfElementType.LINE || (el.type === PdfElementType.SHAPE && el.shapeType === 'line');
      if (width <= 0 || height < 0 || (!isLine && height <= 0)) {
        issues.push({
          severity: 'error',
          code: 'INVALID_DIMENSIONS',
          message: `Element "${fieldName || el.id}" has invalid dimensions (${width} x ${height} pt).`,
          pageIndex,
          fieldName: fieldName || el.id,
        });
      }
      if (left < -tolPt || top < -tolPt) {
        issues.push({
          severity: 'error',
          code: 'NEGATIVE_POSITION',
          message: `Element "${fieldName || el.id}" has negative position (${left}, ${top} pt).`,
          pageIndex,
          fieldName: fieldName || el.id,
        });
      } else if (left + width > pSize.width + tolPt || top + height > pSize.height + tolPt) {
        issues.push({
          severity: strict ? 'error' : 'warning',
          code: 'OUT_OF_BOUNDS',
          message: `Element "${fieldName || el.id}" overflows page bounds (${pSize.width} x ${pSize.height} pt).`,
          pageIndex,
          fieldName: fieldName || el.id,
        });
      }
    }
  });

  const errors = issues.filter((i) => i.severity === 'error');
  const warnings = issues.filter((i) => i.severity === 'warning');
  return {
    valid: errors.length === 0,
    errors,
    warnings,
    issues,
    pageCount: unit.document.pageOrder.length,
    fieldCount,
  };
}

export interface IPdfFieldContractHint {
  fieldName: string;
  pageIndex: number;
  elementType: string;
  expectedInputType:
    | 'string'
    | 'multiVariableJson'
    | 'string[][]'
    | 'boolean'
    | 'option'
    | 'date'
    | 'time'
    | 'dateTime'
    | 'barcode';
  required: boolean;
  readOnly?: boolean;
  variables?: string[];
  options?: string[];
  radioGroupKey?: string;
  columnHeaders?: string[];
  dateFormat?: string;
  barcodeFormat?: string;
  exampleValue: unknown;
}

/**
 * Inspects a Univer `IPdfUnitData` unit or `pdfme` `IPdfmeTemplate` and extracts typed runtime input
 * contract hints for every dynamic field.
 */
export function collectPdfInputContractHints(
  unitOrTemplate: IPdfUnitData | IPdfmeTemplate
): IPdfFieldContractHint[] {
  const hints: IPdfFieldContractHint[] = [];

  if (isPdfmeTemplateLike(unitOrTemplate)) {
    unitOrTemplate.schemas.forEach((pageSchema, pageIndex) => {
      const entries: Array<IPdfmeSchemaItem & { name: string }> = Array.isArray(pageSchema)
        ? (pageSchema as Array<IPdfmeSchemaItem & { name: string }>)
        : Object.entries(pageSchema ?? {}).map(([k, v]) => ({ ...(v as IPdfmeSchemaItem), name: (v as IPdfmeSchemaItem)?.name || k }));

      for (const s of entries) {
        if (!s || !s.name) continue;
        const t = String(s.type || 'text');
        const tLower = t.toLowerCase();
        const readOnly = Boolean(s.readOnly);
        const required = Boolean(s.required);

        if (t === 'multiVariableText') {
          const vars =
            Array.isArray(s.variables) && s.variables.length > 0
              ? [...s.variables]
              : Array.from(new Set(visitTemplateVariables(String(s.text ?? s.content ?? '')).map((m) => m.name)));
          const exObj: Record<string, string> = {};
          vars.forEach((v) => {
            exObj[v] = `<${v}>`;
          });
          hints.push({
            fieldName: s.name,
            pageIndex,
            elementType: t,
            expectedInputType: 'multiVariableJson',
            required,
            readOnly,
            variables: vars,
            exampleValue: JSON.stringify(exObj),
          });
        } else if (tLower === 'table') {
          const cols: string[] = Array.isArray(s.head) ? s.head.map(String) : [];
          hints.push({
            fieldName: s.name,
            pageIndex,
            elementType: t,
            expectedInputType: 'string[][]',
            required,
            readOnly,
            columnHeaders: cols,
            exampleValue: [
              cols.length > 0 ? cols.map((_col: string, idx: number) => `cell_${idx + 1}`) : ['cell_1', 'cell_2'],
            ],
          });
        } else if (t === 'radioGroup') {
          const opts = Array.isArray(s.options) ? s.options.map(String) : [];
          hints.push({
            fieldName: s.name,
            pageIndex,
            elementType: t,
            expectedInputType: s.group ? 'boolean' : 'option',
            required,
            readOnly,
            options: opts.length > 0 ? opts : undefined,
            radioGroupKey: s.group ? String(s.group) : s.name,
            exampleValue: s.group ? 'true' : (opts[0] ?? 'Option1'),
          });
        } else if (tLower === 'checkbox' || tLower === 'circle') {
          hints.push({
            fieldName: s.name,
            pageIndex,
            elementType: t,
            expectedInputType: 'boolean',
            required,
            readOnly,
            exampleValue: 'true',
          });
        } else if (tLower === 'select') {
          const opts = Array.isArray(s.options) ? s.options.map(String) : [];
          hints.push({
            fieldName: s.name,
            pageIndex,
            elementType: t,
            expectedInputType: 'option',
            required,
            readOnly,
            options: opts,
            exampleValue: opts[0] ?? '',
          });
        } else if (t === 'date' || t === 'time' || t === 'dateTime') {
          hints.push({
            fieldName: s.name,
            pageIndex,
            elementType: t,
            expectedInputType: t,
            required,
            readOnly,
            dateFormat: s.format ? String(s.format) : undefined,
            exampleValue:
              t === 'date' ? '2026-05-15' : t === 'time' ? '14:30' : '2026-05-15 14:30',
          });
        } else if (
          [
            'qrcode',
            'ean13',
            'ean8',
            'code39',
            'code128',
            'nw7',
            'codabar',
            'itf14',
            'upca',
            'upce',
            'gs1datamatrix',
            'pdf417',
            'japanpost',
            'datamatrix',
            'gs1-128',
          ].includes(tLower)
        ) {
          hints.push({
            fieldName: s.name,
            pageIndex,
            elementType: t,
            expectedInputType: 'barcode',
            required,
            readOnly,
            barcodeFormat: tLower,
            exampleValue: tLower === 'ean13' ? '6901234567892' : '12345678',
          });
        } else if (!['line', 'rectangle', 'ellipse', 'polygon'].includes(tLower)) {
          hints.push({
            fieldName: s.name,
            pageIndex,
            elementType: t,
            expectedInputType: 'string',
            required,
            readOnly,
            exampleValue: s.content ?? '',
          });
        }
      }
    });
    return hints;
  }

  const unit = unitOrTemplate;
  unit.document.pageOrder.forEach((pageId, pageIndex) => {
    const map = unit.editState.elementsByPage[pageId] ?? {};
    const order = unit.editState.elementOrderByPage[pageId] ?? Object.keys(map);
    for (const id of order) {
      const el = map[id];
      if (!el || el.hidden) continue;
      const fieldName = el.formFieldName || el.fieldKey || el.bindingField || el.name;
      if (!fieldName) continue;
      const required = Boolean(el.required);
      const readOnly = Boolean(el.locked);

      if (el.type === PdfElementType.TEXT) {
        const vars =
          el.requiredVariables && el.requiredVariables.length > 0
            ? [...el.requiredVariables]
            : Array.from(new Set(visitTemplateVariables(el.content || '').map((m) => m.name)));
        if (vars.length > 0) {
          const ex: Record<string, string> = {};
          vars.forEach((v) => {
            ex[v] = `<${v}>`;
          });
          hints.push({
            fieldName,
            pageIndex,
            elementType: PdfElementType.TEXT,
            expectedInputType: 'multiVariableJson',
            required,
            readOnly,
            variables: vars,
            exampleValue: ex,
          });
        } else {
          hints.push({
            fieldName,
            pageIndex,
            elementType: PdfElementType.TEXT,
            expectedInputType: 'string',
            required,
            readOnly,
            exampleValue: el.content || '',
          });
        }
      } else if (el.type === PdfElementType.TABLE) {
        const cols = (el.columns ?? []).map((c) => c.header);
        hints.push({
          fieldName,
          pageIndex,
          elementType: PdfElementType.TABLE,
          expectedInputType: 'string[][]',
          required,
          readOnly,
          columnHeaders: cols,
          exampleValue: [cols.map((_, ci) => `cell_${ci + 1}`)],
        });
      } else if (el.type === PdfElementType.RADIO_GROUP) {
        hints.push({
          fieldName,
          pageIndex,
          elementType: PdfElementType.RADIO_GROUP,
          expectedInputType: 'option',
          required,
          readOnly,
          options: el.options,
          radioGroupKey: String(el.metadata?.radioGroup ?? fieldName),
          exampleValue: el.options?.[0] ?? '',
        });
      } else if (el.type === PdfElementType.SELECT) {
        hints.push({
          fieldName,
          pageIndex,
          elementType: PdfElementType.SELECT,
          expectedInputType: 'option',
          required,
          readOnly,
          options: el.options,
          exampleValue: el.options?.[0] ?? '',
        });
      } else if (el.type === PdfElementType.CHECKBOX || el.type === PdfElementType.CIRCLE_MARK) {
        hints.push({
          fieldName,
          pageIndex,
          elementType: el.type,
          expectedInputType: 'boolean',
          required,
          readOnly,
          exampleValue: true,
        });
      } else if (el.type === PdfElementType.DATE_TIME) {
        const kind = el.dateKind ?? 'dateTime';
        hints.push({
          fieldName,
          pageIndex,
          elementType: PdfElementType.DATE_TIME,
          expectedInputType: kind,
          required,
          readOnly,
          dateFormat: el.format,
          exampleValue:
            kind === 'date' ? '2026-05-15' : kind === 'time' ? '14:30' : '2026-05-15 14:30',
        });
      } else if (el.type === PdfElementType.BARCODE || el.type === PdfElementType.QRCODE) {
        const fmt = el.type === PdfElementType.QRCODE ? 'qrcode' : String(el.barcodeFormat ?? 'code128').toLowerCase();
        hints.push({
          fieldName,
          pageIndex,
          elementType: el.type,
          expectedInputType: 'barcode',
          required,
          readOnly,
          barcodeFormat: fmt,
          exampleValue: fmt === 'ean13' ? '6901234567892' : '12345678',
        });
      }
    }
  });

  return hints;
}

export interface IPdfInputContractViolation {
  recordIndex: number;
  fieldName: string;
  code:
    | 'REQUIRED_FIELD_MISSING'
    | 'INVALID_MULTI_VARIABLE_JSON'
    | 'MISSING_MULTI_VARIABLE_KEY'
    | 'INVALID_TABLE_INPUT'
    | 'TABLE_COLUMN_COUNT_MISMATCH'
    | 'RADIO_GROUP_MUTUAL_EXCLUSION'
    | 'INVALID_OPTION_VALUE'
    | 'INVALID_CALENDAR_DATE'
    | 'INVALID_TIME_VALUE'
    | 'INVALID_BARCODE_PAYLOAD'
    | 'INVALID_BARCODE_CHECK_DIGIT';
  message: string;
}

export interface IPdfInputContractValidationResult {
  valid: boolean;
  violations: IPdfInputContractViolation[];
  hints: IPdfFieldContractHint[];
}

function isLeapYear(year: number): boolean {
  return (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0;
}

function validateStrictCalendarDatePart(raw: string): boolean {
  const s = raw.trim();
  // Match YYYY-MM-DD or YYYY/MM/DD or YYYY.MM.DD
  let year = 0;
  let month = 0;
  let day = 0;

  const ymd = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/.exec(s);
  if (ymd) {
    year = Number(ymd[1]);
    month = Number(ymd[2]);
    day = Number(ymd[3]);
  } else {
    const compact = /^(\d{4})(\d{2})(\d{2})$/.exec(s);
    if (compact) {
      year = Number(compact[1]);
      month = Number(compact[2]);
      day = Number(compact[3]);
    } else {
      return false;
    }
  }

  if (year < 1000 || year > 9999 || month < 1 || month > 12 || day < 1) {
    return false;
  }
  const daysInMonths = [31, isLeapYear(year) ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
  return day <= daysInMonths[month - 1];
}

function validateStrictTimePart(raw: string): boolean {
  const s = raw.trim();
  const m = /^(\d{1,2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?(?:\s*(AM|PM|am|pm|Z|[+-]\d{2}:?\d{2}))?$/.exec(s);
  if (!m) return false;
  const hh = Number(m[1]);
  const mm = Number(m[2]);
  const ss = m[3] !== undefined ? Number(m[3]) : 0;
  const ampm = m[4]?.toUpperCase();
  if (ampm === 'AM' || ampm === 'PM') {
    if (hh < 1 || hh > 12) return false;
  } else if (hh < 0 || hh > 23) {
    return false;
  }
  return mm >= 0 && mm <= 59 && ss >= 0 && ss <= 59;
}

function validateStrictDateTimeValue(
  raw: string,
  kind: 'date' | 'time' | 'dateTime'
): { ok: boolean; errorKind?: 'date' | 'time' } {
  const trimmed = raw.trim();
  if (!trimmed) return { ok: true };
  if (kind === 'date') {
    const dateOnly = trimmed.split(/[T\s]/)[0];
    return validateStrictCalendarDatePart(dateOnly) ? { ok: true } : { ok: false, errorKind: 'date' };
  }
  if (kind === 'time') {
    return validateStrictTimePart(trimmed) ? { ok: true } : { ok: false, errorKind: 'time' };
  }
  const parts = trimmed.split(/[T\s]+/);
  if (parts.length < 2) {
    return validateStrictCalendarDatePart(parts[0]) ? { ok: true } : { ok: false, errorKind: 'date' };
  }
  if (!validateStrictCalendarDatePart(parts[0])) {
    return { ok: false, errorKind: 'date' };
  }
  if (!validateStrictTimePart(parts.slice(1).join(' '))) {
    return { ok: false, errorKind: 'time' };
  }
  return { ok: true };
}

function computeGs1Mod10CheckDigit(dataDigits: string): number {
  let sum = 0;
  const len = dataDigits.length;
  for (let i = 0; i < len; i++) {
    const digit = dataDigits.charCodeAt(len - 1 - i) - 48;
    const weight = i % 2 === 0 ? 3 : 1;
    sum += digit * weight;
  }
  return (10 - (sum % 10)) % 10;
}

function validateBarcodeInputForSymbology(
  rawValue: string,
  symbology: string
): { valid: boolean; code?: 'INVALID_BARCODE_PAYLOAD' | 'INVALID_BARCODE_CHECK_DIGIT'; message?: string } {
  const val = rawValue.trim();
  if (!val) return { valid: true };
  const fmt = symbology.toLowerCase().replace(/[_\s]/g, '');

  if (fmt === 'ean13') {
    if (!/^\d{12,13}$/.test(val)) {
      return {
        valid: false,
        code: 'INVALID_BARCODE_PAYLOAD',
        message: `EAN-13 requires 12 or 13 numeric digits, received "${val}".`,
      };
    }
    if (val.length === 13) {
      const expected = computeGs1Mod10CheckDigit(val.slice(0, 12));
      if (Number(val[12]) !== expected) {
        return {
          valid: false,
          code: 'INVALID_BARCODE_CHECK_DIGIT',
          message: `EAN-13 check digit mismatch for "${val}" (expected ${expected}, got ${val[12]}).`,
        };
      }
    }
    return { valid: true };
  }

  if (fmt === 'ean8') {
    if (!/^\d{7,8}$/.test(val)) {
      return {
        valid: false,
        code: 'INVALID_BARCODE_PAYLOAD',
        message: `EAN-8 requires 7 or 8 numeric digits, received "${val}".`,
      };
    }
    if (val.length === 8) {
      const expected = computeGs1Mod10CheckDigit(val.slice(0, 7));
      if (Number(val[7]) !== expected) {
        return {
          valid: false,
          code: 'INVALID_BARCODE_CHECK_DIGIT',
          message: `EAN-8 check digit mismatch for "${val}" (expected ${expected}, got ${val[7]}).`,
        };
      }
    }
    return { valid: true };
  }

  if (fmt === 'upca') {
    if (!/^\d{11,12}$/.test(val)) {
      return {
        valid: false,
        code: 'INVALID_BARCODE_PAYLOAD',
        message: `UPC-A requires 11 or 12 numeric digits, received "${val}".`,
      };
    }
    if (val.length === 12) {
      const expected = computeGs1Mod10CheckDigit(val.slice(0, 11));
      if (Number(val[11]) !== expected) {
        return {
          valid: false,
          code: 'INVALID_BARCODE_CHECK_DIGIT',
          message: `UPC-A check digit mismatch for "${val}" (expected ${expected}, got ${val[11]}).`,
        };
      }
    }
    return { valid: true };
  }

  if (fmt === 'upce') {
    if (!/^\d{6,8}$/.test(val)) {
      return {
        valid: false,
        code: 'INVALID_BARCODE_PAYLOAD',
        message: `UPC-E requires 6 to 8 numeric digits, received "${val}".`,
      };
    }
    if (val.length === 8 && val[0] !== '0' && val[0] !== '1') {
      return {
        valid: false,
        code: 'INVALID_BARCODE_PAYLOAD',
        message: `8-digit UPC-E must start with number system 0 or 1, received "${val}".`,
      };
    }
    return { valid: true };
  }

  if (fmt === 'itf14') {
    if (!/^\d{13,14}$/.test(val)) {
      return {
        valid: false,
        code: 'INVALID_BARCODE_PAYLOAD',
        message: `ITF-14 requires 13 or 14 numeric digits, received "${val}".`,
      };
    }
    if (val.length === 14) {
      const expected = computeGs1Mod10CheckDigit(val.slice(0, 13));
      if (Number(val[13]) !== expected) {
        return {
          valid: false,
          code: 'INVALID_BARCODE_CHECK_DIGIT',
          message: `ITF-14 check digit mismatch for "${val}" (expected ${expected}, got ${val[13]}).`,
        };
      }
    }
    return { valid: true };
  }

  if (fmt === 'code39') {
    if (!/^[0-9A-Z\-. $/+%]+$/.test(val)) {
      return {
        valid: false,
        code: 'INVALID_BARCODE_PAYLOAD',
        message: `CODE39 allows only [0-9A-Z-. $/+%], received "${val}".`,
      };
    }
    return { valid: true };
  }

  if (fmt === 'nw7' || fmt === 'codabar') {
    if (!/^[A-Da-d]?[0-9\-$:/.+]+[A-Da-d]?$/.test(val)) {
      return {
        valid: false,
        code: 'INVALID_BARCODE_PAYLOAD',
        message: `NW-7 / Codabar allows digits, [-$:/.+], and optional A-D start/stop guards, received "${val}".`,
      };
    }
    return { valid: true };
  }

  if (fmt === 'japanpost') {
    if (!/^[0-9A-Z-]+$/.test(val)) {
      return {
        valid: false,
        code: 'INVALID_BARCODE_PAYLOAD',
        message: `Japan Post 4-state barcode allows only [0-9A-Z-], received "${val}".`,
      };
    }
    return { valid: true };
  }

  if (fmt === 'code128' || fmt === 'gs1-128' || fmt === 'gs1128') {
    for (let i = 0; i < val.length; i++) {
      if (val.charCodeAt(i) > 127) {
        return {
          valid: false,
          code: 'INVALID_BARCODE_PAYLOAD',
          message: `CODE128 requires 7-bit ASCII characters (0x00..0x7F), received "${val}".`,
        };
      }
    }
  }

  return { valid: true };
}

/**
 * Validates runtime input records against a template's field contracts:
 * - `multiVariableText` JSON/object structure & required variable keys
 * - `table` `string[][]` 2D string matrix & column count alignment
 * - `radioGroup` mutual exclusion (both `group`-linked boolean radios and option-list radios)
 * - `date / time / dateTime` strict Gregorian calendar validity (rejecting e.g. `2026-02-30`)
 * - Barcode symbology character sets & GS1/UPC Modulo-10 check digits
 */
export function validatePdfInputContract(
  unitOrTemplate: IPdfUnitData | IPdfmeTemplate,
  inputs: Record<string, unknown> | Array<Record<string, unknown>>
): IPdfInputContractValidationResult {
  const hints = collectPdfInputContractHints(unitOrTemplate);
  const records = Array.isArray(inputs) ? inputs : [inputs ?? {}];
  const violations: IPdfInputContractViolation[] = [];

  // Group radio fields sharing `radioGroupKey` (when multiple boolean radio fields share a group)
  const radioGroupsMap = new Map<string, IPdfFieldContractHint[]>();
  for (const h of hints) {
    if (h.radioGroupKey) {
      const list = radioGroupsMap.get(h.radioGroupKey) ?? [];
      list.push(h);
      radioGroupsMap.set(h.radioGroupKey, list);
    }
  }

  records.forEach((rec, recordIndex) => {
    const safeRec = rec && typeof rec === 'object' ? rec : {};

    // Check grouped boolean radio mutual exclusion
    for (const [groupName, members] of radioGroupsMap.entries()) {
      if (members.length <= 1) continue;
      const activeMembers = members.filter((m) => {
        const v = safeRec[m.fieldName];
        return v === true || v === 'true' || v === '1' || v === 1;
      });
      if (activeMembers.length > 1) {
        violations.push({
          recordIndex,
          fieldName: groupName,
          code: 'RADIO_GROUP_MUTUAL_EXCLUSION',
          message: `Radio group "${groupName}" allows at most 1 active selection, but ${activeMembers.length} fields are selected (${activeMembers.map((m) => m.fieldName).join(', ')}).`,
        });
      }
    }

    for (const hint of hints) {
      const rawVal = safeRec[hint.fieldName];
      const isEmpty =
        rawVal === undefined ||
        rawVal === null ||
        (typeof rawVal === 'string' && rawVal.trim() === '');

      if (isEmpty) {
        if (hint.required && hint.expectedInputType === 'multiVariableJson' && hint.variables?.length) {
          // Also allow top-level variable keys on Univer units when the field itself wasn't passed as a nested dict
          const missingTopLevel = hint.variables.filter((v) => {
            const tv = safeRec[v];
            return tv === undefined || tv === null || String(tv).trim() === '';
          });
          if (missingTopLevel.length > 0) {
            violations.push({
              recordIndex,
              fieldName: hint.fieldName,
              code: 'MISSING_MULTI_VARIABLE_KEY',
              message: `Field "${hint.fieldName}" is missing required variable(s): ${missingTopLevel.join(', ')}.`,
            });
          }
        } else if (hint.required) {
          violations.push({
            recordIndex,
            fieldName: hint.fieldName,
            code: 'REQUIRED_FIELD_MISSING',
            message: `Required field "${hint.fieldName}" is missing or empty.`,
          });
        }
        continue;
      }

      if (hint.expectedInputType === 'multiVariableJson') {
        let parsedObj: Record<string, unknown> | null = null;
        if (typeof rawVal === 'string') {
          if (!mayBeJson(rawVal)) {
            violations.push({
              recordIndex,
              fieldName: hint.fieldName,
              code: 'INVALID_MULTI_VARIABLE_JSON',
              message: `Field "${hint.fieldName}" expects a JSON object string for multiVariableText.`,
            });
            continue;
          }
          try {
            const parsed = JSON.parse(rawVal);
            if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
              parsedObj = parsed as Record<string, unknown>;
            }
          } catch {
            parsedObj = null;
          }
        } else if (typeof rawVal === 'object' && !Array.isArray(rawVal)) {
          parsedObj = rawVal as Record<string, unknown>;
        }

        if (!parsedObj) {
          violations.push({
            recordIndex,
            fieldName: hint.fieldName,
            code: 'INVALID_MULTI_VARIABLE_JSON',
            message: `Field "${hint.fieldName}" expects a valid key-value JSON object.`,
          });
          continue;
        }

        for (const reqKey of hint.variables ?? []) {
          const kv = parsedObj[reqKey];
          if (kv === undefined || kv === null || (hint.required && String(kv).trim() === '')) {
            violations.push({
              recordIndex,
              fieldName: hint.fieldName,
              code: 'MISSING_MULTI_VARIABLE_KEY',
              message: `Field "${hint.fieldName}" is missing variable key "${reqKey}".`,
            });
          }
        }
      } else if (hint.expectedInputType === 'string[][]') {
        let matrix: unknown = rawVal;
        if (typeof rawVal === 'string') {
          try {
            matrix = JSON.parse(rawVal);
          } catch {
            violations.push({
              recordIndex,
              fieldName: hint.fieldName,
              code: 'INVALID_TABLE_INPUT',
              message: `Table field "${hint.fieldName}" expects string[][] or a valid JSON string[][] array.`,
            });
            continue;
          }
        }

        if (!Array.isArray(matrix)) {
          violations.push({
            recordIndex,
            fieldName: hint.fieldName,
            code: 'INVALID_TABLE_INPUT',
            message: `Table field "${hint.fieldName}" must be a 2D array (string[][]).`,
          });
          continue;
        }

        for (let rIdx = 0; rIdx < matrix.length; rIdx++) {
          const row = matrix[rIdx];
          if (!Array.isArray(row) || !row.every((cell) => typeof cell === 'string')) {
            violations.push({
              recordIndex,
              fieldName: hint.fieldName,
              code: 'INVALID_TABLE_INPUT',
              message: `Row ${rIdx} of table "${hint.fieldName}" must be an array of strings (string[]).`,
            });
            break;
          }
          if (hint.columnHeaders && hint.columnHeaders.length > 0 && row.length !== hint.columnHeaders.length) {
            violations.push({
              recordIndex,
              fieldName: hint.fieldName,
              code: 'TABLE_COLUMN_COUNT_MISMATCH',
              message: `Row ${rIdx} of table "${hint.fieldName}" has ${row.length} cell(s), expected ${hint.columnHeaders.length}.`,
            });
            break;
          }
        }
      } else if (hint.expectedInputType === 'option') {
        if (Array.isArray(rawVal)) {
          if (rawVal.length > 1) {
            violations.push({
              recordIndex,
              fieldName: hint.fieldName,
              code: 'RADIO_GROUP_MUTUAL_EXCLUSION',
              message: `Field "${hint.fieldName}" allows only a single selected option, received ${rawVal.length}.`,
            });
          }
        } else if (hint.options && hint.options.length > 0 && !hint.options.includes(String(rawVal))) {
          violations.push({
            recordIndex,
            fieldName: hint.fieldName,
            code: 'INVALID_OPTION_VALUE',
            message: `Value "${String(rawVal)}" for "${hint.fieldName}" is not one of [${hint.options.join(', ')}].`,
          });
        }
      } else if (
        hint.expectedInputType === 'date' ||
        hint.expectedInputType === 'time' ||
        hint.expectedInputType === 'dateTime'
      ) {
        const dtCheck = validateStrictDateTimeValue(String(rawVal), hint.expectedInputType);
        if (!dtCheck.ok) {
          violations.push({
            recordIndex,
            fieldName: hint.fieldName,
            code: dtCheck.errorKind === 'time' ? 'INVALID_TIME_VALUE' : 'INVALID_CALENDAR_DATE',
            message: `Invalid ${hint.expectedInputType} value "${String(rawVal)}" for field "${hint.fieldName}".`,
          });
        }
      } else if (hint.expectedInputType === 'barcode' && hint.barcodeFormat) {
        const bcCheck = validateBarcodeInputForSymbology(String(rawVal), hint.barcodeFormat);
        if (!bcCheck.valid && bcCheck.code) {
          violations.push({
            recordIndex,
            fieldName: hint.fieldName,
            code: bcCheck.code,
            message: bcCheck.message ?? `Invalid barcode value "${String(rawVal)}".`,
          });
        }
      }
    }
  });

  return {
    valid: violations.length === 0,
    violations,
    hints,
  };
}

function isPrivateIpv4Octets(octets: number[]): boolean {
  if (octets.length !== 4 || octets.some((o) => !Number.isInteger(o) || o < 0 || o > 255)) {
    return true;
  }
  const [a, b, c] = octets;
  if (a === 0) return true; // 0.0.0.0/8
  if (a === 10) return true; // 10.0.0.0/8 RFC1918
  if (a === 127) return true; // 127.0.0.0/8 loopback
  if (a === 169 && b === 254) return true; // 169.254.0.0/16 link-local / cloud metadata
  if (a === 172 && b >= 16 && b <= 31) return true; // 172.16.0.0/12 RFC1918
  if (a === 192 && b === 168) return true; // 192.168.0.0/16 RFC1918
  if (a === 100 && b >= 64 && b <= 127) return true; // 100.64.0.0/10 CGNAT
  if (a === 192 && b === 0 && (c === 0 || c === 2)) return true; // IANA / TEST-NET-1
  if (a === 198 && (b === 18 || b === 19 || (b === 51 && c === 100))) return true; // Benchmark / TEST-NET-2
  if (a === 203 && b === 0 && c === 113) return true; // TEST-NET-3
  if (a >= 224) return true; // Multicast / reserved
  return false;
}

/**
 * SSRF-safe URL validator for remote font downloads.
 * Rejects non-HTTP(S) schemes, embedded credentials, `localhost` / `.local` / `.internal` hostnames,
 * IPv4 loopback/private/link-local/metadata ranges, integer/hex IP encodings, and IPv6 loopback/unique-local/link-local addresses.
 */
export function isFontUrlSafeToFetch(rawUrl: string): boolean {
  if (!rawUrl || typeof rawUrl !== 'string') return false;
  let parsed: URL;
  try {
    parsed = new URL(rawUrl.trim());
  } catch {
    return false;
  }

  if (parsed.protocol !== 'https:' && parsed.protocol !== 'http:') {
    return false;
  }
  if (parsed.username || parsed.password) {
    return false;
  }

  const hostRaw = parsed.hostname.trim().toLowerCase().replace(/\.$/, '');
  if (!hostRaw) return false;

  if (
    hostRaw === 'localhost' ||
    hostRaw.endsWith('.localhost') ||
    hostRaw.endsWith('.local') ||
    hostRaw.endsWith('.internal') ||
    hostRaw.endsWith('. nip.io'.trim()) ||
    hostRaw === 'metadata.google.internal'
  ) {
    return false;
  }

  // IPv6 literal `[...]`
  if (hostRaw.startsWith('[') && hostRaw.endsWith(']')) {
    const ipv6 = hostRaw.slice(1, -1);
    if (
      ipv6 === '::1' ||
      ipv6 === '0:0:0:0:0:0:0:1' ||
      ipv6 === '::' ||
      ipv6 === '0:0:0:0:0:0:0:0' ||
      /^fc/i.test(ipv6) ||
      /^fd/i.test(ipv6) ||
      /^fe[89ab]/i.test(ipv6) ||
      ipv6.includes('::ffff:') ||
      /^::ffff:/i.test(ipv6)
    ) {
      return false;
    }
    // Normalized IPv4-mapped IPv6 in URL parser (e.g. `::ffff:7f00:1`)
    const mappedHex = /^::ffff:([0-9a-f]{1,4}):([0-9a-f]{1,4})$/i.exec(ipv6);
    if (mappedHex) {
      const hi = parseInt(mappedHex[1], 16);
      const lo = parseInt(mappedHex[2], 16);
      if (isPrivateIpv4Octets([(hi >> 8) & 0xff, hi & 0xff, (lo >> 8) & 0xff, lo & 0xff])) {
        return false;
      }
    }
    return true;
  }

  // Single-integer, octal, or hex IPv4 bypass forms (e.g. `2130706433`, `0x7f000001`, `0177.0.0.1`)
  if (/^(?:0x[0-9a-f]+|\d+)$/i.test(hostRaw)) {
    return false;
  }

  const parts = hostRaw.split('.');
  if (parts.length === 4 && parts.every((p) => /^(?:0x[0-9a-f]+|\d+)$/i.test(p))) {
    if (parts.some((p) => p.startsWith('0x') || (p.length > 1 && p.startsWith('0')))) {
      return false;
    }
    const octets = parts.map((p) => Number(p));
    return !isPrivateIpv4Octets(octets);
  }

  return true;
}

export interface IPdfFontDoctorInputEntry {
  data: Uint8Array | ArrayBuffer | string;
  fallback?: boolean;
}

export interface IDiagnosePdfFontsOptions {
  fonts?: Record<string, IPdfFontDoctorInputEntry>;
  inputs?: Record<string, unknown> | Array<Record<string, unknown>>;
}

export interface IPdfFontDiagnosticIssue {
  severity: 'error' | 'warning';
  code:
    | 'MISSING_FONT'
    | 'CJK_WITHOUT_EMBEDDED_FONT'
    | 'MULTIPLE_FALLBACK_FONTS'
    | 'NO_FALLBACK_FONT'
    | 'GOOGLE_FONTS_CSS_URL'
    | 'UNSAFE_FONT_URL'
    | 'OTF_CFF_FONT_DETECTED'
    | 'TTC_COLLECTION_FONT_DETECTED'
    | 'WOFF_FONT_DETECTED'
    | 'CORRUPT_FONT_BINARY'
    | 'MISSING_GLYPH_COVERAGE';
  fontName?: string;
  message: string;
  missingChars?: string[];
}

export interface IPdfFontDiagnosisReport {
  healthy: boolean;
  referencedFonts: string[];
  registeredFonts: string[];
  hasCJKContent: boolean;
  issues: IPdfFontDiagnosticIssue[];
  errors: IPdfFontDiagnosticIssue[];
  warnings: IPdfFontDiagnosticIssue[];
}

const STANDARD_PDF_FONT_FAMILIES = new Set([
  'helvetica',
  'helvetica-bold',
  'helvetica-oblique',
  'helvetica-boldoblique',
  'times',
  'times-roman',
  'times-bold',
  'times-italic',
  'times-bolditalic',
  'courier',
  'courier-bold',
  'courier-oblique',
  'courier-boldoblique',
  'symbol',
  'zapfdingbats',
  'sans-serif',
  'serif',
  'monospace',
]);

function decodeDataUriToUint8(dataUri: string): Uint8Array | null {
  const commaIdx = dataUri.indexOf(',');
  if (commaIdx < 0) return null;
  const b64 = dataUri.slice(commaIdx + 1);
  try {
    if (typeof Buffer !== 'undefined') {
      return new Uint8Array(Buffer.from(b64, 'base64'));
    }
    const bin = atob(b64);
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  } catch {
    return null;
  }
}

/**
 * Diagnoses font configuration, CJK readiness, Google Fonts CSS URLs, SSRF URL safety,
 * `.otf` / `.ttc` / `.woff` binary formats, and TrueType `cmap` glyph coverage against template + input text.
 */
export function diagnosePdfFonts(
  unitOrTemplate: IPdfUnitData | IPdfmeTemplate,
  options?: IDiagnosePdfFontsOptions
): IPdfFontDiagnosisReport {
  const issues: IPdfFontDiagnosticIssue[] = [];
  const referencedSet = new Set<string>();

  if (isPdfmeTemplateLike(unitOrTemplate)) {
    for (const pageSchema of unitOrTemplate.schemas) {
      const entries: IPdfmeSchemaItem[] = Array.isArray(pageSchema)
        ? pageSchema
        : Object.values(pageSchema ?? {});
      for (const s of entries) {
        if (s?.fontName && typeof s.fontName === 'string') {
          referencedSet.add(s.fontName.trim());
        }
      }
    }
  } else {
    for (const pageId of unitOrTemplate.document.pageOrder) {
      const map = unitOrTemplate.editState.elementsByPage[pageId] ?? {};
      for (const el of Object.values(map)) {
        const fam = (el as { style?: { fontFamily?: string } })?.style?.fontFamily;
        if (fam) {
          const primary = fam.split(',')[0].trim().replace(/^['"]|['"]$/g, '');
          if (primary) referencedSet.add(primary);
        }
      }
    }
  }

  const combinedFonts: Record<string, IPdfFontDoctorInputEntry> = { ...(options?.fonts ?? {}) };
  if (!isPdfmeTemplateLike(unitOrTemplate) && unitOrTemplate.resourceBindings) {
    for (const binding of Object.values(unitOrTemplate.resourceBindings)) {
      if (binding.type === 'font' && binding.name && binding.dataUri && !combinedFonts[binding.name]) {
        combinedFonts[binding.name] = {
          data: binding.dataUri,
          fallback: Object.keys(combinedFonts).length === 0,
        };
      }
    }
  }

  const registeredNames = Object.keys(combinedFonts);
  const registeredLower = new Set(registeredNames.map((n) => n.toLowerCase()));

  if (registeredNames.length > 0) {
    const fallbackEntries = Object.entries(combinedFonts).filter(([, cfg]) => cfg.fallback);
    if (fallbackEntries.length > 1) {
      issues.push({
        severity: 'error',
        code: 'MULTIPLE_FALLBACK_FONTS',
        message: `Exactly one font may be marked \`fallback: true\`, found ${fallbackEntries.length} (${fallbackEntries.map(([k]) => k).join(', ')}).`,
      });
    } else if (fallbackEntries.length === 0) {
      issues.push({
        severity: 'warning',
        code: 'NO_FALLBACK_FONT',
        message: 'No font is marked `fallback: true`; unmapped characters may fail to render.',
      });
    }
  }

  for (const refName of referencedSet) {
    if (
      !registeredLower.has(refName.toLowerCase()) &&
      !STANDARD_PDF_FONT_FAMILIES.has(refName.toLowerCase())
    ) {
      issues.push({
        severity: 'error',
        code: 'MISSING_FONT',
        fontName: refName,
        message: `Template references font "${refName}", which is not registered in \`fonts\`.`,
      });
    }
  }

  const tplCjk = detectCJKInPdfTemplate(unitOrTemplate);
  const inpCjk = options?.inputs ? detectCJKInPdfInputs(options.inputs) : null;
  const hasCJKContent = tplCjk.hasCJK || Boolean(inpCjk?.hasCJK);

  if (hasCJKContent && registeredNames.length === 0) {
    issues.push({
      severity: 'warning',
      code: 'CJK_WITHOUT_EMBEDDED_FONT',
      message:
        'CJK characters were detected without an embedded custom `.ttf` font. Provide a CJK TrueType font or enable `cjkTextMode: "cid-vector"`.',
    });
  }

  const allUsedChars = new Set<string>([
    ...tplCjk.uniqueChars,
    ...(inpCjk?.uniqueChars ?? []),
  ]);
  const unionMappedCodePoints = new Set<number>();
  let inspectedAnyTtf = false;

  for (const [fontName, entry] of Object.entries(combinedFonts)) {
    const rawData = entry.data;
    let fontBytes: Uint8Array | null = null;

    if (typeof rawData === 'string') {
      const trimmed = rawData.trim();
      if (trimmed.startsWith('data:')) {
        fontBytes = decodeDataUriToUint8(trimmed);
      } else {
        if (/fonts\.googleapis\.com\/css2?/i.test(trimmed) || /\.css(?:\?|$)/i.test(trimmed)) {
          issues.push({
            severity: 'error',
            code: 'GOOGLE_FONTS_CSS_URL',
            fontName,
            message: `Font "${fontName}" points to a CSS stylesheet ("${trimmed}") instead of a direct \`.ttf\` binary URL.`,
          });
          continue;
        }
        if (/\.otf(?:\?|$)/i.test(trimmed)) {
          issues.push({
            severity: 'warning',
            code: 'OTF_CFF_FONT_DETECTED',
            fontName,
            message: `Font "${fontName}" URL ends with \`.otf\`; TrueType (\`.ttf\`) outlines are recommended for subsetting.`,
          });
        } else if (/\.ttc(?:\?|$)/i.test(trimmed)) {
          issues.push({
            severity: 'warning',
            code: 'TTC_COLLECTION_FONT_DETECTED',
            fontName,
            message: `Font "${fontName}" URL ends with \`.ttc\` (TrueType Collection); extract a single \`.ttf\` face for subsetting.`,
          });
        }
        if (!isFontUrlSafeToFetch(trimmed)) {
          issues.push({
            severity: 'error',
            code: 'UNSAFE_FONT_URL',
            fontName,
            message: `Font "${fontName}" URL ("${trimmed}") is blocked by SSRF safety policy (non-HTTP(S) or private/loopback host).`,
          });
        }
      }
    } else if (rawData instanceof Uint8Array) {
      fontBytes = rawData;
    } else if (rawData instanceof ArrayBuffer) {
      fontBytes = new Uint8Array(rawData);
    }

    if (fontBytes && fontBytes.byteLength >= 4) {
      const tag =
        String.fromCharCode(fontBytes[0], fontBytes[1], fontBytes[2], fontBytes[3]);
      const magicU32 = new DataView(
        fontBytes.buffer,
        fontBytes.byteOffset,
        fontBytes.byteLength
      ).getUint32(0, false);

      if (tag === 'OTTO') {
        issues.push({
          severity: 'warning',
          code: 'OTF_CFF_FONT_DETECTED',
          fontName,
          message: `Font "${fontName}" has OpenType CFF ("OTTO") outlines; \`subset-ttf\` requires TrueType \`glyf\`/\`loca\` tables.`,
        });
      } else if (tag === 'ttcf') {
        issues.push({
          severity: 'warning',
          code: 'TTC_COLLECTION_FONT_DETECTED',
          fontName,
          message: `Font "${fontName}" is a TrueType Collection ("ttcf"); extract an individual \`.ttf\` font stream.`,
        });
      } else if (tag === 'wOFF' || tag === 'wOF2') {
        issues.push({
          severity: 'error',
          code: 'WOFF_FONT_DETECTED',
          fontName,
          message: `Font "${fontName}" is compressed WebFont ("${tag}"); provide an uncompressed \`.ttf\` binary.`,
        });
      } else if (magicU32 === 0x00010000 || tag === 'true') {
        try {
          inspectTrueTypeFont(fontBytes);
          const mapped = getTrueTypeMappedCodePoints(fontBytes);
          inspectedAnyTtf = true;
          mapped.forEach((cp) => unionMappedCodePoints.add(cp));
        } catch (err) {
          issues.push({
            severity: 'error',
            code: 'CORRUPT_FONT_BINARY',
            fontName,
            message: `Font "${fontName}" failed TrueType table inspection: ${err instanceof Error ? err.message : String(err)}`,
          });
        }
      } else {
        issues.push({
          severity: 'error',
          code: 'CORRUPT_FONT_BINARY',
          fontName,
          message: `Font "${fontName}" does not have a valid TrueType/OpenType header.`,
        });
      }
    }
  }

  if (inspectedAnyTtf && allUsedChars.size > 0) {
    const missingChars: string[] = [];
    for (const ch of allUsedChars) {
      const cp = ch.codePointAt(0);
      if (cp !== undefined && !unionMappedCodePoints.has(cp)) {
        missingChars.push(ch);
      }
    }
    if (missingChars.length > 0) {
      issues.push({
        severity: 'warning',
        code: 'MISSING_GLYPH_COVERAGE',
        message: `Registered TrueType font(s) are missing ${missingChars.length} character glyph(s): ${missingChars.slice(0, 12).join('')}.`,
        missingChars,
      });
    }
  }

  const errors = issues.filter((i) => i.severity === 'error');
  const warnings = issues.filter((i) => i.severity === 'warning');
  return {
    healthy: errors.length === 0,
    referencedFonts: Array.from(referencedSet),
    registeredFonts: registeredNames,
    hasCJKContent,
    issues,
    errors,
    warnings,
  };
}
