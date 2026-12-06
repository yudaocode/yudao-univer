import type { IBoardFrameElement, IBoardUnitData } from '../types/board-data';
import { escapeXml, exportBoardToSvg } from './board-svg-exporter';

export type BoardPrintScope = 'board' | 'selection' | 'frames';
export type BoardPrintOrientation = 'landscape' | 'portrait';
export type BoardPrintDpiScale = 1 | 2 | 3 | 4;
export type BoardPrintBackgroundMode = 'grid' | 'white' | 'transparent';
export type BoardPrintExportFormat = 'png' | 'jpeg' | 'svg' | 'pdf' | 'print';

export interface IExportBoardPrintHtmlOptions {
  scope?: BoardPrintScope;
  selectedElementIds?: string[];
  orientation?: BoardPrintOrientation;
  dpiScale?: BoardPrintDpiScale;
  background?: BoardPrintBackgroundMode;
  includeComments?: boolean;
  includeHeaderFooter?: boolean;
  paperSize?: 'A4' | 'A3' | 'Letter';
}

function resolveSvgBgFlags(background: BoardPrintBackgroundMode): {
  includeBackground: boolean;
  includeGrid: boolean;
  backgroundColorOverride?: string;
} {
  if (background === 'transparent') {
    return { includeBackground: false, includeGrid: false };
  }
  if (background === 'white') {
    return {
      includeBackground: true,
      includeGrid: false,
      backgroundColorOverride: '#FFFFFF',
    };
  }
  return { includeBackground: true, includeGrid: true };
}

/**
 * Generates a self-contained, high-DPI print-ready HTML document (`@univerjs-pro/boards-print` parity)
 * supporting whole-board, selected-elements, and frame-per-page pagination modes.
 */
export function exportBoardPrintHtml(
  snapshot: IBoardUnitData,
  options?: IExportBoardPrintHtmlOptions
): string {
  const scope: BoardPrintScope = options?.scope ?? 'board';
  const orientation: BoardPrintOrientation = options?.orientation ?? 'landscape';
  const dpiScale: BoardPrintDpiScale = options?.dpiScale ?? 2;
  const background: BoardPrintBackgroundMode = options?.background ?? 'white';
  const paperSize = options?.paperSize ?? 'A4';
  const includeHeaderFooter = options?.includeHeaderFooter ?? true;
  const bgFlags = resolveSvgBgFlags(background);

  const pages: Array<{ id: string; title: string; svg: string }> = [];

  if (scope === 'frames') {
    const frames = snapshot.frameOrder
      .map((fid) => snapshot.elements[fid])
      .filter((el): el is IBoardFrameElement => Boolean(el && el.type === 'frame' && !el.hidden));

    if (frames.length > 0) {
      frames.forEach((frame, idx) => {
        const svg = exportBoardToSvg(snapshot, {
          frameId: frame.id,
          includeComments: options?.includeComments,
          ...bgFlags,
        });
        pages.push({
          id: frame.id,
          title: `${idx + 1}. ${frame.title}`,
          svg,
        });
      });
    }
  } else if (scope === 'selection' && options?.selectedElementIds?.length) {
    const svg = exportBoardToSvg(snapshot, {
      elementIds: options.selectedElementIds,
      includeComments: options?.includeComments,
      ...bgFlags,
    });
    pages.push({
      id: 'selection',
      title: `${snapshot.name} · 选中元素 (${options.selectedElementIds.length})`,
      svg,
    });
  }

  if (pages.length === 0) {
    const svg = exportBoardToSvg(snapshot, {
      includeComments: options?.includeComments,
      ...bgFlags,
    });
    pages.push({
      id: snapshot.id,
      title: snapshot.name || '未命名协作白板',
      svg,
    });
  }

  const effectiveDpi = 96 * dpiScale;
  const pageBgCss =
    background === 'transparent'
      ? 'transparent'
      : background === 'white'
        ? '#ffffff'
        : snapshot.backgroundColor || '#f8fafc';

  const pageSectionsHtml = pages
    .map(
      (p, idx) => [
        `<section class="board-print-page" data-page-index="${idx + 1}" data-page-id="${escapeXml(p.id)}">`,
        includeHeaderFooter
          ? `<header class="board-print-header"><span class="board-print-title">${escapeXml(p.title)}</span><span class="board-print-meta">${effectiveDpi} DPI (${dpiScale}x) · 第 ${idx + 1} / ${pages.length} 页</span></header>`
          : '',
        `<div class="board-print-canvas" style="background:${escapeXml(pageBgCss)}">${p.svg}</div>`,
        `</section>`,
      ].join('')
    )
    .join('\n');

  return [
    '<!DOCTYPE html>',
    `<html lang="zh-CN" data-scope="${scope}" data-orientation="${orientation}" data-dpi-scale="${dpiScale}" data-background="${background}" data-page-count="${pages.length}">`,
    '<head>',
    '<meta charset="UTF-8"/>',
    `<title>${escapeXml(snapshot.name || 'Univer Board')} - Print Preview</title>`,
    '<style>',
    `@page { size: ${paperSize} ${orientation}; margin: 10mm; }`,
    '* { box-sizing: border-box; }',
    'body { margin: 0; padding: 16px; font-family: Inter, -apple-system, BlinkMacSystemFont, "PingFang SC", sans-serif; background: #f1f5f9; color: #0f172a; }',
    '.board-print-page { background: #ffffff; border: 1px solid #cbd5e1; border-radius: 10px; padding: 14px; margin: 0 auto 20px; max-width: 1280px; page-break-after: always; break-after: page; }',
    '.board-print-page:last-child { page-break-after: auto; break-after: auto; margin-bottom: 0; }',
    '.board-print-header { display: flex; justify-content: space-between; align-items: center; padding-bottom: 8px; margin-bottom: 10px; border-bottom: 1px solid #e2e8f0; font-size: 12px; color: #475569; }',
    '.board-print-title { font-weight: 700; color: #0f172a; }',
    '.board-print-canvas { display: flex; align-items: center; justify-content: center; overflow: hidden; border-radius: 6px; }',
    '.board-print-canvas svg { width: 100%; height: auto; max-height: 82vh; display: block; }',
    '@media print { body { background: transparent; padding: 0; } .board-print-page { border: none; border-radius: 0; padding: 0; margin: 0; max-width: none; } }',
    '</style>',
    '</head>',
    '<body>',
    pageSectionsHtml,
    '</body>',
    '</html>',
  ].join('\n');
}
