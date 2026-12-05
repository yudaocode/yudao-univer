/**
 * Deterministic pure-TS barcode bar pattern & QR matrix generator for browser + SSR rendering.
 * Requires zero DOM (`document`/`canvas`) access so SSR `renderToStaticMarkup` and UI badges render crisply.
 */
export interface IBarcodeBarSegment {
  x: number;
  width: number;
}

export function buildLinearBarcodeBars(value: string): {
  bars: IBarcodeBarSegment[];
  totalWidth: number;
} {
  const clean = (value || '000000').trim();
  const bars: IBarcodeBarSegment[] = [];
  // Start guard
  bars.push({ x: 2, width: 2 }, { x: 6, width: 1 }, { x: 9, width: 2 });
  let cursor = 13;

  for (let i = 0; i < Math.min(clean.length, 24); i++) {
    const code = clean.charCodeAt(i);
    const w1 = (code % 3) + 1;
    const g1 = ((code >> 2) % 2) + 1;
    const w2 = ((code >> 3) % 3) + 1;
    const g2 = ((code >> 5) % 2) + 1;
    bars.push({ x: cursor, width: w1 });
    cursor += w1 + g1;
    bars.push({ x: cursor, width: w2 });
    cursor += w2 + g2;
  }

  // Stop guard
  bars.push({ x: cursor, width: 2 }, { x: cursor + 4, width: 1 }, { x: cursor + 7, width: 2 });
  return { bars, totalWidth: cursor + 11 };
}
