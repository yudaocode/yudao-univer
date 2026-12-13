import React from 'react';

const SvgWrap: React.FC<{ children: React.ReactNode }> = ({ children }) => (
  <svg
    width="16"
    height="16"
    viewBox="0 0 16 16"
    fill="none"
    stroke="currentColor"
    strokeWidth="1.4"
    strokeLinecap="round"
    strokeLinejoin="round"
  >
    {children}
  </svg>
);

export const SHEET_EXT_ICON_MAP: Record<string, React.ComponentType<any>> = {
  'yudao-sheet-icon-import': () => (
    <SvgWrap>
      <path d="M8 2.5v7.5M5.2 7.2L8 10l2.8-2.8" />
      <path d="M2.5 11v2.2h11V11" />
    </SvgWrap>
  ),
  'yudao-sheet-icon-export': () => (
    <SvgWrap>
      <rect x="2.2" y="2.2" width="11.6" height="11.6" rx="1.5" />
      <path d="M2.2 6h11.6M6.2 2.2v11.6" />
    </SvgWrap>
  ),
  'yudao-sheet-icon-fill': () => (
    <SvgWrap>
      <path d="M8.5 2L3.5 9h4.2L7 14l5.5-7.2H8.2L8.5 2Z" />
    </SvgWrap>
  ),
  'yudao-sheet-icon-print': () => (
    <SvgWrap>
      <path d="M4.5 5.5V2.5h7v3" />
      <rect x="2.2" y="5.5" width="11.6" height="5.5" rx="1.2" />
      <rect x="4.5" y="9.5" width="7" height="4" />
    </SvgWrap>
  ),
  'yudao-sheet-icon-inspector': () => (
    <SvgWrap>
      <rect x="2" y="2.5" width="12" height="11" rx="1.5" />
      <path d="M9.5 2.5v11" />
    </SvgWrap>
  ),
  'yudao-sheet-icon-clean': () => (
    <SvgWrap>
      <path d="M2.2 3h11.6L9.4 7.8v4.7l-2.8-1.4V7.8L2.2 3Z" />
      <path d="M11.5 10.2h2.5M11.5 12.6h2.5" />
    </SvgWrap>
  ),
};
