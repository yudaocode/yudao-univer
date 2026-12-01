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

export const DOC_EXT_ICON_MAP: Record<string, React.ComponentType<any>> = {
  'yudao-doc-icon-import': () => (
    <SvgWrap>
      <path d="M8 2.5v7.5M5.2 7.2L8 10l2.8-2.8" />
      <path d="M2.5 11v2.2h11V11" />
    </SvgWrap>
  ),
  'yudao-doc-icon-export': () => (
    <SvgWrap>
      <rect x="2.5" y="2" width="11" height="12" rx="1.5" />
      <path d="M5.2 6h5.6M5.2 8.8h5.6M5.2 11.4h3.5" />
    </SvgWrap>
  ),
  'yudao-doc-icon-sdt-text': () => (
    <SvgWrap>
      <rect x="1.8" y="3.2" width="12.4" height="9.6" rx="1.8" strokeDasharray="2 1.5" />
      <path d="M5.5 6h5M8 6v4.5" />
    </SvgWrap>
  ),
  'yudao-doc-icon-sdt-date': () => (
    <SvgWrap>
      <rect x="2.2" y="3.2" width="11.6" height="10.2" rx="1.5" />
      <path d="M5 2v2.2M11 2v2.2M2.2 6.5h11.6" />
    </SvgWrap>
  ),
  'yudao-doc-icon-sdt-select': () => (
    <SvgWrap>
      <rect x="1.8" y="3.5" width="12.4" height="9" rx="1.5" />
      <path d="M5 8h3.5M10.2 7l1.5 1.8 1.5-1.8" />
    </SvgWrap>
  ),
  'yudao-doc-icon-sdt-checkbox': () => (
    <SvgWrap>
      <rect x="2.5" y="2.5" width="11" height="11" rx="2" />
      <path d="M5.2 8.2l2 2 3.8-4.2" />
    </SvgWrap>
  ),
  'yudao-doc-icon-form-check': () => (
    <SvgWrap>
      <path d="M4 3.5h8a1.5 1.5 0 0 1 1.5 1.5v7.5A1.5 1.5 0 0 1 12 14H4a1.5 1.5 0 0 1-1.5-1.5V5A1.5 1.5 0 0 1 4 3.5Z" />
      <path d="M5.5 8.5l1.8 1.8 3.4-3.6" />
    </SvgWrap>
  ),
  'yudao-doc-icon-fill': () => (
    <SvgWrap>
      <path d="M8.5 2L3.5 9h4.2L7 14l5.5-7.2H8.2L8.5 2Z" />
    </SvgWrap>
  ),
  'yudao-doc-icon-inspector': () => (
    <SvgWrap>
      <rect x="2" y="2.5" width="12" height="11" rx="1.5" />
      <path d="M9.5 2.5v11" />
    </SvgWrap>
  ),
  'yudao-doc-icon-print': () => (
    <SvgWrap>
      <path d="M4.5 5.5V2.5h7v3" />
      <rect x="2" y="5.5" width="12" height="5.5" rx="1.2" />
      <rect x="4.5" y="9.5" width="7" height="4" rx="0.6" />
    </SvgWrap>
  ),
};
