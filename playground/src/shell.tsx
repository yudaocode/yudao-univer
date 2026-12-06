import React, { useEffect, useRef, useState } from 'react';
import { createRoot } from 'react-dom/client';

type SuiteTab =
  | 'pdfs-pure'
  | 'pdfs-report'
  | 'docs-pure'
  | 'docs-contract'
  | 'sheets-pure'
  | 'sheets-report'
  | 'bases-project'
  | 'bases-crm'
  | 'slides-deck'
  | 'boards-arch';

type IoMode = 'frontend' | 'backend';
type SlidePreset = 'deck' | 'pure';
type BoardPreset = 'arch' | 'pure';

function resolveInitialTab(rawView: string | null): SuiteTab {
  if (rawView === 'pdfs-pure' || rawView === 'ours-pure') return 'pdfs-pure';
  if (rawView === 'docs-pure') return 'docs-pure';
  if (rawView === 'docs' || rawView === 'docs-contract') return 'docs-contract';
  if (rawView === 'sheets-pure') return 'sheets-pure';
  if (rawView === 'sheets' || rawView === 'sheets-report') return 'sheets-report';
  if (rawView === 'bases-crm') return 'bases-crm';
  if (rawView === 'bases' || rawView === 'bases-project') return 'bases-project';
  if (rawView === 'slides' || rawView === 'slides-deck' || rawView === 'slides-pure') {
    return 'slides-deck';
  }
  if (rawView === 'boards' || rawView === 'boards-arch' || rawView === 'boards-pure') {
    return 'boards-arch';
  }
  return 'pdfs-report';
}

const BasesIcon: React.FC = () => (
  <svg width="13" height="13" viewBox="0 0 16 16" fill="none" aria-hidden="true">
    <rect x="1.5" y="2" width="13" height="12" rx="2" stroke="currentColor" strokeWidth="1.4" />
    <path d="M1.5 6H14.5M6 6V14" stroke="currentColor" strokeWidth="1.3" />
  </svg>
);

const SlidesIcon: React.FC = () => (
  <svg width="13" height="13" viewBox="0 0 16 16" fill="none" aria-hidden="true">
    <rect x="1.5" y="2.5" width="13" height="9" rx="1.8" stroke="currentColor" strokeWidth="1.4" />
    <path d="M8 11.5V14M5.2 14H10.8" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" />
    <path d="M6.6 5.3L10.1 7L6.6 8.7V5.3Z" fill="currentColor" />
  </svg>
);

const BoardsIcon: React.FC = () => (
  <svg width="13" height="13" viewBox="0 0 16 16" fill="none" aria-hidden="true">
    <rect x="1.5" y="2" width="5" height="4.5" rx="1.2" stroke="currentColor" strokeWidth="1.4" />
    <rect x="9.5" y="9.5" width="5" height="4.5" rx="1.2" stroke="currentColor" strokeWidth="1.4" />
    <path
      d="M6.5 4.25H8.5C9.05 4.25 9.5 4.7 9.5 5.25V10.5C9.5 11.05 9.95 11.5 10.5 11.5"
      stroke="currentColor"
      strokeWidth="1.35"
      strokeLinecap="round"
    />
  </svg>
);

const WorkbenchShell: React.FC = () => {
  const rawView = new URLSearchParams(window.location.search).get('view');
  const initialTab = resolveInitialTab(rawView);

  const [tab, setTab] = useState<SuiteTab>(initialTab);

  // PDFs on-demand flags
  const [pdfDatasetBinding, setPdfDatasetBinding] = useState<boolean>(initialTab !== 'pdfs-pure');
  const [pdfReportWidgets, setPdfReportWidgets] = useState<boolean>(initialTab !== 'pdfs-pure');
  const [pdfBaseOverlay, setPdfBaseOverlay] = useState<boolean>(initialTab !== 'pdfs-pure');

  // Docs on-demand flags
  const [docSdtControls, setDocSdtControls] = useState<boolean>(initialTab !== 'docs-pure');
  const [docDatasetBinding, setDocDatasetBinding] = useState<boolean>(initialTab !== 'docs-pure');

  // Sheets on-demand flags
  const [sheetDatasetBinding, setSheetDatasetBinding] = useState<boolean>(
    initialTab !== 'sheets-pure'
  );
  const [sheetPrintTemplate, setSheetPrintTemplate] = useState<boolean>(
    initialTab !== 'sheets-pure'
  );

  // Slides & Boards contextual presets
  const [slidePreset, setSlidePreset] = useState<SlidePreset>(
    rawView === 'slides-pure' ? 'pure' : 'deck'
  );
  const [boardPreset, setBoardPreset] = useState<BoardPreset>(
    rawView === 'boards-pure' ? 'pure' : 'arch'
  );

  const [ioMode, setIoMode] = useState<IoMode>('frontend');
  const [lastIoLog, setLastIoLog] = useState<string>('');

  // Stable boot URLs across all 6 suites so live preset & IO toggles update via postMessage without iframe reload
  const [pdfPureBootSrc, setPdfPureBootSrc] = useState<string>(
    () => `/?engine=pdfs&preset=pure&io=frontend`
  );
  const [pdfReportBootSrc, setPdfReportBootSrc] = useState<string>(
    () => `/?engine=pdfs&preset=report&io=frontend`
  );
  const [docPureBootSrc, setDocPureBootSrc] = useState<string>(
    () => `/?engine=docs&preset=pure&io=frontend`
  );
  const [docContractBootSrc, setDocContractBootSrc] = useState<string>(
    () => `/?engine=docs&preset=contract&io=frontend`
  );
  const [sheetPureBootSrc, setSheetPureBootSrc] = useState<string>(
    () => `/?engine=sheets&preset=pure&io=frontend`
  );
  const [sheetReportBootSrc, setSheetReportBootSrc] = useState<string>(
    () => `/?engine=sheets&preset=report&io=frontend`
  );
  const [baseBootSrc, setBaseBootSrc] = useState<string>(
    () => `/?engine=bases&preset=${initialTab === 'bases-crm' ? 'crm' : 'project'}&io=frontend`
  );
  const [slideBootSrc, setSlideBootSrc] = useState<string>(
    () => `/?engine=slides&preset=${rawView === 'slides-pure' ? 'pure' : 'deck'}&io=frontend`
  );
  const [boardBootSrc, setBoardBootSrc] = useState<string>(
    () => `/?engine=boards&preset=${rawView === 'boards-pure' ? 'pure' : 'arch'}&io=frontend`
  );

  const activeIframeRef = useRef<HTMLIFrameElement | null>(null);

  const isPdfTab = tab === 'pdfs-pure' || tab === 'pdfs-report';
  const isDocTab = tab === 'docs-pure' || tab === 'docs-contract';
  const isSheetTab = tab === 'sheets-pure' || tab === 'sheets-report';
  const isBaseTab = tab === 'bases-project' || tab === 'bases-crm';
  const isSlideTab = tab === 'slides-deck';
  const isBoardTab = tab === 'boards-arch';

  const selectSuiteTab = (nextTab: SuiteTab) => {
    const wasBaseTab = tab === 'bases-project' || tab === 'bases-crm';
    const wasSlideTab = tab === 'slides-deck';
    const wasBoardTab = tab === 'boards-arch';

    if (nextTab === 'pdfs-pure' && tab !== 'pdfs-pure') {
      setPdfPureBootSrc(`/?engine=pdfs&preset=pure&io=${ioMode}`);
    } else if (nextTab === 'pdfs-report' && tab !== 'pdfs-report') {
      setPdfReportBootSrc(`/?engine=pdfs&preset=report&io=${ioMode}`);
    } else if (nextTab === 'docs-pure' && tab !== 'docs-pure') {
      setDocPureBootSrc(`/?engine=docs&preset=pure&io=${ioMode}`);
    } else if (nextTab === 'docs-contract' && tab !== 'docs-contract') {
      setDocContractBootSrc(`/?engine=docs&preset=contract&io=${ioMode}`);
    } else if (nextTab === 'sheets-pure' && tab !== 'sheets-pure') {
      setSheetPureBootSrc(`/?engine=sheets&preset=pure&io=${ioMode}`);
    } else if (nextTab === 'sheets-report' && tab !== 'sheets-report') {
      setSheetReportBootSrc(`/?engine=sheets&preset=report&io=${ioMode}`);
    } else if ((nextTab === 'bases-project' || nextTab === 'bases-crm') && !wasBaseTab) {
      const preset = nextTab === 'bases-crm' ? 'crm' : 'project';
      setBaseBootSrc(`/?engine=bases&preset=${preset}&io=${ioMode}`);
    } else if ((nextTab === 'bases-project' || nextTab === 'bases-crm') && wasBaseTab) {
      const preset = nextTab === 'bases-crm' ? 'crm' : 'project';
      activeIframeRef.current?.contentWindow?.postMessage(
        { type: 'UNIVER_BASE_SET_PRESET', preset },
        '*'
      );
    } else if (nextTab === 'slides-deck' && !wasSlideTab) {
      setSlideBootSrc(`/?engine=slides&preset=${slidePreset}&io=${ioMode}`);
    } else if (nextTab === 'boards-arch' && !wasBoardTab) {
      setBoardBootSrc(`/?engine=boards&preset=${boardPreset}&io=${ioMode}`);
    }

    setTab(nextTab);
    try {
      const nextUrl = new URL(window.location.href);
      nextUrl.searchParams.set('view', nextTab);
      window.history.replaceState(null, '', `${nextUrl.pathname}${nextUrl.search}${nextUrl.hash}`);
    } catch {
      // Ignore history replace failures in restricted sandboxes
    }

    if (nextTab === 'pdfs-pure') {
      setPdfDatasetBinding(false);
      setPdfReportWidgets(false);
      setPdfBaseOverlay(false);
    } else if (nextTab === 'pdfs-report') {
      setPdfDatasetBinding(true);
      setPdfReportWidgets(true);
      setPdfBaseOverlay(true);
    } else if (nextTab === 'docs-pure') {
      setDocSdtControls(false);
      setDocDatasetBinding(false);
    } else if (nextTab === 'docs-contract') {
      setDocSdtControls(true);
      setDocDatasetBinding(true);
    } else if (nextTab === 'sheets-pure') {
      setSheetDatasetBinding(false);
      setSheetPrintTemplate(false);
    } else if (nextTab === 'sheets-report') {
      setSheetDatasetBinding(true);
      setSheetPrintTemplate(true);
    }
  };

  const handleSelectSlidePreset = (nextPreset: SlidePreset) => {
    setSlidePreset(nextPreset);
    activeIframeRef.current?.contentWindow?.postMessage(
      { type: 'UNIVER_SLIDE_SET_PRESET', preset: nextPreset },
      '*'
    );
  };

  const handleSelectBoardPreset = (nextPreset: BoardPreset) => {
    setBoardPreset(nextPreset);
    activeIframeRef.current?.contentWindow?.postMessage(
      { type: 'UNIVER_BOARD_SET_PRESET', preset: nextPreset },
      '*'
    );
  };

  useEffect(() => {
    const win = activeIframeRef.current?.contentWindow;
    if (!win || (tab !== 'pdfs-pure' && tab !== 'pdfs-report')) return;
    win.postMessage(
      {
        type: 'UNIVER_PDF_SET_FEATURES',
        features: {
          datasetBinding: pdfDatasetBinding,
          reportWidgets: pdfReportWidgets,
          basePdfOverlay: pdfBaseOverlay,
        },
        switchTemplate: false,
      },
      '*'
    );
  }, [tab, pdfDatasetBinding, pdfReportWidgets, pdfBaseOverlay]);

  useEffect(() => {
    const win = activeIframeRef.current?.contentWindow;
    if (!win || (tab !== 'docs-pure' && tab !== 'docs-contract')) return;
    win.postMessage(
      {
        type: 'UNIVER_DOC_SET_FEATURES',
        features: {
          sdtControls: docSdtControls,
          datasetBinding: docDatasetBinding,
        },
      },
      '*'
    );
  }, [tab, docSdtControls, docDatasetBinding]);

  useEffect(() => {
    const win = activeIframeRef.current?.contentWindow;
    if (!win || (tab !== 'sheets-pure' && tab !== 'sheets-report')) return;
    win.postMessage(
      {
        type: 'UNIVER_SHEET_SET_FEATURES',
        features: {
          datasetBinding: sheetDatasetBinding,
          printTemplate: sheetPrintTemplate,
        },
      },
      '*'
    );
  }, [tab, sheetDatasetBinding, sheetPrintTemplate]);

  useEffect(() => {
    const win = activeIframeRef.current?.contentWindow;
    if (!win) return;
    if (tab === 'pdfs-pure' || tab === 'pdfs-report') {
      win.postMessage({ type: 'UNIVER_PDF_SET_IO_MODE', ioMode }, '*');
    } else if (tab === 'docs-pure' || tab === 'docs-contract') {
      win.postMessage({ type: 'UNIVER_DOC_SET_IO_MODE', ioMode }, '*');
    } else if (tab === 'sheets-pure' || tab === 'sheets-report') {
      win.postMessage({ type: 'UNIVER_SHEET_SET_IO_MODE', ioMode }, '*');
    } else if (tab === 'bases-project' || tab === 'bases-crm') {
      win.postMessage({ type: 'UNIVER_BASE_SET_IO_MODE', ioMode }, '*');
    } else if (tab === 'slides-deck') {
      win.postMessage({ type: 'UNIVER_SLIDE_SET_IO_MODE', ioMode }, '*');
    } else if (tab === 'boards-arch') {
      win.postMessage({ type: 'UNIVER_BOARD_SET_IO_MODE', ioMode }, '*');
    }
  }, [tab, ioMode]);

  useEffect(() => {
    const onMsg = (e: MessageEvent) => {
      if (e.data?.type === 'YUDAO_IO_LOG' && typeof e.data.message === 'string') {
        setLastIoLog(e.data.message);
      }
    };
    window.addEventListener('message', onMsg);
    return () => window.removeEventListener('message', onMsg);
  }, []);

  const syncIframeAfterLoad = (
    bootSrc: string,
    expectedPreset: string,
    presetMsgType: string,
    ioMsgType: string
  ) => {
    const win = activeIframeRef.current?.contentWindow;
    if (!win) return;
    const queryIndex = bootSrc.indexOf('?');
    const bootParams = new URLSearchParams(queryIndex >= 0 ? bootSrc.slice(queryIndex + 1) : '');
    if (bootParams.get('preset') !== expectedPreset) {
      win.postMessage({ type: presetMsgType, preset: expectedPreset }, '*');
    }
    if (bootParams.get('io') !== ioMode) {
      win.postMessage({ type: ioMsgType, ioMode }, '*');
    }
  };

  const tabStyle = (active: boolean): React.CSSProperties => ({
    display: 'inline-flex',
    alignItems: 'center',
    gap: 5,
    border: 'none',
    background: active ? '#e9edff' : 'transparent',
    color: active ? '#2c53f1' : '#4e5565',
    padding: '5px 10px',
    borderRadius: 5,
    fontSize: 12,
    fontWeight: active ? 600 : 400,
    cursor: 'pointer',
    whiteSpace: 'nowrap',
    transition: 'background 0.14s ease, color 0.14s ease',
  });

  const presetBtnStyle = (active: boolean): React.CSSProperties => ({
    border: active ? '1px solid #bfd0ff' : '1px solid transparent',
    background: active ? '#e9edff' : '#ffffff',
    color: active ? '#2c53f1' : '#4e5565',
    padding: '2px 8px',
    borderRadius: 4,
    fontSize: 11.5,
    fontWeight: active ? 600 : 400,
    cursor: 'pointer',
    whiteSpace: 'nowrap',
    transition: 'all 0.14s ease',
  });

  const groupPillStyle: React.CSSProperties = {
    display: 'flex',
    alignItems: 'center',
    gap: 8,
    background: '#f9fafb',
    border: '1px solid #e3e5ea',
    padding: '3px 9px',
    borderRadius: 6,
    fontSize: 11.5,
    color: '#31363f',
  };

  return (
    <div style={{ display: 'flex', flexDirection: 'column', width: '100vw', height: '100vh', background: '#f9fafb' }}>
      <div
        style={{
          minHeight: 42,
          padding: '4px 12px',
          background: '#ffffff',
          borderBottom: '1px solid #e3e5ea',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          gap: 8,
          flexWrap: 'wrap',
          color: '#1b1c1f',
          flexShrink: 0,
        }}
      >
        <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap' }}>
          <span
            style={{
              fontWeight: 600,
              fontSize: 12.5,
              color: '#1b1c1f',
              paddingRight: 8,
              marginRight: 2,
              borderRight: '1px solid #e3e5ea',
              letterSpacing: '-0.01em',
            }}
          >
            yudao-univer
          </span>
          <div
            style={{
              display: 'flex',
              alignItems: 'center',
              gap: 2,
              background: '#f9fafb',
              border: '1px solid #e3e5ea',
              padding: 2,
              borderRadius: 6,
              flexWrap: 'wrap',
            }}
          >
            <button
              type="button"
              data-testid="suite-tab-pdfs-pure"
              style={tabStyle(tab === 'pdfs-pure')}
              onClick={() => selectSuiteTab('pdfs-pure')}
            >
              PDFs·纯净态
            </button>
            <button
              type="button"
              data-testid="suite-tab-pdfs-report"
              style={tabStyle(tab === 'pdfs-report')}
              onClick={() => selectSuiteTab('pdfs-report')}
            >
              PDFs·套打态
            </button>
            <button
              type="button"
              data-testid="suite-tab-docs-pure"
              style={tabStyle(tab === 'docs-pure')}
              onClick={() => selectSuiteTab('docs-pure')}
            >
              Docs·纯净态
            </button>
            <button
              type="button"
              data-testid="suite-tab-docs-contract"
              style={tabStyle(tab === 'docs-contract')}
              onClick={() => selectSuiteTab('docs-contract')}
            >
              Docs·合同态
            </button>
            <button
              type="button"
              data-testid="suite-tab-sheets-pure"
              style={tabStyle(tab === 'sheets-pure')}
              onClick={() => selectSuiteTab('sheets-pure')}
            >
              Sheets·纯净态
            </button>
            <button
              type="button"
              data-testid="suite-tab-sheets-report"
              style={tabStyle(tab === 'sheets-report')}
              onClick={() => selectSuiteTab('sheets-report')}
            >
              Sheets·报表态
            </button>
            <span
              aria-hidden="true"
              style={{ width: 1, height: 14, background: '#e3e5ea', margin: '0 2px' }}
            />
            <button
              type="button"
              data-testid="suite-tab-bases"
              style={tabStyle(isBaseTab)}
              onClick={() => selectSuiteTab(tab === 'bases-crm' ? 'bases-crm' : 'bases-project')}
            >
              <BasesIcon />
              <span>多维表格 (Bases)</span>
            </button>
            <button
              type="button"
              data-testid="suite-tab-slides"
              style={tabStyle(isSlideTab)}
              onClick={() => selectSuiteTab('slides-deck')}
            >
              <SlidesIcon />
              <span>幻灯片 (Slides)</span>
            </button>
            <button
              type="button"
              data-testid="suite-tab-boards"
              style={tabStyle(isBoardTab)}
              onClick={() => selectSuiteTab('boards-arch')}
            >
              <BoardsIcon />
              <span>无限画布 (Boards)</span>
            </button>
          </div>
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
          {isPdfTab && (
            <div style={groupPillStyle}>
              <span style={{ color: '#7d8698', fontWeight: 500 }}>按需特性:</span>
              <label style={{ display: 'flex', alignItems: 'center', gap: 4, cursor: 'pointer', accentColor: '#2c53f1' }}>
                <input
                  type="checkbox"
                  checked={pdfDatasetBinding}
                  onChange={(e) => setPdfDatasetBinding(e.target.checked)}
                />
                <span>数据集</span>
              </label>
              <label style={{ display: 'flex', alignItems: 'center', gap: 4, cursor: 'pointer', accentColor: '#2c53f1' }}>
                <input
                  type="checkbox"
                  checked={pdfReportWidgets}
                  onChange={(e) => setPdfReportWidgets(e.target.checked)}
                />
                <span>条码/动态表</span>
              </label>
              <label style={{ display: 'flex', alignItems: 'center', gap: 4, cursor: 'pointer', accentColor: '#2c53f1' }}>
                <input
                  type="checkbox"
                  checked={pdfBaseOverlay}
                  onChange={(e) => setPdfBaseOverlay(e.target.checked)}
                />
                <span>PDF底图</span>
              </label>
            </div>
          )}

          {isDocTab && (
            <div style={groupPillStyle}>
              <span style={{ color: '#7d8698', fontWeight: 500 }}>按需特性:</span>
              <label style={{ display: 'flex', alignItems: 'center', gap: 4, cursor: 'pointer', accentColor: '#2c53f1' }}>
                <input
                  type="checkbox"
                  checked={docSdtControls}
                  onChange={(e) => setDocSdtControls(e.target.checked)}
                />
                <span>结构化控件(SDT)</span>
              </label>
              <label style={{ display: 'flex', alignItems: 'center', gap: 4, cursor: 'pointer', accentColor: '#2c53f1' }}>
                <input
                  type="checkbox"
                  checked={docDatasetBinding}
                  onChange={(e) => setDocDatasetBinding(e.target.checked)}
                />
                <span>数据集绑定</span>
              </label>
            </div>
          )}

          {isSheetTab && (
            <div style={groupPillStyle}>
              <span style={{ color: '#7d8698', fontWeight: 500 }}>按需特性:</span>
              <label style={{ display: 'flex', alignItems: 'center', gap: 4, cursor: 'pointer', accentColor: '#2c53f1' }}>
                <input
                  type="checkbox"
                  checked={sheetDatasetBinding}
                  onChange={(e) => setSheetDatasetBinding(e.target.checked)}
                />
                <span>数据集列表展开</span>
              </label>
              <label style={{ display: 'flex', alignItems: 'center', gap: 4, cursor: 'pointer', accentColor: '#2c53f1' }}>
                <input
                  type="checkbox"
                  checked={sheetPrintTemplate}
                  onChange={(e) => setSheetPrintTemplate(e.target.checked)}
                />
                <span>A4打印与重复表头</span>
              </label>
            </div>
          )}

          {isBaseTab && (
            <div style={groupPillStyle}>
              <span style={{ color: '#7d8698', fontWeight: 500 }}>预设场景:</span>
              <div style={{ display: 'inline-flex', gap: 4 }}>
                <button
                  type="button"
                  data-testid="bases-preset-project"
                  style={presetBtnStyle(tab === 'bases-project')}
                  onClick={() => selectSuiteTab('bases-project')}
                >
                  研发排期库
                </button>
                <button
                  type="button"
                  data-testid="bases-preset-crm"
                  style={presetBtnStyle(tab === 'bases-crm')}
                  onClick={() => selectSuiteTab('bases-crm')}
                >
                  客户商机库
                </button>
              </div>
            </div>
          )}

          {isSlideTab && (
            <div style={groupPillStyle}>
              <span style={{ color: '#7d8698', fontWeight: 500 }}>预设场景:</span>
              <div style={{ display: 'inline-flex', gap: 4 }}>
                <button
                  type="button"
                  data-testid="slides-preset-deck"
                  style={presetBtnStyle(slidePreset === 'deck')}
                  onClick={() => handleSelectSlidePreset('deck')}
                >
                  经营汇报模板
                </button>
                <button
                  type="button"
                  data-testid="slides-preset-pure"
                  style={presetBtnStyle(slidePreset === 'pure')}
                  onClick={() => handleSelectSlidePreset('pure')}
                >
                  空白演示
                </button>
              </div>
            </div>
          )}

          {isBoardTab && (
            <div style={groupPillStyle}>
              <span style={{ color: '#7d8698', fontWeight: 500 }}>预设场景:</span>
              <div style={{ display: 'inline-flex', gap: 4 }}>
                <button
                  type="button"
                  data-testid="boards-preset-arch"
                  style={presetBtnStyle(boardPreset === 'arch')}
                  onClick={() => handleSelectBoardPreset('arch')}
                >
                  系统架构与共创画布
                </button>
                <button
                  type="button"
                  data-testid="boards-preset-pure"
                  style={presetBtnStyle(boardPreset === 'pure')}
                  onClick={() => handleSelectBoardPreset('pure')}
                >
                  空白画布
                </button>
              </div>
            </div>
          )}

          <div style={groupPillStyle}>
            <span style={{ color: '#7d8698', fontWeight: 500 }}>IO 钩子:</span>
            <select
              data-testid="suite-io-mode-select"
              value={ioMode}
              onChange={(e) => {
                const next = e.target.value as IoMode;
                setIoMode(next);
                if (next === 'frontend') setLastIoLog('');
              }}
              style={{
                background: '#ffffff',
                color: '#31363f',
                border: '1px solid #e3e5ea',
                borderRadius: 4,
                padding: '2px 6px',
                fontSize: 11.5,
                outline: 'none',
              }}
            >
              <option value="frontend">纯前端引擎 (默认)</option>
              <option value="backend">委托后端钩子 (Spring Boot 模拟)</option>
            </select>
          </div>

          <a
            href="/?view=host-acceptance"
            style={{
              textDecoration: 'none',
              background: '#eff6ff',
              color: '#1d4ed8',
              border: '1px solid #bfdbfe',
              borderRadius: 6,
              padding: '3px 8px',
              fontSize: 11.5,
              fontWeight: 600,
            }}
          >
            双宿主验收台
          </a>
        </div>
      </div>

      {lastIoLog && (
        <div
          style={{
            background: '#f3f5ff',
            color: '#2c53f1',
            padding: '4px 14px',
            fontSize: 11.5,
            borderBottom: '1px solid #d2dafa',
            display: 'flex',
            justifyContent: 'space-between',
            alignItems: 'center',
          }}
        >
          <span>[IO] {lastIoLog}</span>
          <button
            type="button"
            onClick={() => setLastIoLog('')}
            style={{ background: 'transparent', border: 'none', color: '#4e5565', cursor: 'pointer', fontSize: 11 }}
          >
            清除日志
          </button>
        </div>
      )}

      {tab === 'pdfs-pure' ? (
        <iframe
          key="pdfs-pure"
          ref={activeIframeRef}
          title="Yudao Univer PDFs Pure Mode"
          src={pdfPureBootSrc}
          onLoad={() => {
            activeIframeRef.current?.contentWindow?.postMessage(
              {
                type: 'UNIVER_PDF_SET_FEATURES',
                features: {
                  datasetBinding: pdfDatasetBinding,
                  reportWidgets: pdfReportWidgets,
                  basePdfOverlay: pdfBaseOverlay,
                },
                switchTemplate: false,
              },
              '*'
            );
            activeIframeRef.current?.contentWindow?.postMessage(
              { type: 'UNIVER_PDF_SET_IO_MODE', ioMode },
              '*'
            );
          }}
          style={{ flex: 1, width: '100%', border: 'none', background: '#ffffff' }}
        />
      ) : tab === 'pdfs-report' ? (
        <iframe
          key="pdfs-report"
          ref={activeIframeRef}
          title="Yudao Univer PDFs Report Mode"
          src={pdfReportBootSrc}
          onLoad={() => {
            activeIframeRef.current?.contentWindow?.postMessage(
              {
                type: 'UNIVER_PDF_SET_FEATURES',
                features: {
                  datasetBinding: pdfDatasetBinding,
                  reportWidgets: pdfReportWidgets,
                  basePdfOverlay: pdfBaseOverlay,
                },
                switchTemplate: false,
              },
              '*'
            );
            activeIframeRef.current?.contentWindow?.postMessage(
              { type: 'UNIVER_PDF_SET_IO_MODE', ioMode },
              '*'
            );
          }}
          style={{ flex: 1, width: '100%', border: 'none', background: '#ffffff' }}
        />
      ) : tab === 'docs-pure' ? (
        <iframe
          key="docs-pure"
          ref={activeIframeRef}
          title="Yudao Univer Docs Pure Mode"
          src={docPureBootSrc}
          onLoad={() => {
            activeIframeRef.current?.contentWindow?.postMessage(
              {
                type: 'UNIVER_DOC_SET_FEATURES',
                features: {
                  sdtControls: docSdtControls,
                  datasetBinding: docDatasetBinding,
                },
              },
              '*'
            );
            activeIframeRef.current?.contentWindow?.postMessage(
              { type: 'UNIVER_DOC_SET_IO_MODE', ioMode },
              '*'
            );
          }}
          style={{ flex: 1, width: '100%', border: 'none', background: '#ffffff' }}
        />
      ) : tab === 'docs-contract' ? (
        <iframe
          key="docs-contract"
          ref={activeIframeRef}
          title="Yudao Univer Docs Structured Contract Mode"
          src={docContractBootSrc}
          onLoad={() => {
            activeIframeRef.current?.contentWindow?.postMessage(
              {
                type: 'UNIVER_DOC_SET_FEATURES',
                features: {
                  sdtControls: docSdtControls,
                  datasetBinding: docDatasetBinding,
                },
              },
              '*'
            );
            activeIframeRef.current?.contentWindow?.postMessage(
              { type: 'UNIVER_DOC_SET_IO_MODE', ioMode },
              '*'
            );
          }}
          style={{ flex: 1, width: '100%', border: 'none', background: '#ffffff' }}
        />
      ) : tab === 'sheets-pure' ? (
        <iframe
          key="sheets-pure"
          ref={activeIframeRef}
          title="Yudao Univer Sheets Pure Mode"
          src={sheetPureBootSrc}
          onLoad={() => {
            activeIframeRef.current?.contentWindow?.postMessage(
              {
                type: 'UNIVER_SHEET_SET_FEATURES',
                features: {
                  datasetBinding: sheetDatasetBinding,
                  printTemplate: sheetPrintTemplate,
                },
              },
              '*'
            );
            activeIframeRef.current?.contentWindow?.postMessage(
              { type: 'UNIVER_SHEET_SET_IO_MODE', ioMode },
              '*'
            );
          }}
          style={{ flex: 1, width: '100%', border: 'none', background: '#ffffff' }}
        />
      ) : tab === 'sheets-report' ? (
        <iframe
          key="sheets-report"
          ref={activeIframeRef}
          title="Yudao Univer Sheets Report Mode"
          src={sheetReportBootSrc}
          onLoad={() => {
            activeIframeRef.current?.contentWindow?.postMessage(
              {
                type: 'UNIVER_SHEET_SET_FEATURES',
                features: {
                  datasetBinding: sheetDatasetBinding,
                  printTemplate: sheetPrintTemplate,
                },
              },
              '*'
            );
            activeIframeRef.current?.contentWindow?.postMessage(
              { type: 'UNIVER_SHEET_SET_IO_MODE', ioMode },
              '*'
            );
          }}
          style={{ flex: 1, width: '100%', border: 'none', background: '#ffffff' }}
        />
      ) : isBaseTab ? (
        <iframe
          key="bases"
          ref={activeIframeRef}
          title="Yudao Univer Bases Relational Table Mode"
          src={baseBootSrc}
          onLoad={() =>
            syncIframeAfterLoad(
              baseBootSrc,
              tab === 'bases-crm' ? 'crm' : 'project',
              'UNIVER_BASE_SET_PRESET',
              'UNIVER_BASE_SET_IO_MODE'
            )
          }
          style={{ flex: 1, width: '100%', border: 'none', background: '#ffffff' }}
        />
      ) : isSlideTab ? (
        <iframe
          key="slides"
          ref={activeIframeRef}
          title="Yudao Univer Slides Presentation Mode"
          src={slideBootSrc}
          onLoad={() =>
            syncIframeAfterLoad(
              slideBootSrc,
              slidePreset,
              'UNIVER_SLIDE_SET_PRESET',
              'UNIVER_SLIDE_SET_IO_MODE'
            )
          }
          style={{ flex: 1, width: '100%', border: 'none', background: '#ffffff' }}
        />
      ) : (
        <iframe
          key="boards"
          ref={activeIframeRef}
          title="Yudao Univer Boards Infinite Canvas Mode"
          src={boardBootSrc}
          onLoad={() =>
            syncIframeAfterLoad(
              boardBootSrc,
              boardPreset,
              'UNIVER_BOARD_SET_PRESET',
              'UNIVER_BOARD_SET_IO_MODE'
            )
          }
          style={{ flex: 1, width: '100%', border: 'none', background: '#ffffff' }}
        />
      )}
    </div>
  );
};

export function bootstrapWorkbenchShell(container: HTMLElement): void {
  const root = createRoot(container);
  root.render(<WorkbenchShell />);
}
