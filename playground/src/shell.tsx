import React, { useEffect, useRef, useState } from 'react';
import { createRoot } from 'react-dom/client';

type SuiteTab =
  | 'pdfs-pure'
  | 'pdfs-report'
  | 'docs-pure'
  | 'docs-contract'
  | 'sheets-pure'
  | 'sheets-report';
type IoMode = 'frontend' | 'backend';

const WorkbenchShell: React.FC = () => {
  const rawView = new URLSearchParams(window.location.search).get('view');
  const initialTab: SuiteTab =
    rawView === 'pdfs-pure' || rawView === 'ours-pure'
      ? 'pdfs-pure'
      : rawView === 'docs-pure'
        ? 'docs-pure'
        : rawView === 'docs' || rawView === 'docs-contract'
          ? 'docs-contract'
          : rawView === 'sheets-pure'
            ? 'sheets-pure'
            : rawView === 'sheets' || rawView === 'sheets-report'
              ? 'sheets-report'
              : 'pdfs-report';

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

  const [ioMode, setIoMode] = useState<IoMode>('frontend');
  const [lastIoLog, setLastIoLog] = useState<string>('');

  const activeIframeRef = useRef<HTMLIFrameElement | null>(null);

  const selectSuiteTab = (nextTab: SuiteTab) => {
    setTab(nextTab);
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

  const tabStyle = (active: boolean): React.CSSProperties => ({
    border: active ? '1px solid #274fee' : '1px solid #334155',
    background: active ? '#274fee' : '#1e293b',
    color: '#ffffff',
    padding: '5px 9px',
    borderRadius: 6,
    fontSize: 11.5,
    fontWeight: active ? 600 : 400,
    cursor: 'pointer',
    whiteSpace: 'nowrap',
  });

  const isPdfTab = tab === 'pdfs-pure' || tab === 'pdfs-report';
  const isDocTab = tab === 'docs-pure' || tab === 'docs-contract';
  const isSheetTab = tab === 'sheets-pure' || tab === 'sheets-report';

  return (
    <div style={{ display: 'flex', flexDirection: 'column', width: '100vw', height: '100vh', background: '#0f172a' }}>
      <div
        style={{
          minHeight: 46,
          padding: '6px 12px',
          background: '#0f172a',
          borderBottom: '1px solid #1e293b',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          gap: 8,
          flexWrap: 'wrap',
          color: '#f8fafc',
          flexShrink: 0,
        }}
      >
        <div style={{ display: 'flex', alignItems: 'center', gap: 5, flexWrap: 'wrap' }}>
          <span style={{ fontWeight: 700, fontSize: 13, color: '#60a5fa', marginRight: 4 }}>
            yudao-univer
          </span>
          <button type="button" style={tabStyle(tab === 'pdfs-pure')} onClick={() => selectSuiteTab('pdfs-pure')}>
            PDFs·纯净态
          </button>
          <button type="button" style={tabStyle(tab === 'pdfs-report')} onClick={() => selectSuiteTab('pdfs-report')}>
            PDFs·套打态
          </button>
          <button type="button" style={tabStyle(tab === 'docs-pure')} onClick={() => selectSuiteTab('docs-pure')}>
            Docs·纯净态
          </button>
          <button
            type="button"
            style={tabStyle(tab === 'docs-contract')}
            onClick={() => selectSuiteTab('docs-contract')}
          >
            Docs·合同态
          </button>
          <button type="button" style={tabStyle(tab === 'sheets-pure')} onClick={() => selectSuiteTab('sheets-pure')}>
            Sheets·纯净态
          </button>
          <button
            type="button"
            style={tabStyle(tab === 'sheets-report')}
            onClick={() => selectSuiteTab('sheets-report')}
          >
            Sheets·报表态
          </button>
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
          {isPdfTab && (
            <div
              style={{
                display: 'flex',
                alignItems: 'center',
                gap: 8,
                background: '#1e293b',
                border: '1px solid #334155',
                padding: '4px 9px',
                borderRadius: 6,
                fontSize: 11.5,
              }}
            >
              <span style={{ color: '#94a3b8', fontWeight: 600 }}>按需特性:</span>
              <label style={{ display: 'flex', alignItems: 'center', gap: 3, cursor: 'pointer' }}>
                <input
                  type="checkbox"
                  checked={pdfDatasetBinding}
                  onChange={(e) => setPdfDatasetBinding(e.target.checked)}
                />
                <span>数据集</span>
              </label>
              <label style={{ display: 'flex', alignItems: 'center', gap: 3, cursor: 'pointer' }}>
                <input
                  type="checkbox"
                  checked={pdfReportWidgets}
                  onChange={(e) => setPdfReportWidgets(e.target.checked)}
                />
                <span>条码/动态表</span>
              </label>
              <label style={{ display: 'flex', alignItems: 'center', gap: 3, cursor: 'pointer' }}>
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
            <div
              style={{
                display: 'flex',
                alignItems: 'center',
                gap: 8,
                background: '#1e293b',
                border: '1px solid #334155',
                padding: '4px 9px',
                borderRadius: 6,
                fontSize: 11.5,
              }}
            >
              <span style={{ color: '#94a3b8', fontWeight: 600 }}>按需特性:</span>
              <label style={{ display: 'flex', alignItems: 'center', gap: 3, cursor: 'pointer' }}>
                <input
                  type="checkbox"
                  checked={docSdtControls}
                  onChange={(e) => setDocSdtControls(e.target.checked)}
                />
                <span>结构化控件(SDT)</span>
              </label>
              <label style={{ display: 'flex', alignItems: 'center', gap: 3, cursor: 'pointer' }}>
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
            <div
              style={{
                display: 'flex',
                alignItems: 'center',
                gap: 8,
                background: '#1e293b',
                border: '1px solid #334155',
                padding: '4px 9px',
                borderRadius: 6,
                fontSize: 11.5,
              }}
            >
              <span style={{ color: '#94a3b8', fontWeight: 600 }}>按需特性:</span>
              <label style={{ display: 'flex', alignItems: 'center', gap: 3, cursor: 'pointer' }}>
                <input
                  type="checkbox"
                  checked={sheetDatasetBinding}
                  onChange={(e) => setSheetDatasetBinding(e.target.checked)}
                />
                <span>数据集列表展开</span>
              </label>
              <label style={{ display: 'flex', alignItems: 'center', gap: 3, cursor: 'pointer' }}>
                <input
                  type="checkbox"
                  checked={sheetPrintTemplate}
                  onChange={(e) => setSheetPrintTemplate(e.target.checked)}
                />
                <span>A4打印与重复表头</span>
              </label>
            </div>
          )}

          <div
            style={{
              display: 'flex',
              alignItems: 'center',
              gap: 6,
              background: '#1e293b',
              border: '1px solid #334155',
              padding: '4px 9px',
              borderRadius: 6,
              fontSize: 11.5,
            }}
          >
            <span style={{ color: '#94a3b8', fontWeight: 600 }}>IO 钩子:</span>
            <select
              value={ioMode}
              onChange={(e) => {
                const next = e.target.value as IoMode;
                setIoMode(next);
                if (next === 'frontend') setLastIoLog('');
              }}
              style={{
                background: '#0f172a',
                color: '#f8fafc',
                border: '1px solid #475569',
                borderRadius: 4,
                padding: '2px 6px',
                fontSize: 11.5,
              }}
            >
              <option value="frontend">纯前端引擎 (默认)</option>
              <option value="backend">委托后端钩子 (Spring Boot 模拟)</option>
            </select>
          </div>
        </div>
      </div>

      {lastIoLog && (
        <div
          style={{
            background: '#064e3b',
            color: '#a7f3d0',
            padding: '4px 14px',
            fontSize: 11.5,
            borderBottom: '1px solid #047857',
            display: 'flex',
            justifyContent: 'space-between',
            alignItems: 'center',
          }}
        >
          <span>🔌 {lastIoLog}</span>
          <button
            type="button"
            onClick={() => setLastIoLog('')}
            style={{ background: 'transparent', border: 'none', color: '#a7f3d0', cursor: 'pointer', fontSize: 11 }}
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
          src={`/?engine=pdfs&preset=pure&io=${ioMode}`}
          style={{ flex: 1, width: '100%', border: 'none', background: '#ffffff' }}
        />
      ) : tab === 'pdfs-report' ? (
        <iframe
          key="pdfs-report"
          ref={activeIframeRef}
          title="Yudao Univer PDFs Report Mode"
          src={`/?engine=pdfs&preset=report&io=${ioMode}`}
          style={{ flex: 1, width: '100%', border: 'none', background: '#ffffff' }}
        />
      ) : tab === 'docs-pure' ? (
        <iframe
          key="docs-pure"
          ref={activeIframeRef}
          title="Yudao Univer Docs Pure Mode"
          src={`/?engine=docs&preset=pure&io=${ioMode}`}
          style={{ flex: 1, width: '100%', border: 'none', background: '#ffffff' }}
        />
      ) : tab === 'docs-contract' ? (
        <iframe
          key="docs-contract"
          ref={activeIframeRef}
          title="Yudao Univer Docs Structured Contract Mode"
          src={`/?engine=docs&preset=contract&io=${ioMode}`}
          style={{ flex: 1, width: '100%', border: 'none', background: '#ffffff' }}
        />
      ) : tab === 'sheets-pure' ? (
        <iframe
          key="sheets-pure"
          ref={activeIframeRef}
          title="Yudao Univer Sheets Pure Mode"
          src={`/?engine=sheets&preset=pure&io=${ioMode}`}
          style={{ flex: 1, width: '100%', border: 'none', background: '#ffffff' }}
        />
      ) : (
        <iframe
          key="sheets-report"
          ref={activeIframeRef}
          title="Yudao Univer Sheets Report Mode"
          src={`/?engine=sheets&preset=report&io=${ioMode}`}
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
