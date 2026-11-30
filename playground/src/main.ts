const params = new URLSearchParams(window.location.search);
const engine = params.get('engine');
const compact = params.get('compact') === '1';
const container = document.getElementById('app')!;

async function main() {
  if (engine === 'pdfs' || engine === 'ours') {
    const { bootstrapOurs } = await import('./engines/ours');
    bootstrapOurs(container, compact);
  } else if (engine === 'docs') {
    const { bootstrapDocs } = await import('./engines/docs');
    bootstrapDocs(container);
  } else if (engine === 'sheets') {
    const { bootstrapSheets } = await import('./engines/sheets');
    bootstrapSheets(container);
  } else {
    const { bootstrapWorkbenchShell } = await import('./shell');
    bootstrapWorkbenchShell(container);
  }
}

main().catch((err) => {
  console.error('[yudao-univer playground bootstrap failed]', err);
});
