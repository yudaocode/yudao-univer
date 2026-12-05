const params = new URLSearchParams(window.location.search);
const engine = params.get('engine');
const compact = params.get('compact') === '1';
const container = document.getElementById('app')!;

async function main() {
  if (engine === 'host-acceptance' || params.get('view') === 'host-acceptance') {
    const { bootstrapHostAcceptanceDemo } = await import('./host-acceptance');
    bootstrapHostAcceptanceDemo(container);
  } else if (engine === 'pdfs' || engine === 'ours') {
    const { bootstrapOurs } = await import('./engines/ours');
    bootstrapOurs(container, compact);
  } else if (engine === 'docs') {
    const { bootstrapDocs } = await import('./engines/docs');
    bootstrapDocs(container);
  } else if (engine === 'sheets') {
    const { bootstrapSheets } = await import('./engines/sheets');
    bootstrapSheets(container);
  } else if (engine === 'bases') {
    const { bootstrapBases } = await import('./engines/bases');
    bootstrapBases(container);
  } else if (engine === 'slides') {
    const { bootstrapSlides } = await import('./engines/slides');
    bootstrapSlides(container);
  } else if (engine === 'boards') {
    const { bootstrapBoards } = await import('./engines/boards');
    bootstrapBoards(container);
  } else {
    const { bootstrapWorkbenchShell } = await import('./shell');
    bootstrapWorkbenchShell(container);
  }
}

main().catch((err) => {
  console.error('[yudao-univer playground bootstrap failed]', err);
});
