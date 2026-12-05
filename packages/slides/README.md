# @yudaocode/univer-slides

Core presentation unit model (`UniverInstanceType.UNIVER_SLIDE`), bidirectional OpenXML `.pptx` codec, `${}` / `#{}` dataset report template engine, speaker notes, transitions & animations, pure-TS vector Chart / SmartArt renderers, and direct vector PDF exporter for Univer.

## Key Capabilities

- **Presentation Unit Model (`SlideUnitModel`)**:
  - `16:9` (`960 x 540 pt`), `4:3` (`960 x 720 pt`), `A4`, and custom slide dimensions;
  - Theme color & font schemes (`SLIDE_THEME_PRESETS`), slide masters, and 6 built-in placeholder layouts (`title`, `titleAndContent`, `sectionHeader`, `twoColumn`, `comparison`, `blank`);
  - Collapsible slide sections (`ISlideSection`), speaker notes (`speakerNotes`), slide transitions (`fade`, `push`, `wipe`, `split`, `zoom`, `morph`), and element animations (`entrance`, `emphasis`, `exit`);
  - Rich element model: `'text'` (paragraphs/runs, bullets, WordArt gradients & shadows), `'shape'` (16 vector geometries), `'connector'` (`straight`, `elbow`, `curved`), `'image'` / `'svg'`, `'table'`, `'chart'` (9 chart types with pure-TS vector SVG renderer), `'smartArt'` (5 diagram layouts with pure-TS vector SVG renderer), `'codeBlock'`, and `'sheetEmbed'`.
- **Reversible Commands & Undo/Redo**:
  - Full command suite (`AddSlidePageCommand`, `DuplicateSlidePageCommand`, `DeleteSlidePageCommand`, `ReorderSlidePagesCommand`, `UpdateSlidePagePropsCommand`, `AddSlideElementCommand`, `UpdateSlideElementsCommand`, `DeleteSlideElementsCommand`, `AlignSlideElementsCommand`, `FindAndReplaceSlideTextCommand`, etc.) integrated with `IUndoRedoService`.
- **Automated Report Deck Template Engine**:
  - `extractSlideDatasetCodes(snapshot)` & `compileSlidesWithDataset(snapshot, datasets, options)` supporting `${}` scalar expressions, chart dataset bindings, and `#{}` dynamic table row expansion with automatic multi-slide pagination (`(续 2/3)`).
- **Pure-TS Bidirectional `.pptx` OpenXML Codec & Vector PDF Exporter**:
  - `exportPptxBytes` & `importPptxBytes`: zero Node-only dependencies, runs identically in browsers and Node.js;
  - `exportSlidesToPdfBytes`: crisp vector PDF generation powered by `pdf-lib`, including widescreen slide export and A4 portrait Speaker Notes handout mode.

## Quick Start

```ts
import { LocaleType, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { createSampleExecutiveDeckData, UniverSlidesPlugin } from '@yudaocode/univer-slides';
import '@yudaocode/univer-slides/facade';

const univer = new Univer({ locale: LocaleType.ZH_CN });
univer.registerPlugin(UniverSlidesPlugin);

const univerAPI = FUniver.newAPI(univer);
const deck = univerAPI.createSlideDeck(createSampleExecutiveDeckData());

const pptxBytes = await univerAPI.exportPptx();
const pdfBytes = await univerAPI.exportSlidePdf(deck, { handoutNotesMode: true });
```
