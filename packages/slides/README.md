# @yudaocode/univer-slides

Core presentation unit model (`UniverInstanceType.UNIVER_SLIDE`), bidirectional OpenXML `.pptx` codec, `${}` / `#{}` dataset report template engine, speaker notes, transitions & animations, pure-TS vector Chart / SmartArt renderers, and direct vector PDF exporter for Univer.

## Key Capabilities

- **Presentation Unit Model (`SlideUnitModel`)**:
  - `16:9` (`960 x 540 pt`), `4:3` (`960 x 720 pt`), `A4`, and custom slide dimensions;
  - Theme color & font schemes (`SLIDE_THEME_PRESETS`), editable slide masters (`ISlideMaster` with global `masterElements`, `footerText`, and `background`), and 6 built-in placeholder layouts (`title`, `titleAndContent`, `sectionHeader`, `twoColumn`, `comparison`, `blank`);
  - Collapsible slide sections (`ISlideSection`), speaker notes (`speakerNotes`), slide transitions (`fade`, `push`, `wipe`, `split`, `zoom`, `morph`), element animations (`entrance`, `emphasis`, `exit`), interactive element actions (`ISlideElementAction`), and slideshow rehearsal settings (`ISlideShowSettings`);
  - Rich element model: `'group'` (nested element group with proportional scaling & `<p:grpSp>` round-trip), `'text'` (paragraphs/runs, bullets, curved `<textPath>` WordArt `textWarp` `<a:prstTxWarp>`), `'shape'` (vector geometries + 5 planar boolean merge operations `'union' | 'intersect' | 'subtract' | 'fragment' | 'combine'`), `'connector'`, `'image'` / `'svg'` (`FImage` / `FImageBuilder`), `'video'` / `'audio'` (trimming, fade, bookmarks `<p14:media>`), `'table'` (`FSlideTableBuilder` + 48-method `FSlideTable`), `'chart'` (25 chart types + `FSlideChartBuilder`), `'smartArt'` (OfficeArt URN layouts + hierarchical outline tree), `'codeBlock'`, and `'sheetEmbed'`;
  - Slide & element-anchored thread comments (`ISlideCommentThread`), accessibility alt-text & reading order (`inspectSlideDeckAccessibility`), deck-wide find & replace (`findSlideDeckText`), and presentation/slide/element permissions (`FPresentationPermission` / `FSlideObjectPermission`).
- **Cross-Slide `Morph` Interpolation Engine**:
  - `matchMorphSlidePairs(fromSlide, toSlide)` & `computeMorphInterpolatedSlide(fromSlide, toSlide, progress)` matching elements by explicit `morphName` (including `!!name` convention), identical `id`, or unique geometry/title signature, smoothly interpolating geometry, rotation, corner radius, font size, and RGB colors with cubic ease-in-out.
- **Reversible Commands & Undo/Redo**:
  - Full command suite (`AddSlidePageCommand`, `DuplicateSlidePageCommand`, `DeleteSlidePageCommand`, `ReorderSlidePagesCommand`, `UpdateSlidePagePropsCommand`, `UpdateSlideMasterCommand`, `UpdateSlideLayoutCommand`, `UpdateSlideShowSettingsCommand`, `AddSlideElementCommand`, `UpdateSlideElementsCommand`, `DeleteSlideElementsCommand`, `AlignSlideElementsCommand`, `FindAndReplaceSlideTextCommand`, etc.) integrated with `IUndoRedoService`.
- **Automated Report Deck Template Engine**:
  - `extractSlideDatasetCodes(snapshot)` & `compileSlidesWithDataset(snapshot, datasets, options)` supporting `${}` scalar expressions, chart dataset bindings, and `#{}` dynamic table row expansion with automatic multi-slide pagination (`(续 2/3)`).
- **Pure-TS Bidirectional `.pptx` OpenXML Codec, Vector PDF, High-DPI Image Exporters & Full Facade (`@yudaocode/univer-slides/facade` · `@yudaocode/univer-slides-ui/facade`)**:
  - `FSlideTableBuilder` + 48-method `FSlideTable` / `FSlideTableCell`, OfficeArt URN `insertSmartArt` & `replaceSmartArtTextContent`, `FShape` / `FShapeText` / `FConnectorShape` (`'combine'` XOR boolean merge), `FImage` / `FImageBuilder`, `FSlideChart` / `FSlideChartBuilder`, and `printSlidesAsync` handout layouts;
  - `exportPptxBytes` & `importPptxBytes` (+ `encryptPptxBytes` / `decryptPptxBytes`): zero Node-only dependencies, supporting MS-OFFCRYPTO Agile password encryption/decryption, `<p:grpSp>` groups, `<a:prstTxWarp>` curved WordArt, `<a:custGeom>` boolean shapes, `<a:hlinkClick>` action links, `<p159:morph>`, slide masters, 25 chart types, tables, comments, alt-text, notes, and media;
  - `exportSlidesToPdfBytes`: crisp vector PDF generation powered by `pdf-lib`, including widescreen slide export and A4 portrait Speaker Notes handout mode;
  - `exportSlidePageToDataUrl` & `exportAllSlidesToImages`: high-DPI `PNG` / `JPEG` / `SVG` single-slide and batch image export.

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
