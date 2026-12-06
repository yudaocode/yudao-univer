# @yudaocode/univer-boards

Infinite canvas whiteboard core unit model (`UniverInstanceType.UNIVER_BOARD`), bidirectional Mermaid diagram engine, automatic mindmap tree layout, smart orthogonal Manhattan connector routing, and multi-format pure-TypeScript exporters (`.svg`, `.pdf`, `.pptx`, `.csv`, `.png`) for Univer.

## Key Capabilities

- **Native `BoardUnitModel` (`UniverInstanceType.UNIVER_BOARD`)**:
  - Viewport pan/zoom, dot/line/blank grid styles, z-order `elementOrder`, presentation `frameOrder`, and collaboration `comments` pins.
  - Rich native element types: `frame`, `swimlane`, `sticky` (with multi-user voting & tags), `shape` (11 flowchart/architecture geometries), `text`, `connector` (`straight` / `orthogonal` / `curved` with UML & Crow's Foot markers), `ink`, `mindmap`, `entityCard` (`erd` / `uml` / `kanbanCard`), `table`, `chart` (`bar` / `line` / `pie` / `radar`), and `image`.
- **Bidirectional Mermaid <-> Native Board Elements Engine**:
  - `parseMermaidToBoardElements(code, options)`: Parses `flowchart` / `graph` (with `subgraph` frames & Sugiyama layered layout), `sequenceDiagram`, `classDiagram`, `erDiagram` (Crow's Foot), and `mindmap` into real, individually editable board elements.
  - `exportBoardToMermaid(snapshot, options)`: Reverse-compiles board elements and smart connectors back into valid Mermaid code.
- **Multi-Format Pure-TS Exporters & Multi-Page PDF/PPTX Canvas Tiler**:
  - `exportBoardToSvg(snapshot, options)` — Standalone vector `.svg`
  - `exportBoardToPdfBytes(snapshot, options)` — Single full-board or multi-page per-Frame vector `.pdf` via `pdf-lib`
  - `exportBoardToPptxBytes(snapshot, options)` — Native OpenXML `.pptx` with editable `<p:sp>` shapes & `<p:cxnSp>` connectors
  - `exportBoardToCsv(snapshot)` & `importCsvToBoardStickies(csvText)` — RFC-4180 `.csv` round-trip
  - `importPptxBytesToBoardElements(pptxBytes, options)`, `importPdfBytesToBoardElements(pdfBytes, options)`, & `importDeckOrPdfToBoardFrames(bytes, fileName, options)` — Pure-TS multi-slide `.pptx` & multi-page `.pdf` auto-tiler onto ordered infinite canvas `Frame` grids (`ImportDocumentPagesToBoardCommand`).
- **Facilitated Workshop Modes & Collaborative Presence**:
  - **Private Brainstorming & Timed Reveal**: `StartPrivateBrainstormCommand`, `RevealPrivateBrainstormCommand`, `StopPrivateBrainstormCommand`, and `isStickyMaskedForViewer(sticky, brainstorm, viewerUserId)`.
  - **Collaborator Viewport Follow & Facilitator Spotlight**: `BoardSelectionService` (`collaborators$`, `spotlight$`, `updateRemoteCollaborator`, `setFollowingUser`, `setSpotlightHost`, `resolveEffectiveViewport`).
  - **Structured Workshop Voting & Ranked Leaderboard**: `StartBoardVotingSessionCommand`, `CastBoardSessionVoteCommand` (enforcing `maxVotesPerUser` quota & `targetFrameId` scope), `EndBoardVotingSessionCommand`, and `computeBoardVotingLeaderboard(snapshot)`.
- **Full Command & Undo/Redo System + Facade API (`@yudaocode/univer-boards/facade`)**.

## Quick Start

```ts
import { LocaleType, Univer } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { createSampleArchitectureBoardData, UniverBoardsPlugin } from '@yudaocode/univer-boards';
import '@yudaocode/univer-boards/facade';

const univer = new Univer({ locale: LocaleType.ZH_CN });
univer.registerPlugin(UniverBoardsPlugin);

const univerAPI = FUniver.newAPI(univer);
const board = univerAPI.createBoard(createSampleArchitectureBoardData());

board.importMermaid('flowchart LR\n  A[Gateway] --> B[(Order DB)]');
const svg = univerAPI.exportBoardSvg();
const pdfBytes = await univerAPI.exportBoardPdf({ mode: 'frames' });
const pptxBytes = univerAPI.exportBoardPptx();
```
