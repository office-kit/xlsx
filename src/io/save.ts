// Public `saveWorkbook` entry point.
//
// Part names and workbook rIds are settled in one cheap pass over `wb.sheets`
// before anything is serialised, so `xl/workbook.xml` can go out first. Each
// sheet is then serialised straight into its ZIP entry and released, so
// worksheet XML no longer scales the heap: one flush buffer is live at a time
// instead of the sum of every sheet's part.
//
// The side parts a sheet discovers along the way (tables, comments, drawings,
// charts, images) are still collected whole and written after the sheets, and
// the shared-strings table still grows with the workbook. Those two are what
// bound a large save now.
//
// `xl/_rels/workbook.xml.rels` trails the sheet parts because its contents
// depend on whether serialisation produced any shared strings.

import { escapeXmlAttr, escapeXmlText } from '../utils/escape.js';
import { chartToBytes } from '../chart/chart-xml.js';
import {
  CHART_COLOR_STYLE_REL,
  CHART_COLOR_STYLE_TYPE,
  CHART_STYLE_REL,
  CHART_STYLE_TYPE,
  CX_CHART_COLORS_XML,
  CX_CHART_STYLE_XML,
} from '../chart/cx/chart-style.js';
import { chartExToBytes } from '../chart/cx/chartex-xml.js';
import { userShapesToBytes } from '../chart/user-shapes-xml.js';
import { chartsheetToBytes } from '../chartsheet/chartsheet-xml.js';
import type { Drawing, DrawingItem } from '../drawing/drawing.js';
import { drawingToBytes } from '../drawing/drawing-xml.js';
import { IMAGE_FORMAT_EXTENSION, IMAGE_FORMAT_MIME, type XlsxImageFormat } from '../drawing/image.js';
import type { XlsxSink } from '../io/sink.js';
import { OpenXmlIoError, OpenXmlSchemaError } from '../utils/exceptions.js';
import { normalizeFormulaText } from '../utils/formula-text.js';
import { utf8ByteLength } from '../utils/utf8.js';
import { corePropsToBytes } from '../packaging/core.js';
import { customPropsToBytes } from '../packaging/custom.js';
import { extendedPropsToBytes } from '../packaging/extended.js';
import { addDefault, addOverride, makeManifest, manifestToBytes } from '../packaging/manifest.js';
import { makeRelationships, type Relationships, relsToBytes } from '../packaging/relationships.js';
import { stylesheetToBytes } from '../styles/stylesheet-writer.js';
import { makeSharedStrings, sharedStringsToBytes } from '../workbook/shared-strings.js';
import { type SheetRef, type Workbook, validateSheetTitle } from '../workbook/workbook.js';
import type { Worksheet } from '../worksheet/worksheet.js';
import type { LegacyComment } from '../worksheet/comments.js';
import { commentsToBytes, commentsVmlDrawing } from '../worksheet/comments-xml.js';
import type { ThreadedComment } from '../worksheet/threaded-comments.js';
import {
  PERSON_REL,
  PERSON_TYPE,
  personsToBytes,
  THREADED_COMMENT_REL,
  THREADED_COMMENTS_TYPE,
  threadedCommentsToBytes,
  threadPlaceholders,
} from '../worksheet/threaded-comments-xml.js';
import { computePivotStructure, type PivotStructure, type PivotTable } from '../worksheet/pivot-table.js';
import { pivotCacheDefinitionToBytes, pivotCacheRecordsToBytes, pivotTableToBytes } from '../worksheet/pivot-xml.js';
import type { TableDefinition } from '../worksheet/table.js';
import { tableToBytes } from '../worksheet/table-xml.js';
import { type WorksheetXmlSink, writeWorksheetXml } from '../worksheet/writer.js';
import { serializeXml as serializeXmlNode } from '../xml/serializer.js';
import {
  ARC_APP,
  ARC_CONTENT_TYPES,
  ARC_CORE,
  ARC_CUSTOM,
  ARC_ROOT_RELS,
  ARC_SHARED_STRINGS,
  ARC_STYLE,
  ARC_THEME,
  ARC_WORKBOOK,
  ARC_WORKBOOK_RELS,
  CHARTEX_TYPE,
  CPROPS_TYPE,
  parseQName,
  PKG_REL_NS,
  REL_NS,
  SHARED_STRINGS_TYPE,
  SHEET_MAIN_NS,
  STYLES_TYPE,
  THEME_TYPE,
  WORKSHEET_TYPE,
  XLSM_TYPE,
  XLSX_TYPE,
  XLTM_TYPE,
  XLTX_TYPE,
} from '../xml/namespaces.js';
import { type CompressionLevel, createZipWriter } from '../zip/writer.js';
import { getDxfs } from '../styles/differential.js';
import { multiCellRangeToString } from '../worksheet/cell-range.js';
import { isUint8Array } from '../utils/bytes.js';

const CORE_PROPS_TYPE = 'application/vnd.openxmlformats-package.core-properties+xml';
const EXT_PROPS_TYPE = 'application/vnd.openxmlformats-officedocument.extended-properties+xml';
const CORE_PROPS_REL = `${PKG_REL_NS}/metadata/core-properties`;
const EXT_PROPS_REL = `${REL_NS}/extended-properties`;
const CUSTOM_PROPS_REL = `${REL_NS}/custom-properties`;
const THEME_REL = `${REL_NS}/theme`;
const TABLE_REL = `${REL_NS}/table`;
const TABLE_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml';
const COMMENTS_REL = `${REL_NS}/comments`;
const ARC_PERSONS = 'xl/persons/person.xml';
const VML_DRAWING_REL = `${REL_NS}/vmlDrawing`;
const COMMENTS_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml';
const VML_DRAWING_TYPE = 'application/vnd.openxmlformats-officedocument.vmlDrawing';
const DRAWING_REL = `${REL_NS}/drawing`;
const DRAWING_TYPE = 'application/vnd.openxmlformats-officedocument.drawing+xml';
const CHART_REL = `${REL_NS}/chart`;
const CHARTEX_REL = 'http://schemas.microsoft.com/office/2014/relationships/chartEx';
const CHART_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
const IMAGE_REL = `${REL_NS}/image`;
const CHARTSHEET_REL = `${REL_NS}/chartsheet`;
const CHARTSHEET_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml';
const CHART_USER_SHAPES_REL = `${REL_NS}/chartUserShapes`;
const PIVOT_TABLE_REL = `${REL_NS}/pivotTable`;
const PIVOT_CACHE_DEFINITION_REL = `${REL_NS}/pivotCacheDefinition`;
const PIVOT_CACHE_RECORDS_REL = `${REL_NS}/pivotCacheRecords`;
const PIVOT_TABLE_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml';
const PIVOT_CACHE_DEFINITION_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml';
const PIVOT_CACHE_RECORDS_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml';

export interface SaveOptions {
  /**
   * Last-modified timestamp for every ZIP entry. Left unset, fflate stamps the
   * wall clock into each local header and central-directory record, so saving
   * the same workbook twice produces different bytes. Pin it and the output is
   * byte-identical for identical input on any machine, which is what
   * golden-file tests and content-addressed caches need.
   *
   * Recorded as the date's UTC wall time, to ZIP's two-second resolution; the
   * year has to fall in 1980-2099, the range supported by the ZIP backend.
   */
  mtime?: Date;
  /** Deflate level, 0 (no compression) to 9 (smallest). Defaults to fflate's own 6. */
  compressionLevel?: CompressionLevel;
}

/** Convenience: serialise a Workbook to an in-memory `Uint8Array` xlsx.
 *
 * Browser-safe: this path uses an in-memory `Uint8Array` sink and never
 * touches Node's `Buffer` global, so it works unchanged in browser bundles.
 */
export async function workbookToBytes(wb: Workbook, opts: SaveOptions = {}): Promise<Uint8Array> {
  const sink = toUint8ArraySink();
  await saveWorkbook(wb, sink, opts);
  return sink.result();
}

const toUint8ArraySink = (): XlsxSink & { result(): Uint8Array } => {
  const chunks: Uint8Array[] = [];
  let finalised: Uint8Array | undefined;
  const finalise = (): Uint8Array => {
    if (finalised !== undefined) return finalised;
    let total = 0;
    for (const c of chunks) total += c.byteLength;
    const out = new Uint8Array(total);
    let off = 0;
    for (const c of chunks) {
      out.set(c, off);
      off += c.byteLength;
    }
    finalised = out;
    chunks.length = 0;
    return out;
  };
  return {
    toBytes() {
      return {
        write(chunk: Uint8Array): void {
          if (finalised !== undefined) {
            throw new OpenXmlIoError('workbookToBytes sink: write after finish');
          }
          if (!isUint8Array(chunk)) {
            throw new OpenXmlIoError('workbookToBytes sink: chunk is not a Uint8Array');
          }
          chunks.push(chunk);
        },
        async finish(): Promise<Uint8Array> {
          return finalise();
        },
        abort(): void {
          if (finalised !== undefined) return;
          finalised = new Uint8Array(0);
          chunks.length = 0;
        },
      };
    },
    result(): Uint8Array {
      return finalise();
    },
  };
};

/** Flush threshold for a streamed part's pending text, in UTF-8 bytes. */
const STREAM_FLUSH_THRESHOLD_BYTES = 64 * 1024;

/**
 * Open a ZIP entry and let `serialise` push XML fragments into it, flushing
 * once the pending text crosses {@link STREAM_FLUSH_THRESHOLD_BYTES}.
 *
 * The threshold bounds what accumulates between fragments, not what a single
 * fragment can be: a fragment is appended whole, so a one-string block such as
 * `<cols>` or `<hyperlinks>` is still held entire however large it grows. The
 * per-cell and per-row fragments that scale with sheet size are the ones this
 * keeps bounded.
 *
 * The ZIP writer allows one streaming entry at a time, so this awaits `end()`
 * before returning and the caller is free to write the next part.
 */
const writeStreamedEntry = async (
  writer: ReturnType<typeof createZipWriter>,
  archivePath: string,
  serialise: (emit: WorksheetXmlSink) => void,
): Promise<void> => {
  const stream = writer.addStreamingEntry(archivePath);
  try {
    const encoder = new TextEncoder();
    let pending = '';
    let pendingBytes = 0;
    serialise((chunk) => {
      pending += chunk;
      // UTF-8 byte length, computed without a full encode. `chunk.length`
      // counts UTF-16 code units, which undercounts CJK by ~3x and would let
      // the buffer balloon past the threshold on Japanese / Chinese workbooks.
      pendingBytes += utf8ByteLength(chunk);
      if (pendingBytes >= STREAM_FLUSH_THRESHOLD_BYTES) {
        stream.write(encoder.encode(pending));
        pending = '';
        pendingBytes = 0;
      }
    });
    if (pending.length > 0) stream.write(encoder.encode(pending));
  } catch (err) {
    // Seal the entry so the writer's one streaming slot is free again;
    // otherwise every later call fails with "a streaming entry is still open"
    // and buries the real cause. A failure from end() on top of a failed
    // serialisation is noise, so the original error is the one that escapes.
    try {
      await stream.end();
    } catch {
      // ignore
    }
    throw err;
  }
  await stream.end();
};

/**
 * Validate every sheet title against Excel's character + length rules and
 * confirm titles are unique within the workbook. Catches bad state introduced
 * via direct mutation (`ws.title = ...`) that bypassed the public mutators.
 *
 * Without this gate, a workbook with an invalid sheet name would round-trip to
 * an xlsx Excel rejects with a generic "file is corrupt" dialog on open —
 * making it hard to diagnose. Raising at save time keeps the bad state
 * recoverable: callers can `renameSheet` and retry.
 */
const validateSheetTitles = (wb: Workbook): void => {
  const seen = new Map<string, number>();
  for (let i = 0; i < wb.sheets.length; i++) {
    const ref = wb.sheets[i];
    if (!ref) continue;
    const title = ref.sheet.title;
    const reason = validateSheetTitle(title);
    if (reason) {
      throw new OpenXmlSchemaError(`saveWorkbook: sheet[${i}] title "${title}": ${reason}`);
    }
    const lower = title.toLowerCase();
    const prior = seen.get(lower);
    if (prior !== undefined) {
      throw new OpenXmlSchemaError(
        `saveWorkbook: sheet[${i}] title "${title}" collides with sheet[${prior}]` +
          ` (Excel treats sheet names case-insensitively for uniqueness).`,
      );
    }
    seen.set(lower, i);
  }
};

/**
 * A conditional-formatting rule whose `dxfId` points past the stylesheet's
 * differential formats makes Excel refuse the file without even a repair
 * dialog, so it is caught here with the sheet and range named.
 */
const validateDxfReferences = (wb: Workbook): void => {
  const count = getDxfs(wb.styles).length;
  for (const ref of wb.sheets) {
    if (ref.kind !== 'worksheet') continue;
    for (const cf of ref.sheet.conditionalFormatting) {
      for (const rule of cf.rules) {
        const id = rule.dxfId;
        if (id === undefined || (Number.isInteger(id) && id >= 0 && id < count)) continue;
        throw new OpenXmlSchemaError(
          `saveWorkbook: sheet "${ref.sheet.title}" conditional formatting ${multiCellRangeToString(cf.sqref)} uses dxfId ${id}, ` +
            `but the stylesheet has ${count} differential format${count === 1 ? '' : 's'}; add it with addDxf(wb.styles, ...) first`,
        );
      }
    }
  }
};

/** Save a workbook through the given sink. Returns once `finalize()` resolves. */
export async function saveWorkbook(wb: Workbook, sink: XlsxSink, opts: SaveOptions = {}): Promise<void> {
  validateSheetTitles(wb);
  validateDxfReferences(wb);
  const writer = createZipWriter(sink, opts);
  try {
    await saveWorkbookImpl(wb, writer);
  } catch (err) {
    // Release the sink so streaming destinations (`toFile` / `toWritable`)
    // don't leave a half-written file looking valid. Awaited because `toFile`
    // cleans up asynchronously: unawaited, this rejects while the partial file
    // is still on disk. abort() is idempotent so a successful finalize() above
    // is a no-op here.
    await writer.abort(err);
    throw err;
  }
}

async function saveWorkbookImpl(wb: Workbook, writer: ReturnType<typeof createZipWriter>): Promise<void> {
  // ---- 1. name every sheet part and claim its workbook rId ----------------
  const sst = makeSharedStrings();
  const persons = wb.persons ?? [];
  interface SheetPlan {
    ref: SheetRef;
    id: string;
    target: string;
    /** OOXML relationship type used in workbook.xml.rels. */
    relType: string;
    /** ZIP archive path the part is written to. */
    archivePath: string;
    /** Override content type for [Content_Types].xml. */
    contentType: string;
  }
  const sheetPlans: SheetPlan[] = [];
  // Workbook-global table counter so xl/tables/tableN.xml ids stay unique.
  const tableEmits: Array<{ id: number; bytes: Uint8Array }> = [];
  let nextTableId = 1;
  // Same counter pattern for comments parts. The comments part and the VML
  // drawing share their N because Excel always emits them paired.
  interface CommentEmit {
    id: number;
    commentsBytes: Uint8Array;
    vmlBytes: Uint8Array;
  }
  const commentEmits: CommentEmit[] = [];
  // Passthrough carries form-control / header-footer VML under the same
  // xl/drawings/vmlDrawingN.vml naming, so start past whatever is already
  // taken — the zip writer rejects duplicate entries.
  let nextCommentsId = nextFreeIndex(wb, /^xl\/drawings\/vmlDrawing(\d+)\.vml$/);
  const threadedCommentEmits: Array<{ id: number; bytes: Uint8Array }> = [];
  let nextThreadedCommentsId = nextFreeIndex(wb, /^xl\/threadedComments\/threadedComment(\d+)\.xml$/);
  // Drawings: workbook-global drawingN counter for xl/drawings/drawingN.xml +
  // matching drawing-rels file (when chart items are present).
  interface DrawingEmit {
    id: number;
    bytes: Uint8Array;
    /** Drawing rels — when non-empty we also emit the rels file. */
    rels?: Relationships;
  }
  const drawingEmits: DrawingEmit[] = [];
  let nextDrawingId = 1;
  // Chart parts share a workbook-global counter so xl/charts/chartN.xml ids
  // stay unique.
  const chartEmits: Array<{
    id: number;
    bytes: Uint8Array;
    isCx: boolean;
    /** Per-chart rels file: user shapes, or a cx chart's style and colors. */
    rels?: Relationships;
  }> = [];
  let nextChartId = 1;
  // Workbook-global counter for chartDrawing parts. Each chart with userShapes
  // set produces one xl/drawings/chartDrawingN.xml entry.
  const userShapeEmits: Array<{ id: number; bytes: Uint8Array }> = [];
  let nextUserShapesId = 1;
  // Workbook-global counter for image media parts. Excel uses
  // xl/media/imageN.{ext} where N is shared across the package.
  interface ImageEmit {
    id: number;
    /** File extension (without the dot) — also drives the manifest Default. */
    ext: string;
    bytes: Uint8Array;
  }
  const imageEmits: ImageEmit[] = [];
  const imageExts = new Set<string>();
  // Same collision guard as for VML: images referenced by passthrough parts
  // keep their original xl/media/imageN.* names.
  let nextImageId = nextFreeIndex(wb, /^xl\/media\/image(\d+)\./);
  // A logo or photo repeated over many cells is one image the caller loaded
  // once, so every use points at one part. Keyed by identity rather than
  // content: hashing every image would cost each save to catch only copies.
  // Split by extension, since `loadImage` takes an explicit format and the same
  // bytes can therefore carry two.
  const mediaTargets = new Map<string, Map<Uint8Array, string>>();
  // Track separate counters so worksheet / chartsheet IDs do not collide (Excel
  // uses xl/worksheets/sheetN.xml and xl/chartsheets/sheetM.xml independently
  // of one another).
  let nextWorksheetId = 1;
  let nextChartsheetId = 1;
  // Pre-claim every original rId so freshly allocated ones (sheets without a
  // captured rId, plus modeled non-sheet rels) avoid collision with captured
  // workbookRelsExtras and the modeled non-sheet original ids.
  const claimedRIds = new Set<string>();
  for (const ref of wb.sheets) {
    if (ref.rId !== undefined) claimedRIds.add(ref.rId);
  }
  if (wb.workbookRelOriginalIds) {
    for (const v of Object.values(wb.workbookRelOriginalIds)) {
      if (typeof v === 'string') claimedRIds.add(v);
    }
  }
  if (wb.workbookRelsExtras) {
    for (const e of wb.workbookRelsExtras) claimedRIds.add(e.id);
  }
  let nextRIdCursor = 1;
  const allocateRId = (): string => {
    let id = `rId${nextRIdCursor}`;
    while (claimedRIds.has(id)) {
      nextRIdCursor++;
      id = `rId${nextRIdCursor}`;
    }
    claimedRIds.add(id);
    nextRIdCursor++;
    return id;
  };
  // Part names and workbook-level rIds are pure counter arithmetic, so they are
  // settled here, before anything is serialised. That is what lets workbook.xml
  // (which needs every sheet's rId) go out ahead of the sheet parts while the
  // sheets themselves stream one at a time below.
  for (const ref of wb.sheets) {
    const isChartsheet = ref.kind === 'chartsheet';
    const target = isChartsheet ? `chartsheets/sheet${nextChartsheetId}.xml` : `worksheets/sheet${nextWorksheetId}.xml`;
    const archivePath = isChartsheet
      ? `xl/chartsheets/sheet${nextChartsheetId}.xml`
      : `xl/worksheets/sheet${nextWorksheetId}.xml`;
    if (isChartsheet) nextChartsheetId++;
    else nextWorksheetId++;
    sheetPlans.push({
      ref,
      id: ref.rId ?? allocateRId(),
      target,
      relType: isChartsheet ? CHARTSHEET_REL : `${REL_NS}/worksheet`,
      archivePath,
      contentType: isChartsheet ? CHARTSHEET_TYPE : WORKSHEET_TYPE,
    });
  }

  // ---- 1b. modeled pivot tables -------------------------------------------
  // Each gets its own cache. The cache's workbook rId and cacheId have to be in
  // workbook.xml, which goes out before the sheets, so the pivots are computed
  // here; their parts are written after the sheets with the other side parts.
  interface PivotEmit {
    pt: PivotTable;
    computed: PivotStructure;
    cacheId: number;
    /** N of pivotCacheDefinitionN / pivotCacheRecordsN. */
    cacheIndex: number;
    /** N of pivotTableN. */
    tableIndex: number;
    wbRId: string;
  }
  const pivotEmits: PivotEmit[] = [];
  const pivotsBySheet = new Map<Worksheet, PivotEmit[]>();
  let nextCacheId = Math.max(0, ...(wb.pivotCaches ?? []).map((p) => p.cacheId)) + 1;
  let nextPivotCacheIndex = Math.max(
    nextFreeIndex(wb, /^xl\/pivotCache\/pivotCacheDefinition(\d+)\.xml$/),
    nextFreeIndex(wb, /^xl\/pivotCache\/pivotCacheRecords(\d+)\.xml$/),
  );
  let nextPivotTableIndex = nextFreeIndex(wb, /^xl\/pivotTables\/pivotTable(\d+)\.xml$/);
  for (const ref of wb.sheets) {
    if (ref.kind !== 'worksheet') continue;
    for (const pt of ref.sheet.pivotTables ?? []) {
      const emit: PivotEmit = {
        pt,
        computed: computePivotStructure(wb, pt),
        cacheId: nextCacheId++,
        cacheIndex: nextPivotCacheIndex++,
        tableIndex: nextPivotTableIndex++,
        wbRId: allocateRId(),
      };
      pivotEmits.push(emit);
      const list = pivotsBySheet.get(ref.sheet);
      if (list) list.push(emit);
      else pivotsBySheet.set(ref.sheet, [emit]);
    }
  }

  // ---- 2. workbook.xml ----------------------------------------------------
  const workbookXml = serializeWorkbookXml(
    wb,
    sheetPlans.map((p) => p.id),
    pivotEmits.map((e) => ({ cacheId: e.cacheId, rId: e.wbRId })),
  );
  await writer.addEntry(ARC_WORKBOOK, new TextEncoder().encode(workbookXml));

  // ---- 3. each worksheet / chartsheet (and its rels file when present) ----
  // A named function rather than the loop body below: the register* callbacks
  // close over the workbook-global part counters, and `no-loop-func` rejects a
  // closure over a reassigned `let` when it is declared inside a loop. The
  // callbacks are rebuilt per sheet either way.
  const writeSheetPart = async (plan: SheetPlan): Promise<void> => {
    const { ref, archivePath } = plan;
    const sheetRels = makeRelationships();
    // Pre-claim every captured relsExtras rId so freshly allocated modeled rels
    // never clash. The extras themselves are appended to sheetRels at the end
    // so any rId already used inside the worksheet body (drawing / hyperlink
    // refs) keeps pointing at our newly emitted rel.
    const sheetRelsClaimed = new Set<string>();
    const sheetRelsExtras = ref.kind === 'worksheet' ? (ref.sheet.relsExtras ?? []) : [];
    for (const e of sheetRelsExtras) sheetRelsClaimed.add(e.id);
    let sheetRIdCursor = 1;
    const allocateSheetRId = (): string => {
      let id = `rId${sheetRIdCursor}`;
      while (sheetRelsClaimed.has(id) || sheetRels.rels.some((r) => r.id === id)) {
        sheetRIdCursor++;
        id = `rId${sheetRIdCursor}`;
      }
      sheetRIdCursor++;
      return id;
    };
    const registerTable = (table: TableDefinition): { rId: string } => {
      const tableId = nextTableId++;
      const rId = allocateSheetRId();
      sheetRels.rels.push({
        id: rId,
        type: TABLE_REL,
        target: `../tables/table${tableId}.xml`,
      });
      // Emit the table part with its workbook-global id baked in.
      const xmlTable: TableDefinition = { ...table, id: tableId };
      tableEmits.push({ id: tableId, bytes: tableToBytes(xmlTable) });
      return { rId };
    };
    const registerComments = (
      comments: ReadonlyArray<LegacyComment>,
      threads: ReadonlyArray<ThreadedComment>,
    ): { vmlRelId: string } => {
      if (threads.length > 0) {
        const tcId = nextThreadedCommentsId++;
        sheetRels.rels.push({
          id: allocateSheetRId(),
          type: THREADED_COMMENT_REL,
          target: `../threadedComments/threadedComment${tcId}.xml`,
        });
        threadedCommentEmits.push({ id: tcId, bytes: threadedCommentsToBytes(threads) });
      }
      const entries = [...comments, ...threadPlaceholders(threads)];
      const id = nextCommentsId++;
      const commentsRelId = allocateSheetRId();
      sheetRels.rels.push({
        id: commentsRelId,
        type: COMMENTS_REL,
        target: `../comments${id}.xml`,
      });
      const vmlRelId = allocateSheetRId();
      sheetRels.rels.push({
        id: vmlRelId,
        type: VML_DRAWING_REL,
        target: `../drawings/vmlDrawing${id}.vml`,
      });
      commentEmits.push({
        id,
        commentsBytes: commentsToBytes(entries),
        vmlBytes: commentsVmlDrawing(entries),
      });
      return { vmlRelId };
    };
    const registerDrawing = (drawing: Drawing): { rId: string } => {
      const id = nextDrawingId++;
      const rId = allocateSheetRId();
      sheetRels.rels.push({
        id: rId,
        type: DRAWING_REL,
        target: `../drawings/drawing${id}.xml`,
      });
      // Walk drawing items: for each chart with a payload, allocate a
      // workbook-global chartN id and a per-drawing rId. Emit the chart part +
      // collect a drawing-rels entry so drawing.xml's <c:chart r:id> resolves.
      const drawingRels = makeRelationships();
      // Rels the drawing's verbatim nodes reference keep their original ids —
      // those ids are baked into XML we re-emit untouched — so the allocator
      // below has to step over them.
      const usedDrawingRIds = new Set<string>();
      for (const rel of drawing.rawRels?.rels ?? []) {
        drawingRels.rels.push(rel);
        usedDrawingRIds.add(rel.id);
      }
      let nextDrawingRId = 1;
      const allocateDrawingRId = (): string => {
        let candidate = `rId${nextDrawingRId++}`;
        while (usedDrawingRIds.has(candidate)) candidate = `rId${nextDrawingRId++}`;
        usedDrawingRIds.add(candidate);
        return candidate;
      };
      const itemsForXml: DrawingItem[] = [];
      for (const item of drawing.items) {
        if (item.content.kind === 'chart' && (item.content.chart.space || item.content.chart.cxSpace)) {
          const chartId = nextChartId++;
          const chartRId = allocateDrawingRId();
          // chartex parts use a different relationship Type than the legacy
          // ECMA-376 charts. Excel rejects the workbook when the drawing rels
          // claim a `relationships/chart` target that actually contains a
          // `cx:chartSpace` root.
          const isCxChart = item.content.chart.cxSpace !== undefined;
          drawingRels.rels.push({
            id: chartRId,
            type: isCxChart ? CHARTEX_REL : CHART_REL,
            target: `../charts/chart${chartId}.xml`,
          });
          if (item.content.chart.cxSpace) {
            const rels = makeRelationships();
            rels.rels.push(
              { id: 'rId1', type: CHART_STYLE_REL, target: `style${chartId}.xml` },
              { id: 'rId2', type: CHART_COLOR_STYLE_REL, target: `colors${chartId}.xml` },
            );
            chartEmits.push({
              id: chartId,
              bytes: chartExToBytes(item.content.chart.cxSpace),
              isCx: true,
              rels,
            });
          } else if (item.content.chart.space) {
            const space = item.content.chart.space;
            // If the chart carries user shapes, allocate the chartDrawingN part
            // + a per-chart rels file referencing it, then bake the resulting
            // r:id into the chart's <c:userShapes> element.
            let userShapesRId: string | undefined;
            let chartRelsFile: Relationships | undefined;
            if (space.userShapes && space.userShapes.shapes.length > 0) {
              const userShapesId = nextUserShapesId++;
              userShapesRId = 'rId1';
              chartRelsFile = makeRelationships();
              chartRelsFile.rels.push({
                id: userShapesRId,
                type: CHART_USER_SHAPES_REL,
                target: `../drawings/chartDrawing${userShapesId}.xml`,
              });
              userShapeEmits.push({
                id: userShapesId,
                bytes: userShapesToBytes(space.userShapes),
              });
            }
            const chartEmit: typeof chartEmits[number] = {
              id: chartId,
              bytes: chartToBytes(space, userShapesRId !== undefined ? { userShapesRId } : {}),
              isCx: false,
            };
            if (chartRelsFile) chartEmit.rels = chartRelsFile;
            chartEmits.push(chartEmit);
          }
          itemsForXml.push({
            anchor: item.anchor,
            content: {
              kind: 'chart',
              chart: {
                rId: chartRId,
                ...(item.content.chart.cxSpace ? { isCx: true } : {}),
              },
            },
          });
        } else if (item.content.kind === 'picture' && item.content.picture.image) {
          const img = item.content.picture.image;
          const ext = IMAGE_FORMAT_EXTENSION[img.format];
          let targets = mediaTargets.get(ext);
          if (targets === undefined) {
            targets = new Map();
            mediaTargets.set(ext, targets);
          }
          let target = targets.get(img.bytes);
          if (target === undefined) {
            const imageId = nextImageId++;
            target = `../media/image${imageId}.${ext}`;
            targets.set(img.bytes, target);
            imageEmits.push({ id: imageId, ext, bytes: img.bytes });
            imageExts.add(ext);
          }
          const picRId = allocateDrawingRId();
          drawingRels.rels.push({ id: picRId, type: IMAGE_REL, target });
          itemsForXml.push({
            anchor: item.anchor,
            content: {
              kind: 'picture',
              picture: {
                rId: picRId,
                ...(item.content.picture.name !== undefined ? { name: item.content.picture.name } : {}),
                ...(item.content.picture.descr !== undefined ? { descr: item.content.picture.descr } : {}),
                ...(item.content.picture.hidden !== undefined ? { hidden: item.content.picture.hidden } : {}),
                ...(item.content.picture.spPr ? { spPr: item.content.picture.spPr } : {}),
              },
            },
          });
        } else {
          itemsForXml.push(item);
        }
      }
      const emit: DrawingEmit = {
        id,
        bytes: drawingToBytes({
          items: itemsForXml,
          ...(drawing.rawChildren ? { rawChildren: drawing.rawChildren } : {}),
        }),
      };
      if (drawingRels.rels.length > 0) emit.rels = drawingRels;
      drawingEmits.push(emit);
      return { rId };
    };
    if (ref.kind === 'worksheet') {
      // Streamed rather than materialised: a sheet with a million cells
      // deflates to a few MB but would hold hundreds of MB as fragments plus
      // the joined string plus the encoded bytes if built in one piece.
      await writeStreamedEntry(writer, archivePath, (emit) => {
        writeWorksheetXml(ref.sheet, {
          sharedStrings: sst,
          styles: wb.styles,
          date1904: wb.date1904,
          rels: sheetRels,
          registerTable,
          registerComments,
          registerDrawing,
        }, emit);
      });
    } else {
      // Chartsheet: register the drawing (if any), then emit the chartsheet
      // part with the resulting r:id baked in. Chartsheets carry no cell grid,
      // so they stay small and go out in one piece.
      let drawingRId: string | undefined;
      if (ref.sheet.drawing) drawingRId = registerDrawing(ref.sheet.drawing).rId;
      await writer.addEntry(archivePath, chartsheetToBytes(ref.sheet, drawingRId !== undefined ? { drawingRId } : {}));
    }
    if (ref.kind === 'worksheet') {
      for (const e of pivotsBySheet.get(ref.sheet) ?? []) {
        sheetRels.rels.push({
          id: allocateSheetRId(),
          type: PIVOT_TABLE_REL,
          target: `../pivotTables/pivotTable${e.tableIndex}.xml`,
        });
      }
    }
    // Append captured per-sheet rels passthrough (pivotTable / queryTable /
    // printerSettings / oleObject / customProperty / threadedComment …)
    // verbatim. Their original rIds were pre-claimed so the modeled allocations
    // above never collide with them.
    for (const e of sheetRelsExtras) {
      sheetRels.rels.push({ id: e.id, type: e.type, target: e.target });
    }
    if (sheetRels.rels.length > 0) {
      // The rels file sits alongside its part: `xl/<dir>/_rels/<file>.rels`.
      const slash = archivePath.lastIndexOf('/');
      const dir = archivePath.slice(0, slash);
      const file = archivePath.slice(slash + 1);
      await writer.addEntry(`${dir}/_rels/${file}.rels`, relsToBytes(sheetRels));
    }
  };
  // One sheet at a time: the ZIP writer permits a single open streaming entry
  // and rejects a second one, so this is what keeps a sheet's bytes from having
  // to be held while another sheet is written.
  for (const plan of sheetPlans) await writeSheetPart(plan);

  // ---- 4. workbook rels -- sheets first, then sst (if any), then styles, then
  // theme / vbaProject, then any captured workbookRelsExtras (e.g.
  // pivotCacheDefinition rels referenced by `<pivotCaches>`). Modeled non-sheet
  // rels prefer the rId captured at load time so any captured extras XML using
  // that Id still resolves after the round-trip.
  const wbRels = makeRelationships();
  wbRels.rels = sheetPlans.map((p) => ({
    id: p.id,
    type: p.relType,
    target: p.target,
  }));
  const orig = wb.workbookRelOriginalIds;
  if (sst.entries.length > 0) {
    wbRels.rels.push({
      id: orig?.sharedStrings ?? allocateRId(),
      type: `${REL_NS}/sharedStrings`,
      target: 'sharedStrings.xml',
    });
  }
  wbRels.rels.push({
    id: orig?.styles ?? allocateRId(),
    type: `${REL_NS}/styles`,
    target: 'styles.xml',
  });
  if (wb.themeXml) {
    wbRels.rels.push({
      id: orig?.theme ?? allocateRId(),
      type: THEME_REL,
      target: 'theme/theme1.xml',
    });
  }
  if (wb.vbaProject) {
    wbRels.rels.push({
      id: orig?.vbaProject ?? allocateRId(),
      type: 'http://schemas.microsoft.com/office/2006/relationships/vbaProject',
      target: 'vbaProject.bin',
    });
  }
  if (wb.workbookRelsExtras) {
    for (const e of wb.workbookRelsExtras) {
      wbRels.rels.push({ id: e.id, type: e.type, target: e.target });
    }
  }
  if (persons.length > 0) {
    wbRels.rels.push({ id: allocateRId(), type: PERSON_REL, target: 'persons/person.xml' });
  }
  for (const e of pivotEmits) {
    wbRels.rels.push({
      id: e.wbRId,
      type: PIVOT_CACHE_DEFINITION_REL,
      target: `pivotCache/pivotCacheDefinition${e.cacheIndex}.xml`,
    });
  }

  // Written after the sheet parts, not before them: whether a
  // `sharedStrings.xml` rel belongs here is only known once every sheet has
  // been serialised, since that is what fills the shared-strings table. OPC
  // resolves parts by name, so the position of a rels entry in the archive
  // carries no meaning.
  await writer.addEntry(ARC_WORKBOOK_RELS, relsToBytes(wbRels));

  // ---- 4b. table parts ----------------------------------------------------
  for (const t of tableEmits) {
    await writer.addEntry(`xl/tables/table${t.id}.xml`, t.bytes);
  }

  // ---- 4c. comments parts + matching VML drawings ------------------------
  for (const c of commentEmits) {
    await writer.addEntry(`xl/comments${c.id}.xml`, c.commentsBytes);
    await writer.addEntry(`xl/drawings/vmlDrawing${c.id}.vml`, c.vmlBytes);
  }

  for (const t of threadedCommentEmits) {
    await writer.addEntry(`xl/threadedComments/threadedComment${t.id}.xml`, t.bytes);
  }
  if (persons.length > 0) await writer.addEntry(ARC_PERSONS, personsToBytes(persons));

  // ---- 4d. drawings + their rels (when charts are embedded) -------------
  for (const d of drawingEmits) {
    await writer.addEntry(`xl/drawings/drawing${d.id}.xml`, d.bytes);
    if (d.rels) {
      await writer.addEntry(`xl/drawings/_rels/drawing${d.id}.xml.rels`, relsToBytes(d.rels));
    }
  }

  // ---- 4e. chart parts (and per-chart rels when user shapes attach) -----
  for (const c of chartEmits) {
    await writer.addEntry(`xl/charts/chart${c.id}.xml`, c.bytes);
    if (c.rels) {
      await writer.addEntry(`xl/charts/_rels/chart${c.id}.xml.rels`, relsToBytes(c.rels));
    }
    if (c.isCx) {
      await writer.addEntry(`xl/charts/style${c.id}.xml`, new TextEncoder().encode(CX_CHART_STYLE_XML));
      await writer.addEntry(`xl/charts/colors${c.id}.xml`, new TextEncoder().encode(CX_CHART_COLORS_XML));
    }
  }

  // ---- 4f. user-shape drawings (xl/drawings/chartDrawingN.xml) ----------
  for (const us of userShapeEmits) {
    await writer.addEntry(`xl/drawings/chartDrawing${us.id}.xml`, us.bytes);
  }

  // ---- 4g. embedded images (xl/media/imageN.{ext}) ----------------------
  for (const img of imageEmits) {
    await writer.addEntry(`xl/media/image${img.id}.${img.ext}`, img.bytes);
  }

  // ---- 4h. pivot tables, their caches and cache records ------------------
  for (const e of pivotEmits) {
    const tableRels = makeRelationships();
    tableRels.rels.push({
      id: 'rId1',
      type: PIVOT_CACHE_DEFINITION_REL,
      target: `../pivotCache/pivotCacheDefinition${e.cacheIndex}.xml`,
    });
    await writer.addEntry(`xl/pivotTables/pivotTable${e.tableIndex}.xml`, pivotTableToBytes(e.pt, e.computed, e.cacheId));
    await writer.addEntry(`xl/pivotTables/_rels/pivotTable${e.tableIndex}.xml.rels`, relsToBytes(tableRels));
    const cacheRels = makeRelationships();
    cacheRels.rels.push({ id: 'rId1', type: PIVOT_CACHE_RECORDS_REL, target: `pivotCacheRecords${e.cacheIndex}.xml` });
    await writer.addEntry(
      `xl/pivotCache/pivotCacheDefinition${e.cacheIndex}.xml`,
      pivotCacheDefinitionToBytes(e.pt, e.computed, 'rId1'),
    );
    await writer.addEntry(`xl/pivotCache/_rels/pivotCacheDefinition${e.cacheIndex}.xml.rels`, relsToBytes(cacheRels));
    await writer.addEntry(`xl/pivotCache/pivotCacheRecords${e.cacheIndex}.xml`, pivotCacheRecordsToBytes(e.computed));
  }

  // ---- 5. styles.xml + sharedStrings.xml (if any) -------------------------
  await writer.addEntry(ARC_STYLE, stylesheetToBytes(wb.styles));
  if (sst.entries.length > 0) {
    await writer.addEntry(ARC_SHARED_STRINGS, sharedStringsToBytes(sst));
  }

  // ---- 5b. theme1.xml (passthrough) — only when wb carries one. The theme rel
  // was already added to wbRels above so workbook.xml.rels references it.
  if (wb.themeXml) await writer.addEntry(ARC_THEME, wb.themeXml);

  // ---- 5c. docProps/{core,app,custom}.xml (when present) ------------------
  if (wb.properties) await writer.addEntry(ARC_CORE, corePropsToBytes(wb.properties));
  if (wb.appProperties) await writer.addEntry(ARC_APP, extendedPropsToBytes(wb.appProperties));
  if (wb.customProperties) await writer.addEntry(ARC_CUSTOM, customPropsToBytes(wb.customProperties));

  // ---- 5d. VBA project + signature (when present) -------------------------
  if (wb.vbaProject) await writer.addEntry('xl/vbaProject.bin', wb.vbaProject);
  if (wb.vbaSignature) await writer.addEntry('xl/vbaProjectSignature.bin', wb.vbaSignature);

  // ---- 5e. Pass-through bytes (pivot / activeX / customXml / etc.) -------
  if (wb.passthrough) {
    for (const [path, bytes] of wb.passthrough) await writer.addEntry(path, bytes);
  }

  // ---- 6. root rels -------------------------------------------------------
  const rootRels: Relationships = { rels: [] };
  rootRels.rels.push({
    id: 'rId1',
    type: `${REL_NS}/officeDocument`,
    target: 'xl/workbook.xml',
  });
  if (wb.properties) {
    rootRels.rels.push({
      id: `rId${rootRels.rels.length + 1}`,
      type: CORE_PROPS_REL,
      target: 'docProps/core.xml',
    });
  }
  if (wb.appProperties) {
    rootRels.rels.push({
      id: `rId${rootRels.rels.length + 1}`,
      type: EXT_PROPS_REL,
      target: 'docProps/app.xml',
    });
  }
  if (wb.customProperties) {
    rootRels.rels.push({
      id: `rId${rootRels.rels.length + 1}`,
      type: CUSTOM_PROPS_REL,
      target: 'docProps/custom.xml',
    });
  }
  await writer.addEntry(ARC_ROOT_RELS, relsToBytes(rootRels));

  // ---- 7. [Content_Types].xml --------------------------------------------
  const manifest = makeManifest();
  addDefault(manifest, 'rels', 'application/vnd.openxmlformats-package.relationships+xml');
  addDefault(manifest, 'xml', 'application/xml');
  // Defaults carried over for passthrough parts go first: addDefault is
  // last-wins, so the writer's own VML/image registrations below still take
  // precedence on a shared extension. VBA uses a part-specific override.
  if (wb.passthroughDefaults) {
    for (const [ext, ct] of wb.passthroughDefaults) addDefault(manifest, ext, ct);
  }
  // The loaded (or chosen) flavour is kept; VBA-bearing workbooks are promoted to the macro-enabled one.
  const template = wb.fileFormat === 'xltx' || wb.fileFormat === 'xltm';
  const macros = wb.vbaProject !== undefined || wb.fileFormat === 'xlsm' || wb.fileFormat === 'xltm';
  const workbookContentType = template ? (macros ? XLTM_TYPE : XLTX_TYPE) : macros ? XLSM_TYPE : XLSX_TYPE;
  addOverride(manifest, `/${ARC_WORKBOOK}`, workbookContentType);
  for (const p of sheetPlans) {
    addOverride(manifest, `/${p.archivePath}`, p.contentType);
  }
  addOverride(manifest, `/${ARC_STYLE}`, STYLES_TYPE);
  if (sst.entries.length > 0) {
    addOverride(manifest, `/${ARC_SHARED_STRINGS}`, SHARED_STRINGS_TYPE);
  }
  if (wb.themeXml) addOverride(manifest, `/${ARC_THEME}`, THEME_TYPE);
  for (const t of tableEmits) {
    addOverride(manifest, `/xl/tables/table${t.id}.xml`, TABLE_TYPE);
  }
  if (commentEmits.length > 0) {
    addDefault(manifest, 'vml', VML_DRAWING_TYPE);
  }
  for (const c of commentEmits) {
    addOverride(manifest, `/xl/comments${c.id}.xml`, COMMENTS_TYPE);
  }
  for (const t of threadedCommentEmits) {
    addOverride(manifest, `/xl/threadedComments/threadedComment${t.id}.xml`, THREADED_COMMENTS_TYPE);
  }
  if (persons.length > 0) addOverride(manifest, `/${ARC_PERSONS}`, PERSON_TYPE);
  for (const d of drawingEmits) {
    addOverride(manifest, `/xl/drawings/drawing${d.id}.xml`, DRAWING_TYPE);
  }
  for (const c of chartEmits) {
    addOverride(manifest, `/xl/charts/chart${c.id}.xml`, c.isCx ? CHARTEX_TYPE : CHART_TYPE);
    if (c.isCx) {
      addOverride(manifest, `/xl/charts/style${c.id}.xml`, CHART_STYLE_TYPE);
      addOverride(manifest, `/xl/charts/colors${c.id}.xml`, CHART_COLOR_STYLE_TYPE);
    }
  }
  for (const us of userShapeEmits) {
    addOverride(manifest, `/xl/drawings/chartDrawing${us.id}.xml`, DRAWING_TYPE);
  }
  for (const e of pivotEmits) {
    addOverride(manifest, `/xl/pivotTables/pivotTable${e.tableIndex}.xml`, PIVOT_TABLE_TYPE);
    addOverride(manifest, `/xl/pivotCache/pivotCacheDefinition${e.cacheIndex}.xml`, PIVOT_CACHE_DEFINITION_TYPE);
    addOverride(manifest, `/xl/pivotCache/pivotCacheRecords${e.cacheIndex}.xml`, PIVOT_CACHE_RECORDS_TYPE);
  }
  if (wb.vbaProject) {
    addOverride(manifest, '/xl/vbaProject.bin', 'application/vnd.ms-office.vbaProject');
  }
  if (wb.passthrough) {
    for (const path of wb.passthrough.keys()) {
      const ct = wb.passthroughContentTypes?.get(path);
      if (ct !== undefined) addOverride(manifest, `/${path}`, ct);
    }
  }
  // Each unique image extension gets a Default entry (`<Default Extension="png"
  // ContentType="image/png"/>`).
  for (const ext of imageExts) {
    const fmt = (Object.entries(IMAGE_FORMAT_EXTENSION).find(([, e]) => e === ext) ?? [])[0] as
      | XlsxImageFormat
      | undefined;
    if (fmt) addDefault(manifest, ext, IMAGE_FORMAT_MIME[fmt]);
  }
  if (wb.properties) addOverride(manifest, `/${ARC_CORE}`, CORE_PROPS_TYPE);
  if (wb.appProperties) addOverride(manifest, `/${ARC_APP}`, EXT_PROPS_TYPE);
  if (wb.customProperties) addOverride(manifest, `/${ARC_CUSTOM}`, CPROPS_TYPE);
  await writer.addEntry(ARC_CONTENT_TYPES, manifestToBytes(manifest));

  // ---- 8. close ----------------------------------------------------------
  await writer.finalize();
}

/**
 * 1 + the highest N among passthrough paths matching `pattern` (whose first
 * capture group is N), so freshly numbered modeled parts never collide with a
 * carried-over one.
 */
function nextFreeIndex(wb: Workbook, pattern: RegExp): number {
  let max = 0;
  if (wb.passthrough) {
    for (const path of wb.passthrough.keys()) {
      const m = pattern.exec(path);
      if (m?.[1] !== undefined) max = Math.max(max, Number.parseInt(m[1], 10));
    }
  }
  return max + 1;
}

/** Serialise the minimum `<workbook><sheets/></workbook>` Excel needs to load a sheet list. */
function serializeWorkbookXml(
  wb: Workbook,
  sheetRIds: ReadonlyArray<string>,
  modeledPivotCaches: ReadonlyArray<{ cacheId: number; rId: string }>,
): string {
  // Excel's markup-compatibility header: the extra prefixes it declares on the
  // root and the `mc:Ignorable` list naming them. Both are re-emitted exactly
  // as written, and the same prefix map is handed to every captured child so
  // `xr:revisionPtr` doesn't come back as `x16:revisionPtr`.
  const rootNs = wb.workbookXmlRoot?.namespaces ?? [];
  const nsDecls = rootNs.map((d) => ` xmlns:${d.prefix}="${escapeAttr(d.ns)}"`).join('');
  const ignorable = wb.workbookXmlRoot?.ignorable;
  const ignorableAttr = ignorable !== undefined ? ` mc:Ignorable="${escapeAttr(ignorable)}"` : '';
  const inScopePrefixes: Record<string, string> = { [SHEET_MAIN_NS]: '', [REL_NS]: 'r' };
  for (const d of rootNs) inScopePrefixes[d.ns] ??= d.prefix;
  const emitExtra = (node: import('../xml/tree.js').XmlNode): string =>
    serializeChildNode(node, inScopePrefixes);

  const parts: string[] = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    `<workbook xmlns="${SHEET_MAIN_NS}" xmlns:r="${REL_NS}"${nsDecls}${ignorableAttr}>`,
  ];
  if (wb.fileVersion) {
    const fv = serializeFileVersion(wb.fileVersion);
    if (fv) parts.push(fv);
  }
  if (wb.fileSharing) {
    const fs = serializeFileSharing(wb.fileSharing);
    if (fs) parts.push(fs);
  }
  // Emit <workbookPr> from the typed model; fall back to a minimal {date1904:
  // true} synthesis so a fresh workbook (no load history) still round-trips
  // through Excel with the right epoch.
  const effectiveWp = effectiveWorkbookProperties(wb);
  if (effectiveWp) {
    const wp = serializeWorkbookProperties(effectiveWp);
    if (wp) parts.push(wp);
  }
  if (wb.workbookProtection) {
    const wp = serializeWorkbookProtection(wb.workbookProtection);
    if (wp) parts.push(wp);
  }
  // The unmodeled head — `mc:AlternateContent`, `xr:revisionPtr` — sits after
  // `<workbookPr>` in what Excel writes, and CT_Workbook has no slot for it,
  // so it goes here rather than ahead of the modeled elements.
  if (wb.workbookXmlExtras?.beforeSheets) {
    for (const node of wb.workbookXmlExtras.beforeSheets) parts.push(emitExtra(node));
  }
  if (wb.bookViews && wb.bookViews.length > 0) parts.push(serializeBookViews(wb.bookViews, inScopePrefixes));
  parts.push('<sheets>');
  wb.sheets.forEach((ref, i) => {
    const stateAttr = ref.state === 'visible' ? '' : ` state="${ref.state}"`;
    const rId = sheetRIds[i] ?? `rId${i + 1}`;
    parts.push(`<sheet name="${escapeAttr(ref.sheet.title)}" sheetId="${ref.sheetId}"${stateAttr} r:id="${rId}"/>`);
  });
  parts.push('</sheets>');
  // ECMA-376 §18.2.27 makes CT_Workbook an xsd:sequence, so the order below is
  // normative: functionGroups, externalReferences, definedNames, calcPr,
  // oleSize, customWorkbookViews, pivotCaches, smartTagPr, smartTagTypes,
  // webPublishing, fileRecoveryPr, webPublishObjects, extLst. Excel rejects a
  // workbook whose children are out of sequence. `afterSheets` is the
  // unmodeled tail (webPublishing / webPublishObjects / extLst /
  // mc:AlternateContent), so it goes last.
  if (wb.functionGroups) {
    const fg = serializeFunctionGroups(wb.functionGroups);
    if (fg) parts.push(fg);
  }
  if (wb.externalReferences && wb.externalReferences.length > 0) {
    const inner: string[] = ['<externalReferences>'];
    for (const er of wb.externalReferences) {
      inner.push(`<externalReference r:id="${escapeAttr(er.rId)}"/>`);
    }
    inner.push('</externalReferences>');
    parts.push(inner.join(''));
  }
  if (wb.definedNames.length > 0) {
    parts.push('<definedNames>');
    for (const dn of wb.definedNames) {
      let attrs = ` name="${escapeAttr(dn.name)}"`;
      if (dn.scope !== undefined) attrs += ` localSheetId="${dn.scope}"`;
      if (dn.hidden) attrs += ' hidden="1"';
      if (dn.comment !== undefined) attrs += ` comment="${escapeAttr(dn.comment)}"`;
      const value = normalizeFormulaText(dn.value, `workbook: <definedName> "${dn.name}"`);
      parts.push(`<definedName${attrs}>${escapeText(value)}</definedName>`);
    }
    parts.push('</definedNames>');
  }
  if (wb.calcProperties) {
    const cp = serializeCalcProperties(wb.calcProperties);
    if (cp) parts.push(cp);
  }
  // No default `<calcPr>` — Excel handles its absence by inserting one on save.
  // Hand-rolled `calcId` values (especially the modern 191029) made Excel
  // reject workbooks whose future-function formulas (LET / LAMBDA / FILTER…)
  // couldn't be evaluated against the declared engine.
  if (wb.oleSize !== undefined) {
    parts.push(`<oleSize ref="${escapeAttr(wb.oleSize)}"/>`);
  }
  if (wb.customWorkbookViews && wb.customWorkbookViews.length > 0) {
    parts.push(serializeCustomWorkbookViews(wb.customWorkbookViews));
  }
  const pivotCaches = [...(wb.pivotCaches ?? []), ...modeledPivotCaches];
  if (pivotCaches.length > 0) {
    const inner: string[] = ['<pivotCaches>'];
    for (const pc of pivotCaches) {
      inner.push(`<pivotCache cacheId="${pc.cacheId}" r:id="${escapeAttr(pc.rId)}"/>`);
    }
    inner.push('</pivotCaches>');
    parts.push(inner.join(''));
  }
  if (wb.smartTagPr) {
    const stp = serializeSmartTagPr(wb.smartTagPr);
    if (stp) parts.push(stp);
  }
  if (wb.smartTagTypes && wb.smartTagTypes.length > 0) {
    parts.push(serializeSmartTagTypes(wb.smartTagTypes));
  }
  if (wb.fileRecoveryPr) {
    const fp = serializeFileRecoveryPr(wb.fileRecoveryPr);
    if (fp) parts.push(fp);
  }
  if (wb.workbookXmlExtras?.afterSheets) {
    for (const node of wb.workbookXmlExtras.afterSheets) parts.push(emitExtra(node));
  }
  parts.push('</workbook>');
  return parts.join('');
}

function serializeCalcProperties(
  cp: import('../workbook/calc-properties.js').CalcProperties,
): string | undefined {
  let attrs = '';
  if (cp.calcId !== undefined) attrs += ` calcId="${cp.calcId}"`;
  if (cp.calcMode !== undefined) attrs += ` calcMode="${cp.calcMode}"`;
  if (cp.fullCalcOnLoad !== undefined) attrs += ` fullCalcOnLoad="${cp.fullCalcOnLoad ? '1' : '0'}"`;
  if (cp.refMode !== undefined) attrs += ` refMode="${cp.refMode}"`;
  if (cp.iterate !== undefined) attrs += ` iterate="${cp.iterate ? '1' : '0'}"`;
  if (cp.iterateCount !== undefined) attrs += ` iterateCount="${cp.iterateCount}"`;
  if (cp.iterateDelta !== undefined) attrs += ` iterateDelta="${cp.iterateDelta}"`;
  if (cp.fullPrecision !== undefined) attrs += ` fullPrecision="${cp.fullPrecision ? '1' : '0'}"`;
  if (cp.calcCompleted !== undefined) attrs += ` calcCompleted="${cp.calcCompleted ? '1' : '0'}"`;
  if (cp.calcOnSave !== undefined) attrs += ` calcOnSave="${cp.calcOnSave ? '1' : '0'}"`;
  if (cp.concurrentCalc !== undefined) attrs += ` concurrentCalc="${cp.concurrentCalc ? '1' : '0'}"`;
  if (cp.concurrentManualCount !== undefined) attrs += ` concurrentManualCount="${cp.concurrentManualCount}"`;
  if (cp.forceFullCalc !== undefined) attrs += ` forceFullCalc="${cp.forceFullCalc ? '1' : '0'}"`;
  if (attrs.length === 0) return undefined;
  return `<calcPr${attrs}/>`;
}

function serializeFunctionGroups(
  fg: import('../workbook/function-groups.js').FunctionGroups,
): string | undefined {
  let attrs = '';
  if (fg.builtInGroupCount !== undefined) attrs += ` builtInGroupCount="${fg.builtInGroupCount}"`;
  if (fg.groups.length === 0 && attrs.length === 0) return undefined;
  if (fg.groups.length === 0) return `<functionGroups${attrs}/>`;
  const inner: string[] = [`<functionGroups${attrs}>`];
  for (const g of fg.groups) inner.push(`<functionGroup name="${escapeAttr(g.name)}"/>`);
  inner.push('</functionGroups>');
  return inner.join('');
}

function serializeSmartTagPr(
  stp: import('../workbook/smart-tags.js').SmartTagProperties,
): string | undefined {
  let attrs = '';
  if (stp.embed !== undefined) attrs += ` embed="${stp.embed ? '1' : '0'}"`;
  if (stp.show !== undefined) attrs += ` show="${stp.show}"`;
  if (attrs.length === 0) return undefined;
  return `<smartTagPr${attrs}/>`;
}

function serializeSmartTagTypes(
  tags: ReadonlyArray<import('../workbook/smart-tags.js').SmartTagType>,
): string {
  const inner: string[] = ['<smartTagTypes>'];
  for (const t of tags) {
    let attrs = '';
    if (t.namespaceUri !== undefined) attrs += ` namespaceUri="${escapeAttr(t.namespaceUri)}"`;
    if (t.name !== undefined) attrs += ` name="${escapeAttr(t.name)}"`;
    if (t.url !== undefined) attrs += ` url="${escapeAttr(t.url)}"`;
    inner.push(`<smartTagType${attrs}/>`);
  }
  inner.push('</smartTagTypes>');
  return inner.join('');
}

function serializeFileRecoveryPr(
  fp: import('../workbook/file-recovery.js').FileRecoveryProperties,
): string | undefined {
  let attrs = '';
  if (fp.autoRecover !== undefined) attrs += ` autoRecover="${fp.autoRecover ? '1' : '0'}"`;
  if (fp.crashSave !== undefined) attrs += ` crashSave="${fp.crashSave ? '1' : '0'}"`;
  if (fp.dataExtractLoad !== undefined) attrs += ` dataExtractLoad="${fp.dataExtractLoad ? '1' : '0'}"`;
  if (fp.repairLoad !== undefined) attrs += ` repairLoad="${fp.repairLoad ? '1' : '0'}"`;
  if (attrs.length === 0) return undefined;
  return `<fileRecoveryPr${attrs}/>`;
}

function serializeFileSharing(
  fs: import('../workbook/file-sharing.js').FileSharing,
): string | undefined {
  let attrs = '';
  if (fs.readOnlyRecommended !== undefined)
    attrs += ` readOnlyRecommended="${fs.readOnlyRecommended ? '1' : '0'}"`;
  if (fs.userName !== undefined) attrs += ` userName="${escapeAttr(fs.userName)}"`;
  if (fs.reservationPassword !== undefined)
    attrs += ` reservationPassword="${escapeAttr(fs.reservationPassword)}"`;
  if (fs.algorithmName !== undefined) attrs += ` algorithmName="${escapeAttr(fs.algorithmName)}"`;
  if (fs.hashValue !== undefined) attrs += ` hashValue="${escapeAttr(fs.hashValue)}"`;
  if (fs.saltValue !== undefined) attrs += ` saltValue="${escapeAttr(fs.saltValue)}"`;
  if (fs.spinCount !== undefined) attrs += ` spinCount="${fs.spinCount}"`;
  if (attrs.length === 0) return undefined;
  return `<fileSharing${attrs}/>`;
}

function serializeFileVersion(
  fv: import('../workbook/file-version.js').FileVersion,
): string | undefined {
  let attrs = '';
  if (fv.appName !== undefined) attrs += ` appName="${escapeAttr(fv.appName)}"`;
  if (fv.lastEdited !== undefined) attrs += ` lastEdited="${escapeAttr(fv.lastEdited)}"`;
  if (fv.lowestEdited !== undefined) attrs += ` lowestEdited="${escapeAttr(fv.lowestEdited)}"`;
  if (fv.rupBuild !== undefined) attrs += ` rupBuild="${escapeAttr(fv.rupBuild)}"`;
  if (fv.codeName !== undefined) attrs += ` codeName="${escapeAttr(fv.codeName)}"`;
  if (attrs.length === 0) return undefined;
  return `<fileVersion${attrs}/>`;
}

function effectiveWorkbookProperties(
  wb: Workbook,
): import('../workbook/workbook-properties.js').WorkbookProperties | undefined {
  const explicit = wb.workbookProperties;
  if (explicit) {
    // Mirror the canonical date1904 flag if the typed model omits it.
    if (wb.date1904 && explicit.date1904 === undefined) {
      return { ...explicit, date1904: true };
    }
    return explicit;
  }
  if (wb.date1904) return { date1904: true };
  return undefined;
}

function serializeWorkbookProperties(
  wp: import('../workbook/workbook-properties.js').WorkbookProperties,
): string | undefined {
  let attrs = '';
  const boolKeys: ReadonlyArray<keyof import('../workbook/workbook-properties.js').WorkbookProperties> = [
    'date1904',
    'dateCompatibility',
    'showBorderUnselectedTables',
    'filterPrivacy',
    'promptedSolutions',
    'showInkAnnotation',
    'backupFile',
    'saveExternalLinkValues',
    'hidePivotFieldList',
    'showPivotChartFilter',
    'allowRefreshQuery',
    'publishItems',
    'checkCompatibility',
    'autoCompressPictures',
    'refreshAllConnections',
  ];
  for (const k of boolKeys) {
    const v = wp[k];
    if (v !== undefined) attrs += ` ${k}="${v ? '1' : '0'}"`;
  }
  if (wp.showObjects !== undefined) attrs += ` showObjects="${wp.showObjects}"`;
  if (wp.updateLinks !== undefined) attrs += ` updateLinks="${wp.updateLinks}"`;
  if (wp.codeName !== undefined) attrs += ` codeName="${escapeAttr(wp.codeName)}"`;
  if (wp.defaultThemeVersion !== undefined) attrs += ` defaultThemeVersion="${wp.defaultThemeVersion}"`;
  if (attrs.length === 0) return undefined;
  return `<workbookPr${attrs}/>`;
}

function serializeCustomWorkbookViews(
  views: ReadonlyArray<import('../workbook/views.js').CustomWorkbookView>,
): string {
  const parts: string[] = ['<customWorkbookViews>'];
  for (const v of views) {
    let attrs = ` name="${escapeAttr(v.name)}" guid="${escapeAttr(v.guid)}"`;
    if (v.autoUpdate !== undefined) attrs += ` autoUpdate="${v.autoUpdate ? '1' : '0'}"`;
    if (v.mergeInterval !== undefined) attrs += ` mergeInterval="${v.mergeInterval}"`;
    if (v.changesSavedWin !== undefined) attrs += ` changesSavedWin="${v.changesSavedWin ? '1' : '0'}"`;
    if (v.onlySync !== undefined) attrs += ` onlySync="${v.onlySync ? '1' : '0'}"`;
    if (v.personalView !== undefined) attrs += ` personalView="${v.personalView ? '1' : '0'}"`;
    if (v.includePrintSettings !== undefined)
      attrs += ` includePrintSettings="${v.includePrintSettings ? '1' : '0'}"`;
    if (v.includeHiddenRowCol !== undefined)
      attrs += ` includeHiddenRowCol="${v.includeHiddenRowCol ? '1' : '0'}"`;
    if (v.maximized !== undefined) attrs += ` maximized="${v.maximized ? '1' : '0'}"`;
    if (v.minimized !== undefined) attrs += ` minimized="${v.minimized ? '1' : '0'}"`;
    if (v.showHorizontalScroll !== undefined)
      attrs += ` showHorizontalScroll="${v.showHorizontalScroll ? '1' : '0'}"`;
    if (v.showVerticalScroll !== undefined)
      attrs += ` showVerticalScroll="${v.showVerticalScroll ? '1' : '0'}"`;
    if (v.showSheetTabs !== undefined) attrs += ` showSheetTabs="${v.showSheetTabs ? '1' : '0'}"`;
    if (v.xWindow !== undefined) attrs += ` xWindow="${v.xWindow}"`;
    if (v.yWindow !== undefined) attrs += ` yWindow="${v.yWindow}"`;
    attrs += ` windowWidth="${v.windowWidth}" windowHeight="${v.windowHeight}"`;
    if (v.tabRatio !== undefined) attrs += ` tabRatio="${v.tabRatio}"`;
    attrs += ` activeSheetId="${v.activeSheetId}"`;
    if (v.showFormulaBar !== undefined) attrs += ` showFormulaBar="${v.showFormulaBar ? '1' : '0'}"`;
    if (v.showStatusbar !== undefined) attrs += ` showStatusbar="${v.showStatusbar ? '1' : '0'}"`;
    if (v.showComments !== undefined) attrs += ` showComments="${v.showComments}"`;
    if (v.showObjects !== undefined) attrs += ` showObjects="${v.showObjects}"`;
    parts.push(`<customWorkbookView${attrs}/>`);
  }
  parts.push('</customWorkbookViews>');
  return parts.join('');
}

function serializeBookViews(
  views: ReadonlyArray<import('../workbook/views.js').WorkbookView>,
  prefixOf: Readonly<Record<string, string>>,
): string {
  const parts: string[] = ['<bookViews>'];
  for (const v of views) {
    let attrs = '';
    if (v.visibility !== undefined) attrs += ` visibility="${v.visibility}"`;
    if (v.minimized !== undefined) attrs += ` minimized="${v.minimized ? '1' : '0'}"`;
    if (v.showHorizontalScroll !== undefined)
      attrs += ` showHorizontalScroll="${v.showHorizontalScroll ? '1' : '0'}"`;
    if (v.showVerticalScroll !== undefined)
      attrs += ` showVerticalScroll="${v.showVerticalScroll ? '1' : '0'}"`;
    if (v.showSheetTabs !== undefined) attrs += ` showSheetTabs="${v.showSheetTabs ? '1' : '0'}"`;
    if (v.xWindow !== undefined) attrs += ` xWindow="${v.xWindow}"`;
    if (v.yWindow !== undefined) attrs += ` yWindow="${v.yWindow}"`;
    if (v.windowWidth !== undefined) attrs += ` windowWidth="${v.windowWidth}"`;
    if (v.windowHeight !== undefined) attrs += ` windowHeight="${v.windowHeight}"`;
    if (v.tabRatio !== undefined) attrs += ` tabRatio="${v.tabRatio}"`;
    if (v.firstSheet !== undefined) attrs += ` firstSheet="${v.firstSheet}"`;
    if (v.activeTab !== undefined) attrs += ` activeTab="${v.activeTab}"`;
    if (v.autoFilterDateGrouping !== undefined)
      attrs += ` autoFilterDateGrouping="${v.autoFilterDateGrouping ? '1' : '0'}"`;
    // Namespaced extras (`xr2:uid`) only make sense with a prefix the root
    // declares; without one the attribute would be unreadable, so skip it.
    for (const [clark, value] of Object.entries(v.extAttrs ?? {})) {
      const { ns, local } = parseQName(clark);
      const prefix = prefixOf[ns];
      if (prefix === undefined) continue;
      attrs += ` ${prefix}:${local}="${escapeAttr(value)}"`;
    }
    parts.push(`<workbookView${attrs}/>`);
  }
  parts.push('</bookViews>');
  return parts.join('');
}

function serializeWorkbookProtection(
  wp: import('../workbook/protection.js').WorkbookProtection,
): string | undefined {
  let attrs = '';
  const strAttrs = [
    'workbookPassword',
    'workbookPasswordCharacterSet',
    'workbookAlgorithmName',
    'workbookHashValue',
    'workbookSaltValue',
    'revisionsPassword',
    'revisionsPasswordCharacterSet',
    'revisionsAlgorithmName',
    'revisionsHashValue',
    'revisionsSaltValue',
  ] as const;
  for (const k of strAttrs) {
    const v = wp[k];
    if (v !== undefined) attrs += ` ${k}="${escapeAttr(v)}"`;
  }
  if (wp.workbookSpinCount !== undefined) attrs += ` workbookSpinCount="${wp.workbookSpinCount}"`;
  if (wp.revisionsSpinCount !== undefined) attrs += ` revisionsSpinCount="${wp.revisionsSpinCount}"`;
  if (wp.lockStructure !== undefined) attrs += ` lockStructure="${wp.lockStructure ? '1' : '0'}"`;
  if (wp.lockWindows !== undefined) attrs += ` lockWindows="${wp.lockWindows ? '1' : '0'}"`;
  if (wp.lockRevision !== undefined) attrs += ` lockRevision="${wp.lockRevision ? '1' : '0'}"`;
  if (attrs.length === 0) return undefined;
  return `<workbookProtection${attrs}/>`;
}

// Local aliases keep the dense call sites below readable. Canonical
// implementations live in utils/escape.ts so all three writers (this file,
// xml/serializer, xml/stream-writer) agree on how `>` / whitespace are
// handled.
const escapeText = escapeXmlText;
const escapeAttr = escapeXmlAttr;

/**
 * Serialise an XmlNode child of `<workbook>` for inline injection back into the
 * workbook XML stream. Reuses serializeXml then strips the declaration.
 * Captured nodes carry Clark-notation names, so `inScopePrefixes` is what keeps
 * a child on the prefix the root declared for it instead of a freshly
 * allocated one — which matters when `mc:Ignorable` names those prefixes.
 */
function serializeChildNode(
  node: import('../xml/tree.js').XmlNode,
  inScopePrefixes?: Readonly<Record<string, string>>,
): string {
  const bytes = serializeXmlNode(node, {
    xmlDeclaration: false,
    ...(inScopePrefixes ? { inScopePrefixes } : {}),
  });
  return new TextDecoder().decode(bytes);
}
