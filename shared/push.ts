import { cellCount, formatCell, indexToCol, parseA1Range, parseCell, rectAround, rectCells, rectContains, type GridRect } from "./a1.ts";
import { hexToRgb, type GoogleExtendedValue } from "./convert.ts";
import {
  EMPTY_VALUE,
  cellValuesEqual,
  formatCellValue,
  numberFormatsEqual,
  type CellFormat,
  type CellSnapshot,
  type CellValue,
  type Change,
  type DeleteColsChange,
  type DeleteRowsChange,
  type GoogleSheet,
  type LastSend,
  type SentCellUndo,
  type SentColUndo,
  type SentRowUndo,
  type Snapshot,
} from "./document.ts";
import {
  baseCellAt,
  colOriginKey,
  contentOfCols,
  contentOfRows,
  formatOf,
  isColChange,
  isRowChange,
  projectGrid,
  rowOriginKey,
  type ColOrigin,
  type RowOrigin,
} from "./grid.ts";
import { indexAfter, type TabShift } from "./shift.ts";

export interface PushPlan {
  requests: unknown[];
  sent: string[];
  problems: Record<string, string>;
  lastSend: LastSend | null;
  /** What a change that stays pending has new: its place among the rows and columns, and, after a conflict, what it expects to find. */
  left: Record<string, Partial<Change>>;
  shift: TabShift;
}

/** How conflicts are told once the send is planned: a cell, row or column of the sheet as it was checked is named by where the send leaves it. */
interface Telling {
  cell(row: number, col: number): string;
  row(row: number): number;
  col(col: number): string;
  howToSendAnyway: string;
}

interface Conflict {
  tell(telling: Telling): string;
  /** Whether approving the change again sends it in spite of this. */
  canBeAccepted: boolean;
}

const acceptable = (tell: Conflict["tell"]): Conflict => ({ tell, canBeAccepted: true });
const blocking = (tell: Conflict["tell"]): Conflict => ({ tell, canBeAccepted: false });

/** Approving again accepts all that was found, so one conflict stands for the change with how many more there are. */
function conflictOf(found: Conflict[]): Conflict | null {
  const [first, ...others] = found;
  const notAcceptable = found.find(({ canBeAccepted }) => !canBeAccepted);
  if (notAcceptable || !first || others.length === 0) return notAcceptable ?? first ?? null;
  const more = others.length === 1 ? "1 more change was found too." : `${others.length} more changes were found too.`;
  return acceptable((telling) => first.tell({ ...telling, howToSendAnyway: `${more} ${telling.howToSendAnyway}` }));
}

const quoted = (value: CellValue) => `"${formatCellValue(value) || "(empty)"}"`;

const valueChanged = ({ row, col }: { row: number; col: number }, expected: CellValue, actual: CellValue): Conflict =>
  acceptable(({ cell, howToSendAnyway }) => `${cell(row, col)} changed in Google Sheets (now ${quoted(actual)} instead of ${quoted(expected)}). ${howToSendAnyway}`);

const notReadBefore = (where: string, found: string, then: string) =>
  `${where} ${found}, outside the range that was read. Drop this change, read a range with ${where} in it, then ${then}.`;

export interface UndoSendPlan {
  requests: unknown[];
  restoredCells: number;
  restoredRowOps: number;
  restoredColOps: number;
  skipped: string[];
}

function toExtendedValue(v: CellValue): GoogleExtendedValue {
  switch (v.kind) {
    case "empty":
      return {};
    case "string":
      return { stringValue: v.value };
    case "number":
      return { numberValue: v.value };
    case "bool":
      return { boolValue: v.value };
    case "formula":
      return { formulaValue: v.formula };
  }
}

function formatToUpdateCellsPayload(fmt: CellFormat): { userEnteredFormat: Record<string, unknown>; fields: string[] } {
  const cellFormat: Record<string, unknown> = {};
  const fields: string[] = [];

  const textFormat: Record<string, unknown> = {};
  if (fmt.bold !== undefined) {
    textFormat.bold = fmt.bold;
    fields.push("userEnteredFormat.textFormat.bold");
  }
  if (fmt.italic !== undefined) {
    textFormat.italic = fmt.italic;
    fields.push("userEnteredFormat.textFormat.italic");
  }
  if (Object.keys(textFormat).length > 0) cellFormat.textFormat = textFormat;

  if (fmt.numberFormat !== undefined) {
    if (fmt.numberFormat === null) {
      cellFormat.numberFormat = { type: "NUMBER_FORMAT_TYPE_UNSPECIFIED" };
    } else {
      cellFormat.numberFormat = fmt.numberFormat;
    }
    fields.push("userEnteredFormat.numberFormat");
  }

  if (fmt.fill !== undefined) {
    if (fmt.fill === null) {
      cellFormat.backgroundColorStyle = { rgbColor: { red: 1, green: 1, blue: 1 } };
    } else {
      cellFormat.backgroundColorStyle = { rgbColor: hexToRgb(fmt.fill) };
    }
    fields.push("userEnteredFormat.backgroundColorStyle");
  }

  return { userEnteredFormat: cellFormat, fields };
}

function rowSnapshotsAtBase(snapshot: Snapshot, baseRow: number): Record<number, CellSnapshot> {
  const out: Record<number, CellSnapshot> = {};
  for (const [addr, cell] of Object.entries(snapshot.cells)) {
    const p = parseCell(addr);
    if (p.row === baseRow) out[p.col] = structuredClone(cell);
  }
  return out;
}

function colSnapshotsAtBase(snapshot: Snapshot, baseCol: number): Record<number, CellSnapshot> {
  const out: Record<number, CellSnapshot> = {};
  for (const [addr, cell] of Object.entries(snapshot.cells)) {
    const p = parseCell(addr);
    if (p.col === baseCol) out[p.row] = structuredClone(cell);
  }
  return out;
}

const hasAFormat = (format: CellFormat) => Object.values(format).some(Boolean);

function formatDiffers(expected: CellFormat, actual: CellFormat): string | null {
  if (expected.bold !== undefined && Boolean(actual.bold) !== expected.bold) return "bold formatting changed";
  if (expected.italic !== undefined && Boolean(actual.italic) !== expected.italic) return "italic formatting changed";
  if (expected.numberFormat !== undefined && !numberFormatsEqual(actual.numberFormat, expected.numberFormat)) return "number format changed";
  if (expected.fill !== undefined && (actual.fill ?? null) !== expected.fill) return "fill colour changed";
  return null;
}

interface Span {
  start: number;
  end: number;
}

/** The span of ascending row or column indexes, cut to a tab of `size` of them, or null when none is left. */
function spanWithin(size: number, indexes: number[]): Span | null {
  const start = indexes[0];
  const last = indexes.at(-1);
  return start === undefined || last === undefined || start >= size ? null : { start, end: Math.min(last + 1, size) };
}

/** Up to this many cells, ranges near each other are read at once, with what lies between them. */
const JOINED_READ_CELLS = 20_000;

function joinNearby(ranges: GridRect[], range: GridRect): GridRect[] {
  const near = ranges.findIndex((other) => cellCount(rectAround(other, range)) <= Math.max(JOINED_READ_CELLS, cellCount(other), cellCount(range)));
  return near === -1 ? [...ranges, range] : ranges.with(near, rectAround(ranges[near]!, range));
}

/** The targets outside the range `fresh` was read from, those near each other joined. */
const unreadOf = (targets: GridRect[], fresh: Snapshot): GridRect[] =>
  targets.filter((target) => !rectContains(fresh.range, target)).reduce<GridRect[]>(joinNearby, []);

const rectOf = ({ rows, cols }: { rows: Span | null; cols: Span | null }): GridRect[] =>
  rows && cols ? [{ startRow: rows.start, endRow: rows.end, startCol: cols.start, endCol: cols.end }] : [];

const tabSizeOf = (fresh: Snapshot): { rowCount: number; colCount: number } => {
  const tab = fresh.tabs.find(({ title }) => title === fresh.tab);
  return { rowCount: tab?.rowCount ?? fresh.range.endRow, colCount: tab?.columnCount ?? fresh.range.endCol };
};

/** The ranges outside the one `fresh` was read from where the approved changes on this tab write, delete or insert. */
export function unreadTargets(document: GoogleSheet, fresh: Snapshot): GridRect[] {
  if (!document.snapshot) return [];
  const grid = projectGrid(document.snapshot, document.changes);
  const { rowCount, colCount } = tabSizeOf(fresh);

  const targetOf = (change: Change): { rows: Span | null; cols: Span | null } | null => {
    switch (change.kind) {
      case "deleteRows":
        return { rows: spanWithin(rowCount, grid.deleteTargets.get(change.id) ?? []), cols: { start: 0, end: colCount } };
      case "deleteCols":
        return { rows: { start: 0, end: rowCount }, cols: spanWithin(colCount, grid.deleteColTargets.get(change.id) ?? []) };
      case "insertRows":
      case "insertCols": {
        const anchors = Object.keys(change.anchorBefore).map(parseCell);
        const ascending = (indexes: number[]) => indexes.toSorted((a, b) => a - b);
        return { rows: spanWithin(rowCount, ascending(anchors.map(({ row }) => row))), cols: spanWithin(colCount, ascending(anchors.map(({ col }) => col))) };
      }
      case "set":
      case "clear":
      case "format":
      case "note": {
        const rect = parseA1Range(change.kind === "note" ? change.cell : change.range);
        const baseRows = grid.activeRows.slice(rect.startRow, rect.endRow).flatMap((row) => (row.kind === "base" ? [row.baseRow] : []));
        const baseCols = grid.activeCols.slice(rect.startCol, rect.endCol).flatMap((col) => (col.kind === "base" ? [col.baseCol] : []));
        return { rows: spanWithin(rowCount, baseRows), cols: spanWithin(colCount, baseCols) };
      }
      default:
        return null;
    }
  };

  const targets = document.changes.filter((change) => change.approved && change.tab === fresh.tab).flatMap((change) => {
    const target = targetOf(change);
    return target ? rectOf(target) : [];
  });
  return unreadOf(targets, fresh);
}

/** Where the rows or columns a send inserted ended up, ascending: each operation ran on what the ones before it left. */
function insertedBySend(operations: Array<SentRowUndo | SentColUndo>): number[] {
  return operations
    .reduce<number[]>((inserted, { kind, startIndex, count }) => {
      if (kind === "deleteRows" || kind === "deleteCols") {
        return inserted.filter((index) => index < startIndex || index >= startIndex + count).map((index) => (index >= startIndex ? index - count : index));
      }
      const moved = inserted.map((index) => (index >= startIndex ? index + count : index));
      return [...moved, ...Array.from({ length: count }, (_, offset) => startIndex + offset)];
    }, [])
    .sort((a, b) => a - b);
}

/** The runs of consecutive indexes among ascending ones, cut to a tab of `size` of them. */
const runsWithin = (size: number, indexes: number[]): Span[] =>
  indexes
    .filter((index) => index < size)
    .reduce<Span[]>((runs, index) => {
      const last = runs.at(-1);
      return last?.end === index ? runs.with(-1, { ...last, end: index + 1 }) : [...runs, { start: index, end: index + 1 }];
    }, []);

/** The ranges outside the one `fresh` was read from that undoing a send writes again or deletes. */
export function unreadUndoTargets(lastSend: LastSend, fresh: Snapshot): GridRect[] {
  const { rowCount, colCount } = tabSizeOf(fresh);
  return unreadOf(
    [
      ...lastSend.cells.map(({ row, col }) => ({ rows: spanWithin(rowCount, [row]), cols: spanWithin(colCount, [col]) })),
      ...runsWithin(rowCount, insertedBySend(lastSend.rowOps)).map((rows) => ({ rows, cols: { start: 0, end: colCount } })),
      ...runsWithin(colCount, insertedBySend(lastSend.colOps ?? [])).map((cols) => ({ rows: { start: 0, end: rowCount }, cols })),
    ].flatMap(rectOf),
    fresh,
  );
}

function wasRead(fresh: Snapshot, address: string): boolean {
  return rectContains(fresh.range, parseA1Range(address));
}

/** A row or column of the grid, which shows those to be deleted in their place among the others. */
interface ShownLine {
  key: string;
  insertedBy: string | null;
  deletedBy: string | null;
}

/** Where inserted rows or columns go among the lines there are: before the first of those the grid shows after them. */
function placeOfInsert(id: string, shown: ShownLine[], lines: string[]): number {
  const following = new Set(shown.slice(shown.findLastIndex(({ insertedBy }) => insertedBy === id) + 1).map(({ key }) => key));
  const place = lines.findIndex((key) => following.has(key));
  return place === -1 ? lines.length : place;
}

/** Where the rows or columns to insert or delete that stay pending are, each once the ones before it are made in the sheet as the send leaves it. */
function placesOfTheRest(rest: Array<{ id: string; count: number; inserts: boolean }>, shown: ShownLine[], sentLines: string[]): Map<string, number> {
  const lines = [...sentLines];
  return new Map(
    rest.flatMap(({ id, count, inserts }) => {
      const place = inserts ? placeOfInsert(id, shown, lines) : lines.indexOf(shown.find(({ deletedBy }) => deletedBy === id)?.key ?? "");
      if (place === -1) return [];
      if (inserts) lines.splice(place, 0, ...shown.filter(({ insertedBy }) => insertedBy === id).map(({ key }) => key));
      else lines.splice(place, count);
      return [[id, place] as const];
    }),
  );
}

/**
 * Verifies every approved change against a freshly pulled snapshot, keeps conflicted changes pending with a note,
 * and compiles all safe approved changes into one ordered `spreadsheets.batchUpdate` request list:
 * row and column inserts/deletes first, then `updateCells` and comment ops.
 */
export function planPush(document: GoogleSheet, fresh: Snapshot): PushPlan {
  const snapshot = document.snapshot;
  if (!snapshot) throw new Error("Cannot plan send without a pulled snapshot.");

  const grid = projectGrid(snapshot, document.changes);
  const approved = document.changes.filter((c) => c.approved && c.tab === fresh.tab);
  const conflicts: Record<string, Conflict> = {};
  const eligibleRowChanges: Change[] = [];
  const eligibleColChanges: Change[] = [];
  const eligibleCellChanges: Change[] = [];

  const changedCells = (expectedCells: Record<string, CellValue>): Conflict[] =>
    Object.entries(expectedCells).flatMap(([address, expected]) => {
      const place = parseCell(address);
      const actual = baseCellAt(fresh, place.row, place.col)?.input ?? EMPTY_VALUE;
      return cellValuesEqual(expected, actual) ? [] : [valueChanged(place, expected, actual)];
    });

  /** Rows or columns sent into the middle of ones that stay would leave the cells to fill in those beside them. */
  const splitsAnUnsentInsert = (before: RowOrigin | ColOrigin | null | undefined, sending: Set<string>, line: string): Conflict[] =>
    before?.kind === "inserted" && before.offset > 0 && !sending.has(before.byChangeId)
      ? [blocking(() => `Depends on ${line} insert ${before.byChangeId}, which isn't being sent.`)]
      : [];

  /** A value or note the change would delete unseen. An empty cell's format is no loss worth asking about: whole rows and columns have one. */
  const contentLostWith = (
    { before, notes }: DeleteRowsChange | DeleteColsChange,
    isDeleted: (place: { row: number; col: number }) => boolean,
    lineOf: (names: { row: number; col: string }) => string,
    again: string,
  ): Conflict[] =>
    Object.entries(fresh.cells).flatMap(([address, cell]) => {
      const place = parseCell(address);
      if (!isDeleted(place)) return [];
      const hasNewValue = cell.input.kind !== "empty" && !(address in before);
      const hasNewNote = Boolean(cell.note) && cell.note !== notes?.[address];
      if (!hasNewValue && !hasNewNote) return [];
      const namesOf = ({ cell: cellNow, row, col }: Telling) => {
        const where = cellNow(place.row, place.col);
        const found = hasNewValue ? `${quoted(cell.input)} in ${where}` : `a note on ${where}`;
        return { where, found, line: lineOf({ row: row(place.row), col: col(place.col) }) };
      };
      if (wasRead(fresh, address)) {
        return acceptable((telling) => {
          const { line, found } = namesOf(telling);
          return `${line} gained ${found} in Google Sheets. ${telling.howToSendAnyway}`;
        });
      }
      return blocking((telling) => {
        const { line, found, where } = namesOf(telling);
        return `${line} also has ${found}, outside the range that was read. Drop this change, read a range with ${where} in it, then ${again}.`;
      });
    });

  // Phase 1: check row and column ops first so cell ops inside inserted rows/cols know whether they're going through.
  const sendingInsertRowIds = new Set<string>();
  const sendingInsertColIds = new Set<string>();

  for (const c of approved) {
    if (c.kind === "insertRows") {
      const conflict = conflictOf([...splitsAnUnsentInsert(grid.insertAnchors.get(c.id)?.beforeOrigin, sendingInsertRowIds, "row"), ...changedCells(c.anchorBefore)]);
      if (conflict) conflicts[c.id] = conflict;
      else {
        eligibleRowChanges.push(c);
        sendingInsertRowIds.add(c.id);
      }
    } else if (c.kind === "deleteRows") {
      const baseRows = grid.deleteTargets.get(c.id) ?? [];
      const conflict = conflictOf([
        ...changedCells(c.before),
        ...contentLostWith(c, ({ row }) => baseRows.includes(row), ({ row }) => `Row ${row}`, "delete the row again"),
      ]);
      if (conflict) conflicts[c.id] = conflict;
      else eligibleRowChanges.push(c);
    } else if (c.kind === "insertCols") {
      const conflict = conflictOf([...splitsAnUnsentInsert(grid.insertColAnchors.get(c.id)?.beforeOrigin, sendingInsertColIds, "column"), ...changedCells(c.anchorBefore)]);
      if (conflict) conflicts[c.id] = conflict;
      else {
        eligibleColChanges.push(c);
        sendingInsertColIds.add(c.id);
      }
    } else if (c.kind === "deleteCols") {
      const baseCols = grid.deleteColTargets.get(c.id) ?? [];
      const conflict = conflictOf([
        ...changedCells(c.before),
        ...contentLostWith(c, ({ col }) => baseCols.includes(col), ({ col }) => `Column ${col}`, "delete the column again"),
      ]);
      if (conflict) conflicts[c.id] = conflict;
      else eligibleColChanges.push(c);
    }
  }

  /** What the change finds in the sheet, which it expects from here on: whoever approves it again accepts that. */
  const expectingWhatIsThere = (c: Change): Partial<Change> => {
    const cellNow = (row: number, col: number) => {
      const [rowOrigin, colOrigin] = [grid.activeRows[row], grid.activeCols[col]];
      return rowOrigin?.kind === "base" && colOrigin?.kind === "base" ? baseCellAt(fresh, rowOrigin.baseRow, colOrigin.baseCol) : null;
    };
    const eachOf = <T>(range: string, read: (cell: CellSnapshot | null) => T) =>
      Object.fromEntries(rectCells(parseA1Range(range)).map(({ row, col, address }) => [address, read(cellNow(row, col))]));
    switch (c.kind) {
      case "set":
      case "clear":
        return { before: eachOf(c.range, (cell) => cell?.input ?? EMPTY_VALUE) };
      case "format":
        return { before: eachOf(c.range, (cell) => formatOf(cell?.format ?? {}, c.format)) };
      case "note": {
        const { row, col } = parseCell(c.cell);
        return { before: cellNow(row, col)?.note ?? null };
      }
      case "deleteRows":
        return contentOfRows(fresh, grid.deleteTargets.get(c.id) ?? []);
      case "deleteCols":
        return contentOfCols(fresh, grid.deleteColTargets.get(c.id) ?? []);
      case "insertRows":
        return { anchorBefore: c.anchorRow === null ? {} : contentOfRows(fresh, [c.anchorRow - 1]).before };
      case "insertCols":
        return { anchorBefore: c.anchorCol === null ? {} : contentOfCols(fresh, [c.anchorCol]).before };
      default:
        return {};
    }
  };

  const checkCellOrigins = (row: number, col: number, address: string): { rowOrigin: RowOrigin; colOrigin: ColOrigin } | string => {
    const rowOrigin = grid.activeRows[row];
    const colOrigin = grid.activeCols[col];
    if (!rowOrigin || !colOrigin) return `Cell ${address} is outside the sheet.`;
    if (rowOrigin.kind === "inserted" && !sendingInsertRowIds.has(rowOrigin.byChangeId)) {
      return `Depends on row insert ${rowOrigin.byChangeId}, which isn't being sent.`;
    }
    if (colOrigin.kind === "inserted" && !sendingInsertColIds.has(colOrigin.byChangeId)) {
      return `Depends on column insert ${colOrigin.byChangeId}, which isn't being sent.`;
    }
    return { rowOrigin, colOrigin };
  };

  // Phase 2: check cell/note/format/comment changes against `fresh` using their baseRow/baseCol origins.
  for (const c of approved) {
    if (c.kind === "insertRows" || c.kind === "deleteRows" || c.kind === "insertCols" || c.kind === "deleteCols") continue;
    const found: Conflict[] = [];

    if (c.kind === "set" || c.kind === "clear") {
      const rect = parseA1Range(c.range);
      for (const { row, col, address } of rectCells(rect)) {
        const origins = checkCellOrigins(row, col, address);
        if (typeof origins === "string") {
          found.push(blocking(() => origins));
          break;
        }
        if (origins.rowOrigin.kind === "base" && origins.colOrigin.kind === "base") {
          const expected = c.before[address] ?? EMPTY_VALUE;
          const actual = baseCellAt(fresh, origins.rowOrigin.baseRow, origins.colOrigin.baseCol)?.input ?? EMPTY_VALUE;
          if (!cellValuesEqual(expected, actual)) {
            const place = { row: origins.rowOrigin.baseRow, col: origins.colOrigin.baseCol };
            found.push(
              expected.kind === "empty" && !wasRead(fresh, formatCell(place.row, place.col))
                ? blocking(({ cell }) => notReadBefore(cell(place.row, place.col), `already has ${quoted(actual)} in Google Sheets`, "make it again"))
                : valueChanged(place, expected, actual),
            );
          }
        }
      }
    } else if (c.kind === "note") {
      const p = parseCell(c.cell);
      const origins = checkCellOrigins(p.row, p.col, c.cell);
      if (typeof origins === "string") {
        found.push(blocking(() => origins));
      } else if (origins.rowOrigin.kind === "base" && origins.colOrigin.kind === "base") {
        const { baseRow } = origins.rowOrigin;
        const { baseCol } = origins.colOrigin;
        const actualNote = baseCellAt(fresh, baseRow, baseCol)?.note ?? null;
        if (actualNote !== c.before) {
          found.push(
            c.before === null && !wasRead(fresh, formatCell(baseRow, baseCol))
              ? blocking(({ cell }) => notReadBefore(cell(baseRow, baseCol), "already has a note in Google Sheets", "make it again"))
              : acceptable(({ cell, howToSendAnyway }) => `The note on ${cell(baseRow, baseCol)} changed in Google Sheets since it was read. ${howToSendAnyway}`),
          );
        }
      }
    } else if (c.kind === "format") {
      const rect = parseA1Range(c.range);
      for (const { row, col, address } of rectCells(rect)) {
        const origins = checkCellOrigins(row, col, address);
        if (typeof origins === "string") {
          found.push(blocking(() => origins));
          break;
        }
        if (origins.rowOrigin.kind === "base" && origins.colOrigin.kind === "base") {
          const expectedFmt = c.before[address] ?? {};
          const { baseRow } = origins.rowOrigin;
          const { baseCol } = origins.colOrigin;
          const diff = formatDiffers(expectedFmt, baseCellAt(fresh, baseRow, baseCol)?.format ?? {});
          if (diff) {
            found.push(
              wasRead(fresh, formatCell(baseRow, baseCol)) || hasAFormat(expectedFmt)
                ? acceptable(({ cell, howToSendAnyway }) => `${cell(baseRow, baseCol)} ${diff} in Google Sheets since it was read. ${howToSendAnyway}`)
                : blocking(({ cell }) => notReadBefore(cell(baseRow, baseCol), "already has formatting of its own in Google Sheets", "make it again")),
            );
          }
        }
      }
    } else if (c.kind === "comment") {
      const p = parseCell(c.cell);
      const origins = checkCellOrigins(p.row, p.col, c.cell);
      if (typeof origins === "string") found.push(blocking(() => origins));
    } else if (c.kind === "reply" || c.kind === "resolveComment") {
      const thread = (fresh.comments ?? []).find((t) => t.commentId === c.commentId);
      if (!thread) {
        found.push(blocking(() => `Comment thread ${c.commentId} no longer exists in Google Sheets.`));
      }
    }

    const conflict = conflictOf(found);
    if (conflict) conflicts[c.id] = conflict;
    else eligibleCellChanges.push(c);
  }

  // Phase 3: simulate the exact subset of row & column ops being sent so updateCells uses exact post-op coordinates.
  const requests: unknown[] = [];
  const sent: string[] = [];
  const rowOpsUndo: SentRowUndo[] = [];
  const colOpsUndo: SentColUndo[] = [];

  const shownRows = grid.displayRows.map(({ origin, insertedBy, deletedBy }) => ({ key: rowOriginKey(origin), insertedBy, deletedBy }));
  const shownCols = grid.displayCols.map(({ origin, insertedBy, deletedBy }) => ({ key: colOriginKey(origin), insertedBy, deletedBy }));
  const simRows = Math.max(grid.displayRows.length, fresh.range.endRow) + 10;
  const liveRows: RowOrigin[] = [];
  for (let r = 0; r < simRows; r++) liveRows.push({ kind: "base", baseRow: r });

  for (const c of eligibleRowChanges) {
    if (c.kind === "insertRows") {
      const insertIdx = placeOfInsert(c.id, shownRows, liveRows.map(rowOriginKey));
      const inserted: RowOrigin[] = [];
      for (let k = 0; k < c.count; k++) inserted.push({ kind: "inserted", byChangeId: c.id, offset: k });
      liveRows.splice(insertIdx, 0, ...inserted);
      requests.push({
        insertDimension: {
          range: { sheetId: fresh.sheetId, dimension: "ROWS", startIndex: insertIdx, endIndex: insertIdx + c.count },
          inheritFromBefore: insertIdx > 0,
        },
      });
      rowOpsUndo.push({ kind: "insertRows", startIndex: insertIdx, count: c.count });
      sent.push(c.id);
    } else if (c.kind === "deleteRows") {
      const baseRows = grid.deleteTargets.get(c.id) ?? [];
      if (baseRows.length === 0) continue;
      const liveIndices = baseRows
        .map((br) => ({ baseRow: br, liveIdx: liveRows.findIndex((o) => o.kind === "base" && o.baseRow === br) }))
        .filter((x) => x.liveIdx !== -1)
        .sort((a, b) => a.liveIdx - b.liveIdx);

      const runs: Array<{ start: number; end: number; baseRows: number[] }> = [];
      for (const item of liveIndices) {
        const last = runs[runs.length - 1];
        if (last && item.liveIdx === last.end) {
          last.end = item.liveIdx + 1;
          last.baseRows.push(item.baseRow);
        } else {
          runs.push({ start: item.liveIdx, end: item.liveIdx + 1, baseRows: [item.baseRow] });
        }
      }
      for (const run of runs.reverse()) {
        liveRows.splice(run.start, run.end - run.start);
        requests.push({
          deleteDimension: {
            range: { sheetId: fresh.sheetId, dimension: "ROWS", startIndex: run.start, endIndex: run.end },
          },
        });
        rowOpsUndo.push({
          kind: "deleteRows",
          startIndex: run.start,
          count: run.end - run.start,
          deletedRows: run.baseRows.map((br) => rowSnapshotsAtBase(fresh, br)),
        });
      }
      sent.push(c.id);
    }
  }

  const simCols = Math.max(grid.displayCols.length, fresh.range.endCol) + 10;
  const liveCols: ColOrigin[] = [];
  for (let col = 0; col < simCols; col++) liveCols.push({ kind: "base", baseCol: col });

  for (const c of eligibleColChanges) {
    if (c.kind === "insertCols") {
      const insertIdx = placeOfInsert(c.id, shownCols, liveCols.map(colOriginKey));
      const inserted: ColOrigin[] = [];
      for (let k = 0; k < c.count; k++) inserted.push({ kind: "inserted", byChangeId: c.id, offset: k });
      liveCols.splice(insertIdx, 0, ...inserted);
      requests.push({
        insertDimension: {
          range: { sheetId: fresh.sheetId, dimension: "COLUMNS", startIndex: insertIdx, endIndex: insertIdx + c.count },
          inheritFromBefore: insertIdx > 0,
        },
      });
      colOpsUndo.push({ kind: "insertCols", startIndex: insertIdx, count: c.count });
      sent.push(c.id);
    } else if (c.kind === "deleteCols") {
      const baseCols = grid.deleteColTargets.get(c.id) ?? [];
      if (baseCols.length === 0) continue;
      const liveIndices = baseCols
        .map((bc) => ({ baseCol: bc, liveIdx: liveCols.findIndex((o) => o.kind === "base" && o.baseCol === bc) }))
        .filter((x) => x.liveIdx !== -1)
        .sort((a, b) => a.liveIdx - b.liveIdx);

      const runs: Array<{ start: number; end: number; baseCols: number[] }> = [];
      for (const item of liveIndices) {
        const last = runs[runs.length - 1];
        if (last && item.liveIdx === last.end) {
          last.end = item.liveIdx + 1;
          last.baseCols.push(item.baseCol);
        } else {
          runs.push({ start: item.liveIdx, end: item.liveIdx + 1, baseCols: [item.baseCol] });
        }
      }
      for (const run of runs.reverse()) {
        liveCols.splice(run.start, run.end - run.start);
        requests.push({
          deleteDimension: {
            range: { sheetId: fresh.sheetId, dimension: "COLUMNS", startIndex: run.start, endIndex: run.end },
          },
        });
        colOpsUndo.push({
          kind: "deleteCols",
          startIndex: run.start,
          count: run.end - run.start,
          deletedCols: run.baseCols.map((bc) => colSnapshotsAtBase(fresh, bc)),
        });
      }
      sent.push(c.id);
    }
  }

  const finalRowByOrigin = new Map<string, number>();
  liveRows.forEach((origin, idx) => finalRowByOrigin.set(rowOriginKey(origin), idx));
  const finalColByOrigin = new Map<string, number>();
  liveCols.forEach((origin, idx) => finalColByOrigin.set(colOriginKey(origin), idx));

  const targetRowFor = (virtualRow: number): number => {
    const origin = grid.activeRows[virtualRow];
    if (!origin) return virtualRow;
    const mapped = finalRowByOrigin.get(rowOriginKey(origin));
    return mapped !== undefined ? mapped : virtualRow;
  };

  const targetColFor = (virtualCol: number): number => {
    const origin = grid.activeCols[virtualCol];
    if (!origin) return virtualCol;
    const mapped = finalColByOrigin.get(colOriginKey(origin));
    return mapped !== undefined ? mapped : virtualCol;
  };

  const undoCellMap = new Map<string, SentCellUndo>();
  const undoEntryFor = (postRow: number, postCol: number): SentCellUndo => {
    const key = `${postRow}:${postCol}`;
    let entry = undoCellMap.get(key);
    if (!entry) {
      entry = { row: postRow, col: postCol };
      undoCellMap.set(key, entry);
    }
    return entry;
  };

  const preSendCellAtVirtual = (virtualRow: number, virtualCol: number): CellSnapshot | null => {
    const rOrigin = grid.activeRows[virtualRow];
    const cOrigin = grid.activeCols[virtualCol];
    if (!rOrigin || rOrigin.kind !== "base" || !cOrigin || cOrigin.kind !== "base") return null;
    return baseCellAt(fresh, rOrigin.baseRow, cOrigin.baseCol);
  };

  for (const c of eligibleCellChanges) {
    if (c.kind === "set") {
      const rect = parseA1Range(c.range);
      for (let r = rect.startRow; r < rect.endRow; r++) {
        const postRow = targetRowFor(r);
        for (let col = rect.startCol; col < rect.endCol; col++) {
          const postCol = targetColFor(col);
          const v = c.values[r - rect.startRow]![col - rect.startCol]!;
          const entry = undoEntryFor(postRow, postCol);
          if (!entry.value) {
            const pre = preSendCellAtVirtual(r, col)?.input ?? EMPTY_VALUE;
            entry.value = { before: pre, after: v };
          } else {
            entry.value.after = v;
          }
        }
        // Group contiguous post-col cells into one updateCells request per row when possible.
        const postCols = Array.from({ length: rect.endCol - rect.startCol }, (_, i) => targetColFor(rect.startCol + i));
        const contiguous = postCols.every((pc, i) => i === 0 || pc === postCols[i - 1]! + 1);
        if (contiguous && postCols.length > 0) {
          const rowValues = c.values[r - rect.startRow]!.map((v) => ({ userEnteredValue: toExtendedValue(v) }));
          requests.push({
            updateCells: {
              start: { sheetId: fresh.sheetId, rowIndex: postRow, columnIndex: postCols[0]! },
              rows: [{ values: rowValues }],
              fields: "userEnteredValue",
            },
          });
        } else {
          for (let i = 0; i < postCols.length; i++) {
            const v = c.values[r - rect.startRow]![i]!;
            requests.push({
              updateCells: {
                start: { sheetId: fresh.sheetId, rowIndex: postRow, columnIndex: postCols[i]! },
                rows: [{ values: [{ userEnteredValue: toExtendedValue(v) }] }],
                fields: "userEnteredValue",
              },
            });
          }
        }
      }
      sent.push(c.id);
    } else if (c.kind === "clear") {
      const rect = parseA1Range(c.range);
      for (let r = rect.startRow; r < rect.endRow; r++) {
        const postRow = targetRowFor(r);
        for (let col = rect.startCol; col < rect.endCol; col++) {
          const postCol = targetColFor(col);
          const entry = undoEntryFor(postRow, postCol);
          if (!entry.value) {
            const pre = preSendCellAtVirtual(r, col)?.input ?? EMPTY_VALUE;
            entry.value = { before: pre, after: EMPTY_VALUE };
          } else {
            entry.value.after = EMPTY_VALUE;
          }
          requests.push({
            updateCells: {
              start: { sheetId: fresh.sheetId, rowIndex: postRow, columnIndex: postCol },
              rows: [{ values: [{ userEnteredValue: {} }] }],
              fields: "userEnteredValue",
            },
          });
        }
      }
      sent.push(c.id);
    } else if (c.kind === "note") {
      const p = parseCell(c.cell);
      const postRow = targetRowFor(p.row);
      const postCol = targetColFor(p.col);
      const entry = undoEntryFor(postRow, postCol);
      if (!entry.note) {
        const pre = preSendCellAtVirtual(p.row, p.col)?.note ?? null;
        entry.note = { before: pre, after: c.note };
      } else {
        entry.note.after = c.note;
      }
      requests.push({
        updateCells: {
          start: { sheetId: fresh.sheetId, rowIndex: postRow, columnIndex: postCol },
          rows: [{ values: [{ note: c.note ?? "" }] }],
          fields: "note",
        },
      });
      sent.push(c.id);
    } else if (c.kind === "format") {
      const rect = parseA1Range(c.range);
      const { userEnteredFormat, fields } = formatToUpdateCellsPayload(c.format);

      for (let r = rect.startRow; r < rect.endRow; r++) {
        const postRow = targetRowFor(r);
        const postCols: number[] = [];
        for (let col = rect.startCol; col < rect.endCol; col++) {
          const postCol = targetColFor(col);
          postCols.push(postCol);
          const entry = undoEntryFor(postRow, postCol);
          const preFmt = preSendCellAtVirtual(r, col)?.format ?? {};
          if (!entry.format) entry.format = { before: {}, after: {} };
          if (c.format.bold !== undefined) {
            if (entry.format.before.bold === undefined) entry.format.before.bold = Boolean(preFmt.bold);
            entry.format.after.bold = c.format.bold;
          }
          if (c.format.italic !== undefined) {
            if (entry.format.before.italic === undefined) entry.format.before.italic = Boolean(preFmt.italic);
            entry.format.after.italic = c.format.italic;
          }
          if (c.format.numberFormat !== undefined) {
            if (entry.format.before.numberFormat === undefined) entry.format.before.numberFormat = preFmt.numberFormat ?? null;
            entry.format.after.numberFormat = c.format.numberFormat;
          }
          if (c.format.fill !== undefined) {
            if (entry.format.before.fill === undefined) entry.format.before.fill = preFmt.fill ?? null;
            entry.format.after.fill = c.format.fill;
          }
        }
        const contiguous = postCols.every((pc, i) => i === 0 || pc === postCols[i - 1]! + 1);
        if (contiguous && postCols.length > 0) {
          const rowValues = Array.from({ length: postCols.length }, () => ({ userEnteredFormat }));
          requests.push({
            updateCells: {
              start: { sheetId: fresh.sheetId, rowIndex: postRow, columnIndex: postCols[0]! },
              rows: [{ values: rowValues }],
              fields: fields.join(","),
            },
          });
        } else {
          for (const pc of postCols) {
            requests.push({
              updateCells: {
                start: { sheetId: fresh.sheetId, rowIndex: postRow, columnIndex: pc },
                rows: [{ values: [{ userEnteredFormat }] }],
                fields: fields.join(","),
              },
            });
          }
        }
      }
      sent.push(c.id);
    } else if (c.kind === "comment") {
      const p = parseCell(c.cell);
      requests.push({
        insertComment: {
          content: c.content,
          coordinate: { sheetId: fresh.sheetId, rowIndex: targetRowFor(p.row), columnIndex: targetColFor(p.col) },
          ...(c.assignee ? { assigneeEmailAddress: c.assignee } : {}),
        },
      });
      sent.push(c.id);
    } else if (c.kind === "reply") {
      requests.push({
        addCommentReply: { commentId: c.commentId, post: { content: c.content } },
      });
      sent.push(c.id);
    } else if (c.kind === "resolveComment") {
      requests.push({
        addCommentReply: { commentId: c.commentId, post: { commentAction: c.resolved ? "RESOLVE" : "REOPEN" } },
      });
      sent.push(c.id);
    }
  }

  const hasUndoableData = undoCellMap.size > 0 || rowOpsUndo.length > 0 || colOpsUndo.length > 0;
  const lastSend: LastSend | null =
    sent.length > 0 && hasUndoableData
      ? {
          sentAt: Date.now(),
          sheetId: fresh.sheetId,
          tab: fresh.tab,
          count: sent.length,
          summary: `${sent.length} change${sent.length === 1 ? "" : "s"} on ${fresh.tab}`,
          cells: [...undoCellMap.values()],
          rowOps: rowOpsUndo,
          ...(colOpsUndo.length > 0 ? { colOps: colOpsUndo } : {}),
        }
      : null;

  const rowNow = (row: number) => indexAfter(rowOpsUndo, row) ?? row;
  const colNow = (col: number) => indexAfter(colOpsUndo, col) ?? col;
  const telling: Telling = {
    cell: (row, col) => formatCell(rowNow(row), colNow(col)),
    row: (row) => rowNow(row) + 1,
    col: (col) => indexToCol(colNow(col)),
    howToSendAnyway: "Approve it again to send it anyway.",
  };
  const problems = Object.fromEntries(Object.entries(conflicts).map(([id, conflict]) => [id, conflict.tell(telling)]));
  const rest = document.changes.filter((c) => c.tab === fresh.tab && !sent.includes(c.id));
  const rowPlaces = placesOfTheRest(rest.filter(isRowChange).map(({ id, count, kind }) => ({ id, count, inserts: kind === "insertRows" })), shownRows, liveRows.map(rowOriginKey));
  const colPlaces = placesOfTheRest(rest.filter(isColChange).map(({ id, count, kind }) => ({ id, count, inserts: kind === "insertCols" })), shownCols, liveCols.map(colOriginKey));
  const placeOf = (c: Change): Partial<Change> => {
    const [row, col] = [rowPlaces.get(c.id), colPlaces.get(c.id)];
    if (row !== undefined) return c.kind === "insertRows" ? { atRow: row + 1 } : { startRow: row + 1 };
    if (col !== undefined) return c.kind === "insertCols" ? { atCol: indexToCol(col), atColIndex: col } : { startCol: indexToCol(col), startColIndex: col };
    return {};
  };
  const left = Object.fromEntries(rest.map((c) => [c.id, { ...placeOf(c), ...(conflicts[c.id]?.canBeAccepted && expectingWhatIsThere(c)) } as Partial<Change>]));
  const linesOf = (operations: Array<SentRowUndo | SentColUndo>) => operations.map(({ kind, startIndex, count }) => ({ kind, startIndex, count }));
  return { requests, sent, problems, lastSend, left, shift: { tab: fresh.tab, rowOps: linesOf(rowOpsUndo), colOps: linesOf(colOpsUndo) } };
}

function restoreSnapshotCellRequest(sheetId: number, row: number, col: number, snap: CellSnapshot): unknown | null {
  const cellData: Record<string, unknown> = {};
  const fields: string[] = [];
  if (snap.input.kind !== "empty") {
    cellData.userEnteredValue = toExtendedValue(snap.input);
    fields.push("userEnteredValue");
  }
  if (snap.note) {
    cellData.note = snap.note;
    fields.push("note");
  }
  if (snap.format) {
    const { userEnteredFormat, fields: fmtFields } = formatToUpdateCellsPayload(snap.format);
    if (fmtFields.length > 0) {
      cellData.userEnteredFormat = userEnteredFormat;
      fields.push(...fmtFields);
    }
  }
  if (fields.length === 0) return null;
  return {
    updateCells: {
      start: { sheetId, rowIndex: row, columnIndex: col },
      rows: [{ values: [cellData] }],
      fields: fields.join(","),
    },
  };
}

/**
 * Builds the `spreadsheets.batchUpdate` requests to undo `lastSend`, checking every touched cell (and any inserted
 * rows/columns) against `fresh` so nothing a collaborator edited since the send is overwritten.
 */
export function planUndoSend(lastSend: LastSend, fresh: Snapshot): UndoSendPlan {
  if (fresh.tab !== lastSend.tab) {
    throw new Error(`Switch back to tab "${lastSend.tab}" before undoing the last send.`);
  }

  const skipped: string[] = [];
  const requests: unknown[] = [];

  const colOps = lastSend.colOps ?? [];
  const insertedRowSet = new Set(insertedBySend(lastSend.rowOps));
  const insertedColSet = new Set(insertedBySend(colOps));

  const safeCells: SentCellUndo[] = [];
  const cellByKey = new Map<string, SentCellUndo>();
  for (const cell of lastSend.cells) {
    cellByKey.set(`${cell.row}:${cell.col}`, cell);
    const addr = formatCell(cell.row, cell.col);
    const actual = baseCellAt(fresh, cell.row, cell.col);
    let conflict: string | null = null;

    if (cell.value) {
      const actualVal = actual?.input ?? EMPTY_VALUE;
      if (!cellValuesEqual(actualVal, cell.value.after)) {
        conflict = `${addr} changed since the send (now "${formatCellValue(actualVal) || "(empty)"}")`;
      }
    }
    if (!conflict && cell.note) {
      const actualNote = actual?.note ?? null;
      if (actualNote !== cell.note.after) conflict = `note on ${addr} changed since the send`;
    }
    if (!conflict && cell.format) {
      const diff = formatDiffers(cell.format.after, actual?.format ?? {});
      if (diff) conflict = `${addr} ${diff} since the send`;
    }

    if (conflict) skipped.push(conflict);
    else safeCells.push(cell);
  }

  let dimOpsBlocked = false;
  if (lastSend.rowOps.length > 0 || colOps.length > 0) {
    if (skipped.length > 0) {
      dimOpsBlocked = true;
    } else {
      for (const [addr, snap] of Object.entries(fresh.cells)) {
        const p = parseCell(addr);
        if (snap.input.kind === "empty" && !snap.note) continue;
        if (insertedRowSet.has(p.row) && !cellByKey.has(`${p.row}:${p.col}`)) {
          skipped.push(`inserted row ${p.row + 1} gained new content in ${addr} since the send`);
          dimOpsBlocked = true;
        }
        if (insertedColSet.has(p.col) && !cellByKey.has(`${p.row}:${p.col}`)) {
          skipped.push(`inserted column ${indexToCol(p.col)} gained new content in ${addr} since the send`);
          dimOpsBlocked = true;
        }
      }
    }
  }

  let restoredCells = 0;
  for (const cell of safeCells) {
    if (!dimOpsBlocked && (insertedRowSet.has(cell.row) || insertedColSet.has(cell.col))) continue;

    const cellData: Record<string, unknown> = {};
    const fields: string[] = [];

    if (cell.value) {
      cellData.userEnteredValue = toExtendedValue(cell.value.before);
      fields.push("userEnteredValue");
    }
    if (cell.note) {
      cellData.note = cell.note.before ?? "";
      fields.push("note");
    }
    if (cell.format) {
      const { userEnteredFormat, fields: fmtFields } = formatToUpdateCellsPayload(cell.format.before);
      if (fmtFields.length > 0) {
        cellData.userEnteredFormat = userEnteredFormat;
        fields.push(...fmtFields);
      }
    }

    if (fields.length > 0) {
      requests.push({
        updateCells: {
          start: { sheetId: lastSend.sheetId, rowIndex: cell.row, columnIndex: cell.col },
          rows: [{ values: [cellData] }],
          fields: fields.join(","),
        },
      });
      restoredCells++;
    }
  }

  let restoredColOps = 0;
  let restoredRowOps = 0;
  if (!dimOpsBlocked) {
    // Undo columns first (reverse of push order: rows -> cols -> cells), then rows.
    for (const co of [...colOps].reverse()) {
      if (co.kind === "insertCols") {
        requests.push({
          deleteDimension: {
            range: { sheetId: lastSend.sheetId, dimension: "COLUMNS", startIndex: co.startIndex, endIndex: co.startIndex + co.count },
          },
        });
        restoredColOps++;
      } else if (co.kind === "deleteCols") {
        requests.push({
          insertDimension: {
            range: { sheetId: lastSend.sheetId, dimension: "COLUMNS", startIndex: co.startIndex, endIndex: co.startIndex + co.count },
            inheritFromBefore: co.startIndex > 0,
          },
        });
        const savedCols = co.deletedCols ?? [];
        for (let cOff = 0; cOff < savedCols.length; cOff++) {
          for (const [rowStr, snap] of Object.entries(savedCols[cOff]!)) {
            const req = restoreSnapshotCellRequest(lastSend.sheetId, Number(rowStr), co.startIndex + cOff, snap);
            if (req) requests.push(req);
          }
        }
        restoredColOps++;
      }
    }

    for (const ro of [...lastSend.rowOps].reverse()) {
      if (ro.kind === "insertRows") {
        requests.push({
          deleteDimension: {
            range: { sheetId: lastSend.sheetId, dimension: "ROWS", startIndex: ro.startIndex, endIndex: ro.startIndex + ro.count },
          },
        });
        restoredRowOps++;
      } else if (ro.kind === "deleteRows") {
        requests.push({
          insertDimension: {
            range: { sheetId: lastSend.sheetId, dimension: "ROWS", startIndex: ro.startIndex, endIndex: ro.startIndex + ro.count },
            inheritFromBefore: ro.startIndex > 0,
          },
        });
        const savedRows = ro.deletedRows ?? [];
        for (let rOff = 0; rOff < savedRows.length; rOff++) {
          for (const [colStr, snap] of Object.entries(savedRows[rOff]!)) {
            const req = restoreSnapshotCellRequest(lastSend.sheetId, ro.startIndex + rOff, Number(colStr), snap);
            if (req) requests.push(req);
          }
        }
        restoredRowOps++;
      }
    }
  }

  return { requests, restoredCells, restoredRowOps, restoredColOps, skipped };
}
