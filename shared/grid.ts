import { formatCell, indexToCol, parseA1Range, parseCell, rectCells, rectContains, type GridRect } from "./a1.ts";
import {
  EMPTY_VALUE,
  cellValuesEqual,
  formatCellValue,
  type CellDisplayStyle,
  type CellFormat,
  type CellSnapshot,
  type CellValue,
  type Change,
  type CommentChange,
  type CommentThread,
  type DeleteColsChange,
  type DeleteRowsChange,
  type FormatChange,
  type GoogleSheet,
  type InsertColsChange,
  type InsertRowsChange,
  type NoteChange,
  type Snapshot,
} from "./document.ts";

export type RowOrigin =
  | { kind: "base"; baseRow: number }
  | { kind: "inserted"; byChangeId: string; offset: number };

export type ColOrigin =
  | { kind: "base"; baseCol: number }
  | { kind: "inserted"; byChangeId: string; offset: number };

export interface DisplayRow {
  /** 0-based active virtual row index, or null for a pending deleted row. */
  virtualRow: number | null;
  origin: RowOrigin;
  /** Change id if this row is pending deletion. */
  deletedBy: string | null;
  /** Change id if this row is pending insertion. */
  insertedBy: string | null;
  /** Non-empty values for deleted rows (keyed by base 0-based column index). */
  deletedValues?: Record<number, CellValue>;
}

export interface DisplayCol {
  /** 0-based active virtual column index, or null for a pending deleted column. */
  virtualCol: number | null;
  origin: ColOrigin;
  /** Change id if this column is pending deletion. */
  deletedBy: string | null;
  /** Change id if this column is pending insertion. */
  insertedBy: string | null;
  /** Non-empty values for deleted columns (keyed by base 0-based row index). */
  deletedValues?: Record<number, CellValue>;
}

export interface CellOverlay {
  /** Base snapshot cell (from Google Sheets before pending changes). */
  base: CellSnapshot | null;
  /** Effective value after applying all pending set/clear changes. */
  value: CellValue;
  /** Formatted text to display for the effective value. */
  formatted: string;
  /** Effective note after pending note changes. */
  note: string | null;
  /** Effective format after pending format changes. */
  format: CellFormat;
  /** Resolved visual styling (effectiveFormat + pending format overlays). */
  display: CellDisplayStyle;
  /** True when the cell has a dropdown list/range data validation. */
  hasDropdown: boolean;
  /** Pending value/clear change touching this cell, if any (most recent). */
  valueChange: Change | null;
  /** Original value before the pending value change, when changed. */
  beforeValue: CellValue | null;
  /** Pending note change touching this cell, if any. */
  noteChange: NoteChange | null;
  /** Pending format change touching this cell, if any. */
  formatChange: FormatChange | null;
  /** Open comment threads pinned to this cell. */
  comments: CommentThread[];
  /** Pending new comment pinned to this cell, if any. */
  commentChange: CommentChange | null;
}

export interface ProjectedGrid {
  /** Active (non-deleted) rows in 0-based virtual order. */
  activeRows: RowOrigin[];
  /** Rows for rendering in the UI, interleaving pending deleted rows. */
  displayRows: DisplayRow[];
  /** For each insertRows change id, the base/inserted row origin it was inserted before (or null). */
  insertAnchors: Map<string, { beforeOrigin: RowOrigin | null; count: number }>;
  /** For each deleteRows change id, the exact base rows being deleted. */
  deleteTargets: Map<string, number[]>;
  /** Active (non-deleted) columns in 0-based virtual order. */
  activeCols: ColOrigin[];
  /** Columns for rendering in the UI, interleaving pending deleted columns. */
  displayCols: DisplayCol[];
  /** For each insertCols change id, the col origin it was inserted before (or null). */
  insertColAnchors: Map<string, { beforeOrigin: ColOrigin | null; count: number }>;
  /** For each deleteCols change id, the exact base columns being deleted. */
  deleteColTargets: Map<string, number[]>;
  /** Total columns to display (at least the window width). */
  colCount: number;
  startCol: number;
  startRow: number;
}

export function rowOriginKey(origin: RowOrigin): string {
  return origin.kind === "base" ? `b:${origin.baseRow}` : `i:${origin.byChangeId}:${origin.offset}`;
}

export function colOriginKey(origin: ColOrigin): string {
  return origin.kind === "base" ? `b:${origin.baseCol}` : `i:${origin.byChangeId}:${origin.offset}`;
}

export function baseCellAt(snapshot: Snapshot, baseRow: number, baseCol: number): CellSnapshot | null {
  return snapshot.cells[formatCell(baseRow, baseCol)] ?? null;
}

/** What rows or columns hold, as a change that deletes them or inserts beside them remembers it. */
function contentWhere(snapshot: Snapshot, holds: (place: { row: number; col: number }) => boolean): { before: Record<string, CellValue>; notes: Record<string, string> } {
  const cells = Object.entries(snapshot.cells).filter(([address]) => holds(parseCell(address)));
  return {
    before: Object.fromEntries(cells.flatMap(([address, { input }]) => (input.kind === "empty" ? [] : [[address, input]]))),
    notes: Object.fromEntries(cells.flatMap(([address, { note }]) => (note ? [[address, note]] : []))),
  };
}

export const contentOfRows = (snapshot: Snapshot, baseRows: number[]) => contentWhere(snapshot, ({ row }) => baseRows.includes(row));
export const contentOfCols = (snapshot: Snapshot, baseCols: number[]) => contentWhere(snapshot, ({ col }) => baseCols.includes(col));

/** A cell's format in the attributes a change of its format asks for. */
export const formatOf = (cell: CellFormat, asked: CellFormat): CellFormat => ({
  ...(asked.bold !== undefined && { bold: Boolean(cell.bold) }),
  ...(asked.italic !== undefined && { italic: Boolean(cell.italic) }),
  ...(asked.numberFormat !== undefined && { numberFormat: cell.numberFormat ?? null }),
  ...(asked.fill !== undefined && { fill: cell.fill ?? null }),
});

function initialBounds(snapshot: Snapshot, changes: Change[]): { rowCount: number; colCount: number } {
  let maxRow = Math.max(snapshot.range.endRow, 20);
  let maxCol = Math.max(snapshot.range.endCol, 12);
  const onThisTab = changes.filter(({ tab }) => tab === snapshot.tab);
  // A change is placed on the rows and columns left by the pending deletions, so it can lie that much further down or right.
  const deletedRows = onThisTab.reduce((count, c) => count + (c.kind === "deleteRows" ? c.count : 0), 0);
  const deletedCols = onThisTab.reduce((count, c) => count + (c.kind === "deleteCols" ? c.count : 0), 0);
  const reach = (endRow: number, endCol: number) => {
    maxRow = Math.max(maxRow, endRow + deletedRows);
    maxCol = Math.max(maxCol, endCol + deletedCols);
  };
  for (const c of onThisTab) {
    if (c.kind === "insertRows") reach(c.atRow + c.count + 5, 0);
    else if (c.kind === "deleteRows") reach(c.startRow + c.count + 5, 0);
    else if (c.kind === "insertCols") reach(0, c.atColIndex + c.count + 5);
    else if (c.kind === "deleteCols") reach(0, c.startColIndex + c.count + 5);
    else if (c.kind === "note" || c.kind === "comment") {
      const p = parseCell(c.cell);
      reach(p.row + 2, p.col + 2);
    } else if (c.kind === "reply" || c.kind === "resolveComment") {
      if (c.cell) {
        const p = parseCell(c.cell);
        reach(p.row + 2, p.col + 2);
      }
    } else {
      const r = parseA1Range(c.range);
      reach(r.endRow + 2, r.endCol + 2);
    }
  }
  return { rowCount: maxRow, colCount: maxCol };
}

/**
 * Projects base rows and columns through all pending insert/delete row & column changes on the active tab.
 */
export function projectGrid(snapshot: Snapshot, changes: Change[]): ProjectedGrid {
  const { rowCount: baseRowCount, colCount: baseColCount } = initialBounds(snapshot, changes);

  const activeRows: RowOrigin[] = [];
  for (let r = 0; r < baseRowCount; r++) activeRows.push({ kind: "base", baseRow: r });

  interface WorkDisplayRow {
    origin: RowOrigin;
    deletedBy: string | null;
    insertedBy: string | null;
    deletedValues?: Record<number, CellValue>;
  }
  const workDisplayRows: WorkDisplayRow[] = activeRows.map((origin) => ({
    origin,
    deletedBy: null,
    insertedBy: null,
  }));

  const insertAnchors = new Map<string, { beforeOrigin: RowOrigin | null; count: number }>();
  const deleteTargets = new Map<string, number[]>();

  const findDisplayRowIdx = (activeIdx: number): number => {
    let seen = 0;
    for (let i = 0; i < workDisplayRows.length; i++) {
      if (workDisplayRows[i]!.deletedBy !== null) continue;
      if (seen === activeIdx) return i;
      seen++;
    }
    return workDisplayRows.length;
  };

  const activeCols: ColOrigin[] = [];
  for (let c = 0; c < baseColCount; c++) activeCols.push({ kind: "base", baseCol: c });

  interface WorkDisplayCol {
    origin: ColOrigin;
    deletedBy: string | null;
    insertedBy: string | null;
    deletedValues?: Record<number, CellValue>;
  }
  const workDisplayCols: WorkDisplayCol[] = activeCols.map((origin) => ({
    origin,
    deletedBy: null,
    insertedBy: null,
  }));

  const insertColAnchors = new Map<string, { beforeOrigin: ColOrigin | null; count: number }>();
  const deleteColTargets = new Map<string, number[]>();

  const findDisplayColIdx = (activeIdx: number): number => {
    let seen = 0;
    for (let i = 0; i < workDisplayCols.length; i++) {
      if (workDisplayCols[i]!.deletedBy !== null) continue;
      if (seen === activeIdx) return i;
      seen++;
    }
    return workDisplayCols.length;
  };

  for (const c of changes) {
    if (c.tab !== snapshot.tab) continue;
    if (c.kind === "insertRows") {
      const idx = Math.max(0, Math.min(c.atRow - 1, activeRows.length));
      const beforeOrigin = idx < activeRows.length ? activeRows[idx]! : null;
      insertAnchors.set(c.id, { beforeOrigin, count: c.count });
      const inserted: RowOrigin[] = [];
      for (let k = 0; k < c.count; k++) inserted.push({ kind: "inserted", byChangeId: c.id, offset: k });
      activeRows.splice(idx, 0, ...inserted);
      const dispIdx = findDisplayRowIdx(idx);
      workDisplayRows.splice(
        dispIdx,
        0,
        ...inserted.map((origin) => ({ origin, deletedBy: null, insertedBy: c.id })),
      );
    } else if (c.kind === "deleteRows") {
      const idx = c.startRow - 1;
      const removed = activeRows.splice(idx, c.count);
      const baseRows: number[] = [];
      for (const r of removed) {
        if (r.kind === "base") baseRows.push(r.baseRow);
      }
      deleteTargets.set(c.id, baseRows);
      let seen = 0;
      let marked = 0;
      for (let i = 0; i < workDisplayRows.length && marked < c.count; i++) {
        if (workDisplayRows[i]!.deletedBy !== null) continue;
        if (seen >= idx) {
          workDisplayRows[i]!.deletedBy = c.id;
          const rowVals: Record<number, CellValue> = {};
          const origin = workDisplayRows[i]!.origin;
          if (origin.kind === "base") {
            for (const [addr, cell] of Object.entries(snapshot.cells)) {
              const coord = parseCell(addr);
              if (coord.row === origin.baseRow && cell.input.kind !== "empty") {
                rowVals[coord.col] = cell.input;
              }
            }
          }
          workDisplayRows[i]!.deletedValues = rowVals;
          marked++;
        }
        seen++;
      }
    } else if (c.kind === "insertCols") {
      const idx = Math.max(0, Math.min(c.atColIndex, activeCols.length));
      const beforeOrigin = idx < activeCols.length ? activeCols[idx]! : null;
      insertColAnchors.set(c.id, { beforeOrigin, count: c.count });
      const inserted: ColOrigin[] = [];
      for (let k = 0; k < c.count; k++) inserted.push({ kind: "inserted", byChangeId: c.id, offset: k });
      activeCols.splice(idx, 0, ...inserted);
      const dispIdx = findDisplayColIdx(idx);
      workDisplayCols.splice(
        dispIdx,
        0,
        ...inserted.map((origin) => ({ origin, deletedBy: null, insertedBy: c.id })),
      );
    } else if (c.kind === "deleteCols") {
      const idx = c.startColIndex;
      const removed = activeCols.splice(idx, c.count);
      const baseCols: number[] = [];
      for (const col of removed) {
        if (col.kind === "base") baseCols.push(col.baseCol);
      }
      deleteColTargets.set(c.id, baseCols);
      let seen = 0;
      let marked = 0;
      for (let i = 0; i < workDisplayCols.length && marked < c.count; i++) {
        if (workDisplayCols[i]!.deletedBy !== null) continue;
        if (seen >= idx) {
          workDisplayCols[i]!.deletedBy = c.id;
          const colVals: Record<number, CellValue> = {};
          const origin = workDisplayCols[i]!.origin;
          if (origin.kind === "base") {
            for (const [addr, cell] of Object.entries(snapshot.cells)) {
              const coord = parseCell(addr);
              if (coord.col === origin.baseCol && cell.input.kind !== "empty") {
                colVals[coord.row] = cell.input;
              }
            }
          }
          workDisplayCols[i]!.deletedValues = colVals;
          marked++;
        }
        seen++;
      }
    }
  }

  let activeRowCounter = 0;
  const displayRows: DisplayRow[] = workDisplayRows.map((row) => ({
    virtualRow: row.deletedBy === null ? activeRowCounter++ : null,
    origin: row.origin,
    deletedBy: row.deletedBy,
    insertedBy: row.insertedBy,
    deletedValues: row.deletedValues,
  }));

  let activeColCounter = 0;
  const displayCols: DisplayCol[] = workDisplayCols.map((col) => ({
    virtualCol: col.deletedBy === null ? activeColCounter++ : null,
    origin: col.origin,
    deletedBy: col.deletedBy,
    insertedBy: col.insertedBy,
    deletedValues: col.deletedValues,
  }));

  const colCount = Math.max(snapshot.range.endCol - snapshot.range.startCol, 8);
  return {
    activeRows,
    displayRows,
    insertAnchors,
    deleteTargets,
    activeCols,
    displayCols,
    insertColAnchors,
    deleteColTargets,
    colCount,
    startCol: snapshot.range.startCol,
    startRow: snapshot.range.startRow,
  };
}

const baseRowsOf = (grid: ProjectedGrid) => grid.activeRows.map((row) => (row.kind === "base" ? row.baseRow : null));
const baseColsOf = (grid: ProjectedGrid) => grid.activeCols.map((col) => (col.kind === "base" ? col.baseCol : null));

/** The base rows or columns under the active ones of a span, or null when all of them are inserted. */
function baseSpanOf(bases: Array<number | null>, start: number, end: number): { start: number; end: number } | null {
  const lastActive = bases.length - 1;
  const pastTheGrid = (index: number) => (bases[lastActive] ?? lastActive) + index - lastActive;
  const first = start > lastActive ? pastTheGrid(start) : bases.slice(start, end).find((base) => base !== null);
  const last = end - 1 > lastActive ? pastTheGrid(end - 1) : bases.slice(start, end).findLast((base) => base !== null);
  return first == null || last == null ? null : { start: first, end: last + 1 };
}

/** The cells of the sheet as it was read that lie under an area of the grid, or null when they are all newly inserted. */
export function baseAreaOf(grid: ProjectedGrid, area: GridRect): GridRect | null {
  const rows = baseSpanOf(baseRowsOf(grid), area.startRow, area.endRow);
  const cols = baseSpanOf(baseColsOf(grid), area.startCol, area.endCol);
  return rows && cols ? { startRow: rows.start, endRow: rows.end, startCol: cols.start, endCol: cols.end } : null;
}

/** Computes the effective cell state and pending diff overlay for one active virtual cell (0-based). */
export function cellOverlayAt(
  snapshot: Snapshot,
  grid: ProjectedGrid,
  changes: Change[],
  virtualRow: number,
  virtualCol: number,
): CellOverlay {
  const rowOrigin = grid.activeRows[virtualRow];
  const colOrigin = grid.activeCols[virtualCol];
  const base =
    rowOrigin?.kind === "base" && colOrigin?.kind === "base"
      ? baseCellAt(snapshot, rowOrigin.baseRow, colOrigin.baseCol)
      : null;

  let value: CellValue = base?.input ?? EMPTY_VALUE;
  let formatted = base?.formatted ?? "";
  let note: string | null = base?.note ?? null;
  let format: CellFormat = base?.format ? { ...base.format } : {};
  let display: CellDisplayStyle = base?.display ? { ...base.display } : {};
  const hasDropdown = Boolean(base?.hasDropdown);
  let valueChange: Change | null = null;
  let beforeValue: CellValue | null = null;
  let noteChange: NoteChange | null = null;
  let formatChange: FormatChange | null = null;
  let commentChange: CommentChange | null = null;

  const baseAddr =
    rowOrigin?.kind === "base" && colOrigin?.kind === "base" ? formatCell(rowOrigin.baseRow, colOrigin.baseCol) : null;
  const comments = baseAddr
    ? (snapshot.comments ?? []).filter((t) => t.status === "OPEN" && t.cell === baseAddr)
    : [];

  const addr = formatCell(virtualRow, virtualCol);
  for (const c of changes) {
    if (c.tab !== snapshot.tab) continue;
    if (c.kind === "set") {
      const rect = parseA1Range(c.range);
      if (virtualRow >= rect.startRow && virtualRow < rect.endRow && virtualCol >= rect.startCol && virtualCol < rect.endCol) {
        const next = c.values[virtualRow - rect.startRow]?.[virtualCol - rect.startCol] ?? EMPTY_VALUE;
        if (!cellValuesEqual(value, next)) {
          if (!valueChange) beforeValue = value;
          value = next;
          formatted = formatCellValue(next);
          valueChange = c;
        }
      }
    } else if (c.kind === "clear") {
      const rect = parseA1Range(c.range);
      if (virtualRow >= rect.startRow && virtualRow < rect.endRow && virtualCol >= rect.startCol && virtualCol < rect.endCol) {
        if (value.kind !== "empty") {
          if (!valueChange) beforeValue = value;
          value = EMPTY_VALUE;
          formatted = "";
          valueChange = c;
        }
      }
    } else if (c.kind === "note") {
      if (c.cell === addr) {
        note = c.note;
        noteChange = c;
      }
    } else if (c.kind === "comment") {
      if (c.cell === addr) commentChange = c;
    } else if (c.kind === "format") {
      const rect = parseA1Range(c.range);
      if (virtualRow >= rect.startRow && virtualRow < rect.endRow && virtualCol >= rect.startCol && virtualCol < rect.endCol) {
        format = mergeFormat(format, c.format);
        display = mergeDisplayWithFormat(display, c.format);
        formatChange = c;
      }
    }
  }

  return { base, value, formatted, note, format, display, hasDropdown, valueChange, beforeValue, noteChange, formatChange, comments, commentChange };
}

function mergeDisplayWithFormat(base: CellDisplayStyle, patch: CellFormat): CellDisplayStyle {
  const out: CellDisplayStyle = { ...base };
  if (patch.bold !== undefined) out.bold = patch.bold;
  if (patch.italic !== undefined) out.italic = patch.italic;
  if (patch.fill !== undefined) {
    if (patch.fill === null) delete out.fill;
    else out.fill = patch.fill;
  }
  return out;
}

export function mergeFormat(base: CellFormat, patch: CellFormat): CellFormat {
  const out: CellFormat = { ...base };
  if (patch.bold !== undefined) out.bold = patch.bold;
  if (patch.italic !== undefined) out.italic = patch.italic;
  if (patch.numberFormat !== undefined) out.numberFormat = patch.numberFormat;
  if (patch.fill !== undefined) out.fill = patch.fill;
  return out;
}

/** Collects all active virtual cells touched by a pending change, for UI selection and highlighting. */
export function changeTouchedAddresses(change: Change, sheet: GoogleSheet): string[] {
  switch (change.kind) {
    case "set": {
      const rect = parseA1Range(change.range);
      const changed: string[] = [];
      for (let r = rect.startRow; r < rect.endRow; r++) {
        for (let c = rect.startCol; c < rect.endCol; c++) {
          const addr = formatCell(r, c);
          const before = change.before[addr] ?? EMPTY_VALUE;
          const after = change.values[r - rect.startRow]?.[c - rect.startCol] ?? EMPTY_VALUE;
          if (!cellValuesEqual(before, after)) changed.push(addr);
        }
      }
      return changed.length > 0 ? changed : rectCells(rect).map((c) => c.address);
    }
    case "clear": {
      const rect = parseA1Range(change.range);
      const changed = rectCells(rect)
        .filter(({ address }) => (change.before[address] ?? EMPTY_VALUE).kind !== "empty")
        .map((c) => c.address);
      return changed.length > 0 ? changed : rectCells(rect).map((c) => c.address);
    }
    case "format":
      return rectCells(parseA1Range(change.range)).map((c) => c.address);
    case "note":
    case "comment":
      return [change.cell];
    case "reply":
    case "resolveComment":
      return change.cell ? [change.cell] : [];
    case "insertRows": {
      const startCol = sheet.snapshot?.range.startCol ?? 0;
      return [formatCell(change.atRow - 1, startCol)];
    }
    case "deleteRows": {
      const startCol = sheet.snapshot?.range.startCol ?? 0;
      return [formatCell(Math.max(0, change.startRow - 1), startCol)];
    }
    case "insertCols": {
      const startRow = sheet.snapshot?.range.startRow ?? 0;
      return [formatCell(startRow, change.atColIndex)];
    }
    case "deleteCols": {
      const startRow = sheet.snapshot?.range.startRow ?? 0;
      return [formatCell(startRow, Math.max(0, change.startColIndex))];
    }
  }
}

/** The grid is drawn this far around what was read: a range or an edit far down a big sheet would draw every row above it. */
const ROWS_DRAWN_AROUND = 500;
const COLS_DRAWN_AROUND = 60;
const LEAST_ROWS_DRAWN = 16;
const LEAST_COLS_DRAWN = 8;

/** The drawn part of the active rows or columns, from the first one when what was read starts near it. */
function drawnSpan(bases: Array<number | null>, read: { start: number; end: number }, wantedEnd: number, around: number, least: number): { start: number; end: number } {
  const firstRead = Math.max(0, bases.findIndex((base) => base !== null && base >= read.start));
  const pastRead = bases.findLastIndex((base) => base !== null && base < read.end) + 1;
  const start = firstRead > around ? firstRead : 0;
  const leastEnd = start === 0 ? 0 : start + least;
  return { start, end: Math.min(Math.max(wantedEnd, leastEnd), bases.length, Math.max(firstRead, pastRead) + around) };
}

/** Where the last row or column up to a base one is now, with the pending inserts and deletes before it. */
const lastActiveUpTo = (bases: Array<number | null>, base: number): number => Math.max(0, bases.findLastIndex((at) => at !== null && at <= base));

/** The bounds of what the grid draws: what was read and the pending changes near it, from A1 on when that is near too. */
export function visibleGridBounds(snapshot: Snapshot, grid: ProjectedGrid, changes: Change[]): GridRect {
  let maxRow = Math.max(snapshot.range.endRow - 1, 0);
  let maxCol = Math.max(snapshot.range.endCol - 1, 0);

  let dataMaxRow = 0;
  let dataMaxCol = 0;
  for (const addr of Object.keys(snapshot.cells)) {
    const c = parseCell(addr);
    dataMaxRow = Math.max(dataMaxRow, c.row);
    dataMaxCol = Math.max(dataMaxCol, c.col);
  }
  const baseRows = baseRowsOf(grid);
  const baseCols = baseColsOf(grid);
  dataMaxRow = lastActiveUpTo(baseRows, dataMaxRow);
  dataMaxCol = lastActiveUpTo(baseCols, dataMaxCol);
  for (const c of changes) {
    if (c.tab !== snapshot.tab) continue;
    if (c.kind === "set" || c.kind === "clear" || c.kind === "format") {
      const r = parseA1Range(c.range);
      dataMaxRow = Math.max(dataMaxRow, r.endRow - 1);
      dataMaxCol = Math.max(dataMaxCol, r.endCol - 1);
    } else if (c.kind === "note" || c.kind === "comment") {
      const p = parseCell(c.cell);
      dataMaxRow = Math.max(dataMaxRow, p.row);
      dataMaxCol = Math.max(dataMaxCol, p.col);
    } else if (c.kind === "insertRows") {
      dataMaxRow = Math.max(dataMaxRow, c.atRow + c.count - 1);
    } else if (c.kind === "deleteRows") {
      dataMaxRow = Math.max(dataMaxRow, c.startRow + c.count - 1);
    } else if (c.kind === "insertCols") {
      dataMaxCol = Math.max(dataMaxCol, c.atColIndex + c.count);
    } else if (c.kind === "deleteCols") {
      dataMaxCol = Math.max(dataMaxCol, c.startColIndex + c.count);
    }
  }

  const insertedRows = changes
    .filter((c): c is InsertRowsChange => c.tab === snapshot.tab && c.kind === "insertRows")
    .reduce((sum, c) => sum + c.count, 0);
  const insertedCols = changes
    .filter((c): c is InsertColsChange => c.tab === snapshot.tab && c.kind === "insertCols")
    .reduce((sum, c) => sum + c.count, 0);

  // Anchor at A1 (0, 0) so narrowing a window (e.g. Z2:Z14) never hides columns A..Y or pending edits elsewhere on the tab.
  const endRow = Math.min(
    Math.max(dataMaxRow + 6, LEAST_ROWS_DRAWN),
    Math.max(maxRow + 1 + insertedRows, dataMaxRow + 6),
  );
  const endCol = Math.min(
    Math.max(dataMaxCol + 4, LEAST_COLS_DRAWN),
    Math.max(maxCol + 1 + insertedCols, dataMaxCol + 4),
  );

  const rows = drawnSpan(baseRows, { start: snapshot.range.startRow, end: snapshot.range.endRow }, endRow, ROWS_DRAWN_AROUND, LEAST_ROWS_DRAWN);
  const cols = drawnSpan(baseCols, { start: snapshot.range.startCol, end: snapshot.range.endCol }, endCol, COLS_DRAWN_AROUND, LEAST_COLS_DRAWN);
  return { startRow: rows.start, endRow: rows.end, startCol: cols.start, endCol: cols.end };
}

/** The base cells the drawn grid covers, those of rows and columns deleted at its start and among it too. */
export function drawnBaseArea(snapshot: Snapshot, grid: ProjectedGrid, bounds: GridRect): GridRect {
  const area = baseAreaOf(grid, bounds) ?? snapshot.range;
  return {
    ...area,
    startRow: bounds.startRow === 0 ? 0 : Math.min(area.startRow, snapshot.range.startRow),
    startCol: bounds.startCol === 0 ? 0 : Math.min(area.startCol, snapshot.range.startCol),
  };
}

export const isDrawn = (bounds: GridRect, address: string): boolean => rectContains(bounds, parseA1Range(address));

export function changeSummary(change: Change): string {
  switch (change.kind) {
    case "set": {
      const rect = parseA1Range(change.range);
      if (rect.endRow - rect.startRow === 1 && rect.endCol - rect.startCol === 1) {
        const val = formatCellValue(change.values[0]?.[0] ?? EMPTY_VALUE);
        return `Set ${change.range} to ${val === "" ? "(empty)" : val}`;
      }
      return `Set ${change.range} (${rect.endRow - rect.startRow}×${rect.endCol - rect.startCol})`;
    }
    case "clear":
      return `Clear ${change.range}`;
    case "note":
      return change.note ? `Note on ${change.cell}` : `Remove note on ${change.cell}`;
    case "format": {
      const parts: string[] = [];
      if (change.format.bold !== undefined) parts.push(change.format.bold ? "bold" : "unbold");
      if (change.format.italic !== undefined) parts.push(change.format.italic ? "italic" : "unitalic");
      if (change.format.numberFormat !== undefined) {
        parts.push(change.format.numberFormat ? `format ${change.format.numberFormat.pattern ?? change.format.numberFormat.type}` : "clear number format");
      }
      if (change.format.fill !== undefined) parts.push(change.format.fill ? `fill ${change.format.fill}` : "clear fill");
      return `Format ${change.range}: ${parts.join(", ")}`;
    }
    case "insertRows":
      return `Insert ${change.count === 1 ? "1 row" : `${change.count} rows`} at row ${change.atRow}`;
    case "deleteRows":
      return `Delete ${change.count === 1 ? `row ${change.startRow}` : `rows ${change.startRow}–${change.startRow + change.count - 1}`}`;
    case "insertCols":
      return `Insert ${change.count === 1 ? "1 column" : `${change.count} columns`} at column ${change.atCol}`;
    case "deleteCols":
      return `Delete ${
        change.count === 1
          ? `column ${change.startCol}`
          : `columns ${change.startCol}–${indexToCol(change.startColIndex + change.count - 1)}`
      }`;
    case "comment":
      return `Comment on ${change.cell}`;
    case "reply":
      return `Reply to comment${change.cell ? ` on ${change.cell}` : ""}`;
    case "resolveComment":
      return `${change.resolved ? "Resolve" : "Reopen"} comment${change.cell ? ` on ${change.cell}` : ""}`;
  }
}

export function isRowChange(change: Change): change is InsertRowsChange | DeleteRowsChange {
  return change.kind === "insertRows" || change.kind === "deleteRows";
}

export function isColChange(change: Change): change is InsertColsChange | DeleteColsChange {
  return change.kind === "insertCols" || change.kind === "deleteCols";
}
