import type { GridRect } from "./a1.ts";

export const DEFAULT_RANGE = "A1:AZ500";

export interface SheetWindow {
  /** Tab title; null means the spreadsheet's first tab. */
  tab: string | null;
  /** A1 range within the tab, e.g. "A1:Z100". */
  range: string;
}

export interface TabMeta {
  sheetId: number;
  title: string;
  rowCount: number;
  columnCount: number;
}

export type CellValue =
  | { kind: "empty" }
  | { kind: "string"; value: string }
  | { kind: "number"; value: number }
  | { kind: "bool"; value: boolean }
  | { kind: "formula"; formula: string };

export interface NumberFormat {
  type: string;
  pattern?: string;
}

export interface CellFormat {
  bold?: boolean;
  italic?: boolean;
  numberFormat?: NumberFormat | null;
  /** Hex colour like "#e8f0fe", or null for default/cleared fill. */
  fill?: string | null;
}

export interface CellDisplayStyle {
  fill?: string;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  fontSize?: number;
  wrap?: "WRAP" | "CLIP" | "OVERFLOW_CELL";
  hAlign?: "LEFT" | "CENTER" | "RIGHT";
  vAlign?: "TOP" | "MIDDLE" | "BOTTOM";
}

export interface CellSnapshot {
  input: CellValue;
  /** Evaluated/formatted text shown in the cell. */
  formatted: string;
  note?: string;
  format?: CellFormat;
  /** Resolved visual styling (including conditional formatting, text colour, alignment, wrapping). */
  display?: CellDisplayStyle;
  /** True when the cell has a dropdown list/range data validation. */
  hasDropdown?: boolean;
}

export interface CommentReply {
  postId: string;
  content: string;
  author: string;
  createTime?: string;
}

export interface CommentThread {
  commentId: string;
  /** Canonical A1 cell address (e.g. "B2") where the comment is pinned, or null if unanchored. */
  cell: string | null;
  content: string;
  author: string;
  status: "OPEN" | "RESOLVED";
  createTime?: string;
  replies: CommentReply[];
}

export interface Snapshot {
  title: string;
  locale: string | null;
  account: string;
  pulledAt: number;
  tabs: TabMeta[];
  sheetId: number;
  tab: string;
  range: GridRect;
  /** Sparse map of canonical A1 addresses (e.g. "B4") in `tab` within `range`. */
  cells: Record<string, CellSnapshot>;
  /** Cell-pinned comment threads on the active tab (Google Sheets v4). */
  comments?: CommentThread[];
  /** Merged cell ranges (0-based GridRects) on the active tab. */
  merges?: GridRect[];
  /** Number of frozen rows at the top of the tab. */
  frozenRows?: number;
  /** Number of frozen columns at the left of the tab. */
  frozenCols?: number;
  /** Column widths in CSS pixels, keyed by 0-based column index. */
  colWidths?: Record<number, number>;
  /** Non-default row heights in CSS pixels, keyed by 0-based row index. */
  rowHeights?: Record<number, number>;
}

export type ChangeAuthor = "agent" | "you";

interface ChangeBase {
  id: string;
  author: ChangeAuthor;
  approved: boolean;
  tab: string;
  problem?: string;
}

export interface SetChange extends ChangeBase {
  kind: "set";
  range: string;
  values: CellValue[][];
  before: Record<string, CellValue>;
}

export interface ClearChange extends ChangeBase {
  kind: "clear";
  range: string;
  before: Record<string, CellValue>;
}

export interface NoteChange extends ChangeBase {
  kind: "note";
  cell: string;
  note: string | null;
  before: string | null;
}

export interface FormatChange extends ChangeBase {
  kind: "format";
  range: string;
  format: CellFormat;
  before: Record<string, CellFormat>;
}

export interface InsertRowsChange extends ChangeBase {
  kind: "insertRows";
  /** 1-based row index where new rows are inserted before. */
  atRow: number;
  count: number;
  /** 1-based anchor row snapshotted in the base sheet for conflict checks, or null if empty. */
  anchorRow: number | null;
  anchorBefore: Record<string, CellValue>;
}

export interface DeleteRowsChange extends ChangeBase {
  kind: "deleteRows";
  /** 1-based inclusive start row to delete. */
  startRow: number;
  count: number;
  /** Non-empty cells in the deleted rows (keyed by A1 address) for conflict checks and visual display. */
  before: Record<string, CellValue>;
  /** Notes in the deleted rows (keyed by A1 address) for conflict checks; one made by an older version has none. */
  notes?: Record<string, string>;
}

export interface InsertColsChange extends ChangeBase {
  kind: "insertCols";
  /** Column letter where new columns are inserted before, e.g. "B". */
  atCol: string;
  /** 0-based column index matching `atCol`. */
  atColIndex: number;
  count: number;
  /** 0-based base column index snapshotted for conflict checks, or null if empty. */
  anchorCol: number | null;
  anchorBefore: Record<string, CellValue>;
}

export interface DeleteColsChange extends ChangeBase {
  kind: "deleteCols";
  /** Inclusive start column letter to delete, e.g. "B". */
  startCol: string;
  /** 0-based column index matching `startCol`. */
  startColIndex: number;
  count: number;
  /** Non-empty cells in the deleted columns (keyed by A1 address) for conflict checks and visual display. */
  before: Record<string, CellValue>;
  /** Notes in the deleted columns (keyed by A1 address) for conflict checks; one made by an older version has none. */
  notes?: Record<string, string>;
}

export interface CommentChange extends ChangeBase {
  kind: "comment";
  cell: string;
  content: string;
  assignee?: string | null;
}

export interface ReplyChange extends ChangeBase {
  kind: "reply";
  commentId: string;
  content: string;
  cell?: string | null;
}

export interface ResolveCommentChange extends ChangeBase {
  kind: "resolveComment";
  commentId: string;
  resolved: boolean;
  cell?: string | null;
}

export type Change =
  | SetChange
  | ClearChange
  | NoteChange
  | FormatChange
  | InsertRowsChange
  | DeleteRowsChange
  | InsertColsChange
  | DeleteColsChange
  | CommentChange
  | ReplyChange
  | ResolveCommentChange;

export interface SentCellUndo {
  /** 0-based post-send row index in `tab`. */
  row: number;
  /** 0-based column index in `tab`. */
  col: number;
  value?: { before: CellValue; after: CellValue };
  note?: { before: string | null; after: string | null };
  format?: { before: CellFormat; after: CellFormat };
}

export interface SentRowUndo {
  kind: "insertRows" | "deleteRows";
  /** 0-based start row index when the row op ran in the batch. */
  startIndex: number;
  count: number;
  /** Saved cells for each deleted row (col -> snapshot) so undo can re-insert and restore them. */
  deletedRows?: Array<Record<number, CellSnapshot>>;
}

export interface SentColUndo {
  kind: "insertCols" | "deleteCols";
  startIndex: number;
  count: number;
  /** Saved cells for each deleted column (row -> snapshot) so undo can re-insert and restore them. */
  deletedCols?: Array<Record<number, CellSnapshot>>;
}

export interface LastSend {
  sentAt: number;
  sheetId: number;
  tab: string;
  count: number;
  summary: string;
  cells: SentCellUndo[];
  rowOps: SentRowUndo[];
  colOps?: SentColUndo[];
}

export interface GoogleSheet {
  version: 1;
  url: string | null;
  spreadsheetId: string | null;
  /** Local .xlsx file path relative to this .gsheet sidecar's folder, when editing a local workbook. */
  localFile?: string | null;
  window: SheetWindow;
  snapshot: Snapshot | null;
  changes: Change[];
  lastSend?: LastSend | null;
  nextId: number;
}

/** Sidecar .gsheet document for a local .xlsx workbook opened directly with app_open. */
export function sheetDocumentFor(file: string): string | null {
  if (/\.xlsx$/i.test(file)) return file.replace(/\.xlsx$/i, ".gsheet");
  return null;
}

export function newDocument(openedFile?: string): GoogleSheet {
  const localFile = openedFile && /\.xlsx$/i.test(openedFile) ? openedFile : null;
  return {
    version: 1,
    url: null,
    spreadsheetId: null,
    localFile,
    window: { tab: null, range: DEFAULT_RANGE },
    snapshot: null,
    changes: [],
    lastSend: null,
    nextId: 1,
  };
}

export function spreadsheetIdFromUrl(url: string): string | null {
  const trimmed = url.trim();
  const match = /\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/.exec(trimmed);
  if (match) return match[1]!;
  if (/^[a-zA-Z0-9_-]{20,}$/.test(trimmed)) return trimmed;
  return null;
}

export const EMPTY_VALUE: CellValue = { kind: "empty" };

export function cellValuesEqual(a: CellValue, b: CellValue): boolean {
  if (a.kind !== b.kind) return false;
  switch (a.kind) {
    case "empty":
      return true;
    case "string":
      return a.value === (b as { kind: "string"; value: string }).value;
    case "number":
      return Object.is(a.value, (b as { kind: "number"; value: number }).value) || a.value === (b as { kind: "number"; value: number }).value;
    case "bool":
      return a.value === (b as { kind: "bool"; value: boolean }).value;
    case "formula":
      return a.formula === (b as { kind: "formula"; formula: string }).formula;
  }
}

export function numberFormatsEqual(a: NumberFormat | null | undefined, b: NumberFormat | null | undefined): boolean {
  if (!a && !b) return true;
  if (!a || !b) return false;
  return a.type === b.type && (a.pattern ?? "") === (b.pattern ?? "");
}

export function formatCellValue(v: CellValue): string {
  switch (v.kind) {
    case "empty":
      return "";
    case "string":
      return v.value;
    case "number":
      return String(v.value);
    case "bool":
      return v.value ? "TRUE" : "FALSE";
    case "formula":
      return v.formula;
  }
}

export function rawToCellValue(raw: unknown): CellValue {
  if (raw === null || raw === undefined || raw === "") return EMPTY_VALUE;
  if (typeof raw === "number") {
    if (!Number.isFinite(raw)) throw new Error(`Cell number must be finite, got ${raw}.`);
    return { kind: "number", value: raw };
  }
  if (typeof raw === "boolean") return { kind: "bool", value: raw };
  if (typeof raw === "string") {
    if (raw.startsWith("=")) return { kind: "formula", formula: raw };
    return { kind: "string", value: raw };
  }
  throw new Error(`Cell value must be a string, number, boolean, or null (got ${typeof raw}).`);
}

/** Parses text a user typed into a cell in the UI, matching spreadsheet conventions. */
export function parseUserInput(raw: string): CellValue {
  if (raw === "") return EMPTY_VALUE;
  if (raw.startsWith("=")) return { kind: "formula", formula: raw };
  if (raw.startsWith("'")) return { kind: "string", value: raw.slice(1) };
  if (/^(true|false)$/i.test(raw.trim())) return { kind: "bool", value: raw.trim().toLowerCase() === "true" };
  if (/^[+-]?(\d+(\.\d+)?|\.\d+)$/.test(raw.trim())) {
    const n = Number(raw.trim());
    if (Number.isFinite(n)) return { kind: "number", value: n };
  }
  return { kind: "string", value: raw };
}

export function normalizeHexColor(color: string): string {
  const trimmed = color.trim().toLowerCase();
  const short = /^#([0-9a-f]{3})$/.exec(trimmed);
  if (short) {
    const [r, g, b] = short[1]!.split("");
    return `#${r}${r}${g}${g}${b}${b}`;
  }
  if (/^#[0-9a-f]{6}$/.test(trimmed)) return trimmed;
  throw new Error(`Fill colour must be a hex colour like "#e8f0fe" (got "${color}").`);
}
