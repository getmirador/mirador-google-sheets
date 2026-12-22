import type { AppAuthor } from "../mirador/api.ts";
import {
  colToIndex,
  formatCell,
  formatRect,
  indexToCol,
  parseA1Range,
  parseCell,
  rectCells,
  rectCols,
  rectContains,
  rectRows,
  shiftRectCols,
  shiftRectRows,
  type GridRect,
} from "./a1.ts";
import {
  DEFAULT_RANGE,
  EMPTY_VALUE,
  cellValuesEqual,
  newDocument,
  normalizeHexColor,
  numberFormatsEqual,
  rawToCellValue,
  spreadsheetIdFromUrl,
  type CellFormat,
  type CellValue,
  type Change,
  type ChangeAuthor,
  type ClearChange,
  type CommentChange,
  type DeleteColsChange,
  type DeleteRowsChange,
  type FormatChange,
  type GoogleSheet,
  type InsertColsChange,
  type InsertRowsChange,
  type NoteChange,
  type NumberFormat,
  type ReplyChange,
  type ResolveCommentChange,
  type SetChange,
  type Snapshot,
} from "./document.ts";
import { baseCellAt, cellOverlayAt, changeSummary, changeTouchedAddresses, colOriginKey, projectGrid, rowOriginKey } from "./grid.ts";

export function parseDocument(text: string): GoogleSheet {
  const trimmed = text.trim();
  if (!trimmed) return newDocument();
  let parsed: unknown;
  try {
    parsed = JSON.parse(trimmed);
  } catch (error) {
    throw new Error(`Invalid .gsheet JSON: ${(error as Error).message}`);
  }
  if (!parsed || typeof parsed !== "object") throw new Error("A .gsheet file must hold a JSON object.");
  const obj = parsed as Partial<GoogleSheet>;
  const doc = newDocument();
  if (typeof obj.url === "string" && obj.url.trim()) {
    doc.url = obj.url.trim();
    doc.spreadsheetId = typeof obj.spreadsheetId === "string" ? obj.spreadsheetId : spreadsheetIdFromUrl(doc.url);
  } else if (typeof obj.spreadsheetId === "string" && obj.spreadsheetId.trim()) {
    doc.spreadsheetId = obj.spreadsheetId.trim();
  }
  if (typeof obj.localFile === "string" && obj.localFile.trim()) {
    doc.localFile = obj.localFile.trim();
  }
  if (obj.window && typeof obj.window === "object") {
    doc.window = {
      tab: typeof obj.window.tab === "string" && obj.window.tab.trim() ? obj.window.tab.trim() : null,
      range: typeof obj.window.range === "string" && obj.window.range.trim() ? formatRect(parseA1Range(obj.window.range)) : DEFAULT_RANGE,
    };
  }
  if (obj.snapshot && typeof obj.snapshot === "object") doc.snapshot = obj.snapshot;
  if (Array.isArray(obj.changes)) doc.changes = obj.changes;
  if (obj.lastSend && typeof obj.lastSend === "object") doc.lastSend = obj.lastSend;
  if (typeof obj.nextId === "number" && Number.isInteger(obj.nextId) && obj.nextId >= 1) doc.nextId = obj.nextId;
  return doc;
}

function asChangeAuthor(author: AppAuthor): ChangeAuthor {
  return author.kind === "you" ? "you" : "agent";
}

function requireSnapshot(doc: GoogleSheet): Snapshot {
  if (!doc.snapshot) {
    throw new Error('The sheet has not been read yet: run the "pull" task first.');
  }
  return doc.snapshot;
}

function requireUser(author: AppAuthor, action: string) {
  if (author.kind !== "you") {
    throw new Error(`Only the user can ${action}; the agent cannot approve changes.`);
  }
}

/** What only the user may set going puts whole documents in place, their approvals included. */
function requireUsersTask(author: AppAuthor, action: string) {
  if (author.kind !== "you") throw new Error(`Only the user can ${action}.`);
}

/** Linking another sheet lets go of the pending changes, which the agent may do with its own ones only. */
function leavesChanges(doc: GoogleSheet, author: AppAuthor): Change[] {
  const theUsers = doc.changes.find((change) => change.author === "you");
  if (theUsers && author.kind !== "you") throw new Error(`Change ${theUsers.id} is the user's own edit; linking another sheet would drop it. Ask the user to send or drop it first.`);
  return [];
}

function parseNumberFormatInput(raw: unknown): NumberFormat | null {
  if (raw === null) return null;
  if (typeof raw === "string") {
    const trimmed = raw.trim();
    if (!trimmed) return null;
    if (trimmed.includes("$") || trimmed.includes("€") || trimmed.includes("£")) return { type: "CURRENCY", pattern: trimmed };
    if (trimmed.includes("%")) return { type: "PERCENT", pattern: trimmed };
    return { type: "NUMBER", pattern: trimmed };
  }
  if (typeof raw === "object" && raw !== null) {
    const obj = raw as { type?: unknown; pattern?: unknown };
    if (typeof obj.type !== "string" || !obj.type.trim()) {
      throw new Error('numberFormat.type must be a non-empty string (e.g. "NUMBER", "CURRENCY", "PERCENT", "DATE", "TEXT").');
    }
    const nf: NumberFormat = { type: obj.type.trim().toUpperCase() };
    if (typeof obj.pattern === "string" && obj.pattern.trim()) nf.pattern = obj.pattern.trim();
    return nf;
  }
  throw new Error('numberFormat must be { type, pattern? }, a format pattern string, or null.');
}

function cellChangeRowSpan(change: Change): { startRow: number; endRow: number } | null {
  switch (change.kind) {
    case "set":
    case "clear":
    case "format": {
      const r = parseA1Range(change.range);
      return { startRow: r.startRow, endRow: r.endRow };
    }
    case "note":
    case "comment": {
      const p = parseCell(change.cell);
      return { startRow: p.row, endRow: p.row + 1 };
    }
    default:
      return null;
  }
}

function shiftCellChangeRows(change: Change, delta: number): Change {
  if (delta === 0) return change;
  switch (change.kind) {
    case "set": {
      const nextRect = shiftRectRows(parseA1Range(change.range), delta);
      const nextBefore: Record<string, CellValue> = {};
      for (const [addr, val] of Object.entries(change.before)) {
        const p = parseCell(addr);
        nextBefore[formatCell(p.row + delta, p.col)] = val;
      }
      return { ...change, range: formatRect(nextRect), before: nextBefore };
    }
    case "clear": {
      const nextRect = shiftRectRows(parseA1Range(change.range), delta);
      const nextBefore: Record<string, CellValue> = {};
      for (const [addr, val] of Object.entries(change.before)) {
        const p = parseCell(addr);
        nextBefore[formatCell(p.row + delta, p.col)] = val;
      }
      return { ...change, range: formatRect(nextRect), before: nextBefore };
    }
    case "format": {
      const nextRect = shiftRectRows(parseA1Range(change.range), delta);
      const nextBefore: Record<string, CellFormat> = {};
      for (const [addr, fmt] of Object.entries(change.before)) {
        const p = parseCell(addr);
        nextBefore[formatCell(p.row + delta, p.col)] = fmt;
      }
      return { ...change, range: formatRect(nextRect), before: nextBefore };
    }
    case "note":
    case "comment": {
      const p = parseCell(change.cell);
      return { ...change, cell: formatCell(p.row + delta, p.col) };
    }
    default:
      return change;
  }
}

/** Re-anchors all existing cell/note/format changes on `tab` when rows are inserted at `atRow0` (0-based). */
function reanchorAfterInsert(changes: Change[], tab: string, atRow0: number, count: number): Change[] {
  return changes.map((c) => {
    if (c.tab !== tab) return c;
    const span = cellChangeRowSpan(c);
    if (!span) return c;
    if (span.startRow >= atRow0) return shiftCellChangeRows(c, count);
    if (span.endRow > atRow0) {
      throw new Error(`Cannot insert rows at row ${atRow0 + 1} because pending change ${c.id} spans across it. Drop ${c.id} first.`);
    }
    return c;
  });
}

/** Re-anchors all existing cell/note/format changes on `tab` when rows `[startRow0, startRow0+count)` are deleted. */
function reanchorAfterDelete(changes: Change[], tab: string, startRow0: number, count: number): Change[] {
  const endRow0 = startRow0 + count;
  return changes.map((c) => {
    if (c.tab !== tab) return c;
    const span = cellChangeRowSpan(c);
    if (!span) return c;
    if (span.startRow >= endRow0) return shiftCellChangeRows(c, -count);
    if (span.endRow > startRow0) {
      throw new Error(`Cannot delete row ${startRow0 + 1} because pending change ${c.id} touches it. Drop ${c.id} first.`);
    }
    return c;
  });
}

function cellChangeColSpan(change: Change): { startCol: number; endCol: number } | null {
  switch (change.kind) {
    case "set":
    case "clear":
    case "format": {
      const r = parseA1Range(change.range);
      return { startCol: r.startCol, endCol: r.endCol };
    }
    case "note":
    case "comment": {
      const p = parseCell(change.cell);
      return { startCol: p.col, endCol: p.col + 1 };
    }
    default:
      return null;
  }
}

function shiftCellChangeCols(change: Change, delta: number): Change {
  if (delta === 0) return change;
  switch (change.kind) {
    case "set": {
      const nextRect = shiftRectCols(parseA1Range(change.range), delta);
      const nextBefore: Record<string, CellValue> = {};
      for (const [addr, val] of Object.entries(change.before)) {
        const p = parseCell(addr);
        nextBefore[formatCell(p.row, p.col + delta)] = val;
      }
      return { ...change, range: formatRect(nextRect), before: nextBefore };
    }
    case "clear": {
      const nextRect = shiftRectCols(parseA1Range(change.range), delta);
      const nextBefore: Record<string, CellValue> = {};
      for (const [addr, val] of Object.entries(change.before)) {
        const p = parseCell(addr);
        nextBefore[formatCell(p.row, p.col + delta)] = val;
      }
      return { ...change, range: formatRect(nextRect), before: nextBefore };
    }
    case "format": {
      const nextRect = shiftRectCols(parseA1Range(change.range), delta);
      const nextBefore: Record<string, CellFormat> = {};
      for (const [addr, fmt] of Object.entries(change.before)) {
        const p = parseCell(addr);
        nextBefore[formatCell(p.row, p.col + delta)] = fmt;
      }
      return { ...change, range: formatRect(nextRect), before: nextBefore };
    }
    case "note":
    case "comment": {
      const p = parseCell(change.cell);
      return { ...change, cell: formatCell(p.row, p.col + delta) };
    }
    default:
      return change;
  }
}

function reanchorAfterInsertCols(changes: Change[], tab: string, atCol0: number, count: number): Change[] {
  return changes.map((c) => {
    if (c.tab !== tab) return c;
    const span = cellChangeColSpan(c);
    if (!span) return c;
    if (span.startCol >= atCol0) return shiftCellChangeCols(c, count);
    if (span.endCol > atCol0) {
      throw new Error(`Cannot insert columns at ${indexToCol(atCol0)} because pending change ${c.id} spans across it. Drop ${c.id} first.`);
    }
    return c;
  });
}

function reanchorAfterDeleteCols(changes: Change[], tab: string, startCol0: number, count: number): Change[] {
  const endCol0 = startCol0 + count;
  return changes.map((c) => {
    if (c.tab !== tab) return c;
    const span = cellChangeColSpan(c);
    if (!span) return c;
    if (span.startCol >= endCol0) return shiftCellChangeCols(c, -count);
    if (span.endCol > startCol0) {
      throw new Error(`Cannot delete column ${indexToCol(startCol0)} because pending change ${c.id} touches it. Drop ${c.id} first.`);
    }
    return c;
  });
}

function collectColValues(snapshot: Snapshot, baseCol: number): Record<string, CellValue> {
  const out: Record<string, CellValue> = {};
  for (const [addr, cell] of Object.entries(snapshot.cells)) {
    const p = parseCell(addr);
    if (p.col === baseCol && cell.input.kind !== "empty") {
      out[addr] = cell.input;
    }
  }
  return out;
}

function parseColSpec(raw: unknown, fieldName: string): { col: string; index: number } {
  if (typeof raw === "number" && Number.isInteger(raw) && raw >= 1) {
    return { col: indexToCol(raw - 1), index: raw - 1 };
  }
  if (typeof raw === "string" && /^[A-Za-z]{1,3}$/.test(raw.trim())) {
    const upper = raw.trim().toUpperCase();
    return { col: upper, index: colToIndex(upper) };
  }
  throw new Error(`${fieldName} must be a column letter like "B" or a 1-based positive integer.`);
}

function collectRowValues(snapshot: Snapshot, baseRow: number): Record<string, CellValue> {
  const out: Record<string, CellValue> = {};
  for (const [addr, cell] of Object.entries(snapshot.cells)) {
    const p = parseCell(addr);
    if (p.row === baseRow && cell.input.kind !== "empty") {
      out[addr] = cell.input;
    }
  }
  return out;
}

/**
 * When dropping a pending insertRows or deleteRows change, re-maps every remaining change's coordinates cleanly
 * using the row-origin mapping before vs after removal.
 */
function dropChangeWithReanchor(doc: GoogleSheet, id: string): GoogleSheet {
  const idx = doc.changes.findIndex((c) => c.id === id);
  if (idx === -1) throw new Error(`No pending change with id "${id}".`);
  const target = doc.changes[idx]!;
  const snapshot = doc.snapshot;

  const isDimChange =
    target.kind === "insertRows" ||
    target.kind === "deleteRows" ||
    target.kind === "insertCols" ||
    target.kind === "deleteCols";
  if (!snapshot || !isDimChange) {
    return { ...doc, changes: doc.changes.filter((c) => c.id !== id) };
  }

  const beforeGrid = projectGrid(snapshot, doc.changes);

  // Also adjust any dimension ops that came AFTER `target` on the same tab.
  const withoutTarget: Change[] = [];
  for (let i = 0; i < doc.changes.length; i++) {
    if (i === idx) continue;
    const c = doc.changes[i]!;
    if (i > idx && c.tab === target.tab) {
      if (target.kind === "insertRows") {
        const insStart = target.atRow;
        const insEnd = target.atRow + target.count;
        if (c.kind === "insertRows" && c.atRow >= insEnd) {
          withoutTarget.push({ ...c, atRow: c.atRow - target.count });
          continue;
        }
        if (c.kind === "insertRows" && c.atRow > insStart) {
          throw new Error(`Drop ${c.id} (inside inserted rows) before dropping ${target.id}.`);
        }
        if (c.kind === "deleteRows" && c.startRow >= insEnd) {
          withoutTarget.push({ ...c, startRow: c.startRow - target.count });
          continue;
        }
        if (c.kind === "deleteRows" && c.startRow + c.count > insStart) {
          throw new Error(`Drop ${c.id} before dropping ${target.id}.`);
        }
      } else if (target.kind === "deleteRows") {
        if (c.kind === "insertRows" && c.atRow > target.startRow) {
          withoutTarget.push({ ...c, atRow: c.atRow + target.count });
          continue;
        }
        if (c.kind === "deleteRows" && c.startRow >= target.startRow) {
          withoutTarget.push({ ...c, startRow: c.startRow + target.count });
          continue;
        }
      } else if (target.kind === "insertCols") {
        const insStart = target.atColIndex;
        const insEnd = target.atColIndex + target.count;
        if (c.kind === "insertCols" && c.atColIndex >= insEnd) {
          const nextIdx = c.atColIndex - target.count;
          withoutTarget.push({ ...c, atColIndex: nextIdx, atCol: indexToCol(nextIdx) });
          continue;
        }
        if (c.kind === "insertCols" && c.atColIndex > insStart) {
          throw new Error(`Drop ${c.id} (inside inserted columns) before dropping ${target.id}.`);
        }
        if (c.kind === "deleteCols" && c.startColIndex >= insEnd) {
          const nextIdx = c.startColIndex - target.count;
          withoutTarget.push({ ...c, startColIndex: nextIdx, startCol: indexToCol(nextIdx) });
          continue;
        }
        if (c.kind === "deleteCols" && c.startColIndex + c.count > insStart) {
          throw new Error(`Drop ${c.id} before dropping ${target.id}.`);
        }
      } else if (target.kind === "deleteCols") {
        if (c.kind === "insertCols" && c.atColIndex > target.startColIndex) {
          const nextIdx = c.atColIndex + target.count;
          withoutTarget.push({ ...c, atColIndex: nextIdx, atCol: indexToCol(nextIdx) });
          continue;
        }
        if (c.kind === "deleteCols" && c.startColIndex >= target.startColIndex) {
          const nextIdx = c.startColIndex + target.count;
          withoutTarget.push({ ...c, startColIndex: nextIdx, startCol: indexToCol(nextIdx) });
          continue;
        }
      }
    }
    withoutTarget.push(c);
  }

  const afterGrid = projectGrid(snapshot, withoutTarget);

  if (target.kind === "insertCols" || target.kind === "deleteCols") {
    const newColByOrigin = new Map<string, number>();
    afterGrid.activeCols.forEach((origin, col) => newColByOrigin.set(colOriginKey(origin), col));

    const remapped = withoutTarget.map((c) => {
      if (c.tab !== target.tab) return c;
      const span = cellChangeColSpan(c);
      if (!span) return c;
      const deltas = new Set<number>();
      for (let col = span.startCol; col < span.endCol; col++) {
        const origin = beforeGrid.activeCols[col];
        if (!origin) continue;
        if (target.kind === "insertCols" && origin.kind === "inserted" && origin.byChangeId === target.id) {
          throw new Error(`Drop pending change ${c.id} inside the inserted columns before dropping ${target.id}.`);
        }
        const nextCol = newColByOrigin.get(colOriginKey(origin));
        if (nextCol === undefined) {
          throw new Error(`Cannot remap pending change ${c.id} after dropping ${target.id}; drop ${c.id} first.`);
        }
        deltas.add(nextCol - col);
      }
      if (deltas.size > 1) {
        throw new Error(`Pending change ${c.id} spans across ${target.id}; drop ${c.id} first.`);
      }
      const delta = [...deltas][0] ?? 0;
      return shiftCellChangeCols(c, delta);
    });
    return { ...doc, changes: remapped };
  }

  const newRowByOrigin = new Map<string, number>();
  afterGrid.activeRows.forEach((origin, row) => newRowByOrigin.set(rowOriginKey(origin), row));

  const remapped = withoutTarget.map((c) => {
    if (c.tab !== target.tab) return c;
    const span = cellChangeRowSpan(c);
    if (!span) return c;
    const deltas = new Set<number>();
    for (let r = span.startRow; r < span.endRow; r++) {
      const origin = beforeGrid.activeRows[r];
      if (!origin) continue;
      if (target.kind === "insertRows" && origin.kind === "inserted" && origin.byChangeId === target.id) {
        throw new Error(`Drop pending change ${c.id} inside the inserted rows before dropping ${target.id}.`);
      }
      const nextRow = newRowByOrigin.get(rowOriginKey(origin));
      if (nextRow === undefined) {
        throw new Error(`Cannot remap pending change ${c.id} after dropping ${target.id}; drop ${c.id} first.`);
      }
      deltas.add(nextRow - r);
    }
    if (deltas.size > 1) {
      throw new Error(`Pending change ${c.id} spans across ${target.id}; drop ${c.id} first.`);
    }
    const delta = [...deltas][0] ?? 0;
    return shiftCellChangeRows(c, delta);
  });

  return { ...doc, changes: remapped };
}

/**
 * Merges a freshly pulled sub-range into an existing snapshot of the same tab so narrowing the agent's window
 * (e.g. Z2:Z14) refreshes those cells without wiping the rest of the sheet from the user's grid. Every cell within a
 * snapshot's range was read, so one that reaches outside takes the old one's place: joined, they would pass the cells
 * between them for empty ones.
 */
function mergeTabSnapshot(prev: Snapshot | null, incoming: Snapshot): Snapshot {
  if (!prev || prev.tab !== incoming.tab || prev.sheetId !== incoming.sheetId || !rectContains(prev.range, incoming.range)) return incoming;
  const r = incoming.range;
  const cells: Snapshot["cells"] = {};
  for (const [addr, cell] of Object.entries(prev.cells)) {
    const p = parseCell(addr);
    const inIncoming = p.row >= r.startRow && p.row < r.endRow && p.col >= r.startCol && p.col < r.endCol;
    if (!inIncoming) cells[addr] = cell;
  }
  Object.assign(cells, incoming.cells);

  const colWidths = { ...(prev.colWidths ?? {}), ...(incoming.colWidths ?? {}) };
  const rowHeights = { ...(prev.rowHeights ?? {}), ...(incoming.rowHeights ?? {}) };

  return {
    ...incoming,
    range: prev.range,
    cells,
    merges: incoming.merges ?? prev.merges,
    frozenRows: incoming.frozenRows ?? prev.frozenRows,
    frozenCols: incoming.frozenCols ?? prev.frozenCols,
    ...(Object.keys(colWidths).length > 0 ? { colWidths } : {}),
    ...(Object.keys(rowHeights).length > 0 ? { rowHeights } : {}),
  };
}

function nextChangeId(doc: GoogleSheet): [string, number] {
  return [`c${doc.nextId}`, doc.nextId + 1];
}

function restoreOp(doc: GoogleSheet) {
  return { op: "restore", document: structuredClone(doc) };
}

export function applyOperation(
  document: GoogleSheet,
  rawOp: unknown,
  author: AppAuthor,
): { document: GoogleSheet; inverse: unknown; summary: string; touched?: string[] } {
  if (!rawOp || typeof rawOp !== "object" || typeof (rawOp as { op?: unknown }).op !== "string") {
    throw new Error('Operation must be an object with an "op" string.');
  }
  const op = rawOp as Record<string, unknown>;
  const inverse = restoreOp(document);

  switch (op.op) {
    case "restore": {
      requireUsersTask(author, "bring back an earlier state");
      const restored = op.document as GoogleSheet;
      if (!restored || typeof restored !== "object") throw new Error("Invalid restore snapshot.");
      return { document: structuredClone(restored), inverse, summary: "Restored previous sheet state" };
    }

    case "link": {
      if (typeof op.file === "string" && op.file.trim()) {
        const localFile = op.file.trim();
        if (!/\.xlsx$/i.test(localFile)) {
          throw new Error(`Local spreadsheet must be an .xlsx file (got "${localFile}").`);
        }
        const tab = op.tab === undefined ? document.window.tab : typeof op.tab === "string" && op.tab.trim() ? op.tab.trim() : null;
        const range =
          op.range === undefined ? document.window.range : typeof op.range === "string" && op.range.trim() ? formatRect(parseA1Range(op.range)) : DEFAULT_RANGE;
        const sameFile = document.localFile === localFile;
        const next: GoogleSheet = {
          ...document,
          url: null,
          spreadsheetId: null,
          localFile,
          window: { tab: sameFile ? tab : op.tab === undefined ? null : tab, range },
          snapshot: sameFile ? document.snapshot : null,
          changes: sameFile ? document.changes : leavesChanges(document, author),
          lastSend: sameFile ? (document.lastSend ?? null) : null,
        };
        return { document: next, inverse, summary: `Linked local workbook ${localFile}` };
      }
      if (typeof op.url !== "string" || !op.url.trim()) {
        throw new Error('link requires a "url" string or a local .xlsx "file" path.');
      }
      const spreadsheetId = spreadsheetIdFromUrl(op.url);
      if (!spreadsheetId) {
        throw new Error(`Could not find a Google Sheets spreadsheet id in "${op.url}".`);
      }
      const url = op.url.trim().startsWith("http")
        ? op.url.trim()
        : `https://docs.google.com/spreadsheets/d/${spreadsheetId}/edit`;
      const tab = op.tab === undefined ? document.window.tab : typeof op.tab === "string" && op.tab.trim() ? op.tab.trim() : null;
      const range =
        op.range === undefined ? document.window.range : typeof op.range === "string" && op.range.trim() ? formatRect(parseA1Range(op.range)) : DEFAULT_RANGE;
      const sameSheet = document.spreadsheetId === spreadsheetId && !document.localFile;
      const next: GoogleSheet = {
        ...document,
        url,
        spreadsheetId,
        localFile: null,
        window: { tab: sameSheet ? tab : op.tab === undefined ? null : tab, range },
        snapshot: sameSheet ? document.snapshot : null,
        changes: sameSheet ? document.changes : leavesChanges(document, author),
        lastSend: sameSheet ? (document.lastSend ?? null) : null,
      };
      return { document: next, inverse, summary: `Linked Google Sheet (${next.window.tab ?? "first tab"} · ${next.window.range})` };
    }

    case "window": {
      const tab =
        op.tab === undefined ? document.window.tab : op.tab === null || op.tab === "" ? null : typeof op.tab === "string" ? op.tab.trim() : (() => { throw new Error("window.tab must be a string or null."); })();
      const range =
        op.range === undefined ? document.window.range : typeof op.range === "string" && op.range.trim() ? formatRect(parseA1Range(op.range)) : (() => { throw new Error('window.range must be an A1 range like "A1:Z100".'); })();
      const next: GoogleSheet = { ...document, window: { tab, range } };
      return { document: next, inverse, summary: `Set window to ${tab ?? "first tab"} · ${range}` };
    }

    case "pulled": {
      const snapshot = op.snapshot as Snapshot;
      if (!snapshot || typeof snapshot !== "object" || typeof snapshot.tab !== "string") {
        throw new Error("pulled requires a valid snapshot.");
      }
      const merged = mergeTabSnapshot(document.snapshot, snapshot);
      const next: GoogleSheet = {
        ...document,
        window: { tab: snapshot.tab, range: formatRect(typeof op.window === "string" ? parseA1Range(op.window) : snapshot.range) },
        snapshot: merged,
      };
      return { document: next, inverse, summary: `Read “${snapshot.title}” (${snapshot.tab})` };
    }

    case "pushed": {
      requireUsersTask(author, "send changes");
      const snapshot = op.snapshot as Snapshot;
      const sent = new Set(Array.isArray(op.sent) ? (op.sent as string[]) : []);
      const problems = (op.problems && typeof op.problems === "object" ? op.problems : {}) as Record<string, string>;
      const remaining = document.changes
        .filter((c) => !sent.has(c.id))
        .map((c) => {
          const problem = problems[c.id];
          if (problem) return { ...c, approved: false, problem };
          return c;
        });
      const lastSend = op.lastSend !== undefined ? (op.lastSend as GoogleSheet["lastSend"]) : (document.lastSend ?? null);
      // If any sent change was a row/col insert or delete, don't keep stale coordinates from outside the pulled sub-range.
      const shiftedSheet = document.changes.some(
        (c) => sent.has(c.id) && (c.kind === "insertRows" || c.kind === "deleteRows" || c.kind === "insertCols" || c.kind === "deleteCols"),
      );
      const merged = shiftedSheet ? snapshot : mergeTabSnapshot(document.snapshot, snapshot);
      const next: GoogleSheet = {
        ...document,
        window: { tab: snapshot.tab, range: formatRect(snapshot.range) },
        snapshot: merged,
        changes: remaining,
        lastSend: sent.size > 0 ? lastSend : (document.lastSend ?? null),
      };
      return { document: next, inverse, summary: `Sent ${sent.size} change${sent.size === 1 ? "" : "s"} to Google Sheets` };
    }

    case "undoneSend": {
      requireUsersTask(author, "undo a send");
      const snapshot = op.snapshot as Snapshot;
      if (!snapshot || typeof snapshot !== "object" || typeof snapshot.tab !== "string") {
        throw new Error("undoneSend requires a valid snapshot.");
      }
      const next: GoogleSheet = {
        ...document,
        window: { tab: snapshot.tab, range: formatRect(snapshot.range) },
        snapshot,
        lastSend: null,
      };
      return { document: next, inverse, summary: "Undid the last send to Google Sheets" };
    }

    case "set": {
      const snapshot = requireSnapshot(document);
      let rect: GridRect;
      let values: CellValue[][];

      if (typeof op.cell === "string" && op.values === undefined) {
        const coord = parseCell(op.cell);
        rect = { startRow: coord.row, endRow: coord.row + 1, startCol: coord.col, endCol: coord.col + 1 };
        values = [[rawToCellValue(op.value)]];
      } else if (typeof op.range === "string") {
        rect = parseA1Range(op.range);
        if (Array.isArray(op.values)) {
          const rows = op.values as unknown[];
          if (rows.length === 0) throw new Error("set.values must be a non-empty 2D array.");
          if (!Array.isArray(rows[0])) {
            // Allow 1D array for single-row or single-col range? Keep strict 2D to avoid ambiguity, with clear error.
            throw new Error('set.values must be a 2D array (rows of cells), e.g. [["Apples", 10.5]].');
          }
          values = (rows as unknown[][]).map((row, rIdx) => {
            if (!Array.isArray(row)) throw new Error(`set.values[${rIdx}] must be an array.`);
            return row.map(rawToCellValue);
          });
          const expectedRows = rectRows(rect);
          const expectedCols = rectCols(rect);
          if (values.length !== expectedRows || values.some((r) => r.length !== expectedCols)) {
            throw new Error(
              `set.values shape (${values.length}×${values[0]?.length ?? 0}) does not match range ${formatRect(rect)} (${expectedRows}×${expectedCols}).`,
            );
          }
        } else if (op.value !== undefined && rectRows(rect) === 1 && rectCols(rect) === 1) {
          values = [[rawToCellValue(op.value)]];
        } else {
          throw new Error('set requires either { cell, value } or { range, values } (a 2D array).');
        }
      } else {
        throw new Error('set requires either { cell, value } or { range, values }.');
      }

      const canonicalRange = formatRect(rect);
      const grid = projectGrid(snapshot, document.changes);
      const before: Record<string, CellValue> = {};
      let changed = false;
      for (let r = rect.startRow; r < rect.endRow; r++) {
        for (let c = rect.startCol; c < rect.endCol; c++) {
          const addr = formatCell(r, c);
          const overlay = cellOverlayAt(snapshot, grid, document.changes, r, c);
          const rowOrigin = grid.activeRows[r];
          const colOrigin = grid.activeCols[c];
          // Store the base snapshot's cell value so Send can verify against Google Sheets.
          const baseVal =
            rowOrigin?.kind === "base" && colOrigin?.kind === "base"
              ? (baseCellAt(snapshot, rowOrigin.baseRow, colOrigin.baseCol)?.input ?? EMPTY_VALUE)
              : EMPTY_VALUE;
          before[addr] = baseVal;
          const nextVal = values[r - rect.startRow]![c - rect.startCol]!;
          if (!cellValuesEqual(overlay.value, nextVal)) changed = true;
        }
      }
      if (!changed) {
        return { document, inverse, summary: `No change to ${canonicalRange}`, touched: [canonicalRange] };
      }

      const who = asChangeAuthor(author);
      // If the user edits the exact same single cell they already have a pending set change on, replace it cleanly.
      const existingIdx =
        who === "you" && rectRows(rect) === 1 && rectCols(rect) === 1
          ? document.changes.findIndex((c) => c.kind === "set" && c.author === "you" && c.tab === snapshot.tab && c.range === canonicalRange)
          : -1;
      if (existingIdx !== -1) {
        const existing = document.changes[existingIdx] as SetChange;
        // If user typed back the original value, drop their pending edit!
        if (cellValuesEqual(existing.before[canonicalRange] ?? EMPTY_VALUE, values[0]![0]!)) {
          const nextChanges = document.changes.filter((_, i) => i !== existingIdx);
          return {
            document: { ...document, changes: nextChanges },
            inverse,
            summary: `Reverted ${canonicalRange}`,
            touched: [canonicalRange],
          };
        }
        const updated: SetChange = { ...existing, values, approved: true, problem: undefined };
        const nextChanges = document.changes.map((c, i) => (i === existingIdx ? updated : c));
        return {
          document: { ...document, changes: nextChanges },
          inverse,
          summary: changeSummary(updated),
          touched: changeTouchedAddresses(updated, document),
        };
      }

      const [id, nextId] = nextChangeId(document);
      const change: SetChange = {
        id,
        kind: "set",
        author: who,
        approved: who === "you",
        tab: snapshot.tab,
        range: canonicalRange,
        values,
        before,
      };
      const next: GoogleSheet = { ...document, changes: [...document.changes, change], nextId };
      return { document: next, inverse, summary: changeSummary(change), touched: changeTouchedAddresses(change, next) };
    }

    case "clear": {
      const snapshot = requireSnapshot(document);
      const rangeInput = typeof op.range === "string" ? op.range : typeof op.cell === "string" ? op.cell : null;
      if (!rangeInput) throw new Error('clear requires "range" (or "cell"), e.g. "B2:B5".');
      const rect = parseA1Range(rangeInput);
      const canonicalRange = formatRect(rect);
      const grid = projectGrid(snapshot, document.changes);
      const before: Record<string, CellValue> = {};
      let anyNonEmpty = false;
      for (const { row, col, address } of rectCells(rect)) {
        const overlay = cellOverlayAt(snapshot, grid, document.changes, row, col);
        if (overlay.value.kind !== "empty") anyNonEmpty = true;
        const rowOrigin = grid.activeRows[row];
        const colOrigin = grid.activeCols[col];
        before[address] =
          rowOrigin?.kind === "base" && colOrigin?.kind === "base"
            ? (baseCellAt(snapshot, rowOrigin.baseRow, colOrigin.baseCol)?.input ?? EMPTY_VALUE)
            : EMPTY_VALUE;
      }
      if (!anyNonEmpty) {
        return { document, inverse, summary: `${canonicalRange} is already empty`, touched: [canonicalRange] };
      }
      const who = asChangeAuthor(author);
      const [id, nextId] = nextChangeId(document);
      const change: ClearChange = {
        id,
        kind: "clear",
        author: who,
        approved: who === "you",
        tab: snapshot.tab,
        range: canonicalRange,
        before,
      };
      const next: GoogleSheet = { ...document, changes: [...document.changes, change], nextId };
      return { document: next, inverse, summary: changeSummary(change), touched: changeTouchedAddresses(change, next) };
    }

    case "note": {
      const snapshot = requireSnapshot(document);
      if (typeof op.cell !== "string" || !op.cell.trim()) throw new Error('note requires "cell", e.g. "B4".');
      const coord = parseCell(op.cell);
      const cell = formatCell(coord.row, coord.col);
      const noteText = op.note === null || op.note === undefined ? null : typeof op.note === "string" ? (op.note.trim() ? op.note : null) : (() => { throw new Error("note.note must be a string or null."); })();
      const grid = projectGrid(snapshot, document.changes);
      const overlay = cellOverlayAt(snapshot, grid, document.changes, coord.row, coord.col);
      if ((overlay.note ?? null) === noteText) {
        return { document, inverse, summary: `No note change on ${cell}`, touched: [cell] };
      }
      const rowOrigin = grid.activeRows[coord.row];
      const colOrigin = grid.activeCols[coord.col];
      const baseNote =
        rowOrigin?.kind === "base" && colOrigin?.kind === "base"
          ? (baseCellAt(snapshot, rowOrigin.baseRow, colOrigin.baseCol)?.note ?? null)
          : null;
      const who = asChangeAuthor(author);
      const [id, nextId] = nextChangeId(document);
      const change: NoteChange = {
        id,
        kind: "note",
        author: who,
        approved: who === "you",
        tab: snapshot.tab,
        cell,
        note: noteText,
        before: baseNote,
      };
      const next: GoogleSheet = { ...document, changes: [...document.changes, change], nextId };
      return { document: next, inverse, summary: changeSummary(change), touched: [cell] };
    }

    case "format": {
      const snapshot = requireSnapshot(document);
      const rangeInput = typeof op.range === "string" ? op.range : typeof op.cell === "string" ? op.cell : null;
      if (!rangeInput) throw new Error('format requires "range" (or "cell"), e.g. "A1:C1".');
      const rect = parseA1Range(rangeInput);
      const canonicalRange = formatRect(rect);

      const patch: CellFormat = {};
      if (op.bold !== undefined) {
        if (typeof op.bold !== "boolean") throw new Error("format.bold must be a boolean.");
        patch.bold = op.bold;
      }
      if (op.italic !== undefined) {
        if (typeof op.italic !== "boolean") throw new Error("format.italic must be a boolean.");
        patch.italic = op.italic;
      }
      if (op.numberFormat !== undefined) {
        patch.numberFormat = parseNumberFormatInput(op.numberFormat);
      }
      if (op.fill !== undefined) {
        if (op.fill === null || op.fill === "") patch.fill = null;
        else if (typeof op.fill === "string") patch.fill = normalizeHexColor(op.fill);
        else throw new Error('format.fill must be a hex colour string like "#e8f0fe" or null.');
      }
      if (Object.keys(patch).length === 0) {
        throw new Error("format requires at least one of bold, italic, numberFormat, or fill.");
      }

      const grid = projectGrid(snapshot, document.changes);
      const before: Record<string, CellFormat> = {};
      let anyDiff = false;
      for (const { row, col, address } of rectCells(rect)) {
        const overlay = cellOverlayAt(snapshot, grid, document.changes, row, col);
        const rowOrigin = grid.activeRows[row];
        const colOrigin = grid.activeCols[col];
        const baseFmt =
          rowOrigin?.kind === "base" && colOrigin?.kind === "base"
            ? (baseCellAt(snapshot, rowOrigin.baseRow, colOrigin.baseCol)?.format ?? {})
            : {};
        const snapFmt: CellFormat = {};
        if (patch.bold !== undefined) {
          snapFmt.bold = Boolean(baseFmt.bold);
          if (Boolean(overlay.format.bold) !== patch.bold) anyDiff = true;
        }
        if (patch.italic !== undefined) {
          snapFmt.italic = Boolean(baseFmt.italic);
          if (Boolean(overlay.format.italic) !== patch.italic) anyDiff = true;
        }
        if (patch.numberFormat !== undefined) {
          snapFmt.numberFormat = baseFmt.numberFormat ?? null;
          if (!numberFormatsEqual(overlay.format.numberFormat, patch.numberFormat)) anyDiff = true;
        }
        if (patch.fill !== undefined) {
          snapFmt.fill = baseFmt.fill ?? null;
          if ((overlay.format.fill ?? null) !== patch.fill) anyDiff = true;
        }
        before[address] = snapFmt;
      }
      if (!anyDiff) {
        return { document, inverse, summary: `${canonicalRange} already has that formatting`, touched: [canonicalRange] };
      }

      const who = asChangeAuthor(author);
      const [id, nextId] = nextChangeId(document);
      const change: FormatChange = {
        id,
        kind: "format",
        author: who,
        approved: who === "you",
        tab: snapshot.tab,
        range: canonicalRange,
        format: patch,
        before,
      };
      const next: GoogleSheet = { ...document, changes: [...document.changes, change], nextId };
      return { document: next, inverse, summary: changeSummary(change), touched: changeTouchedAddresses(change, next) };
    }

    case "insertRows": {
      const snapshot = requireSnapshot(document);
      const atRow = op.atRow;
      const count = op.count === undefined ? 1 : op.count;
      if (typeof atRow !== "number" || !Number.isInteger(atRow) || atRow < 1) {
        throw new Error("insertRows.atRow must be a 1-based positive integer.");
      }
      if (typeof count !== "number" || !Number.isInteger(count) || count < 1 || count > 500) {
        throw new Error("insertRows.count must be an integer between 1 and 500.");
      }

      const reanchored = reanchorAfterInsert(document.changes, snapshot.tab, atRow - 1, count);
      const grid = projectGrid(snapshot, document.changes);
      // Snapshot the base anchor row at `atRow` (or `atRow - 1` if inserting after last row) for conflict detection.
      const anchorOrigin = grid.activeRows[atRow - 1] ?? grid.activeRows[atRow - 2] ?? null;
      let anchorRow: number | null = null;
      let anchorBefore: Record<string, CellValue> = {};
      if (anchorOrigin?.kind === "base") {
        const vals = collectRowValues(snapshot, anchorOrigin.baseRow);
        if (Object.keys(vals).length > 0) {
          anchorRow = anchorOrigin.baseRow + 1;
          anchorBefore = vals;
        }
      }

      const who = asChangeAuthor(author);
      const [id, nextId] = nextChangeId(document);
      const change: InsertRowsChange = {
        id,
        kind: "insertRows",
        author: who,
        approved: who === "you",
        tab: snapshot.tab,
        atRow,
        count,
        anchorRow,
        anchorBefore,
      };
      const next: GoogleSheet = { ...document, changes: [...reanchored, change], nextId };
      return { document: next, inverse, summary: changeSummary(change), touched: changeTouchedAddresses(change, next) };
    }

    case "deleteRows": {
      const snapshot = requireSnapshot(document);
      const startRow = op.startRow;
      const count = op.count === undefined ? 1 : op.count;
      if (typeof startRow !== "number" || !Number.isInteger(startRow) || startRow < 1) {
        throw new Error("deleteRows.startRow must be a 1-based positive integer.");
      }
      if (typeof count !== "number" || !Number.isInteger(count) || count < 1 || count > 500) {
        throw new Error("deleteRows.count must be an integer between 1 and 500.");
      }

      const grid = projectGrid(snapshot, document.changes);
      const before: Record<string, CellValue> = {};
      for (let r = startRow - 1; r < startRow - 1 + count; r++) {
        const origin = grid.activeRows[r];
        if (!origin) throw new Error(`Row ${r + 1} is outside the sheet.`);
        if (origin.kind === "inserted") {
          throw new Error(`Row ${r + 1} comes from pending change ${origin.byChangeId}: drop ${origin.byChangeId} instead of deleting it.`);
        }
        Object.assign(before, collectRowValues(snapshot, origin.baseRow));
      }

      const reanchored = reanchorAfterDelete(document.changes, snapshot.tab, startRow - 1, count);
      const who = asChangeAuthor(author);
      const [id, nextId] = nextChangeId(document);
      const change: DeleteRowsChange = {
        id,
        kind: "deleteRows",
        author: who,
        approved: who === "you",
        tab: snapshot.tab,
        startRow,
        count,
        before,
      };
      const next: GoogleSheet = { ...document, changes: [...reanchored, change], nextId };
      return { document: next, inverse, summary: changeSummary(change), touched: changeTouchedAddresses(change, next) };
    }

    case "insertCols": {
      const snapshot = requireSnapshot(document);
      const { col: atCol, index: atColIndex } = parseColSpec(op.atCol, "insertCols.atCol");
      const count = op.count === undefined ? 1 : op.count;
      if (typeof count !== "number" || !Number.isInteger(count) || count < 1 || count > 100) {
        throw new Error("insertCols.count must be an integer between 1 and 100.");
      }

      const reanchored = reanchorAfterInsertCols(document.changes, snapshot.tab, atColIndex, count);
      const grid = projectGrid(snapshot, document.changes);
      const anchorOrigin = grid.activeCols[atColIndex] ?? grid.activeCols[atColIndex - 1] ?? null;
      let anchorCol: number | null = null;
      let anchorBefore: Record<string, CellValue> = {};
      if (anchorOrigin?.kind === "base") {
        const vals = collectColValues(snapshot, anchorOrigin.baseCol);
        if (Object.keys(vals).length > 0) {
          anchorCol = anchorOrigin.baseCol;
          anchorBefore = vals;
        }
      }

      const who = asChangeAuthor(author);
      const [id, nextId] = nextChangeId(document);
      const change: InsertColsChange = {
        id,
        kind: "insertCols",
        author: who,
        approved: who === "you",
        tab: snapshot.tab,
        atCol,
        atColIndex,
        count,
        anchorCol,
        anchorBefore,
      };
      const next: GoogleSheet = { ...document, changes: [...reanchored, change], nextId };
      return { document: next, inverse, summary: changeSummary(change), touched: changeTouchedAddresses(change, next) };
    }

    case "deleteCols": {
      const snapshot = requireSnapshot(document);
      const { col: startCol, index: startColIndex } = parseColSpec(op.startCol, "deleteCols.startCol");
      const count = op.count === undefined ? 1 : op.count;
      if (typeof count !== "number" || !Number.isInteger(count) || count < 1 || count > 100) {
        throw new Error("deleteCols.count must be an integer between 1 and 100.");
      }

      const grid = projectGrid(snapshot, document.changes);
      const before: Record<string, CellValue> = {};
      for (let col = startColIndex; col < startColIndex + count; col++) {
        const origin = grid.activeCols[col];
        if (!origin) throw new Error(`Column ${indexToCol(col)} is outside the sheet.`);
        if (origin.kind === "inserted") {
          throw new Error(
            `Column ${indexToCol(col)} comes from pending change ${origin.byChangeId}: drop ${origin.byChangeId} instead of deleting it.`,
          );
        }
        Object.assign(before, collectColValues(snapshot, origin.baseCol));
      }

      const reanchored = reanchorAfterDeleteCols(document.changes, snapshot.tab, startColIndex, count);
      const who = asChangeAuthor(author);
      const [id, nextId] = nextChangeId(document);
      const change: DeleteColsChange = {
        id,
        kind: "deleteCols",
        author: who,
        approved: who === "you",
        tab: snapshot.tab,
        startCol,
        startColIndex,
        count,
        before,
      };
      const next: GoogleSheet = { ...document, changes: [...reanchored, change], nextId };
      return { document: next, inverse, summary: changeSummary(change), touched: changeTouchedAddresses(change, next) };
    }

    case "comment": {
      const snapshot = requireSnapshot(document);
      if (document.localFile) {
        throw new Error('Threaded cell comments are for Google Sheets; on a local .xlsx workbook use the "note" operation instead.');
      }
      if (typeof op.cell !== "string" || !op.cell.trim()) throw new Error('comment requires "cell", e.g. "B2".');
      if (typeof op.content !== "string" || !op.content.trim()) throw new Error('comment requires non-empty "content".');
      const coord = parseCell(op.cell);
      const cell = formatCell(coord.row, coord.col);
      const assignee = typeof op.assignee === "string" && op.assignee.trim() ? op.assignee.trim() : null;
      const who = asChangeAuthor(author);
      const [id, nextId] = nextChangeId(document);
      const change: CommentChange = {
        id,
        kind: "comment",
        author: who,
        approved: who === "you",
        tab: snapshot.tab,
        cell,
        content: op.content.trim(),
        ...(assignee ? { assignee } : {}),
      };
      const next: GoogleSheet = { ...document, changes: [...document.changes, change], nextId };
      return { document: next, inverse, summary: changeSummary(change), touched: [cell] };
    }

    case "reply": {
      const snapshot = requireSnapshot(document);
      if (document.localFile) {
        throw new Error("Comment replies are only supported on Google Sheets.");
      }
      if (typeof op.commentId !== "string" || !op.commentId.trim()) throw new Error('reply requires "commentId".');
      if (typeof op.content !== "string" || !op.content.trim()) throw new Error('reply requires non-empty "content".');
      const thread = (snapshot.comments ?? []).find((t) => t.commentId === op.commentId);
      if (!thread) throw new Error(`No comment thread "${op.commentId}" on this tab.`);
      const who = asChangeAuthor(author);
      const [id, nextId] = nextChangeId(document);
      const change: ReplyChange = {
        id,
        kind: "reply",
        author: who,
        approved: who === "you",
        tab: snapshot.tab,
        commentId: thread.commentId,
        content: op.content.trim(),
        cell: thread.cell,
      };
      const next: GoogleSheet = { ...document, changes: [...document.changes, change], nextId };
      return { document: next, inverse, summary: changeSummary(change), touched: thread.cell ? [thread.cell] : undefined };
    }

    case "resolveComment": {
      const snapshot = requireSnapshot(document);
      if (document.localFile) {
        throw new Error("Resolving comments is only supported on Google Sheets.");
      }
      if (typeof op.commentId !== "string" || !op.commentId.trim()) throw new Error('resolveComment requires "commentId".');
      const thread = (snapshot.comments ?? []).find((t) => t.commentId === op.commentId);
      if (!thread) throw new Error(`No comment thread "${op.commentId}" on this tab.`);
      const resolved = op.resolved === undefined ? true : Boolean(op.resolved);
      if ((thread.status === "RESOLVED") === resolved) {
        return { document, inverse, summary: `Comment ${thread.commentId} is already ${resolved ? "resolved" : "open"}` };
      }
      const who = asChangeAuthor(author);
      const [id, nextId] = nextChangeId(document);
      const change: ResolveCommentChange = {
        id,
        kind: "resolveComment",
        author: who,
        approved: who === "you",
        tab: snapshot.tab,
        commentId: thread.commentId,
        resolved,
        cell: thread.cell,
      };
      const next: GoogleSheet = { ...document, changes: [...document.changes, change], nextId };
      return { document: next, inverse, summary: changeSummary(change), touched: thread.cell ? [thread.cell] : undefined };
    }

    case "approve": {
      requireUser(author, "approve or unapprove changes");
      if (typeof op.id !== "string") throw new Error('approve requires "id".');
      const idx = document.changes.findIndex((c) => c.id === op.id);
      if (idx === -1) throw new Error(`No pending change "${op.id}".`);
      const target = document.changes[idx]!;
      const approved = op.approved === undefined ? !target.approved : Boolean(op.approved);
      const nextChanges = document.changes.map((c, i) => (i === idx ? { ...c, approved, problem: approved ? undefined : c.problem } : c));
      return {
        document: { ...document, changes: nextChanges },
        inverse,
        summary: `${approved ? "Approved" : "Unapproved"} ${target.id}`,
        touched: changeTouchedAddresses(target, document),
      };
    }

    case "approveAll": {
      requireUser(author, "approve all changes");
      const approved = op.approved === undefined ? true : Boolean(op.approved);
      const nextChanges = document.changes.map((c) => ({ ...c, approved, problem: approved ? undefined : c.problem }));
      return {
        document: { ...document, changes: nextChanges },
        inverse,
        summary: approved ? `Approved all ${nextChanges.length} changes` : "Cleared all approvals",
      };
    }

    case "drop": {
      if (typeof op.id !== "string") throw new Error('drop requires "id".');
      const target = document.changes.find((c) => c.id === op.id);
      if (!target) throw new Error(`No pending change "${op.id}".`);
      if (author.kind !== "you" && target.author === "you") {
        throw new Error(`Change ${target.id} is the user's own edit; the agent cannot drop it.`);
      }
      const next = dropChangeWithReanchor(document, op.id);
      return { document: next, inverse, summary: `Dropped ${target.id}` };
    }

    default:
      throw new Error(
        `Unknown operation "${op.op}". Supported ops: link, window, set, clear, note, format, insertRows, deleteRows, insertCols, deleteCols, comment, reply, resolveComment, drop, approve, approveAll.`,
      );
  }
}
