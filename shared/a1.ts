export interface CellCoord {
  /** 0-based row index. */
  row: number;
  /** 0-based column index. */
  col: number;
}

export interface GridRect {
  /** 0-based inclusive start row. */
  startRow: number;
  /** 0-based exclusive end row. */
  endRow: number;
  /** 0-based inclusive start column. */
  startCol: number;
  /** 0-based exclusive end column. */
  endCol: number;
}

const CELL_RE = /^([A-Za-z]{1,3})([1-9][0-9]*)$/;

export function colToIndex(letters: string): number {
  const upper = letters.toUpperCase();
  let n = 0;
  for (let i = 0; i < upper.length; i++) {
    const code = upper.charCodeAt(i) - 64;
    if (code < 1 || code > 26) throw new Error(`Invalid column "${letters}".`);
    n = n * 26 + code;
  }
  return n - 1;
}

export function indexToCol(index: number): string {
  if (!Number.isInteger(index) || index < 0) throw new Error(`Invalid column index ${index}.`);
  let n = index + 1;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

export function parseCell(ref: string): CellCoord {
  const trimmed = ref.trim();
  const match = CELL_RE.exec(trimmed);
  if (!match) throw new Error(`Invalid A1 cell reference "${ref}" (expected e.g. "B4").`);
  const col = colToIndex(match[1]!);
  const row = Number(match[2]!) - 1;
  if (!Number.isSafeInteger(row) || row < 0 || col > 18277) {
    throw new Error(`Cell reference "${ref}" is out of range.`);
  }
  return { row, col };
}

export function formatCell(row: number, col: number): string {
  return `${indexToCol(col)}${row + 1}`;
}

export function parseA1Range(range: string): GridRect {
  const trimmed = range.trim();
  const parts = trimmed.split(":");
  if (parts.length === 1) {
    const c = parseCell(parts[0]!);
    return { startRow: c.row, endRow: c.row + 1, startCol: c.col, endCol: c.col + 1 };
  }
  if (parts.length === 2) {
    const a = parseCell(parts[0]!);
    const b = parseCell(parts[1]!);
    return {
      startRow: Math.min(a.row, b.row),
      endRow: Math.max(a.row, b.row) + 1,
      startCol: Math.min(a.col, b.col),
      endCol: Math.max(a.col, b.col) + 1,
    };
  }
  throw new Error(`Invalid A1 range "${range}" (expected e.g. "A1:D20" or "B4").`);
}

export function formatRect(rect: GridRect): string {
  const start = formatCell(rect.startRow, rect.startCol);
  if (rect.endRow - rect.startRow === 1 && rect.endCol - rect.startCol === 1) return start;
  return `${start}:${formatCell(rect.endRow - 1, rect.endCol - 1)}`;
}

export function rectRows(rect: GridRect): number {
  return rect.endRow - rect.startRow;
}

export function rectCols(rect: GridRect): number {
  return rect.endCol - rect.startCol;
}

export function rectContains(outer: GridRect, inner: GridRect): boolean {
  return (
    inner.startRow >= outer.startRow &&
    inner.endRow <= outer.endRow &&
    inner.startCol >= outer.startCol &&
    inner.endCol <= outer.endCol
  );
}

/** The smallest rectangle with both in it. */
export function rectAround(a: GridRect, b: GridRect): GridRect {
  return {
    startRow: Math.min(a.startRow, b.startRow),
    endRow: Math.max(a.endRow, b.endRow),
    startCol: Math.min(a.startCol, b.startCol),
    endCol: Math.max(a.endCol, b.endCol),
  };
}

export const cellCount = (rect: GridRect): number => (rect.endRow - rect.startRow) * (rect.endCol - rect.startCol);

export function rectCells(rect: GridRect): Array<CellCoord & { address: string }> {
  const out: Array<CellCoord & { address: string }> = [];
  for (let row = rect.startRow; row < rect.endRow; row++) {
    for (let col = rect.startCol; col < rect.endCol; col++) {
      out.push({ row, col, address: formatCell(row, col) });
    }
  }
  return out;
}

export function shiftRectRows(rect: GridRect, delta: number): GridRect {
  return {
    startRow: rect.startRow + delta,
    endRow: rect.endRow + delta,
    startCol: rect.startCol,
    endCol: rect.endCol,
  };
}

export function shiftRectCols(rect: GridRect, delta: number): GridRect {
  return {
    startRow: rect.startRow,
    endRow: rect.endRow,
    startCol: rect.startCol + delta,
    endCol: rect.endCol + delta,
  };
}

/** Formats a tab + A1 range for Google Sheets API query params, quoting sheet titles when needed. */
export function formatQualifiedRange(tab: string | null, range: string): string {
  const cleanRange = formatRect(parseA1Range(range));
  if (!tab) return cleanRange;
  const safe = /^[A-Za-z0-9_]+$/.test(tab) && !/^[A-Za-z]{1,3}[0-9]+$/.test(tab);
  const quoted = safe ? tab : `'${tab.replace(/'/g, "''")}'`;
  return `${quoted}!${cleanRange}`;
}
