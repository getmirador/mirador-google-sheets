import { formatCell, parseCell } from "./a1.ts";
import type { Change, SentColUndo, SentRowUndo } from "./document.ts";

type LineOperation = Pick<SentRowUndo | SentColUndo, "kind" | "startIndex" | "count">;

/** The rows and columns a send put in and took out of a tab, in order: each operation ran on what the ones before it left. */
export interface TabShift {
  tab: string;
  rowOps: LineOperation[];
  colOps: LineOperation[];
}

/** Where a row or column is once the operations ran; null when one of them deleted it. */
export function indexAfter(operations: LineOperation[], index: number): number | null {
  return operations.reduce<number | null>((now, { kind, startIndex, count }) => {
    if (now === null || now < startIndex) return now;
    if (kind === "insertRows" || kind === "insertCols") return now + count;
    return now < startIndex + count ? null : now - count;
  }, index);
}

/**
 * Pending changes name their cells as the grid shows them, which a send leaves as it was. Rows and columns to delete, or
 * to insert before, also remember cells by where they are in the sheet, which a send moves.
 */
export function afterShift(change: Change, { tab, rowOps, colOps }: TabShift): Change {
  if (change.tab !== tab || (rowOps.length === 0 && colOps.length === 0)) return change;
  const moved = <T>(cells: Record<string, T>): Record<string, T> =>
    Object.fromEntries(
      Object.entries(cells).flatMap(([address, value]) => {
        const { row, col } = parseCell(address);
        const [toRow, toCol] = [indexAfter(rowOps, row), indexAfter(colOps, col)];
        return toRow === null || toCol === null ? [] : [[formatCell(toRow, toCol), value]];
      }),
    );
  switch (change.kind) {
    case "deleteRows":
    case "deleteCols":
      return { ...change, before: moved(change.before), ...(change.notes && { notes: moved(change.notes) }) };
    case "insertRows": {
      const anchor = change.anchorRow === null ? null : indexAfter(rowOps, change.anchorRow - 1);
      return { ...change, anchorRow: anchor === null ? null : anchor + 1, anchorBefore: anchor === null ? {} : moved(change.anchorBefore) };
    }
    case "insertCols": {
      const anchorCol = change.anchorCol === null ? null : indexAfter(colOps, change.anchorCol);
      return { ...change, anchorCol, anchorBefore: anchorCol === null ? {} : moved(change.anchorBefore) };
    }
    default:
      return change;
  }
}
