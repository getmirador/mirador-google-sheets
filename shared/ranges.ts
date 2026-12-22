import { formatRect, parseA1Range, parseCell, rectContains, type GridRect } from "./a1.ts";
import { DEFAULT_RANGE, type TabMeta } from "./document.ts";
import { baseAreaOf, type ProjectedGrid } from "./grid.ts";

const MOST_ROWS = 500;
const MOST_COLS = 52;
const ROWS_ABOVE = 100;
const COLS_BEFORE = 10;

/** The start of a tab, as much of it as is loaded at once. */
export function wholeRangeForTab(tabs: TabMeta[], tabTitle: string | null): string {
  const tab = tabTitle ? tabs.find(({ title }) => title === tabTitle) : tabs[0];
  if (!tab) return DEFAULT_RANGE;
  return formatRect({ startRow: 0, startCol: 0, endRow: Math.max(1, Math.min(tab.rowCount, MOST_ROWS)), endCol: Math.max(1, Math.min(tab.columnCount, MOST_COLS)) });
}

/**
 * The range to load to see a cell: the start of the tab when the cell is there, or isn't on the tab at all, else what is
 * around it. `grid` is the one the cell's address is from, when it is the open tab's: its rows are not yet the sheet's.
 */
export function rangeWithCell(tabs: TabMeta[], tabTitle: string, cell: string, grid: ProjectedGrid | null): string {
  const whole = wholeRangeForTab(tabs, tabTitle);
  const tab = tabs.find(({ title }) => title === tabTitle);
  const { row, col } = parseCell(cell);
  const onSheet = (area: GridRect) => (grid && baseAreaOf(grid, area)) ?? area;
  const at = onSheet({ startRow: row, endRow: row + 1, startCol: col, endCol: col + 1 });
  if (rectContains(parseA1Range(whole), at) || !tab || at.startRow >= tab.rowCount || at.startCol >= tab.columnCount) return whole;
  const startRow = Math.max(0, row - ROWS_ABOVE);
  const startCol = col < MOST_COLS ? 0 : col - COLS_BEFORE;
  const around = onSheet({ startRow, endRow: startRow + MOST_ROWS, startCol, endCol: startCol + MOST_COLS });
  return formatRect({ ...around, endRow: Math.min(around.endRow, tab.rowCount), endCol: Math.min(around.endCol, tab.columnCount) });
}
