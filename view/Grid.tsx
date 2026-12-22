import { useEffect, useLayoutEffect, useMemo, useRef, useState, type CSSProperties, type KeyboardEvent } from "react";
import { formatCell, formatRect, indexToCol, parseCell, rectCols, rectRows, type CellCoord, type GridRect } from "../shared/a1.ts";
import {
  cellValuesEqual,
  formatCellValue,
  parseUserInput,
  type CellValue,
  type Change,
  type Snapshot,
} from "../shared/document.ts";
import { cellOverlayAt, drawnBaseArea, isDrawn, type ProjectedGrid } from "../shared/grid.ts";

interface ScrollRequest {
  cell: string;
  changeId?: string | null;
  seq: number;
}

interface GridProps {
  snapshot: Snapshot;
  grid: ProjectedGrid;
  bounds: GridRect;
  changes: Change[];
  isLocalFile: boolean;
  busy: boolean;
  selectedCell: string;
  activeChangeId: string | null;
  highlightedCells: Set<string>;
  scrollRequest: ScrollRequest | null;
  partialRangeNotice: string | null;
  onLoadWholeSheet(): void;
  onSelectCell(addr: string, changeId?: string | null): void;
  onSelectTab(tab: string): void;
  onCommitCell(addr: string, raw: string): void;
  onClearRange(range: string): void;
  onFormatRange(range: string, patch: Record<string, unknown>): void;
  onNoteCell(addr: string, note: string | null): void;
  onCommentCell(addr: string, content: string): void;
  onAskAgent(range: string, question: string): Promise<void>;
  onInsertRow(atRow: number): void;
  onDeleteRow(startRow: number): void;
  onInsertCol(atCol: string): void;
  onDeleteCol(startCol: string): void;
}

const FILL_SWATCHES = [
  { label: "No fill", value: null, swatch: "transparent" },
  { label: "Blue", value: "#e8f0fe", swatch: "#e8f0fe" },
  { label: "Green", value: "#e6f4ea", swatch: "#e6f4ea" },
  { label: "Yellow", value: "#fef7e0", swatch: "#fef7e0" },
  { label: "Red", value: "#fce8e6", swatch: "#fce8e6" },
];

const ROW_HDR_WIDTH = 44;
const COL_HDR_HEIGHT = 24;

function clamp(n: number, min: number, max: number): number {
  return Math.max(min, Math.min(max, n));
}

function contrastTextForFill(hex: string): string {
  const clean = hex.replace(/^#/, "");
  if (clean.length !== 6) return "#1f1f1f";
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  const luminance = 0.299 * r + 0.587 * g + 0.114 * b;
  return luminance < 140 ? "#ffffff" : "#1f1f1f";
}

function rawValueForEditor(value: CellValue): string {
  switch (value.kind) {
    case "empty":
      return "";
    case "string":
      return value.value;
    case "number":
      return String(value.value);
    case "bool":
      return value.value ? "TRUE" : "FALSE";
    case "formula":
      return value.formula;
  }
}

function rectFromCoords(a: CellCoord, b: CellCoord): GridRect {
  return {
    startRow: Math.min(a.row, b.row),
    endRow: Math.max(a.row, b.row) + 1,
    startCol: Math.min(a.col, b.col),
    endCol: Math.max(a.col, b.col) + 1,
  };
}

interface MergeSpanInfo {
  colSpan: number;
  rowSpan: number;
  /** When a merge was split at a freeze boundary, the continuation piece inherits the master cell's fill. */
  masterBaseAddr?: string;
}

export function Grid({
  snapshot,
  grid,
  bounds,
  changes,
  isLocalFile,
  busy,
  selectedCell,
  activeChangeId,
  highlightedCells,
  scrollRequest,
  partialRangeNotice,
  onLoadWholeSheet,
  onSelectCell,
  onSelectTab,
  onCommitCell,
  onClearRange,
  onFormatRange,
  onNoteCell,
  onCommentCell,
  onAskAgent,
  onInsertRow,
  onDeleteRow,
  onInsertCol,
  onDeleteCol,
}: GridProps) {
  const initialCoord = parseCell(selectedCell);
  const [anchor, setAnchor] = useState<CellCoord>(initialCoord);
  const [focus, setFocus] = useState<CellCoord>(initialCoord);
  const draggingRef = useRef(false);
  const lastEmittedCellRef = useRef<string>(selectedCell);

  const [editingCell, setEditingCell] = useState<string | null>(null);
  const [draft, setDraft] = useState("");
  const [formulaDraft, setFormulaDraft] = useState("");
  const [noteOpen, setNoteOpen] = useState(false);
  const [noteDraft, setNoteDraft] = useState("");
  const [commentOpen, setCommentOpen] = useState(false);
  const [commentDraft, setCommentDraft] = useState("");
  const [askOpen, setAskOpen] = useState(false);
  const [askDraft, setAskDraft] = useState("");
  const [asking, setAsking] = useState(false);
  const [customWidths, setCustomWidths] = useState<Record<number, number>>({});
  const [measuredFrozenTops, setMeasuredFrozenTops] = useState<number[]>([]);
  const [scrollMetrics, setScrollMetrics] = useState({
    scrollLeft: 0,
    scrollTop: 0,
    scrollWidth: 0,
    scrollHeight: 0,
    clientWidth: 0,
    clientHeight: 0,
  });

  const cellInputRef = useRef<HTMLInputElement | null>(null);
  const tableWrapRef = useRef<HTMLDivElement | null>(null);
  const tableRef = useRef<HTMLTableElement | null>(null);
  const tbodyRef = useRef<HTMLTableSectionElement | null>(null);
  const hTrackRef = useRef<HTMLDivElement | null>(null);
  const vTrackRef = useRef<HTMLDivElement | null>(null);

  const syncScrollMetrics = () => {
    const wrap = tableWrapRef.current;
    if (!wrap) return;
    setScrollMetrics((prev) => {
      if (
        prev.scrollLeft === wrap.scrollLeft &&
        prev.scrollTop === wrap.scrollTop &&
        prev.scrollWidth === wrap.scrollWidth &&
        prev.scrollHeight === wrap.scrollHeight &&
        prev.clientWidth === wrap.clientWidth &&
        prev.clientHeight === wrap.clientHeight
      ) {
        return prev;
      }
      return {
        scrollLeft: wrap.scrollLeft,
        scrollTop: wrap.scrollTop,
        scrollWidth: wrap.scrollWidth,
        scrollHeight: wrap.scrollHeight,
        clientWidth: wrap.clientWidth,
        clientHeight: wrap.clientHeight,
      };
    });
  };

  useEffect(() => {
    syncScrollMetrics();
    const wrap = tableWrapRef.current;
    const tbl = tableRef.current;
    if (!wrap || typeof ResizeObserver === "undefined") return;
    const ro = new ResizeObserver(syncScrollMetrics);
    ro.observe(wrap);
    if (tbl) ro.observe(tbl);
    return () => ro.disconnect();
  }, [snapshot, changes, customWidths]);

  // Reset per-tab width overrides when switching tabs.
  useEffect(() => {
    setCustomWidths({});
  }, [snapshot.tab, snapshot.sheetId]);

  useEffect(() => {
    if (selectedCell === lastEmittedCellRef.current) return;
    lastEmittedCellRef.current = selectedCell;
    const next = parseCell(selectedCell);
    setAnchor(next);
    setFocus(next);
  }, [selectedCell]);

  // Scroll the grid viewport to a clicked change card or comment, clearing sticky frozen panes.
  useEffect(() => {
    if (!scrollRequest || !tableWrapRef.current) return;
    const wrap = tableWrapRef.current;
    const target =
      (scrollRequest.changeId
        ? wrap.querySelector<HTMLElement>(
            `[data-deleted-by="${scrollRequest.changeId}"], [data-deleted-col-by="${scrollRequest.changeId}"], th[data-inserted-col-by="${scrollRequest.changeId}"]`,
          )
        : null) ?? wrap.querySelector<HTMLElement>(`[data-cell="${scrollRequest.cell}"]`);
    if (!target) return;

    const wrapRect = wrap.getBoundingClientRect();
    const targetRect = target.getBoundingClientRect();

    // Compute sticky frozen offsets so the target cell never lands underneath frozen headers/columns.
    let frozenTopPx = COL_HDR_HEIGHT;
    const frozenTrs = wrap.querySelectorAll<HTMLElement>("tr[data-frozen-row]");
    frozenTrs.forEach((tr) => {
      frozenTopPx += tr.getBoundingClientRect().height || 0;
    });
    let frozenLeftPx = ROW_HDR_WIDTH;
    const frozenThs = wrap.querySelectorAll<HTMLElement>("thead th.frozen-col-hdr");
    frozenThs.forEach((th) => {
      frozenLeftPx += th.getBoundingClientRect().width || 0;
    });

    const targetLeftInScroll = targetRect.left - wrapRect.left + wrap.scrollLeft;
    const targetTopInScroll = targetRect.top - wrapRect.top + wrap.scrollTop;

    const visibleLeft = wrap.scrollLeft + frozenLeftPx + 16;
    const visibleRight = wrap.scrollLeft + wrap.clientWidth - 24;
    const visibleTop = wrap.scrollTop + frozenTopPx + 16;
    const visibleBottom = wrap.scrollTop + wrap.clientHeight - 24;

    let nextLeft = wrap.scrollLeft;
    let nextTop = wrap.scrollTop;
    const targetRightInScroll = targetLeftInScroll + targetRect.width;
    const targetBottomInScroll = targetTopInScroll + targetRect.height;

    if (targetLeftInScroll < visibleLeft || targetRightInScroll > visibleRight) {
      nextLeft = Math.max(0, targetLeftInScroll - frozenLeftPx - 24);
    }
    if (targetTopInScroll < visibleTop || targetBottomInScroll > visibleBottom) {
      nextTop = Math.max(0, targetTopInScroll - frozenTopPx - 24);
    }
    wrap.scrollTo({ left: nextLeft, top: nextTop });
    syncScrollMetrics();
  }, [scrollRequest]);

  useEffect(() => {
    const stop = () => {
      draggingRef.current = false;
    };
    window.addEventListener("mouseup", stop);
    return () => window.removeEventListener("mouseup", stop);
  }, []);

  const selection = rectFromCoords(anchor, focus);
  const selectedRange = formatRect(selection);
  const isMultiCell = rectRows(selection) > 1 || rectCols(selection) > 1;
  const selectedOverlay = cellOverlayAt(snapshot, grid, changes, anchor.row, anchor.col);
  const selectedRaw = rawValueForEditor(selectedOverlay.value);

  useEffect(() => {
    setFormulaDraft(selectedRaw);
    setNoteOpen(false);
    setCommentOpen(false);
    setNoteDraft(selectedOverlay.note ?? "");
    setCommentDraft("");
  }, [selectedCell, selectedRaw, selectedOverlay.note]);

  useEffect(() => {
    if (editingCell && cellInputRef.current) {
      cellInputRef.current.focus();
    }
  }, [editingCell]);

  const startEdit = (addr: string, initialText?: string) => {
    const coord = parseCell(addr);
    const ov = cellOverlayAt(snapshot, grid, changes, coord.row, coord.col);
    setEditingCell(addr);
    setDraft(initialText !== undefined ? initialText : rawValueForEditor(ov.value));
  };

  const commitEdit = (addr: string, text: string) => {
    setEditingCell(null);
    const coord = parseCell(addr);
    const ov = cellOverlayAt(snapshot, grid, changes, coord.row, coord.col);
    const parsed = parseUserInput(text);
    if (!cellValuesEqual(ov.value, parsed)) {
      onCommitCell(addr, text);
    }
  };

  const nearestDrawn = ({ row, col }: CellCoord): CellCoord => ({
    row: clamp(row, bounds.startRow, bounds.endRow - 1),
    col: clamp(col, bounds.startCol, bounds.endCol - 1),
  });

  const selectOnly = (coord: CellCoord) => {
    setAnchor(coord);
    setFocus(coord);
    const address = formatCell(coord.row, coord.col);
    lastEmittedCellRef.current = address;
    onSelectCell(address);
  };

  const moveSelection = (dRow: number, dCol: number, extend = false) => {
    const base = extend ? focus : anchor;
    const next = nearestDrawn({ row: base.row + dRow, col: base.col + dCol });
    if (extend) setFocus(next);
    else selectOnly(next);
  };

  // The buttons above the grid work on the selected cells, so those must be ones the user can see.
  useEffect(() => {
    if (!isDrawn(bounds, formatCell(anchor.row, anchor.col))) selectOnly(nearestDrawn(anchor));
    else if (!isDrawn(bounds, formatCell(focus.row, focus.col))) setFocus(nearestDrawn(focus));
  }, [bounds]);

  const handleCellKeyDown = (e: KeyboardEvent<HTMLTableCellElement>, addr: string) => {
    if (editingCell === addr) return;
    if (e.key === "Enter" || e.key === "F2") {
      e.preventDefault();
      startEdit(addr);
    } else if (e.key === "Backspace" || e.key === "Delete") {
      e.preventDefault();
      if (isMultiCell) onClearRange(selectedRange);
      else onCommitCell(addr, "");
    } else if (e.key === "ArrowDown") {
      e.preventDefault();
      moveSelection(1, 0, e.shiftKey);
    } else if (e.key === "ArrowUp") {
      e.preventDefault();
      moveSelection(-1, 0, e.shiftKey);
    } else if (e.key === "ArrowRight" || e.key === "Tab") {
      e.preventDefault();
      moveSelection(0, 1, e.shiftKey && e.key !== "Tab");
    } else if (e.key === "ArrowLeft") {
      e.preventDefault();
      moveSelection(0, -1, e.shiftKey);
    } else if (e.key.length === 1 && !e.metaKey && !e.ctrlKey && !e.altKey) {
      e.preventDefault();
      startEdit(addr, e.key);
    }
  };

  const handleEditorKeyDown = (e: KeyboardEvent<HTMLInputElement>, addr: string) => {
    if (e.key === "Enter") {
      e.preventDefault();
      commitEdit(addr, draft);
      moveSelection(1, 0);
    } else if (e.key === "Tab") {
      e.preventDefault();
      commitEdit(addr, draft);
      moveSelection(0, e.shiftKey ? -1 : 1);
    } else if (e.key === "Escape") {
      e.preventDefault();
      setEditingCell(null);
    }
  };

  const drawnBase = useMemo(() => drawnBaseArea(snapshot, grid, bounds), [snapshot, grid, bounds]);

  const visibleDisplayRows = useMemo(
    () =>
      grid.displayRows.filter((dr) => {
        if (dr.virtualRow !== null) return dr.virtualRow >= bounds.startRow && dr.virtualRow < bounds.endRow;
        if (dr.origin.kind === "base") return dr.origin.baseRow >= drawnBase.startRow && dr.origin.baseRow < drawnBase.endRow;
        return false;
      }),
    [grid.displayRows, bounds, drawnBase],
  );

  const visibleDisplayCols = useMemo(
    () =>
      grid.displayCols.filter((dc) => {
        if (dc.virtualCol !== null) return dc.virtualCol >= bounds.startCol && dc.virtualCol < bounds.endCol;
        if (dc.origin.kind === "base") return dc.origin.baseCol >= drawnBase.startCol && dc.origin.baseCol < drawnBase.endCol;
        return false;
      }),
    [grid.displayCols, bounds, drawnBase],
  );

  // Frozen rows/cols only apply when the window starts at row 0 / col 0 and no pending row/col op interferes.
  const hasRowDimChanges = changes.some((c) => c.tab === snapshot.tab && (c.kind === "insertRows" || c.kind === "deleteRows"));
  const hasColDimChanges = changes.some((c) => c.tab === snapshot.tab && (c.kind === "insertCols" || c.kind === "deleteCols"));
  const frozenRows = bounds.startRow === 0 && !hasRowDimChanges ? Math.min(snapshot.frozenRows ?? 0, 10) : 0;
  const frozenCols = bounds.startCol === 0 && !hasColDimChanges ? Math.min(snapshot.frozenCols ?? 0, 8) : 0;

  // Pixel width for each visible column (respecting Sheets columnMetadata + user drag resizes).
  const colPixelWidths = useMemo(
    () =>
      visibleDisplayCols.map((dc) => {
        if (dc.virtualCol !== null && customWidths[dc.virtualCol] !== undefined) return customWidths[dc.virtualCol]!;
        if (dc.origin.kind === "base" && snapshot.colWidths?.[dc.origin.baseCol] !== undefined) {
          return clamp(snapshot.colWidths[dc.origin.baseCol]!, 44, 540);
        }
        return 100;
      }),
    [visibleDisplayCols, customWidths, snapshot.colWidths],
  );

  const totalTableWidth = useMemo(
    () => ROW_HDR_WIDTH + colPixelWidths.reduce((sum, w) => sum + w, 0),
    [colPixelWidths],
  );

  const maxScrollX = Math.max(0, scrollMetrics.scrollWidth - scrollMetrics.clientWidth);
  const maxScrollY = Math.max(0, scrollMetrics.scrollHeight - scrollMetrics.clientHeight);
  const hThumbPct =
    scrollMetrics.scrollWidth > 0 && maxScrollX > 1
      ? Math.max(8, Math.min(100, (scrollMetrics.clientWidth / scrollMetrics.scrollWidth) * 100))
      : 100;
  const hThumbLeftPct = maxScrollX > 1 ? (scrollMetrics.scrollLeft / maxScrollX) * (100 - hThumbPct) : 0;
  const vThumbPct =
    scrollMetrics.scrollHeight > 0 && maxScrollY > 1
      ? Math.max(8, Math.min(100, (scrollMetrics.clientHeight / scrollMetrics.scrollHeight) * 100))
      : 100;
  const vThumbTopPct = maxScrollY > 1 ? (scrollMetrics.scrollTop / maxScrollY) * (100 - vThumbPct) : 0;

  const startThumbDrag = (axis: "x" | "y", startClientPos: number) => {
    const wrap = tableWrapRef.current;
    const track = axis === "x" ? hTrackRef.current : vTrackRef.current;
    if (!wrap || !track) return;
    const maxScroll = axis === "x" ? wrap.scrollWidth - wrap.clientWidth : wrap.scrollHeight - wrap.clientHeight;
    if (maxScroll <= 0) return;
    const trackSize = axis === "x" ? track.clientWidth : track.clientHeight;
    const thumbFrac = (axis === "x" ? hThumbPct : vThumbPct) / 100;
    const usableTrack = Math.max(1, trackSize * (1 - thumbFrac));
    const startScroll = axis === "x" ? wrap.scrollLeft : wrap.scrollTop;

    const onMove = (e: PointerEvent) => {
      const delta = (axis === "x" ? e.clientX : e.clientY) - startClientPos;
      const next = clamp(startScroll + (delta / usableTrack) * maxScroll, 0, maxScroll);
      if (axis === "x") wrap.scrollLeft = next;
      else wrap.scrollTop = next;
      syncScrollMetrics();
    };
    const onUp = () => {
      window.removeEventListener("pointermove", onMove);
      window.removeEventListener("pointerup", onUp);
      window.removeEventListener("pointercancel", onUp);
    };
    window.addEventListener("pointermove", onMove);
    window.addEventListener("pointerup", onUp);
    window.addEventListener("pointercancel", onUp);
  };

  const jumpOnTrack = (axis: "x" | "y", clientPos: number) => {
    const wrap = tableWrapRef.current;
    const track = axis === "x" ? hTrackRef.current : vTrackRef.current;
    if (!wrap || !track) return;
    const rect = track.getBoundingClientRect();
    const maxScroll = axis === "x" ? wrap.scrollWidth - wrap.clientWidth : wrap.scrollHeight - wrap.clientHeight;
    if (maxScroll <= 0) return;
    const frac = clamp((clientPos - (axis === "x" ? rect.left : rect.top)) / Math.max(1, axis === "x" ? rect.width : rect.height), 0, 1);
    if (axis === "x") wrap.scrollLeft = frac * maxScroll;
    else wrap.scrollTop = frac * maxScroll;
    syncScrollMetrics();
  };

  // Cumulative sticky left offsets for frozen columns.
  const frozenLeftByColIdx = useMemo(() => {
    const map = new Map<number, number>();
    let acc = ROW_HDR_WIDTH;
    visibleDisplayCols.forEach((dc, idx) => {
      if (dc.virtualCol !== null && dc.virtualCol < frozenCols) {
        map.set(idx, acc);
        acc += colPixelWidths[idx]!;
      }
    });
    return map;
  }, [visibleDisplayCols, frozenCols, colPixelWidths]);

  // Measure actual rendered heights of frozen rows so wrapped frozen headers stack with zero overlap.
  useLayoutEffect(() => {
    if (frozenRows === 0 || !tbodyRef.current) {
      setMeasuredFrozenTops([]);
      return;
    }
    const trs = tbodyRef.current.querySelectorAll<HTMLTableRowElement>("tr[data-frozen-row]");
    const tops: number[] = [];
    let acc = COL_HDR_HEIGHT;
    trs.forEach((tr) => {
      tops.push(acc);
      acc += tr.getBoundingClientRect().height || 24;
    });
    setMeasuredFrozenTops((prev) =>
      prev.length === tops.length && prev.every((v, i) => Math.abs(v - tops[i]!) < 0.5) ? prev : tops,
    );
  }, [frozenRows, snapshot, visibleDisplayRows, colPixelWidths, changes]);

  // Compute merged cell spans (splitting cleanly across frozenCols/frozenRows boundaries so sticky panes never clip).
  const { mergeSpans, coveredCells } = useMemo(() => {
    const spans = new Map<string, MergeSpanInfo>();
    const covered = new Set<string>();
    if (!snapshot.merges?.length || hasRowDimChanges || hasColDimChanges) {
      return { mergeSpans: spans, coveredCells: covered };
    }

    const rowIdxByBase = new Map<number, number>();
    visibleDisplayRows.forEach((dr, idx) => {
      if (dr.virtualRow !== null && dr.origin.kind === "base") rowIdxByBase.set(dr.origin.baseRow, idx);
    });
    const colIdxByBase = new Map<number, number>();
    visibleDisplayCols.forEach((dc, idx) => {
      if (dc.virtualCol !== null && dc.origin.kind === "base") colIdxByBase.set(dc.origin.baseCol, idx);
    });

    const registerRect = (startR: number, endR: number, startC: number, endC: number, masterAddr?: string) => {
      const r0 = Math.max(startR, bounds.startRow);
      const r1 = Math.min(endR, bounds.endRow);
      const c0 = Math.max(startC, bounds.startCol);
      const c1 = Math.min(endC, bounds.endCol);
      if (r0 >= r1 || c0 >= c1) return;
      if (!rowIdxByBase.has(r0) || !colIdxByBase.has(c0)) return;
      const key = `${r0}:${c0}`;
      spans.set(key, {
        rowSpan: r1 - r0,
        colSpan: c1 - c0,
        ...(masterAddr ? { masterBaseAddr: masterAddr } : {}),
      });
      for (let r = r0; r < r1; r++) {
        for (let c = c0; c < c1; c++) {
          if (r !== r0 || c !== c0) covered.add(`${r}:${c}`);
        }
      }
    };

    for (const m of snapshot.merges) {
      const masterAddr = formatCell(m.startRow, m.startCol);
      const crossesColFreeze = frozenCols > 0 && m.startCol < frozenCols && m.endCol > frozenCols;
      const crossesRowFreeze = frozenRows > 0 && m.startRow < frozenRows && m.endRow > frozenRows;
      if (crossesColFreeze && !crossesRowFreeze) {
        registerRect(m.startRow, m.endRow, m.startCol, frozenCols);
        registerRect(m.startRow, m.endRow, frozenCols, m.endCol, masterAddr);
      } else if (crossesRowFreeze && !crossesColFreeze) {
        registerRect(m.startRow, frozenRows, m.startCol, m.endCol);
        registerRect(frozenRows, m.endRow, m.startCol, m.endCol, masterAddr);
      } else if (!crossesColFreeze && !crossesRowFreeze) {
        registerRect(m.startRow, m.endRow, m.startCol, m.endCol);
      }
    }

    return { mergeSpans: spans, coveredCells: covered };
  }, [snapshot.merges, visibleDisplayRows, visibleDisplayCols, bounds, frozenCols, frozenRows, hasRowDimChanges, hasColDimChanges]);

  const startColResize = (vCol: number, startX: number, initialWidth: number) => {
    const onMove = (e: MouseEvent) => {
      const next = clamp(Math.round(initialWidth + (e.clientX - startX)), 44, 600);
      setCustomWidths((prev) => ({ ...prev, [vCol]: next }));
    };
    const onUp = () => {
      window.removeEventListener("mousemove", onMove);
      window.removeEventListener("mouseup", onUp);
    };
    window.addEventListener("mousemove", onMove);
    window.addEventListener("mouseup", onUp);
  };

  const submitAsk = async () => {
    const q = askDraft.trim();
    if (!q || asking) return;
    setAsking(true);
    try {
      await onAskAgent(selectedRange, q);
      setAskDraft("");
      setAskOpen(false);
    } finally {
      setAsking(false);
    }
  };

  return (
    <section className="grid-pane">
      <div className="toolbar">
        <div className="formula-group">
          <span className="cell-badge" data-testid="selected-cell">
            {selectedRange}
          </span>
          <input
            aria-label="Formula bar"
            className="formula-input"
            value={formulaDraft}
            placeholder="Value or =FORMULA"
            onChange={(e) => setFormulaDraft(e.target.value)}
            onBlur={() => {
              if (formulaDraft !== selectedRaw) onCommitCell(selectedCell, formulaDraft);
            }}
            onKeyDown={(e) => {
              if (e.key === "Enter") {
                e.preventDefault();
                if (formulaDraft !== selectedRaw) onCommitCell(selectedCell, formulaDraft);
                (e.target as HTMLInputElement).blur();
              } else if (e.key === "Escape") {
                setFormulaDraft(selectedRaw);
                (e.target as HTMLInputElement).blur();
              }
            }}
          />
        </div>

        <div className="format-group">
          <button
            type="button"
            className={selectedOverlay.format.bold ? "active" : ""}
            title={`Bold (${selectedRange})`}
            aria-label="Bold"
            onClick={() => onFormatRange(selectedRange, { bold: !selectedOverlay.format.bold })}
          >
            <strong>B</strong>
          </button>
          <button
            type="button"
            className={selectedOverlay.format.italic ? "active" : ""}
            title={`Italic (${selectedRange})`}
            aria-label="Italic"
            onClick={() => onFormatRange(selectedRange, { italic: !selectedOverlay.format.italic })}
          >
            <em>I</em>
          </button>
          <button
            type="button"
            className={selectedOverlay.format.numberFormat?.type === "CURRENCY" ? "active" : ""}
            title={`Currency (${selectedRange})`}
            aria-label="Currency format"
            onClick={() =>
              onFormatRange(selectedRange, {
                numberFormat:
                  selectedOverlay.format.numberFormat?.type === "CURRENCY"
                    ? null
                    : { type: "CURRENCY", pattern: "$#,##0.00" },
              })
            }
          >
            $
          </button>
          <button
            type="button"
            className={selectedOverlay.format.numberFormat?.type === "PERCENT" ? "active" : ""}
            title={`Percent (${selectedRange})`}
            aria-label="Percent format"
            onClick={() =>
              onFormatRange(selectedRange, {
                numberFormat:
                  selectedOverlay.format.numberFormat?.type === "PERCENT" ? null : { type: "PERCENT", pattern: "0.0%" },
              })
            }
          >
            %
          </button>

          <span className="divider" />

          {FILL_SWATCHES.map((s) => (
            <button
              key={s.label}
              type="button"
              className={`swatch-btn ${(selectedOverlay.format.fill ?? null) === s.value ? "active" : ""}`}
              title={`Fill ${s.label} (${selectedRange})`}
              aria-label={`Fill ${s.label}`}
              onClick={() => onFormatRange(selectedRange, { fill: s.value })}
            >
              <span className="swatch" style={{ background: s.swatch }} />
            </button>
          ))}

          <span className="divider" />

          <button
            type="button"
            className={selectedOverlay.note ? "active" : ""}
            title="Edit cell note"
            onClick={() => {
              setNoteDraft(selectedOverlay.note ?? "");
              setCommentOpen(false);
              setAskOpen(false);
              setNoteOpen((v) => !v);
            }}
          >
            Note
          </button>
          {!isLocalFile && (
            <button
              type="button"
              className={selectedOverlay.comments.length > 0 || selectedOverlay.commentChange ? "active" : ""}
              title="Add comment pinned to cell"
              onClick={() => {
                setCommentDraft("");
                setNoteOpen(false);
                setAskOpen(false);
                setCommentOpen((v) => !v);
              }}
            >
              Comment
            </button>
          )}
          <button
            type="button"
            className={askOpen ? "active" : ""}
            title={`Ask the agent about ${selectedRange}`}
            onClick={() => {
              setNoteOpen(false);
              setCommentOpen(false);
              setAskOpen((v) => !v);
            }}
          >
            Ask agent
          </button>

          <span className="divider" />

          <button type="button" title={`Insert row at ${anchor.row + 1}`} onClick={() => onInsertRow(anchor.row + 1)}>
            + Row
          </button>
          <button type="button" title={`Delete row ${anchor.row + 1}`} onClick={() => onDeleteRow(anchor.row + 1)}>
            − Row
          </button>
          <button type="button" title={`Insert column at ${indexToCol(anchor.col)}`} onClick={() => onInsertCol(indexToCol(anchor.col))}>
            + Col
          </button>
          <button type="button" title={`Delete column ${indexToCol(anchor.col)}`} onClick={() => onDeleteCol(indexToCol(anchor.col))}>
            − Col
          </button>
        </div>
      </div>

      {noteOpen && (
        <div className="note-popover">
          <label className="quiet" htmlFor="cell-note-input">
            Note on {selectedCell}
          </label>
          <textarea
            id="cell-note-input"
            value={noteDraft}
            rows={2}
            placeholder="Write a note, or leave blank to remove it"
            onChange={(e) => setNoteDraft(e.target.value)}
          />
          <div className="row">
            <button
              type="button"
              className="primary"
              onClick={() => {
                onNoteCell(selectedCell, noteDraft.trim() ? noteDraft : null);
                setNoteOpen(false);
              }}
            >
              Save note
            </button>
            {selectedOverlay.note && (
              <button
                type="button"
                onClick={() => {
                  onNoteCell(selectedCell, null);
                  setNoteOpen(false);
                }}
              >
                Remove note
              </button>
            )}
            <button type="button" onClick={() => setNoteOpen(false)}>
              Cancel
            </button>
          </div>
        </div>
      )}

      {commentOpen && !isLocalFile && (
        <div className="note-popover comment-popover">
          <label className="quiet" htmlFor="cell-comment-input">
            Comment pinned to {selectedCell}
          </label>
          <textarea
            id="cell-comment-input"
            value={commentDraft}
            rows={2}
            placeholder="Write a comment for this cell"
            onChange={(e) => setCommentDraft(e.target.value)}
          />
          <div className="row">
            <button
              type="button"
              className="primary"
              disabled={!commentDraft.trim()}
              onClick={() => {
                onCommentCell(selectedCell, commentDraft.trim());
                setCommentOpen(false);
              }}
            >
              Add comment
            </button>
            <button type="button" onClick={() => setCommentOpen(false)}>
              Cancel
            </button>
          </div>
        </div>
      )}

      {askOpen && (
        <div className="note-popover ask-popover">
          <label className="quiet" htmlFor="ask-agent-input">
            Ask the agent about <strong>{selectedRange}</strong>
          </label>
          <textarea
            id="ask-agent-input"
            value={askDraft}
            rows={2}
            placeholder="What should the agent check or change in these cells?"
            onChange={(e) => setAskDraft(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === "Enter" && (e.metaKey || e.ctrlKey)) {
                e.preventDefault();
                void submitAsk();
              }
            }}
          />
          <div className="row">
            <button type="button" className="primary" disabled={!askDraft.trim() || asking} onClick={() => void submitAsk()}>
              {asking ? "Sending…" : "Send to agent"}
            </button>
            <button type="button" onClick={() => setAskOpen(false)}>
              Cancel
            </button>
          </div>
        </div>
      )}

      {partialRangeNotice && (
        <div className="partial-notice row">
          <span>{partialRangeNotice}</span>
          <button type="button" className="primary" disabled={busy} onClick={onLoadWholeSheet}>
            Show whole sheet
          </button>
        </div>
      )}

      <div className="table-viewport">
        <div className="table-wrap" ref={tableWrapRef} onScroll={syncScrollMetrics}>
          <table className="sheet-grid" ref={tableRef} style={{ width: totalTableWidth }} role="grid">
          <colgroup>
            <col style={{ width: ROW_HDR_WIDTH }} />
            {colPixelWidths.map((w, i) => (
              <col key={i} style={{ width: w }} />
            ))}
          </colgroup>
          <thead>
            <tr>
              <th className="corner" />
              {visibleDisplayCols.map((dc, cIdx) => {
                if (dc.deletedBy) {
                  return (
                    <th
                      key={`delcol-${dc.deletedBy}-${cIdx}`}
                      scope="col"
                      className="deleted-hdr"
                      data-deleted-col-by={dc.deletedBy}
                      title="Pending column deletion"
                    >
                      −
                    </th>
                  );
                }
                const vCol = dc.virtualCol!;
                const isSelectedCol = vCol >= selection.startCol && vCol < selection.endCol;
                const isInsertedCol = dc.insertedBy !== null;
                const isFrozenCol = vCol < frozenCols;
                const isFreezeColEdge = frozenCols > 0 && vCol === frozenCols - 1;
                const left = frozenLeftByColIdx.get(cIdx);
                return (
                  <th
                    key={`col-${vCol}`}
                    scope="col"
                    data-col={indexToCol(vCol)}
                    data-inserted-col-by={dc.insertedBy ?? undefined}
                    className={[
                      isSelectedCol ? "col-selected" : "",
                      isInsertedCol ? "inserted-hdr" : "",
                      isFrozenCol ? "frozen-col-hdr" : "",
                      isFreezeColEdge ? "freeze-col-edge" : "",
                    ]
                      .filter(Boolean)
                      .join(" ")}
                    style={left !== undefined ? { left } : undefined}
                    title={isInsertedCol ? "Pending inserted column" : `Column ${indexToCol(vCol)}`}
                  >
                    <span>{isInsertedCol ? `+${indexToCol(vCol)}` : indexToCol(vCol)}</span>
                    <span
                      className="col-resize-handle"
                      onMouseDown={(e) => {
                        e.stopPropagation();
                        e.preventDefault();
                        startColResize(vCol, e.clientX, colPixelWidths[cIdx]!);
                      }}
                    />
                  </th>
                );
              })}
            </tr>
          </thead>
          <tbody ref={tbodyRef}>
            {visibleDisplayRows.map((dr, rowIdx) => {
              if (dr.deletedBy) {
                const isActiveDel = activeChangeId === dr.deletedBy;
                return (
                  <tr
                    key={`del-${dr.deletedBy}-${rowIdx}`}
                    className={`row-deleted ${isActiveDel ? "row-active-change" : ""}`}
                    data-deleted-by={dr.deletedBy}
                    onClick={() => onSelectCell(selectedCell, dr.deletedBy)}
                  >
                    <th scope="row" className="row-hdr deleted-hdr" title="Pending row deletion">
                      −
                    </th>
                    {visibleDisplayCols.map((dc, cIdx) => {
                      const baseCol = dc.origin.kind === "base" ? dc.origin.baseCol : null;
                      const v = baseCol !== null ? dr.deletedValues?.[baseCol] : undefined;
                      return (
                        <td key={cIdx} className="cell-deleted">
                          {v ? <del>{formatCellValue(v)}</del> : ""}
                        </td>
                      );
                    })}
                  </tr>
                );
              }

              const vRow = dr.virtualRow!;
              const isInsertedRow = dr.insertedBy !== null;
              const isActiveIns = isInsertedRow && activeChangeId === dr.insertedBy;
              const isSelectedRow = vRow >= selection.startRow && vRow < selection.endRow;
              const isFrozenRow = vRow < frozenRows;
              const isFreezeRowEdge = frozenRows > 0 && vRow === frozenRows - 1;
              const frozenTop = isFrozenRow ? (measuredFrozenTops[vRow] ?? COL_HDR_HEIGHT + vRow * 24) : undefined;
              const explicitHeight =
                dr.origin.kind === "base" && snapshot.rowHeights?.[dr.origin.baseRow] !== undefined
                  ? clamp(snapshot.rowHeights[dr.origin.baseRow]!, 22, 360)
                  : undefined;

              return (
                <tr
                  key={`row-${vRow}`}
                  className={[
                    isInsertedRow ? "row-inserted" : "",
                    isActiveIns ? "row-active-change" : "",
                    isFrozenRow ? "row-frozen" : "",
                    isFreezeRowEdge ? "freeze-row-edge" : "",
                  ]
                    .filter(Boolean)
                    .join(" ")}
                  style={explicitHeight !== undefined ? { height: explicitHeight } : undefined}
                  data-row={vRow + 1}
                  data-frozen-row={isFrozenRow ? "true" : undefined}
                  data-inserted-by={dr.insertedBy ?? undefined}
                >
                  <th
                    scope="row"
                    className={[
                      "row-hdr",
                      isSelectedRow ? "row-selected" : "",
                      isInsertedRow ? "inserted-hdr" : "",
                      isFrozenRow ? "frozen-row-hdr" : "",
                      isFreezeRowEdge ? "freeze-row-edge" : "",
                    ]
                      .filter(Boolean)
                      .join(" ")}
                    style={frozenTop !== undefined ? { top: frozenTop } : undefined}
                    title={isInsertedRow ? "Pending inserted row" : `Row ${vRow + 1}`}
                  >
                    {isInsertedRow ? `+${vRow + 1}` : vRow + 1}
                  </th>
                  {visibleDisplayCols.map((dc, cIdx) => {
                    if (dc.deletedBy) {
                      const baseRow = dr.origin.kind === "base" ? dr.origin.baseRow : null;
                      const v = baseRow !== null ? dc.deletedValues?.[baseRow] : undefined;
                      return (
                        <td
                          key={`delc-${cIdx}`}
                          className="cell-deleted col-deleted"
                          data-deleted-col-by={dc.deletedBy}
                          onClick={() => onSelectCell(selectedCell, dc.deletedBy)}
                        >
                          {v ? <del>{formatCellValue(v)}</del> : ""}
                        </td>
                      );
                    }

                    const col = dc.virtualCol!;
                    const mergeKey = `${vRow}:${col}`;
                    if (coveredCells.has(mergeKey)) return null;
                    const spanInfo = mergeSpans.get(mergeKey);

                    const addr = formatCell(vRow, col);
                    const ov = cellOverlayAt(snapshot, grid, changes, vRow, col);
                    const masterSnap = spanInfo?.masterBaseAddr ? snapshot.cells[spanInfo.masterBaseAddr] : null;
                    const isAnchor = anchor.row === vRow && anchor.col === col;
                    const inSelection =
                      vRow >= selection.startRow &&
                      vRow < selection.endRow &&
                      col >= selection.startCol &&
                      col < selection.endCol;
                    const isEditing = editingCell === addr;
                    const isHighlighted = highlightedCells.has(addr);
                    const pendingVal = ov.valueChange !== null;
                    const pendingFmt = ov.formatChange !== null;
                    const pendingNote = ov.noteChange !== null;
                    const hasComment = ov.comments.length > 0 || ov.commentChange !== null;
                    const isInsertedCol = dc.insertedBy !== null;
                    const isFrozenCol = col < frozenCols;
                    const isFreezeColEdge =
                      frozenCols > 0 && col + (spanInfo?.colSpan ?? 1) - 1 === frozenCols - 1 && isFrozenCol;
                    const frozenLeft = frozenLeftByColIdx.get(cIdx);
                    const linkedChangeId =
                      ov.valueChange?.id ??
                      ov.noteChange?.id ??
                      ov.commentChange?.id ??
                      ov.formatChange?.id ??
                      dr.insertedBy ??
                      dc.insertedBy;

                    const disp = ov.display;
                    const fill = disp.fill ?? ov.format.fill ?? masterSnap?.display?.fill ?? masterSnap?.format?.fill;
                    const textColor = disp.color ?? (fill ? contrastTextForFill(fill) : undefined);
                    const beforeText = ov.beforeValue ? formatCellValue(ov.beforeValue) : "";
                    const afterText = ov.value.kind === "empty" ? "" : ov.formatted || formatCellValue(ov.value);
                    const isWrapped =
                      disp.wrap === "WRAP" ||
                      ov.formatted.includes("\n") ||
                      (pendingVal && beforeText.length + afterText.length > 24);
                    const isNumeric =
                      ov.value.kind === "number" ||
                      (ov.value.kind === "formula" && /^[\d$€£+\-.,%\s]+$/.test(ov.formatted));

                    const cellStyle: CSSProperties = {};
                    if (disp.bold ?? ov.format.bold) cellStyle.fontWeight = 700;
                    if (disp.italic ?? ov.format.italic) cellStyle.fontStyle = "italic";
                    if (disp.underline && disp.strikethrough) cellStyle.textDecoration = "underline line-through";
                    else if (disp.underline) cellStyle.textDecoration = "underline";
                    else if (disp.strikethrough) cellStyle.textDecoration = "line-through";
                    if (disp.fontSize) cellStyle.fontSize = `${Math.round(disp.fontSize * 1.25)}px`;
                    if (fill && !pendingVal) cellStyle.backgroundColor = fill;
                    if (textColor && !pendingVal) cellStyle.color = textColor;
                    if (disp.hAlign) cellStyle.textAlign = disp.hAlign.toLowerCase() as CSSProperties["textAlign"];
                    if (disp.vAlign) cellStyle.verticalAlign = disp.vAlign.toLowerCase() as CSSProperties["verticalAlign"];
                    if (frozenTop !== undefined) cellStyle.top = frozenTop;
                    if (frozenLeft !== undefined) cellStyle.left = frozenLeft;

                    const classes = [
                      "cell",
                      isAnchor ? "selected" : "",
                      inSelection && isMultiCell ? "in-selection" : "",
                      isHighlighted ? "highlighted" : "",
                      isInsertedCol ? "col-inserted" : "",
                      isFrozenRow ? "frozen-row-cell" : "",
                      isFrozenCol ? "frozen-col-cell" : "",
                      isFrozenRow && isFrozenCol ? "frozen-corner-cell" : "",
                      isFreezeColEdge ? "freeze-col-edge" : "",
                      isFreezeRowEdge ? "freeze-row-edge" : "",
                      isWrapped ? "cell-wrap" : "",
                      ov.hasDropdown ? "has-dropdown" : "",
                      pendingVal ? "pending-value" : "",
                      pendingVal && ov.valueChange?.author === "you" ? "pending-yours" : "",
                      pendingFmt ? "pending-format" : "",
                      pendingNote ? "pending-note" : "",
                      !disp.hAlign && isNumeric ? "num" : "",
                    ]
                      .filter(Boolean)
                      .join(" ");

                    const tooltip = [
                      ov.value.kind === "formula" ? `Formula: ${ov.value.formula}` : null,
                      ov.note ? `Note: ${ov.note}` : null,
                      ...ov.comments.map((t) => `Comment (${t.author}): ${t.content}`),
                      ov.commentChange ? `Pending comment: ${ov.commentChange.content}` : null,
                    ]
                      .filter(Boolean)
                      .join("\n");

                    return (
                      <td
                        key={`c-${col}`}
                        data-cell={addr}
                        colSpan={spanInfo && spanInfo.colSpan > 1 ? spanInfo.colSpan : undefined}
                        rowSpan={spanInfo && spanInfo.rowSpan > 1 ? spanInfo.rowSpan : undefined}
                        tabIndex={isAnchor ? 0 : -1}
                        className={classes}
                        style={cellStyle}
                        title={tooltip || undefined}
                        onMouseDown={(e) => {
                          if (editingCell && editingCell !== addr) commitEdit(editingCell, draft);
                          if (e.shiftKey) {
                            setFocus({ row: vRow, col });
                          } else {
                            setAnchor({ row: vRow, col });
                            setFocus({ row: vRow, col });
                            draggingRef.current = true;
                            lastEmittedCellRef.current = addr;
                            onSelectCell(addr, linkedChangeId);
                          }
                        }}
                        onMouseOver={() => {
                          if (draggingRef.current) setFocus({ row: vRow, col });
                        }}
                        onDoubleClick={() => startEdit(addr)}
                        onKeyDown={(e) => handleCellKeyDown(e, addr)}
                      >
                        {hasComment ? (
                          <span className={`comment-corner ${ov.commentChange ? "pending" : ""}`} />
                        ) : (
                          ov.note && <span className={`note-corner ${pendingNote ? "pending" : ""}`} />
                        )}
                        {ov.hasDropdown && !isEditing && (
                          <span className="dropdown-arrow" aria-hidden="true">
                            ▾
                          </span>
                        )}
                        {isEditing ? (
                          <input
                            ref={cellInputRef}
                            aria-label={`Edit cell ${addr}`}
                            className="cell-editor"
                            value={draft}
                            onChange={(e) => setDraft(e.target.value)}
                            onBlur={() => commitEdit(addr, draft)}
                            onKeyDown={(e) => handleEditorKeyDown(e, addr)}
                          />
                        ) : pendingVal ? (
                          <div className="cell-diff">
                            {beforeText !== "" && <del className="diff-old">{beforeText}</del>}
                            {afterText !== "" ? (
                              <ins className="diff-new">{afterText}</ins>
                            ) : (
                              <span className="diff-cleared">(cleared)</span>
                            )}
                          </div>
                        ) : (
                          <span className="cell-text">{ov.formatted}</span>
                        )}
                      </td>
                    );
                  })}
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>

        <div
          className={`v-scrollbar ${maxScrollY <= 1 ? "inactive" : ""}`}
          ref={vTrackRef}
          role="scrollbar"
          aria-orientation="vertical"
          aria-label="Vertical sheet scrollbar"
          aria-valuenow={Math.round(scrollMetrics.scrollTop)}
          aria-valuemin={0}
          aria-valuemax={Math.round(maxScrollY)}
          onPointerDown={(e) => {
            if (e.target === vTrackRef.current) jumpOnTrack("y", e.clientY);
          }}
        >
          {maxScrollY > 1 && (
            <div
              className="sb-thumb v-thumb"
              style={{ height: `${vThumbPct}%`, top: `${vThumbTopPct}%` }}
              onPointerDown={(e) => {
                e.stopPropagation();
                e.preventDefault();
                startThumbDrag("y", e.clientY);
              }}
            />
          )}
        </div>

        <div
          className={`h-scrollbar ${maxScrollX <= 1 ? "inactive" : ""}`}
          ref={hTrackRef}
          role="scrollbar"
          aria-orientation="horizontal"
          aria-label="Horizontal sheet scrollbar"
          aria-valuenow={Math.round(scrollMetrics.scrollLeft)}
          aria-valuemin={0}
          aria-valuemax={Math.round(maxScrollX)}
          onPointerDown={(e) => {
            if (e.target === hTrackRef.current) jumpOnTrack("x", e.clientX);
          }}
        >
          {maxScrollX > 1 && (
            <div
              className="sb-thumb h-thumb"
              style={{ width: `${hThumbPct}%`, left: `${hThumbLeftPct}%` }}
              onPointerDown={(e) => {
                e.stopPropagation();
                e.preventDefault();
                startThumbDrag("x", e.clientX);
              }}
            />
          )}
        </div>
        <div className="sb-corner" />
      </div>

      {snapshot.tabs.length > 0 && (
        <div className="sheet-tabs" role="tablist" aria-label="Sheet tabs">
          {snapshot.tabs.map((t) => {
            const active = t.title === snapshot.tab;
            return (
              <button
                key={t.sheetId}
                type="button"
                role="tab"
                data-sheet-tab={t.title}
                aria-selected={active}
                disabled={busy}
                className={`sheet-tab ${active ? "active" : ""}`}
                onClick={() => {
                  if (!active) onSelectTab(t.title);
                }}
              >
                {t.title}
              </button>
            );
          })}
        </div>
      )}
    </section>
  );
}
