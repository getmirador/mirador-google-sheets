import { useEffect, useMemo, useRef, useState } from "react";
import type { AppDocumentState } from "../mirador/api.ts";
import { formatCell, formatRect, indexToCol, parseA1Range, parseCell, rectCells } from "../shared/a1.ts";
import { DEFAULT_RANGE, formatCellValue, parseUserInput, type Change, type GoogleSheet, type TabMeta } from "../shared/document.ts";
import { cellOverlayAt, changeTouchedAddresses, isDrawn, projectGrid, visibleGridBounds } from "../shared/grid.ts";
import { SIGN_IN } from "../shared/sign-in.ts";
import { Grid } from "./Grid.tsx";
import { Sidebar } from "./Sidebar.tsx";

const ROWS_LOADED_ABOVE = 100;
const ROWS_LOADED_FROM = 400;

/** The start of the tab when the cell is in it, else the rows around the cell. */
function rangeWithCell(tabs: TabMeta[], tabTitle: string, cell: string): string {
  const whole = parseA1Range(wholeRangeForTab(tabs, tabTitle));
  const { row, col } = parseCell(cell);
  if (row < whole.endRow && col < whole.endCol) return formatRect(whole);
  const rowCount = tabs.find(({ title }) => title === tabTitle)?.rowCount ?? row + ROWS_LOADED_FROM;
  return formatRect({
    startRow: Math.max(0, row - ROWS_LOADED_ABOVE),
    endRow: Math.max(row + 1, Math.min(rowCount, row + ROWS_LOADED_FROM)),
    startCol: 0,
    endCol: Math.max(whole.endCol, col + 1),
  });
}

function wholeRangeForTab(tabs: TabMeta[], tabTitle: string | null): string {
  const meta = tabTitle ? tabs.find((t) => t.title === tabTitle) : tabs[0];
  if (!meta) return DEFAULT_RANGE;
  const cols = Math.max(1, Math.min(meta.columnCount, 52));
  const rows = Math.max(1, Math.min(meta.rowCount, 500));
  return `A1:${indexToCol(cols - 1)}${rows}`;
}

export function App({ state }: { state: AppDocumentState<GoogleSheet> }) {
  const { document: doc, problem, task } = state;
  const busy = task?.state === "running";
  const isLocalFile = Boolean(doc.localFile);

  const [urlInput, setUrlInput] = useState(doc.url ?? "");
  const [rangeInput, setRangeInput] = useState(doc.window.range);
  const [menuOpen, setMenuOpen] = useState(false);
  const [selectedCell, setSelectedCell] = useState("A1");
  const [activeChangeId, setActiveChangeId] = useState<string | null>(null);
  const [narrow, setNarrow] = useState(() => typeof window !== "undefined" && window.matchMedia("(max-width: 680px)").matches);
  const [sheetOpen, setSheetOpen] = useState(false);
  const [dismissedRunId, setDismissedRunId] = useState<number | null>(null);
  const [scrollRequest, setScrollRequest] = useState<{ cell: string; changeId?: string | null; seq: number } | null>(null);
  const pendingTabScrollRef = useRef<{ tab: string; cell: string; changeId?: string | null } | null>(null);
  const pendingPullRef = useRef<
    | { kind: "window"; tab: string | null; range: string; task: "pull" | "switch-tab" }
    | { kind: "link"; url: string }
    | null
  >(null);
  const scrollSeqRef = useRef(1);

  const requestScroll = (cell: string, changeId?: string | null) => {
    setSelectedCell(cell);
    setScrollRequest({ cell, changeId, seq: scrollSeqRef.current++ });
  };

  useEffect(() => {
    const pending = pendingPullRef.current;
    if (!pending || busy) return;
    if (pending.kind === "window" && doc.window.tab === pending.tab && doc.window.range === pending.range) {
      pendingPullRef.current = null;
      window.mirador.run(pending.task);
    } else if (pending.kind === "link" && doc.url === pending.url && doc.spreadsheetId) {
      pendingPullRef.current = null;
      window.mirador.run("pull");
    }
  }, [doc.window.tab, doc.window.range, doc.url, doc.spreadsheetId, busy]);

  useEffect(() => {
    const pending = pendingTabScrollRef.current;
    if (pending && doc.snapshot && doc.snapshot.tab === pending.tab) {
      pendingTabScrollRef.current = null;
      requestScroll(pending.cell, pending.changeId);
    }
  }, [doc.snapshot?.tab, doc.snapshot?.pulledAt]);

  useEffect(() => {
    const mq = window.matchMedia("(max-width: 680px)");
    const update = () => {
      setNarrow(mq.matches);
      if (!mq.matches) setSheetOpen(false);
    };
    update();
    mq.addEventListener("change", update);
    return () => mq.removeEventListener("change", update);
  }, []);

  useEffect(() => {
    setUrlInput(doc.url ?? "");
  }, [doc.url]);

  useEffect(() => {
    setRangeInput(doc.window.range);
  }, [doc.window.range]);

  const grid = useMemo(() => (doc.snapshot ? projectGrid(doc.snapshot, doc.changes) : null), [doc.snapshot, doc.changes]);

  const bounds = useMemo(() => (doc.snapshot && grid ? visibleGridBounds(doc.snapshot, grid, doc.changes) : null), [doc.snapshot, grid, doc.changes]);

  const highlightedCells = useMemo(() => {
    if (!activeChangeId) return new Set<string>();
    const found = doc.changes.find((c) => c.id === activeChangeId);
    if (!found) return new Set<string>();
    return new Set(changeTouchedAddresses(found, doc));
  }, [activeChangeId, doc]);

  // Keyboard shortcuts for reviewing pending changes when not typing in an input.
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      const target = e.target as HTMLElement | null;
      if (target && ["INPUT", "TEXTAREA", "SELECT"].includes(target.tagName)) return;
      if (e.metaKey || e.ctrlKey || e.altKey || doc.changes.length === 0) return;

      const idx = doc.changes.findIndex((c) => c.id === activeChangeId);
      if (e.key === "j" || e.key === "J") {
        e.preventDefault();
        focusChange(doc.changes[(idx + 1) % doc.changes.length]!);
      } else if (e.key === "k" || e.key === "K") {
        e.preventDefault();
        focusChange(doc.changes[(idx <= 0 ? doc.changes.length : idx) - 1]!);
      } else if ((e.key === "a" || e.key === "A") && idx !== -1 && !busy) {
        e.preventDefault();
        const cur = doc.changes[idx]!;
        window.mirador.apply({ op: "approve", id: cur.id, approved: !cur.approved });
      } else if ((e.key === "d" || e.key === "D") && idx !== -1 && !busy) {
        e.preventDefault();
        window.mirador.apply({ op: "drop", id: doc.changes[idx]!.id });
      }
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [doc, activeChangeId, busy]);

  const applyLinkAndPull = () => {
    const trimmed = urlInput.trim();
    if (!trimmed) return;
    if (doc.url === trimmed && doc.spreadsheetId) {
      window.mirador.run("pull");
      return;
    }
    pendingPullRef.current = { kind: "link", url: trimmed };
    window.mirador.apply({ op: "link", url: trimmed, range: rangeInput.trim() || undefined });
  };

  const applyWindowAndPull = (tab: string | null, range: string, task: "pull" | "switch-tab" = "pull") => {
    let normRange = range.trim() || DEFAULT_RANGE;
    try {
      normRange = formatRect(parseA1Range(normRange));
    } catch {
      // Let the host's apply() report the invalid range error.
    }
    if (doc.window.tab === tab && doc.window.range === normRange) {
      if (!busy) window.mirador.run(task);
      return;
    }
    pendingPullRef.current = { kind: "window", tab, range: normRange, task };
    if (busy) window.mirador.stopTask();
    window.mirador.apply({ op: "window", tab, range: normRange });
  };

  const loadRange = (tab: string | null, range: string, forceFresh = false) => {
    const switching = Boolean(tab && doc.snapshot && tab !== doc.snapshot.tab);
    setRangeInput(range);
    applyWindowAndPull(tab, range, switching && !forceFresh ? "switch-tab" : "pull");
  };

  const loadWholeSheet = (tabName?: string | null, forceFresh = false) => {
    const targetTab = tabName ?? doc.snapshot?.tab ?? doc.window.tab;
    loadRange(targetTab, wholeRangeForTab(doc.snapshot?.tabs ?? [], targetTab), forceFresh);
  };

  /** Scrolls to a cell, first loading what is around it when it is on another tab or further than the grid is drawn. */
  const goToCell = (tab: string, cell: string, changeId?: string | null) => {
    if (doc.snapshot?.tab === tab && bounds && isDrawn(bounds, cell)) {
      requestScroll(cell, changeId);
    } else {
      pendingTabScrollRef.current = { tab, cell, changeId };
      loadRange(tab, rangeWithCell(doc.snapshot?.tabs ?? [], tab, cell));
    }
  };

  const loadedIsPartial = Boolean(
    doc.snapshot &&
      (doc.snapshot.range.startRow > 0 ||
        doc.snapshot.range.startCol > 0 ||
        (doc.window.range !== wholeRangeForTab(doc.snapshot.tabs, doc.snapshot.tab) &&
          formatRect(doc.snapshot.range) !== wholeRangeForTab(doc.snapshot.tabs, doc.snapshot.tab))),
  );

  const partialRangeNotice =
    doc.snapshot && (doc.snapshot.range.startRow > 0 || doc.snapshot.range.startCol > 0)
      ? `Only ${formatRect(doc.snapshot.range)} was loaded from ${doc.localFile ? doc.localFile : "Google Sheets"}.`
      : null;

  const focusChange = (c: Change) => {
    setActiveChangeId(c.id);
    const cells = changeTouchedAddresses(c, doc);
    let targetCell = cells[0];
    if (!targetCell && (c.kind === "set" || c.kind === "clear" || c.kind === "format")) {
      const r = parseA1Range(c.range);
      targetCell = formatCell(r.startRow, r.startCol);
    }
    if (!targetCell) return;
    goToCell(c.tab, targetCell, c.id);
  };

  const taskNeedsSignIn =
    task?.state === "failed" &&
    Boolean(task.problem && /sign in|reauthentication|gcloud|account/i.test(task.problem));

  return (
    <div className="app">
      <header>
        <div className="header-left">
          <h2>{doc.snapshot ? doc.snapshot.title : "Google Sheets"}</h2>
          {doc.snapshot && (
            <span className="quiet account-pill">
              {doc.snapshot.account}
              {doc.snapshot.locale ? ` · ${doc.snapshot.locale}` : ""}
            </span>
          )}
        </div>

        <div className="header-right row">
          {doc.snapshot && (
            <>
              <select
                aria-label="Tab"
                value={doc.snapshot.tab}
                disabled={busy}
                onChange={(e) => loadWholeSheet(e.target.value)}
              >
                {doc.snapshot.tabs.map((t) => (
                  <option key={t.sheetId} value={t.title}>
                    {t.title}
                  </option>
                ))}
              </select>
              <input
                aria-label="Window range"
                className="range-input desktop-only"
                value={rangeInput}
                disabled={busy}
                onChange={(e) => setRangeInput(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === "Enter") {
                    e.preventDefault();
                    applyWindowAndPull(doc.snapshot?.tab ?? null, rangeInput);
                  }
                }}
              />
              {loadedIsPartial && (
                <button type="button" className="desktop-only" disabled={busy} onClick={() => loadWholeSheet()}>
                  Whole sheet
                </button>
              )}
              <button
                type="button"
                className="desktop-only"
                disabled={busy}
                onClick={() => applyWindowAndPull(doc.snapshot?.tab ?? null, rangeInput)}
              >
                Read again
              </button>
              <div className="menu-wrap">
                <button
                  type="button"
                  aria-label="More actions"
                  aria-expanded={menuOpen}
                  onClick={() => setMenuOpen((v) => !v)}
                >
                  ⋮
                </button>
                {menuOpen && (
                  <div className="menu" onMouseLeave={() => setMenuOpen(false)}>
                    {!isLocalFile && (
                      <button
                        type="button"
                        disabled={busy}
                        onClick={() => {
                          setMenuOpen(false);
                          window.mirador.run("sign-in");
                        }}
                      >
                        {SIGN_IN}
                      </button>
                    )}
                    <button
                      type="button"
                      disabled={busy}
                      onClick={() => {
                        setMenuOpen(false);
                        loadWholeSheet();
                      }}
                    >
                      Show whole sheet
                    </button>
                    <button
                      type="button"
                      disabled={busy}
                      onClick={() => {
                        setMenuOpen(false);
                        window.mirador.run("pull");
                      }}
                    >
                      Read again
                    </button>
                    {doc.lastSend && (
                      <button
                        type="button"
                        disabled={busy}
                        onClick={() => {
                          setMenuOpen(false);
                          window.mirador.run("undo-send");
                        }}
                      >
                        {isLocalFile ? "Undo last save" : "Undo last send"}
                      </button>
                    )}
                  </div>
                )}
              </div>
            </>
          )}
        </div>
      </header>

      {problem && <p className="problem">{problem}</p>}

      {task && task.state === "running" && (
        <div className="task running row">
          <span>{task.text ?? task.title}…</span>
          <button type="button" onClick={() => window.mirador.stopTask()}>
            Stop
          </button>
        </div>
      )}

      {task && task.state === "failed" && task.problem && (
        <div className="problem row">
          <span>{task.problem}</span>
          {taskNeedsSignIn && (
            <button type="button" className="primary" onClick={() => window.mirador.run("sign-in")}>
              {SIGN_IN}
            </button>
          )}
        </div>
      )}

      {task && task.state === "done" && task.summary && dismissedRunId !== task.runId && (
        <div className="task done row">
          <span>{task.summary}</span>
          <button
            type="button"
            className="dismiss-btn"
            aria-label="Dismiss status"
            onClick={() => setDismissedRunId(task.runId)}
          >
            ×
          </button>
        </div>
      )}

      {!doc.snapshot || !grid || !bounds ? (
        <main className="empty-state">
          <div className="empty-card">
            {isLocalFile ? (
              <>
                <h3>Open local workbook</h3>
                <p className="quiet">
                  Linked to <code>{doc.localFile}</code>. Click below to load its cells into the grid.
                </p>
                <div className="row">
                  <button type="button" className="primary" disabled={busy} onClick={() => window.mirador.run("pull")}>
                    Read the sheet
                  </button>
                </div>
              </>
            ) : (
              <>
                <h3>Open a Google Sheet</h3>
                <p className="quiet">
                  Paste a Google Sheets link below, or ask your agent to link and pull a sheet. Sign-in is shared with the Google Docs plugin.
                </p>
                <div className="field-row">
                  <input
                    aria-label="Google Sheet URL"
                    className="url-input"
                    placeholder="https://docs.google.com/spreadsheets/d/…/edit"
                    value={urlInput}
                    onChange={(e) => setUrlInput(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === "Enter") applyLinkAndPull();
                    }}
                  />
                  <input
                    aria-label="Range"
                    className="range-input"
                    placeholder="A1:AZ500"
                    value={rangeInput}
                    onChange={(e) => setRangeInput(e.target.value)}
                  />
                </div>
                <div className="row">
                  <button
                    type="button"
                    className="primary"
                    disabled={busy || (!urlInput.trim() && !doc.spreadsheetId)}
                    onClick={() => {
                      if (urlInput.trim() && urlInput.trim() !== doc.url) applyLinkAndPull();
                      else window.mirador.run("pull");
                    }}
                  >
                    Read the sheet
                  </button>
                  <button type="button" disabled={busy} onClick={() => window.mirador.run("sign-in")}>
                    {SIGN_IN}
                  </button>
                </div>
              </>
            )}
          </div>
        </main>
      ) : (
        <main className="workspace">
          <Grid
            snapshot={doc.snapshot}
            grid={grid}
            bounds={bounds}
            changes={doc.changes}
            isLocalFile={isLocalFile}
            busy={busy}
            selectedCell={selectedCell}
            activeChangeId={activeChangeId}
            highlightedCells={highlightedCells}
            scrollRequest={scrollRequest}
            partialRangeNotice={partialRangeNotice}
            onLoadWholeSheet={() => loadWholeSheet()}
            onSelectCell={(addr, changeId) => {
              setSelectedCell(addr);
              if (changeId !== undefined) setActiveChangeId(changeId);
            }}
            onSelectTab={(tabName) => loadWholeSheet(tabName)}
            onCommitCell={(addr, raw) => {
              const parsed = parseUserInput(raw);
              const val =
                parsed.kind === "empty"
                  ? null
                  : parsed.kind === "formula"
                    ? parsed.formula
                    : parsed.value;
              window.mirador.apply({ op: "set", cell: addr, value: val });
            }}
            onClearRange={(range) => {
              window.mirador.apply({ op: "clear", range });
            }}
            onFormatRange={(range, patch) => {
              window.mirador.apply({ op: "format", range, ...patch });
            }}
            onNoteCell={(addr, note) => {
              window.mirador.apply({ op: "note", cell: addr, note });
            }}
            onCommentCell={(addr, content) => {
              window.mirador.apply({ op: "comment", cell: addr, content });
            }}
            onAskAgent={async (range, question) => {
              const snap = doc.snapshot!;
              const rect = parseA1Range(range);
              const cellSummaries = rectCells(rect).map(({ row, col, address }) => {
                const ov = cellOverlayAt(snap, grid, doc.changes, row, col);
                if (ov.value.kind === "empty") return `${address}: (empty)`;
                if (ov.value.kind === "formula") {
                  return `${address}: ${JSON.stringify(ov.formatted)} [formula: ${ov.value.formula}]`;
                }
                return `${address}: ${JSON.stringify(ov.formatted || formatCellValue(ov.value))}`;
              });
              const where = doc.localFile ? `local workbook “${snap.title}”` : `Google Sheet “${snap.title}”`;
              const text = `In ${where} (tab “${snap.tab}”), regarding ${range}:\n${cellSummaries.join("\n")}\n\n${question}`;
              await window.mirador.prompt(text);
            }}
            onInsertRow={(atRow) => {
              window.mirador.apply({ op: "insertRows", atRow, count: 1 });
            }}
            onDeleteRow={(startRow) => {
              window.mirador.apply({ op: "deleteRows", startRow, count: 1 });
            }}
            onInsertCol={(atCol) => {
              window.mirador.apply({ op: "insertCols", atCol, count: 1 });
            }}
            onDeleteCol={(startCol) => {
              window.mirador.apply({ op: "deleteCols", startCol, count: 1 });
            }}
          />
          <Sidebar
            changes={doc.changes}
            comments={doc.snapshot.comments ?? []}
            activeTabName={doc.snapshot.tab}
            lastSend={doc.lastSend ?? null}
            isLocalFile={isLocalFile}
            activeChangeId={activeChangeId}
            busy={busy}
            narrow={narrow}
            sheetOpen={sheetOpen}
            onToggleSheet={setSheetOpen}
            onSelectChange={focusChange}
            onJumpCell={(cell) => goToCell(doc.snapshot!.tab, cell)}
            onApprove={(id, approved) => window.mirador.apply({ op: "approve", id, approved })}
            onApproveAll={() => window.mirador.apply({ op: "approveAll", approved: true })}
            onDrop={(id) => window.mirador.apply({ op: "drop", id })}
            onSend={() => window.mirador.run("push")}
            onUndoSend={() => window.mirador.run("undo-send")}
            onReplyComment={(commentId, content) => window.mirador.apply({ op: "reply", commentId, content })}
            onResolveComment={(commentId, resolved) => window.mirador.apply({ op: "resolveComment", commentId, resolved })}
          />
        </main>
      )}
    </div>
  );
}
