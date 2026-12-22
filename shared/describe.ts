import { formatCell, formatRect, parseA1Range, parseCell, rectContains, type GridRect } from "./a1.ts";
import { formatCellValue, type CellFormat, type Change, type CommentThread, type GoogleSheet, type Snapshot } from "./document.ts";
import { baseAreaOf, cellOverlayAt, changeSummary, projectGrid, type CellOverlay, type ProjectedGrid } from "./grid.ts";

/** Some harnesses pass on only the first 20 KB of a tool's answer, and Mirador adds words of its own to this one. */
const ANSWER_BYTES = 16_000;
const LEAST_CELL_BYTES = 3_000;
const COMMENT_BYTES = 3_000;
const CHANGE_BYTES = 6_000;
const COMMENT_TEXT_BYTES = 500;
const CHANGE_TEXT_BYTES = 300;
const TEXT_BYTES = 1_000;
const TEXT_BYTES_ALONE = 12_000;

const bytesOf = (text: string) => new TextEncoder().encode(text).length;
const isOneCell = (area: GridRect) => area.endRow - area.startRow === 1 && area.endCol - area.startCol === 1;

function formatTags(fmt?: CellFormat): string[] {
  if (!fmt) return [];
  const tags: string[] = [];
  if (fmt.bold) tags.push("bold");
  if (fmt.italic) tags.push("italic");
  if (fmt.numberFormat) tags.push(`fmt:${fmt.numberFormat.pattern ?? fmt.numberFormat.type}`);
  if (fmt.fill) tags.push(`fill:${fmt.fill}`);
  return tags;
}

/** A text as `shown` writes it, cut to what fits in so many bytes, saying how long it is. */
function cutText(text: string, room: number, shown: (text: string) => string): string {
  if (bytesOf(shown(text)) <= room) return shown(text);
  let length = Math.min(text.length, room);
  while (bytesOf(shown(text.slice(0, length))) > room) length = Math.floor(length * 0.9);
  return `${shown(`${text.slice(0, length)}…`)} (the first ${length} of ${text.length} characters)`;
}

/** The lines that fit in so many bytes, then how many don't, with what `restWords` says of them. */
function asManyAsFit(lines: string[], room: number, restWords: string): string[] {
  let bytesLeft = room;
  const firstLeftOut = lines.findIndex((line) => (bytesLeft -= bytesOf(line) + 1) < 0);
  return firstLeftOut === -1 ? lines : [...lines.slice(0, firstLeftOut), `… and ${lines.length - firstLeftOut} more lines${restWords}`];
}

function cellWords(address: string, overlay: CellOverlay, alone: boolean): string | null {
  const { value, formatted, note } = overlay;
  const tags = formatTags(overlay.format);
  const textsInCell = [true, note, value.kind === "formula"].filter(Boolean).length;
  const longestText = alone ? TEXT_BYTES_ALONE / textsInCell : TEXT_BYTES;
  if (value.kind === "empty" && !note && tags.length === 0 && !overlay.valueChange) return null;
  const quoted = (text: string) => cutText(text, longestText, JSON.stringify);
  const valueWords = () => {
    switch (value.kind) {
      case "empty":
        return "(empty)";
      case "formula": {
        const formula = `[formula: ${cutText(value.formula, longestText, String)}]`;
        return formatted && formatted !== value.formula ? `${quoted(formatted)} ${formula}` : formula;
      }
      case "number":
        return `${formatted || formatCellValue(value)} (${value.value})`;
      default:
        return quoted(formatted || formatCellValue(value));
    }
  };
  if (note) tags.push(`note:${quoted(note)}`);
  if (overlay.valueChange || overlay.noteChange || overlay.formatChange) tags.push("pending");
  return `${address}: ${valueWords()}${tags.length ? ` {${tags.join(", ")}}` : ""}`;
}

/** The cells of an area with something in them, read or pending, as ascending columns by ascending row. */
function filledCells(doc: GoogleSheet, snap: Snapshot, grid: ProjectedGrid, area: GridRect): Array<[row: number, cols: number[]]> {
  const colsByRow = new Map<number, Set<number>>();
  const add = (row: number, col: number) => {
    if (row < area.startRow || row >= area.endRow || col < area.startCol || col >= area.endCol) return;
    colsByRow.set(row, (colsByRow.get(row) ?? new Set()).add(col));
  };

  const activeRowOf = new Map(grid.activeRows.flatMap((origin, row): Array<[number, number]> => (origin.kind === "base" ? [[origin.baseRow, row]] : [])));
  const activeColOf = new Map(grid.activeCols.flatMap((origin, col): Array<[number, number]> => (origin.kind === "base" ? [[origin.baseCol, col]] : [])));
  for (const address of Object.keys(snap.cells)) {
    const base = parseCell(address);
    const row = activeRowOf.get(base.row);
    const col = activeColOf.get(base.col);
    if (row !== undefined && col !== undefined) add(row, col);
  }
  for (const change of doc.changes) {
    if (change.tab !== snap.tab) continue;
    if (change.kind === "note") {
      const { row, col } = parseCell(change.cell);
      add(row, col);
    } else if (change.kind === "set" || change.kind === "clear" || change.kind === "format") {
      const rect = parseA1Range(change.range);
      for (let row = Math.max(rect.startRow, area.startRow); row < Math.min(rect.endRow, area.endRow); row++) {
        for (let col = Math.max(rect.startCol, area.startCol); col < Math.min(rect.endCol, area.endCol); col++) add(row, col);
      }
    }
  }
  return [...colsByRow]
    .sort(([a], [b]) => a - b)
    .map(([row, cols]) => [row, [...cols].sort((a, b) => a - b)]);
}

interface CellListing {
  lines: string[];
  /** What didn't fit, in reading order. */
  left: GridRect[];
}

/** The cells of an area row by row, as many as fit: whole rows, except that a first row too long by itself is cut between two cells. */
function listCells(doc: GoogleSheet, snap: Snapshot, grid: ProjectedGrid, area: GridRect, room: number): CellListing {
  const lines: string[] = [];
  let bytesLeft = room;
  for (const [row, cols] of filledCells(doc, snap, grid, area)) {
    const cells = cols.flatMap((col) => {
      const words = cellWords(formatCell(row, col), cellOverlayAt(snap, grid, doc.changes, row, col), isOneCell(area));
      return words ? [{ col, words }] : [];
    });
    if (cells.length === 0) continue;
    const rowOf = (listed: typeof cells) => `Row ${row + 1}: ${listed.map(({ words }) => words).join(" | ")}`;
    const line = rowOf(cells);
    if (bytesOf(line) < bytesLeft) {
      lines.push(line);
      bytesLeft -= bytesOf(line) + 1;
      continue;
    }
    if (lines.length > 0) return { lines, left: [{ ...area, startRow: row }] };

    const firstLeftOut = cells.findIndex((_, index) => index > 0 && bytesOf(rowOf(cells.slice(0, index + 1))) >= bytesLeft);
    const restOfRow = firstLeftOut === -1 ? [] : [{ startRow: row, endRow: row + 1, startCol: cells[firstLeftOut]!.col, endCol: area.endCol }];
    const rowsBelow = row + 1 < area.endRow ? [{ ...area, startRow: row + 1 }] : [];
    return { lines: [rowOf(firstLeftOut === -1 ? cells : cells.slice(0, firstLeftOut))], left: [...restOfRow, ...rowsBelow] };
  }
  return { lines, left: [] };
}

function readOnWords(left: GridRect[], takesPart: boolean): string {
  const [next, ...later] = left.map(formatRect);
  const then = later.length ? `, then ${later.join(", ")}` : "";
  return takesPart
    ? `Not all of it fits here. Read on with app_state({ "part": "${next}" })${then}.`
    : `Not all of it fits here. To read on, apply { "op": "window", "range": "${next}" } and read app_state again${then}.`;
}

/** Says which cells of an area nobody read, so the agent doesn't take them for empty ones. */
function unreadWords(snap: Snapshot, grid: ProjectedGrid, area: GridRect): string | null {
  const base = baseAreaOf(grid, area);
  if (!base) return null;
  const tab = snap.tabs.find(({ title }) => title === snap.tab);
  const onTab = {
    ...base,
    endRow: Math.min(base.endRow, tab?.rowCount ?? base.endRow),
    endCol: Math.min(base.endCol, tab?.columnCount ?? base.endCol),
  };
  if (onTab.startRow >= onTab.endRow || onTab.startCol >= onTab.endCol) return `${snap.tab} has only ${tab?.rowCount} rows and ${tab?.columnCount} columns.`;
  if (rectContains(snap.range, onTab)) return null;
  return `Only ${formatRect(snap.range)} has been read, so the other cells of ${formatRect(area)} are unknown here, not empty. To read them, apply { "op": "window", "range": "${formatRect(onTab)}" }, then run the task "pull".`;
}

function cellSection(doc: GoogleSheet, snap: Snapshot, grid: ProjectedGrid, area: GridRect, room: number, takesPart: boolean): string[] {
  const { lines, left } = listCells(doc, snap, grid, area, room);
  const unread = unreadWords(snap, grid, area);
  return [
    ...(lines.length ? lines : [unread ? "(nothing read here)" : "(empty)"]),
    ...(left.length ? [readOnWords(left, takesPart)] : []),
    ...(unread ? [unread] : []),
  ];
}

/** The area an A1 range asks for on the tab that was read; a sheet name before it must be that tab's. */
function askedArea(snap: Snapshot, part: string): GridRect {
  const bang = part.lastIndexOf("!");
  const tab = bang === -1 ? null : part.slice(0, bang).trim().replace(/^'(.*)'$/, "$1").replaceAll("''", "'");
  if (tab !== null && tab !== snap.tab) {
    throw new Error(`${tab} isn't the tab that was read, ${snap.tab} is. Apply { "op": "window", "tab": ${JSON.stringify(tab)}, "range": "A1:Z100" }, then run the task "pull".`);
  }
  try {
    return parseA1Range(part.slice(bang + 1));
  } catch {
    throw new Error(`"${part}" isn't a range: give both corners, as in "A1:D20", or one cell, as in "B4".`);
  }
}

function headLines(doc: GoogleSheet, snap: Snapshot): string[] {
  return [
    `# ${snap.title}`,
    doc.localFile ? `Local file: ${doc.localFile}` : `URL: ${doc.url ?? snap.title}`,
    `Account: ${snap.account}${snap.locale ? ` · Locale: ${snap.locale}` : ""}`,
    `Active window: ${snap.tab} · ${doc.window.range}${formatRect(snap.range) !== doc.window.range ? ` (loaded: ${formatRect(snap.range)})` : ""}`,
    ...(snap.tabs.length > 0 ? [`Tabs: ${snap.tabs.map((t) => `${t.title} (${t.rowCount}×${t.columnCount})`).join(", ")}`] : []),
  ];
}

/** The open comments with their replies, a line for each. */
function commentLines(comments: CommentThread[], longestText: number): string[] {
  const quoted = (text: string) => cutText(text, longestText, JSON.stringify);
  return comments.flatMap(({ commentId, cell, author, content, replies }) => {
    const replyInfo = replies.length > 0 ? ` (${replies.length} repl${replies.length === 1 ? "y" : "ies"})` : "";
    return [`- ${commentId} [${cell || "sheet"}] ${author}: ${quoted(content)}${replyInfo}`, ...replies.map((reply) => `  - ${reply.author}: ${quoted(reply.content)}`)];
  });
}

function commentSection(snap: Snapshot, room: number, restWords = ""): string[] {
  const all = snap.comments ?? [];
  if (all.length === 0) return ["## Comments\nNone."];
  const open = all.filter(({ status }) => status === "OPEN");
  const resolved = all.length - open.length;
  const whole = commentLines(open, TEXT_BYTES_ALONE);
  const lines = bytesOf(whole.join("\n")) < room ? whole : commentLines(open, COMMENT_TEXT_BYTES);
  return [`## Comments (${open.length} open${resolved > 0 ? `, ${resolved} resolved` : ""})`, ...asManyAsFit(lines, room, restWords)];
}

function changeLine(change: Change): string {
  const cut = (text: string) => cutText(text, CHANGE_TEXT_BYTES, String);
  const problem = change.problem ? ` — CONFLICT: ${cut(change.problem)}` : "";
  return `- ${change.id} [${change.approved ? "approved" : "pending"}, ${change.author}]: ${cut(changeSummary(change))}${problem}`;
}

function changeSection(changes: Change[], room: number, restWords = ""): string[] {
  if (changes.length === 0) return ["## Pending changes\nNone."];
  const approved = changes.filter((change) => change.approved).length;
  return [`## Pending changes (${changes.length}, ${approved} approved)`, ...asManyAsFit(changes.map(changeLine), room, restWords)];
}

function describePart(doc: GoogleSheet, snap: Snapshot, part: string): string {
  const title = `# ${snap.title}`;
  if (part === "changes") return [title, ...changeSection(doc.changes, ANSWER_BYTES)].join("\n");
  if (part === "comments") return [title, ...commentSection(snap, ANSWER_BYTES)].join("\n");
  const grid = projectGrid(snap, doc.changes);
  const area = askedArea(snap, part);
  const head = [title, `## Cells of ${formatRect(area)} (${snap.tab})`];
  const pending = doc.changes.length ? `${doc.changes.length} pending change${doc.changes.length === 1 ? "" : "s"}: app_state({ "part": "changes" }) lists them.` : "No pending changes.";
  return [...head, ...cellSection(doc, snap, grid, area, ANSWER_BYTES - bytesOf([...head, pending].join("\n")), true), "", pending].join("\n");
}

/**
 * The sheet in words, short enough to reach the agent whole; `asked` is what Mirador passes from plugin API 43 on, with
 * what the agent wrote in app_state's `part`: an A1 range, "changes" or "comments".
 */
export function describeDocument(doc: GoogleSheet, asked?: { part?: string }): string {
  const lines: string[] = [];

  if (!doc.spreadsheetId && !doc.localFile) {
    lines.push("No Google Sheet or local .xlsx workbook is linked yet.");
    lines.push('Apply { "op": "link", "url": "https://docs.google.com/spreadsheets/d/<id>/edit", "tab": "<optional tab>", "range": "A1:Z100" } (or { "op": "link", "file": "budget.xlsx" }), then run the task "pull".');
    return lines.join("\n");
  }

  if (!doc.snapshot) {
    const target = doc.localFile ? `local workbook ${doc.localFile}` : (doc.url ?? doc.spreadsheetId);
    lines.push(`Linked to ${target} (window: ${doc.window.tab ?? "first tab"} · ${doc.window.range}).`);
    lines.push('Run the task "pull" to read the sheet.');
    return lines.join("\n");
  }

  const snap = doc.snapshot;
  if (asked?.part) return describePart(doc, snap, asked.part);
  const grid = projectGrid(snap, doc.changes);
  const takesPart = asked !== undefined;
  const head = [...headLines(doc, snap), "", `## Cells (${snap.tab})`];

  const restIn = (part: string) => (takesPart ? `: app_state({ "part": "${part}" })` : "");
  if (snap.comments?.length) lines.push("", ...commentSection(snap, COMMENT_BYTES, restIn("comments")));
  lines.push("", ...changeSection(doc.changes, CHANGE_BYTES, restIn("changes")));

  if (doc.lastSend) {
    lines.push(`Last send: ${doc.lastSend.summary} (user can undo if unchanged in Google Sheets).`);
  }

  lines.push("");
  lines.push("Operations (one per apply call):");
  lines.push('- { "op": "set", "cell": "B2", "value": 42 } or { "op": "set", "range": "A2:B3", "values": [["Apples", 10.5], ["Total", "=SUM(B2:B2)"]] }');
  lines.push('- { "op": "clear", "range": "B2:B4" }');
  lines.push('- { "op": "note", "cell": "B4", "note": "Auto-summed" } (or null to remove)');
  if (!doc.localFile) {
    lines.push('- { "op": "comment", "cell": "B2", "content": "Check this figure" } | { "op": "reply", "commentId": "doco.…", "content": "Looks right" } | { "op": "resolveComment", "commentId": "doco.…" }');
  }
  lines.push('- { "op": "format", "range": "A1:B1", "bold": true, "italic": false, "numberFormat": { "type": "CURRENCY", "pattern": "$#,##0.00" }, "fill": "#e8f0fe" }');
  lines.push('- { "op": "insertRows", "atRow": 3, "count": 1 } | { "op": "deleteRows", "startRow": 3, "count": 1 }');
  lines.push('- { "op": "insertCols", "atCol": "B", "count": 1 } | { "op": "deleteCols", "startCol": "B", "count": 1 }');
  lines.push('- { "op": "window", "tab": "Sheet2", "range": "A1:Z100" } (then run task "pull")');
  if (takesPart) lines.push('- To read some cells only: app_state({ "part": "A1:D20" }), one cell in full: app_state({ "part": "B4" }), or only the lists: app_state({ "part": "changes" }) or app_state({ "part": "comments" })');
  lines.push('- { "op": "drop", "id": "c1" }');
  lines.push("Only the user can approve changes and send them to Google Sheets.");

  const room = Math.max(LEAST_CELL_BYTES, ANSWER_BYTES - bytesOf([...head, ...lines].join("\n")));
  return [...head, ...cellSection(doc, snap, grid, parseA1Range(doc.window.range), room, takesPart), ...lines].join("\n");
}
