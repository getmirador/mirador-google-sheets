import { describe, expect, test } from "bun:test";
import type { AppAuthor } from "../mirador/api.ts";
import { parseA1Range } from "../shared/a1.ts";
import { describeDocument } from "../shared/describe.ts";
import { newDocument, type CellSnapshot, type GoogleSheet } from "../shared/document.ts";
import { applyOperation } from "../shared/operations.ts";

const agent: AppAuthor = { kind: "agent", conversationId: "c1", turnSeq: 1 };
const you: AppAuthor = { kind: "you" };
const TOOL_ANSWER_LIMIT = 20_000;

const words = (formatted: string): CellSnapshot => ({ input: { kind: "string", value: formatted }, formatted });

/** A tab of 5000 rows and 26 columns, read as far as `range`. */
function sheetWith(cells: Record<string, CellSnapshot>, range = "A1:Z1000"): GoogleSheet {
  return {
    ...newDocument(),
    url: "https://docs.google.com/spreadsheets/d/1big/edit",
    spreadsheetId: "1big",
    window: { tab: "Árak", range },
    snapshot: {
      title: "Big sheet",
      locale: "hu_HU",
      account: "ana@example.com",
      pulledAt: 1,
      tabs: [
        { sheetId: 1, title: "Árak", rowCount: 5000, columnCount: 26 },
        { sheetId: 2, title: "Bob's tab", rowCount: 100, columnCount: 26 },
      ],
      sheetId: 1,
      tab: "Árak",
      range: parseA1Range(range),
      cells,
    },
  };
}

const bigSheet = () =>
  sheetWith(Object.fromEntries(Array.from({ length: 1000 }, (_, index) => index + 1).flatMap((row) => ["A", "B", "C"].map((col) => [`${col}${row}`, words(`${col}${row} értéke`)]))));

const bytes = (text: string) => new TextEncoder().encode(text).length;
const listedRows = (text: string) => [...text.matchAll(/^Row (\d+):/gm)].map(([, row]) => Number(row));
const nextPart = (text: string) => /Read on with app_state\(\{ "part": "([^"]+)" \}\)/.exec(text)?.[1];

describe("describeDocument on a big sheet", () => {
  test("stays short enough to reach the agent whole, with the pending changes and operations in it, and says where to read on", () => {
    const doc = applyOperation(bigSheet(), { op: "set", cell: "A900", value: "Far down" }, agent).document;
    const text = describeDocument(doc, {});
    expect(bytes(text)).toBeLessThan(TOOL_ANSWER_LIMIT * 0.85);
    expect(text).toContain("## Pending changes (1, 0 approved)");
    expect(text).toContain("Set A900 to Far down");
    expect(text).toContain("Only the user can approve changes and send them to Google Sheets.");
    expect(nextPart(text)).toBe(`A${listedRows(text).at(-1)! + 1}:Z1000`);
  });

  test("reading on from where each answer stopped gives every row once", () => {
    const doc = bigSheet();
    const answers = [describeDocument(doc, {})];
    for (let part = nextPart(answers[0]!); part; part = nextPart(answers.at(-1)!)) answers.push(describeDocument(doc, { part }));
    expect(answers.flatMap(listedRows)).toEqual(Array.from({ length: 1000 }, (_, index) => index + 1));
    expect(answers.every((text) => bytes(text) < TOOL_ANSWER_LIMIT)).toBe(true);
    expect(answers.length).toBeLessThan(10);
  });

  test("a row too long for one answer is cut between two cells, and long text in a cell is shown in full by itself", () => {
    const columns = Array.from({ length: 26 }, (_, index) => String.fromCharCode(65 + index));
    const doc = sheetWith({ ...Object.fromEntries(columns.map((col) => [`${col}1`, words(`${col} `.repeat(4000))])), A2: words("Second row") });
    const first = describeDocument(doc, { part: "A1:Z2" });
    expect(first).toContain("of 8000 characters)");
    expect(first).toMatch(/Read on with app_state\(\{ "part": "[B-Z]1:Z1" \}\), then A2:Z2\./);
    const second = describeDocument(doc, { part: nextPart(first)! });
    expect(second).toContain(`${nextPart(first)!.split(":")[0]}: `);
    expect(second).not.toContain("Second row");
    expect(describeDocument(doc, { part: "B1" })).toContain(JSON.stringify("B ".repeat(4000)));
  });

  test("a Mirador without parts reads on by moving the window", () => {
    const text = describeDocument(bigSheet());
    expect(text).not.toContain('"part"');
    const range = /apply \{ "op": "window", "range": "([^"]+)" \} and read app_state again/.exec(text)![1]!;
    const moved = applyOperation(bigSheet(), { op: "window", range }, agent).document;
    expect(listedRows(describeDocument(moved))[0]).toBe(listedRows(text).at(-1)! + 1);
  });
});

describe("long texts and lists", () => {
  const longText = "ő".repeat(30_000);

  test("texts of any alphabet leave room for what comes after them", () => {
    const everything: CellSnapshot = { input: { kind: "formula", formula: `="${longText}"` }, formatted: `${longText}\n`, note: longText };
    const doc = sheetWith({ A1: everything, B1: everything, A2: words("Second row") });
    const whole = describeDocument(doc, {});
    expect(bytes(whole)).toBeLessThan(TOOL_ANSWER_LIMIT * 0.85);
    expect(whole).toContain("Second row");
    expect(whole).toContain("Only the user can approve changes and send them to Google Sheets.");
    const alone = describeDocument(doc, { part: "A1" });
    expect(bytes(alone)).toBeLessThan(TOOL_ANSWER_LIMIT * 0.85);
    expect(bytes(alone)).toBeGreaterThan(bytes(describeDocument(doc, { part: "A1:B1" })) * 1.5);
    expect(alone).toContain("of 30001 characters)");
  });

  test("many changes and comments are cut in the whole sheet's description, and listed when asked for", () => {
    const thread = (index: number) => ({ commentId: `doco.${index}`, cell: "A1", content: index === 0 ? "ő".repeat(400) : `Comment ${index}`, author: "Bob", status: "OPEN" as const, replies: [{ postId: `p${index}`, author: "Ana", content: "Yes" }] });
    const bare = bigSheet();
    const commented: GoogleSheet = { ...bare, snapshot: { ...bare.snapshot!, comments: Array.from({ length: 150 }, (_, index) => thread(index)) } };
    const doc = Array.from({ length: 250 }, (_, index) => index + 1).reduce((changed, row) => applyOperation(changed, { op: "set", cell: `D${row}`, value: `New ${row}` }, agent).document, commented);
    const whole = describeDocument(doc, {});
    expect(bytes(whole)).toBeLessThan(TOOL_ANSWER_LIMIT * 0.85);
    expect(listedRows(whole).length).toBeGreaterThan(10);
    expect(whole).toContain("## Pending changes (250, 0 approved)");
    expect(whole).toMatch(/… and \d+ more lines: app_state\(\{ "part": "changes" \}\)/);
    expect(whole).toMatch(/… and \d+ more lines: app_state\(\{ "part": "comments" \}\)/);
    expect(whole).toContain("of 400 characters)");
    expect(describeDocument(doc)).toMatch(/… and \d+ more lines$/m);

    const changes = describeDocument(doc, { part: "changes" });
    expect(changes).toContain("Set D250 to New 250");
    const comments = describeDocument(doc, { part: "comments" });
    expect(comments).toContain('"Comment 149"');
    expect(comments).toContain("ő".repeat(400));
    expect(bytes(changes)).toBeLessThan(TOOL_ANSWER_LIMIT * 0.85);
    expect(bytes(comments)).toBeLessThan(TOOL_ANSWER_LIMIT * 0.85);
    expect(describeDocument(bigSheet(), { part: "comments" })).toContain("None.");
    expect(describeDocument(bigSheet(), { part: "changes" })).toContain("None.");
  });
});

describe("long changes and comments", () => {
  const isShortEnough = (text: string) => expect(bytes(text)).toBeLessThan(TOOL_ANSWER_LIMIT * 0.85);

  test("every change is listed, however long the text it sets or its conflict is", () => {
    const rows = Array.from({ length: 10 }, (_, index) => index + 1);
    const long = rows.reduce((doc, row) => applyOperation(doc, { op: "set", cell: `D${row}`, value: "x".repeat(3_000) }, agent).document, bigSheet());
    const doc = { ...long, changes: long.changes.map((change, index) => (index === 0 ? { ...change, problem: `D1 changed in Google Sheets (now "${"ő".repeat(30_000)}")` } : change)) };
    for (const text of [describeDocument(doc, {}), describeDocument(doc, { part: "changes" })]) {
      expect([...text.matchAll(/^- (c\d+) \[pending/gm)].map(([, id]) => id)).toEqual(rows.map((row) => `c${row}`));
      expect(text).toContain("CONFLICT: D1 changed in Google Sheets");
      isShortEnough(text);
    }
  });

  test("a long comment is whole when the others leave room for it, else every one is listed", () => {
    const withComments = (...contents: string[]): GoogleSheet => {
      const doc = bigSheet();
      return { ...doc, snapshot: { ...doc.snapshot!, comments: contents.map((content, index) => ({ commentId: `doco.${index}`, cell: "A1", content, author: "Bob", status: "OPEN", replies: [] })) } };
    };
    const long = "y".repeat(9_000);
    expect(describeDocument(withComments(long, "Short"), { part: "comments" })).toContain(long);
    const several = describeDocument(withComments(long, long, long), { part: "comments" });
    expect([...several.matchAll(/^- (doco\.\d)/gm)]).toHaveLength(3);
    isShortEnough(several);
  });

  test("a long pending text beside a long note is cut when its cell is asked for", () => {
    const noted = applyOperation(sheetWith({}), { op: "note", cell: "A1", note: "ő".repeat(20_000) }, agent).document;
    const text = describeDocument(applyOperation(noted, { op: "set", cell: "A1", value: "ű".repeat(20_000) }, agent).document, { part: "A1" });
    expect(text).toContain("note:");
    isShortEnough(text);
  });
});

describe("a part of the sheet", () => {
  test("holds the cells of the asked range only, pending ones marked", () => {
    const doc = applyOperation(bigSheet(), { op: "set", cell: "B501", value: "New" }, agent).document;
    const text = describeDocument(doc, { part: "b500:c501" });
    expect(text).toContain("## Cells of B500:C501 (Árak)");
    expect(text).toContain('Row 500: B500: "B500 értéke" | C500: "C500 értéke"');
    expect(text).toContain('Row 501: B501: "New" {pending} | C501: "C501 értéke"');
    expect(listedRows(text)).toEqual([500, 501]);
    expect(text).toContain('1 pending change: app_state({ "part": "changes" }) lists them.');
    expect(describeDocument(bigSheet(), { part: "'Árak'!A7" })).toContain('Row 7: A7: "A7 értéke"');
  });

  test("says which cells nobody read instead of calling them empty, by the rows Google has under pending row changes", () => {
    expect(describeDocument(bigSheet(), { part: "D1:E20" })).toContain("(empty)");
    const unread = describeDocument(bigSheet(), { part: "A990:C1200" });
    expect(listedRows(unread)).toHaveLength(11);
    expect(unread).toContain('Only A1:Z1000 has been read, so the other cells of A990:C1200 are unknown here, not empty. To read them, apply { "op": "window", "range": "A990:C1200" }');

    const withRowsAbove = applyOperation(bigSheet(), { op: "insertRows", atRow: 3, count: 10 }, agent).document;
    expect(describeDocument(withRowsAbove, { part: "A1010:C1010" })).toContain('A1010: "A1000 értéke"');
    expect(describeDocument(withRowsAbove, { part: "A1010:C1010" })).not.toContain("has been read");
    const past = describeDocument(withRowsAbove, { part: "A4010:C4010" });
    expect(past).toContain("(nothing read here)");
    expect(past).toContain('{ "op": "window", "range": "A4000:C4000" }');
    expect(describeDocument(withRowsAbove, { part: "A4:C5" })).toContain("(empty)");
  });

  test("a range past the end of the tab, on another tab, or without its corners says so", () => {
    expect(describeDocument(bigSheet(), { part: "A6000:C6001" })).toContain("Árak has only 5000 rows and 26 columns.");
    expect(() => describeDocument(bigSheet(), { part: "'Bob''s tab'!A1:B2" })).toThrow('Bob\'s tab isn\'t the tab that was read, Árak is. Apply { "op": "window", "tab": "Bob\'s tab"');
    expect(() => describeDocument(bigSheet(), { part: "A:C" })).toThrow('"A:C" isn\'t a range: give both corners, as in "A1:D20", or one cell, as in "B4".');
  });

  test("a window moved but not read yet isn't described as empty", () => {
    const moved = applyOperation(bigSheet(), { op: "window", range: "A4000:Z4100" }, agent).document;
    const text = describeDocument(moved, {});
    expect(text).toContain("(nothing read here)");
    expect(text).toContain('Only A1:Z1000 has been read');
    expect(describeDocument(applyOperation(moved, { op: "set", cell: "A1", value: "x" }, you).document, {})).toContain("Set A1 to x");
  });
});
