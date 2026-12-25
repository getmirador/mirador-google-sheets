import { describe, expect, test } from "bun:test";
import type { AppAuthor } from "../mirador/api.ts";
import { formatCell, parseA1Range, parseCell } from "../shared/a1.ts";
import { snapshotOf } from "../shared/convert.ts";
import { newDocument, type GoogleSheet, type Snapshot } from "../shared/document.ts";
import { projectGrid } from "../shared/grid.ts";
import { applyOperation } from "../shared/operations.ts";
import { planPush, type PushPlan } from "../shared/push.ts";
import { indexAfter } from "../shared/shift.ts";
import { sampleGoogleResponse } from "./sheet.test.ts";

const agent: AppAuthor = { kind: "agent", conversationId: "conv-1", turnSeq: 1 };
const you: AppAuthor = { kind: "you" };
const text = (value: string) => ({ input: { kind: "string" as const, value }, formatted: value });

/** A1:B4 of the sample is Item/Amount, Apples, Oranges, Total. */
function docWith(...changes: Record<string, unknown>[]): GoogleSheet {
  const linked = applyOperation(newDocument(), { op: "link", url: "https://docs.google.com/spreadsheets/d/1testSpreadsheetIdForMiradorSheets/edit" }, agent).document;
  const pulled = applyOperation(linked, { op: "pulled", snapshot: snapshotOf(sampleGoogleResponse(), sampleGoogleResponse(), "A1:F20", "ana@example.com", 1000) }, agent).document;
  return changes.reduce((doc, change) => applyOperation(doc, change, agent).document, pulled);
}

const approved = (doc: GoogleSheet, ...ids: string[]) => ids.reduce((current, id) => applyOperation(current, { op: "approve", id, approved: true }, you).document, doc);

const withCells = (snapshot: Snapshot, cells: Snapshot["cells"]): Snapshot => ({ ...structuredClone(snapshot), cells: { ...structuredClone(snapshot.cells), ...cells } });

/** The sheet once the rows and columns of a send went in or out. */
const shifted = (snapshot: Snapshot, { shift }: PushPlan): Snapshot => ({
  ...snapshot,
  cells: Object.fromEntries(
    Object.entries(snapshot.cells).flatMap(([address, cell]) => {
      const { row, col } = parseCell(address);
      const [toRow, toCol] = [indexAfter(shift.rowOps, row), indexAfter(shift.colOps, col)];
      return toRow === null || toCol === null ? [] : [[formatCell(toRow, toCol), cell]];
    }),
  ),
});

function afterSending(doc: GoogleSheet, live: Snapshot): { doc: GoogleSheet; live: Snapshot; plan: PushPlan } {
  const plan = planPush(doc, live);
  const now = shifted(live, plan);
  return { plan, live: now, doc: applyOperation(doc, { op: "pushed", snapshot: now, sent: plan.sent, problems: plan.problems, lastSend: plan.lastSend, left: plan.left, shifts: [plan.shift] }, you).document };
}

describe("changes that conflict with the sheet", () => {
  test("a conflict names where its cells are once the same send has moved them", () => {
    const doc = approved(docWith({ op: "insertRows", atRow: 1 }, { op: "insertCols", atCol: "A" }, { op: "set", cell: "C3", value: 99 }, { op: "note", cell: "C5", note: "mine" }, { op: "deleteRows", startRow: 4 }), "c1", "c2", "c3", "c4", "c5");
    const live = withCells(doc.snapshot!, { B2: text("theirs"), B3: text("theirs"), B4: { ...doc.snapshot!.cells.B4!, note: "theirs" } });
    const { problems, sent } = planPush(doc, live);
    expect(sent).toEqual(["c1", "c2"]);
    expect(problems.c3).toStartWith("C3 changed in Google Sheets");
    expect(problems.c4).toStartWith("The note on C5 changed in Google Sheets");
    expect(problems.c5).toStartWith("C4 changed in Google Sheets");
  });

  test("a row left to delete keeps its cells when a send inserts a row above it", () => {
    const doc = approved(docWith({ op: "insertRows", atRow: 2 }, { op: "deleteRows", startRow: 4 }), "c1");
    const { doc: after, live } = afterSending(doc, doc.snapshot!);
    expect(after.changes.map(({ id }) => id)).toEqual(["c2"]);
    const { problems, requests } = planPush(approved(after, "c2"), live);
    expect(problems).toEqual({});
    expect(requests).toEqual([{ deleteDimension: { range: { sheetId: 42, dimension: "ROWS", startIndex: 3, endIndex: 4 } } }]);
  });

  test("rows and columns left to insert keep the line they go before when a send moves it", () => {
    const doc = approved(docWith({ op: "insertRows", atRow: 2 }, { op: "insertCols", atCol: "A" }, { op: "insertRows", atRow: 5 }, { op: "insertCols", atCol: "C" }), "c1", "c2");
    const { doc: after, live } = afterSending(doc, doc.snapshot!);
    expect(planPush(approved(after, "c3", "c4"), live)).toMatchObject({ problems: {}, sent: ["c3", "c4"] });
  });

  test("a change approved again after a conflict goes over what the sheet was found to hold", () => {
    for (const [change, theirs] of [
      [{ op: "set", cell: "B2", value: 99 }, { B2: text("theirs") }],
      [{ op: "clear", range: "A2:B2" }, { B2: text("theirs") }],
      [{ op: "note", cell: "B2", note: "mine" }, { B2: { ...text("$10.50"), note: "theirs" } }],
      [{ op: "format", range: "A2", bold: true }, { A2: { ...text("Apples"), format: { bold: true } } }],
      [{ op: "deleteRows", startRow: 2 }, { B2: text("theirs") }],
      [{ op: "deleteRows", startRow: 2 }, { C2: { ...text(""), input: { kind: "empty" as const }, note: "theirs" } }],
      [{ op: "deleteCols", startCol: "B" }, { B2: text("theirs") }],
      [{ op: "insertRows", atRow: 2 }, { B2: text("theirs") }],
      [{ op: "insertCols", atCol: "B" }, { B2: text("theirs") }],
    ] as const) {
      const doc = approved(docWith(change), "c1");
      const { doc: conflicted, live, plan } = afterSending(doc, withCells(doc.snapshot!, theirs));
      expect([change, plan.sent, plan.problems.c1]).toEqual([change, [], expect.stringContaining("Approve it again to send it anyway.")]);
      expect([change, planPush(approved(conflicted, "c1"), live)]).toMatchObject([change, { problems: {}, sent: ["c1"] }]);
      const changedOnceMore = withCells(live, Object.fromEntries(Object.keys(theirs).map((address) => [address, { ...text("newer"), note: "newer", format: { bold: false } }])));
      expect([change, planPush(approved(conflicted, "c1"), changedOnceMore).sent]).toEqual([change, []]);
    }
  });

  test("typing in a cell whose change met a conflict goes over what the sheet was found to hold", () => {
    const doc = applyOperation(docWith(), { op: "set", cell: "B2", value: 99 }, you).document;
    const { doc: conflicted, live } = afterSending(doc, withCells(doc.snapshot!, { B2: text("theirs") }));
    const typed = applyOperation(conflicted, { op: "set", cell: "B2", value: 100 }, you).document;
    expect(planPush(typed, live)).toMatchObject({ problems: {}, sent: ["c1"] });
    expect(applyOperation(conflicted, { op: "set", cell: "B2", value: "theirs" }, you).document.changes).toEqual([]);
  });

  test("a note that came into a row or column to delete is told, whatever was read or sent meanwhile", () => {
    const note = { C2: { ...text(""), input: { kind: "empty" as const }, note: "theirs" } };
    for (const change of [{ op: "deleteRows", startRow: 2 }, { op: "deleteCols", startCol: "C" }]) {
      const doc = docWith(change, { op: "set", cell: "A9", value: "mine" });
      const live = withCells(doc.snapshot!, note);
      expect(planPush({ ...approved(doc, "c1"), snapshot: live }, live).problems.c1).toContain("gained a note on C2 in Google Sheets");
      const afterAnother = afterSending(approved(doc, "c2"), live).doc;
      const told = afterSending(approved(afterAnother, "c1"), live).doc;
      expect(told.changes[0]!.problem).toContain("gained a note on C2 in Google Sheets");
      expect(planPush(approved(told, "c1"), live)).toMatchObject({ problems: {}, sent: ["c1"] });
      const alsoTheirNextNote = withCells(live, { C2: { ...note.C2, note: "theirs again" } });
      expect(planPush(approved(told, "c1"), alsoTheirNextNote).problems.c1).toContain("gained a note on C2");
    }
  });

  test("a change approved again is held to what the conflict told, wherever the sheet was read since", () => {
    for (const change of [{ op: "set", cell: "B2", value: 99 }, { op: "insertRows", atRow: 2 }, { op: "deleteRows", startRow: 2 }]) {
      const doc = approved(docWith(change), "c1");
      const live = withCells(doc.snapshot!, { B2: text("theirs") });
      const told = afterSending(doc, live).doc;
      const readElsewhere = { ...told, snapshot: { ...told.snapshot!, range: parseA1Range("A30:F50"), cells: {} } };
      expect(planPush(approved(readElsewhere, "c1"), live)).toMatchObject({ problems: {}, sent: ["c1"] });
      expect(planPush(approved(readElsewhere, "c1"), withCells(live, { B2: text("theirs again") })).problems.c1).toStartWith("B2 changed in Google Sheets");
    }
  });

  test("rows and columns to insert or delete keep their place when a later one is sent first", () => {
    const inserted = (dimension: string, startIndex: number) => ({ insertDimension: { range: { sheetId: 42, dimension, startIndex, endIndex: startIndex + 1 }, inheritFromBefore: true } });
    const deleted = (dimension: string, startIndex: number) => ({ deleteDimension: { range: { sheetId: 42, dimension, startIndex, endIndex: startIndex + 1 } } });
    for (const [first, second, request] of [
      [{ op: "deleteRows", startRow: 3 }, { op: "insertRows", atRow: 2 }, deleted("ROWS", 3)],
      [{ op: "deleteRows", startRow: 3 }, { op: "deleteRows", startRow: 2 }, deleted("ROWS", 1)],
      [{ op: "insertRows", atRow: 3 }, { op: "insertRows", atRow: 2 }, inserted("ROWS", 3)],
      [{ op: "insertRows", atRow: 3 }, { op: "deleteRows", startRow: 4 }, inserted("ROWS", 2)],
      [{ op: "deleteRows", startRow: 3 }, { op: "insertRows", atRow: 3 }, deleted("ROWS", 2)],
      [{ op: "deleteCols", startCol: "B" }, { op: "insertCols", atCol: "A" }, deleted("COLUMNS", 2)],
      [{ op: "insertCols", atCol: "B" }, { op: "insertCols", atCol: "A" }, inserted("COLUMNS", 2)],
      [{ op: "insertCols", atCol: "C" }, { op: "deleteCols", startCol: "B" }, inserted("COLUMNS", 1)],
    ] as const) {
      const { doc, live } = afterSending(approved(docWith(first, second), "c2"), docWith().snapshot!);
      expect([first, second, planPush(approved(doc, "c1"), live)]).toMatchObject([first, second, { problems: {}, requests: [request] }]);
    }
  });

  test("what goes into rows still to insert stays in them when a later insert is sent first", () => {
    const doc = docWith({ op: "insertRows", atRow: 3 }, { op: "set", cell: "A3", value: "Bananas" }, { op: "insertRows", atRow: 2 });
    const { doc: left, live } = afterSending(approved(doc, "c3"), doc.snapshot!);
    expect(projectGrid(left.snapshot!, left.changes).activeRows[3]).toMatchObject({ kind: "inserted", byChangeId: "c1" });
    expect(planPush(approved(left, "c1", "c2"), live)).toMatchObject({
      problems: {},
      requests: [{ insertDimension: { range: { startIndex: 3 } } }, { updateCells: { start: { rowIndex: 3, columnIndex: 0 } } }],
    });
  });

  test("a row can't be sent into the middle of rows that aren't", () => {
    const doc = docWith({ op: "insertRows", atRow: 3, count: 2 }, { op: "insertRows", atRow: 4 }, { op: "insertCols", atCol: "B", count: 2 }, { op: "insertCols", atCol: "C" });
    expect(planPush(approved(doc, "c2", "c4"), doc.snapshot!).problems).toEqual({
      c2: "Depends on row insert c1, which isn't being sent.",
      c4: "Depends on column insert c3, which isn't being sent.",
    });
    expect(planPush(approved(doc, "c1", "c2", "c3", "c4"), doc.snapshot!).problems).toEqual({});
  });

  test("a format that was read and is gone since is told as a change of it", () => {
    const filled = docWith();
    const doc = applyOperation({ ...filled, snapshot: withCells(filled.snapshot!, { A2: { ...text("Apples"), format: { bold: true } } }) }, { op: "format", range: "A2", bold: false }, you).document;
    const readElsewhere = { ...doc.snapshot!, range: parseA1Range("A30:F50"), cells: { A2: text("Apples") } };
    expect(planPush(doc, readElsewhere).problems.c1).toEndWith("in Google Sheets since it was read. Approve it again to send it anyway.");
  });

  test("a conflict says how many more changes it found, as approving again accepts them all", () => {
    const [mine, theirs] = [{ B2: text("theirs") }, { B2: text("theirs"), A3: text("theirs"), B3: text("theirs") }];
    for (const [change, live, told] of [
      [{ op: "clear", range: "A2:B3" }, mine, "instead of \"10.5\"). Approve it again to send it anyway."],
      [{ op: "clear", range: "A2:B3" }, theirs, "instead of \"10.5\"). 2 more changes were found too. Approve it again to send it anyway."],
      [{ op: "deleteRows", startRow: 3 }, { ...theirs, C3: text("new") }, "2 more changes were found too. Approve it again to send it anyway."],
      [{ op: "format", range: "A2:A3", bold: true }, { A2: { ...text("Apples"), format: { bold: true } }, A3: { ...text("Oranges"), format: { bold: true } } }, "1 more change was found too. Approve it again to send it anyway."],
    ] as const) {
      const doc = approved(docWith(change), "c1");
      expect(planPush(doc, withCells(doc.snapshot!, live)).problems.c1).toEndWith(told);
    }
  });

  test("a note or format outside the range that was read says so, also in a deleted row or column", () => {
    const farNote = { input: { kind: "empty" as const }, formatted: "", note: "theirs" };
    for (const [change, far, said] of [
      [{ op: "note", cell: "H2", note: "mine" }, { H2: farNote }, "H2 already has a note in Google Sheets, outside the range that was read."],
      [{ op: "format", range: "H2", bold: true }, { H2: { ...text("x"), format: { bold: true } } }, "H2 already has formatting of its own in Google Sheets, outside the range that was read."],
      [{ op: "deleteRows", startRow: 2 }, { H2: farNote }, "Row 2 also has a note on H2, outside the range that was read."],
      [{ op: "deleteCols", startCol: "B" }, { B40: farNote }, "Column B also has a note on B40, outside the range that was read."],
    ] as const) {
      const doc = approved(docWith(change), "c1");
      const live = withCells(doc.snapshot!, far);
      const { problems, sent } = planPush(doc, live);
      expect(sent).toEqual([]);
      expect(problems.c1).toStartWith(said);
      expect(planPush(approved(afterSending(doc, live).doc, "c1"), live).sent).toEqual([]);
    }
  });

  test("empty cells that only have a format don't keep a row from being deleted", () => {
    const doc = approved(docWith({ op: "deleteRows", startRow: 2 }), "c1");
    expect(planPush(doc, withCells(doc.snapshot!, { H2: { input: { kind: "empty" }, formatted: "", format: { fill: "#fef7e0" } } })).sent).toEqual(["c1"]);
  });
});
