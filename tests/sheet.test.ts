import { describe, expect, test } from "bun:test";
import type { AppAuthor } from "../mirador/api.ts";
import { formatRect, parseA1Range } from "../shared/a1.ts";
import { snapshotOf, type GoogleSpreadsheetResponse } from "../shared/convert.ts";
import { newDocument, parseUserInput, type GoogleSheet, type Snapshot } from "../shared/document.ts";
import { describeDocument } from "../shared/describe.ts";
import { cellOverlayAt, changeTouchedAddresses, drawnBaseArea, isDrawn, projectGrid, visibleGridBounds } from "../shared/grid.ts";
import { applyOperation, parseDocument } from "../shared/operations.ts";
import { planPush, planUndoSend, unreadUndoTargets } from "../shared/push.ts";

const agent: AppAuthor = { kind: "agent", conversationId: "conv-1", turnSeq: 1 };
const you: AppAuthor = { kind: "you" };

export function sampleGoogleResponse(): GoogleSpreadsheetResponse {
  return {
    spreadsheetId: "1testSpreadsheetIdForMiradorSheets",
    properties: { title: "Q4 Budget", locale: "hu_HU" },
    sheets: [
      {
        properties: { sheetId: 42, title: "Budget", gridProperties: { rowCount: 100, columnCount: 26 } },
        data: [
          {
            startRow: 0,
            startColumn: 0,
            rowData: [
              {
                values: [
                  {
                    userEnteredValue: { stringValue: "Item" },
                    formattedValue: "Item",
                    userEnteredFormat: { textFormat: { bold: true }, backgroundColorStyle: { rgbColor: { red: 0.91, green: 0.94, blue: 0.996 } } },
                  },
                  {
                    userEnteredValue: { stringValue: "Amount" },
                    formattedValue: "Amount",
                    userEnteredFormat: { textFormat: { bold: true } },
                  },
                ],
              },
              {
                values: [
                  { userEnteredValue: { stringValue: "Apples" }, formattedValue: "Apples" },
                  {
                    userEnteredValue: { numberValue: 10.5 },
                    formattedValue: "$10.50",
                    userEnteredFormat: { numberFormat: { type: "CURRENCY", pattern: "$#,##0.00" } },
                  },
                ],
              },
              {
                values: [
                  { userEnteredValue: { stringValue: "Oranges" }, formattedValue: "Oranges" },
                  {
                    userEnteredValue: { numberValue: 20.25 },
                    formattedValue: "$20.25",
                    userEnteredFormat: { numberFormat: { type: "CURRENCY", pattern: "$#,##0.00" } },
                  },
                ],
              },
              {
                values: [
                  { userEnteredValue: { stringValue: "Total" }, formattedValue: "Total" },
                  {
                    userEnteredValue: { formulaValue: "=SUM(B2:B3)" },
                    effectiveValue: { numberValue: 30.75 },
                    formattedValue: "$30.75",
                    note: "Auto-summed",
                    userEnteredFormat: { numberFormat: { type: "CURRENCY", pattern: "$#,##0.00" } },
                  },
                ],
              },
            ],
          },
        ],
      },
    ],
  };
}

function pulledDoc(resp = sampleGoogleResponse()): GoogleSheet {
  let doc = newDocument();
  doc = applyOperation(doc, { op: "link", url: "https://docs.google.com/spreadsheets/d/1testSpreadsheetIdForMiradorSheets/edit" }, agent).document;
  const snap = snapshotOf(resp, resp, "A1:Z100", "ana@example.com", 1000);
  doc = applyOperation(doc, { op: "pulled", snapshot: snap }, agent).document;
  return doc;
}

describe("Google Sheets document & operations", () => {
  test("parses user cell input with spreadsheet conventions", () => {
    expect(parseUserInput("")).toEqual({ kind: "empty" });
    expect(parseUserInput("42.5")).toEqual({ kind: "number", value: 42.5 });
    expect(parseUserInput("true")).toEqual({ kind: "bool", value: true });
    expect(parseUserInput("=SUM(B2:B3)")).toEqual({ kind: "formula", formula: "=SUM(B2:B3)" });
    expect(parseUserInput("'00123")).toEqual({ kind: "string", value: "00123" });
    expect(parseUserInput("Apples")).toEqual({ kind: "string", value: "Apples" });
  });

  test("links, serializes, parses, and describes a pulled sheet", () => {
    const doc = pulledDoc();
    const roundTrip = parseDocument(JSON.stringify(doc));
    expect(roundTrip.spreadsheetId).toBe("1testSpreadsheetIdForMiradorSheets");
    expect(roundTrip.snapshot?.cells["B4"]?.input).toEqual({ kind: "formula", formula: "=SUM(B2:B3)" });
    expect(roundTrip.snapshot?.cells["B4"]?.note).toBe("Auto-summed");
    expect(roundTrip.snapshot?.cells["A1"]?.format?.bold).toBe(true);

    const desc = describeDocument(roundTrip);
    expect(desc).toContain("# Q4 Budget");
    expect(desc).toContain("Locale: hu_HU");
    expect(desc).toContain('B4: "$30.75" [formula: =SUM(B2:B3)]');
    expect(desc).toContain('note:"Auto-summed"');
  });

  test("enforces user-only approvals and protects user edits from agent drops", () => {
    let doc = pulledDoc();
    doc = applyOperation(doc, { op: "set", cell: "B2", value: 15 }, agent).document;
    expect(doc.changes[0]?.approved).toBe(false);
    expect(() => applyOperation(doc, { op: "approve", id: "c1" }, agent)).toThrow(/Only the user/);
    expect(() => applyOperation(doc, { op: "approveAll" }, agent)).toThrow(/Only the user/);

    doc = applyOperation(doc, { op: "approve", id: "c1" }, you).document;
    expect(doc.changes[0]?.approved).toBe(true);

    doc = applyOperation(doc, { op: "set", cell: "A2", value: "Green Apples" }, you).document;
    expect(doc.changes[1]?.approved).toBe(true);
    expect(() => applyOperation(doc, { op: "drop", id: "c2" }, agent)).toThrow(/cannot drop/);

    // Editing the same cell back to its original value drops the user's pending edit.
    doc = applyOperation(doc, { op: "set", cell: "A2", value: "Apples" }, you).document;
    expect(doc.changes).toHaveLength(1);
  });

  test("supports range set, clear, note, and format operations", () => {
    let doc = pulledDoc();
    doc = applyOperation(doc, { op: "set", range: "A2:B3", values: [["Pears", 12], ["Plums", 8.5]] }, agent).document;
    doc = applyOperation(doc, { op: "note", cell: "B2", note: "Updated price" }, agent).document;
    doc = applyOperation(doc, { op: "format", range: "A1:B1", italic: true, fill: "#fef7e0" }, agent).document;
    doc = applyOperation(doc, { op: "clear", range: "A3" }, agent).document;
    expect(doc.changes).toHaveLength(4);
    expect(() => applyOperation(doc, { op: "set", range: "A2:B3", values: [["WrongShape"]] }, agent)).toThrow(/does not match range/);
  });

  test("re-anchors pending changes across insertRows, deleteRows, and drop", () => {
    let doc = pulledDoc();
    // Pending edit on B4 (Total) and note on B4.
    doc = applyOperation(doc, { op: "set", cell: "B4", value: "=SUM(B2:B4)" }, agent).document;
    doc = applyOperation(doc, { op: "note", cell: "B4", note: "Includes bananas" }, agent).document;

    // Insert 1 row at row 3 (before Oranges) -> B4 re-anchors to B5!
    doc = applyOperation(doc, { op: "insertRows", atRow: 3, count: 1 }, agent).document;
    expect((doc.changes[0] as { range: string }).range).toBe("B5");
    expect((doc.changes[1] as { cell: string }).cell).toBe("B5");

    // Put values in the newly inserted row 3.
    doc = applyOperation(doc, { op: "set", range: "A3:B3", values: [["Bananas", 15]] }, agent).document;

    // Cannot drop insertRows while c4 sits inside the inserted row.
    expect(() => applyOperation(doc, { op: "drop", id: "c3" }, you)).toThrow(/Drop pending change c4/);

    // Cannot delete row 5 while c1 touches it.
    expect(() => applyOperation(doc, { op: "deleteRows", startRow: 5, count: 1 }, agent)).toThrow(/Drop c1 first/);

    // Drop c4, then drop c3 -> c1 and c2 shift back to B4!
    doc = applyOperation(doc, { op: "drop", id: "c4" }, you).document;
    doc = applyOperation(doc, { op: "drop", id: "c3" }, you).document;
    expect((doc.changes[0] as { range: string }).range).toBe("B4");
    expect((doc.changes[1] as { cell: string }).cell).toBe("B4");
  });

  test("planPush emits row ops before updateCells and uses typed ExtendedValue", () => {
    let doc = pulledDoc();
    doc = applyOperation(doc, { op: "insertRows", atRow: 3, count: 1 }, agent).document;
    doc = applyOperation(doc, { op: "set", range: "A3:B3", values: [["Bananas", 15.75]] }, agent).document;
    doc = applyOperation(doc, { op: "set", cell: "B5", value: "=SUM(B2:B4)" }, agent).document;
    doc = applyOperation(doc, { op: "note", cell: "B5", note: "New total" }, agent).document;
    doc = applyOperation(doc, { op: "format", range: "A3:B3", bold: true, fill: "#e6f4ea" }, agent).document;
    doc = applyOperation(doc, { op: "approveAll" }, you).document;

    const fresh = doc.snapshot!;
    const plan = planPush(doc, fresh);
    expect(Object.keys(plan.problems)).toHaveLength(0);
    expect(plan.sent).toEqual(["c1", "c2", "c3", "c4", "c5"]);

    // First request is insertDimension at index 2..3 (row 3).
    const first = plan.requests[0] as { insertDimension?: { range: { startIndex: number; endIndex: number } } };
    expect(first.insertDimension?.range.startIndex).toBe(2);
    expect(first.insertDimension?.range.endIndex).toBe(3);

    // Second request sets A3:B3 using typed stringValue + numberValue (immune to hu_HU locale date parsing!).
    const second = plan.requests[1] as {
      updateCells?: { start: { sheetId: number; rowIndex: number; columnIndex: number }; rows: Array<{ values: Array<{ userEnteredValue: unknown }> }> };
    };
    expect(second.updateCells?.start).toEqual({ sheetId: 42, rowIndex: 2, columnIndex: 0 });
    expect(second.updateCells?.rows[0]?.values).toEqual([
      { userEnteredValue: { stringValue: "Bananas" } },
      { userEnteredValue: { numberValue: 15.75 } },
    ]);

    // Third request updates B5 (post-insert index 4, col 1) with formulaValue.
    const third = plan.requests[2] as {
      updateCells?: { start: { sheetId: number; rowIndex: number; columnIndex: number }; rows: Array<{ values: Array<{ userEnteredValue: unknown }> }> };
    };
    expect(third.updateCells?.start).toEqual({ sheetId: 42, rowIndex: 4, columnIndex: 1 });
    expect(third.updateCells?.rows[0]?.values[0]?.userEnteredValue).toEqual({ formulaValue: "=SUM(B2:B4)" });
  });

  test("planPush handles partial approval when insertRows stays unapproved", () => {
    let doc = pulledDoc();
    doc = applyOperation(doc, { op: "insertRows", atRow: 3, count: 1 }, agent).document; // c1 (unapproved)
    doc = applyOperation(doc, { op: "set", cell: "A3", value: "Bananas" }, agent).document; // c2 (inside c1)
    doc = applyOperation(doc, { op: "set", cell: "B5", value: "=SUM(B2:B4)" }, agent).document; // c3 (base row B4)
    // Approve c2 and c3, leave c1 unapproved.
    doc = applyOperation(doc, { op: "approve", id: "c2", approved: true }, you).document;
    doc = applyOperation(doc, { op: "approve", id: "c3", approved: true }, you).document;

    const plan = planPush(doc, doc.snapshot!);
    // c2 depends on unapproved c1 -> flagged with problem; c3 maps back to base row 3 (B4)!
    expect(plan.problems["c2"]).toContain("Depends on row insert c1");
    expect(plan.sent).toEqual(["c3"]);
    const req = plan.requests[0] as { updateCells?: { start: { sheetId: number; rowIndex: number; columnIndex: number } } };
    expect(req.updateCells?.start).toEqual({ sheetId: 42, rowIndex: 3, columnIndex: 1 });
  });

  test("planPush keeps changes whose cells changed in Google Sheets pending with a conflict note", () => {
    let doc = pulledDoc();
    doc = applyOperation(doc, { op: "set", cell: "B2", value: 99 }, agent).document; // c1
    doc = applyOperation(doc, { op: "set", cell: "B3", value: 88 }, agent).document; // c2
    doc = applyOperation(doc, { op: "approveAll" }, you).document;

    // Simulate collaborator changing B2 on Google Sheets from 10.5 to 12.
    const fresh: Snapshot = structuredClone(doc.snapshot!);
    fresh.cells["B2"] = { input: { kind: "number", value: 12 }, formatted: "$12.00" };

    const plan = planPush(doc, fresh);
    expect(plan.problems["c1"]).toContain("B2 changed in Google Sheets");
    expect(plan.sent).toEqual(["c2"]);
    expect(plan.requests).toHaveLength(1);
  });

  test("planUndoSend restores overwritten values, notes, formats, and skips collaborator-edited cells", () => {
    let doc = pulledDoc();
    doc = applyOperation(doc, { op: "set", cell: "B2", value: 99 }, agent).document;
    doc = applyOperation(doc, { op: "note", cell: "B4", note: "Revised note" }, agent).document;
    doc = applyOperation(doc, { op: "format", range: "A2", bold: true, fill: "#fef7e0" }, agent).document;
    doc = applyOperation(doc, { op: "approveAll" }, you).document;

    const pushPlan = planPush(doc, doc.snapshot!);
    expect(pushPlan.lastSend).not.toBeNull();

    // Simulate post-send sheet state matching what we sent.
    const postSend: Snapshot = structuredClone(doc.snapshot!);
    postSend.cells["B2"] = { input: { kind: "number", value: 99 }, formatted: "$99.00" };
    postSend.cells["B4"]!.note = "Revised note";
    postSend.cells["A2"]!.format = { bold: true, fill: "#fef7e0" };

    const undoAll = planUndoSend(pushPlan.lastSend!, postSend);
    expect(undoAll.skipped).toHaveLength(0);
    expect(undoAll.restoredCells).toBe(3);
    const serialized = JSON.stringify(undoAll.requests);
    expect(serialized).toContain('"numberValue":10.5');
    expect(serialized).toContain('"note":"Auto-summed"');
    expect(serialized).toContain('"bold":false');

    // Now simulate a collaborator changing B2 after our send -> B2 skipped, B4 and A2 still restored.
    const collaboratorEdited = structuredClone(postSend);
    collaboratorEdited.cells["B2"] = { input: { kind: "number", value: 500 }, formatted: "$500.00" };
    const partialUndo = planUndoSend(pushPlan.lastSend!, collaboratorEdited);
    expect(partialUndo.skipped).toHaveLength(1);
    expect(partialUndo.skipped[0]).toContain("B2 changed since the send");
    expect(partialUndo.restoredCells).toBe(2);
  });

  test("planUndoSend reverses insertRows and deleteRows, and blocks if inserted row was edited by collaborator", () => {
    let doc = pulledDoc();
    doc = applyOperation(doc, { op: "deleteRows", startRow: 3, count: 1 }, agent).document; // deletes Oranges ($20.25)
    doc = applyOperation(doc, { op: "approveAll" }, you).document;

    const delPlan = planPush(doc, doc.snapshot!);
    const undoDel = planUndoSend(delPlan.lastSend!, doc.snapshot!);
    expect(undoDel.restoredRowOps).toBe(1);
    expect(undoDel.requests[0]).toHaveProperty("insertDimension");
    const restoreJson = JSON.stringify(undoDel.requests);
    expect(restoreJson).toContain('"stringValue":"Oranges"');
    expect(restoreJson).toContain('"numberValue":20.25');

    // Now test insertRows undo + collaborator guard.
    let doc2 = pulledDoc();
    doc2 = applyOperation(doc2, { op: "insertRows", atRow: 3, count: 1 }, agent).document;
    doc2 = applyOperation(doc2, { op: "approveAll" }, you).document;
    const insPlan = planPush(doc2, doc2.snapshot!);
    const cleanAfterInsert: Snapshot = structuredClone(doc2.snapshot!);
    delete cleanAfterInsert.cells["A3"];
    delete cleanAfterInsert.cells["B3"];
    const undoIns = planUndoSend(insPlan.lastSend!, cleanAfterInsert);
    expect(undoIns.restoredRowOps).toBe(1);
    expect(undoIns.requests[0]).toHaveProperty("deleteDimension");

    // Collaborator writes a value into inserted row 3 -> refuse to delete it!
    const dirtyAfterInsert: Snapshot = structuredClone(cleanAfterInsert);
    dirtyAfterInsert.cells["A3"] = { input: { kind: "string", value: "Collaborator data" }, formatted: "Collaborator data" };
    const blocked = planUndoSend(insPlan.lastSend!, dirtyAfterInsert);
    expect(blocked.restoredRowOps).toBe(0);
    expect(blocked.skipped[0]).toContain("inserted row 3 gained new content");
  });

  test("undoing a send looks for a collaborator's text where its inserted rows and columns ended up", () => {
    const sentWith = (...operations: Array<Record<string, unknown>>) => {
      const changed = operations.reduce((doc, operation) => applyOperation(doc, operation, agent).document, pulledDoc());
      return planPush(applyOperation(changed, { op: "approveAll" }, you).document, changed.snapshot!).lastSend!;
    };
    const sheetWithTextIn = (cell: string): Snapshot => ({ ...structuredClone(pulledDoc().snapshot!), cells: { [cell]: { input: { kind: "string", value: "Bob's" }, formatted: "Bob's" } } });

    const twoRows = sentWith({ op: "insertRows", atRow: 10, count: 1 }, { op: "insertRows", atRow: 2, count: 1 });
    expect(planUndoSend(twoRows, sheetWithTextIn("A11")).requests, "the row inserted at 10 is row 11 by now").toEqual([]);
    expect(planUndoSend(twoRows, sheetWithTextIn("A2")).requests).toEqual([]);
    expect(planUndoSend(twoRows, sheetWithTextIn("A10")).restoredRowOps, "row 10 was in the sheet before").toBe(2);

    const deletedAbove = sentWith({ op: "insertRows", atRow: 10, count: 2 }, { op: "deleteRows", startRow: 2, count: 3 });
    expect(planUndoSend(deletedAbove, sheetWithTextIn("A7")).requests).toEqual([]);
    expect(planUndoSend(deletedAbove, sheetWithTextIn("A10")).restoredRowOps).toBe(2);

    const twoCols = sentWith({ op: "insertCols", atCol: "E", count: 1 }, { op: "insertCols", atCol: "B", count: 1 });
    expect(planUndoSend(twoCols, sheetWithTextIn("F5")).requests).toEqual([]);
    expect(planUndoSend(twoCols, sheetWithTextIn("E5")).restoredColOps).toBe(2);
  });

  test("an undo reads the rows its send inserted where they ended up", () => {
    const inserted = [{ op: "insertRows", atRow: 90, count: 1 }, { op: "insertRows", atRow: 2, count: 1 }].reduce((doc, operation) => applyOperation(doc, operation, agent).document, pulledDoc());
    const lastSend = planPush(applyOperation(inserted, { op: "approveAll" }, you).document, inserted.snapshot!).lastSend!;
    const read: Snapshot = { ...inserted.snapshot!, range: parseA1Range("A1:Z90"), cells: {} };
    expect(unreadUndoTargets(lastSend, read).map(formatRect)).toEqual(["A91:Z91"]);
    expect(unreadUndoTargets(lastSend, { ...read, range: parseA1Range("A1:Z91") })).toEqual([]);
  });

  test("parses cell-pinned comments, re-anchors pending comments, and plans insertComment + addCommentReply", () => {
    const resp = sampleGoogleResponse();
    resp.sheets![0]!.commentAnchors = [
      {
        anchorId: "anc-b2",
        range: { sheetId: 42, startRowIndex: 1, endRowIndex: 2, startColumnIndex: 1, endColumnIndex: 2 },
      },
    ];
    resp.comments = [
      {
        commentId: "doco.c1",
        anchorId: "anc-b2",
        status: "OPEN",
        headPost: { postId: "doco.c1", content: "Double-check Apples price", author: { displayName: "Ben" } },
        replies: [{ postId: "doco.r1", content: "Checking", author: { displayName: "Ana" } }],
      },
    ];

    let doc = pulledDoc(resp);
    expect(doc.snapshot?.comments).toHaveLength(1);
    expect(doc.snapshot?.comments?.[0]?.cell).toBe("B2");
    expect(describeDocument(doc)).toContain("Double-check Apples price");

    // Propose new comment on B4, then insert row at 3 -> comment re-anchors to B5!
    doc = applyOperation(doc, { op: "comment", cell: "B4", content: "Verify sum", assignee: "ben@example.com" }, agent).document;
    doc = applyOperation(doc, { op: "insertRows", atRow: 3, count: 1 }, agent).document;
    expect((doc.changes[0] as { cell: string }).cell).toBe("B5");

    // Reply and resolve existing comment thread.
    doc = applyOperation(doc, { op: "reply", commentId: "doco.c1", content: "Confirmed!" }, agent).document;
    doc = applyOperation(doc, { op: "resolveComment", commentId: "doco.c1", resolved: true }, agent).document;
    doc = applyOperation(doc, { op: "approveAll" }, you).document;

    const plan = planPush(doc, doc.snapshot!);
    expect(Object.keys(plan.problems)).toHaveLength(0);
    expect(plan.sent).toEqual(["c2", "c1", "c3", "c4"]);

    const json = JSON.stringify(plan.requests);
    expect(json).toContain('"insertComment":{"content":"Verify sum","coordinate":{"sheetId":42,"rowIndex":4,"columnIndex":1},"assigneeEmailAddress":"ben@example.com"}');
    expect(json).toContain('"addCommentReply":{"commentId":"doco.c1","post":{"content":"Confirmed!"}}');
    expect(json).toContain('"addCommentReply":{"commentId":"doco.c1","post":{"commentAction":"RESOLVE"}}');
  });

  test("supports insertCols and deleteCols with re-anchoring, batchUpdate planning, and undo-send", () => {
    let doc = pulledDoc();
    // Pending edit on B2 ($10.50 -> 15).
    doc = applyOperation(doc, { op: "set", cell: "B2", value: 15 }, agent).document;
    // Insert 1 column at B -> B2 re-anchors to C2!
    doc = applyOperation(doc, { op: "insertCols", atCol: "B", count: 1 }, agent).document;
    expect((doc.changes[0] as { range: string }).range).toBe("C2");

    // Put a header in the newly inserted column B1.
    doc = applyOperation(doc, { op: "set", cell: "B1", value: "Category" }, agent).document;
    expect(() => applyOperation(doc, { op: "drop", id: "c2" }, you)).toThrow(/Drop pending change c3/);

    doc = applyOperation(doc, { op: "approveAll" }, you).document;
    const plan = planPush(doc, doc.snapshot!);
    expect(Object.keys(plan.problems)).toHaveLength(0);
    expect(plan.requests[0]).toMatchObject({
      insertDimension: { range: { sheetId: 42, dimension: "COLUMNS", startIndex: 1, endIndex: 2 } },
    });
    const reqJson = JSON.stringify(plan.requests);
    expect(reqJson).toContain('"columnIndex":2');
    expect(reqJson).toContain('"stringValue":"Category"');

    // Undo insertCols: clean post-send state deletes column B back out and restores C2.
    const postSend: Snapshot = structuredClone(doc.snapshot!);
    postSend.cells["B1"] = { input: { kind: "string", value: "Category" }, formatted: "Category" };
    postSend.cells["C2"] = { input: { kind: "number", value: 15 }, formatted: "$15.00" };
    delete postSend.cells["B2"];
    delete postSend.cells["B3"];
    delete postSend.cells["B4"];
    const undo = planUndoSend(plan.lastSend!, postSend);
    expect(undo.restoredColOps).toBe(1);
    expect(JSON.stringify(undo.requests)).toContain('"dimension":"COLUMNS"');

    // Delete column B and verify undo restores its cells.
    let doc2 = pulledDoc();
    doc2 = applyOperation(doc2, { op: "deleteCols", startCol: "B", count: 1 }, agent).document;
    doc2 = applyOperation(doc2, { op: "approveAll" }, you).document;
    const delPlan = planPush(doc2, doc2.snapshot!);
    expect(delPlan.requests[0]).toMatchObject({
      deleteDimension: { range: { sheetId: 42, dimension: "COLUMNS", startIndex: 1, endIndex: 2 } },
    });
    const undoDel = planUndoSend(delPlan.lastSend!, doc2.snapshot!);
    expect(undoDel.restoredColOps).toBe(1);
    expect(JSON.stringify(undoDel.requests)).toContain('"numberValue":10.5');
    expect(JSON.stringify(undoDel.requests)).toContain('"formulaValue":"=SUM(B2:B3)"');
  });

  test("snapshotOf parses merges, frozen panes, pixel sizes, effectiveFormat, and dropdowns", () => {
    const resp = sampleGoogleResponse();
    resp.sheets![0]!.properties.gridProperties = {
      rowCount: 100,
      columnCount: 30,
      frozenRowCount: 2,
      frozenColumnCount: 3,
    };
    resp.sheets![0]!.merges = [{ sheetId: 42, startRowIndex: 0, endRowIndex: 1, startColumnIndex: 0, endColumnIndex: 4 }];
    resp.sheets![0]!.data![0]!.columnMetadata = [{ pixelSize: 64 }, { pixelSize: 180 }];
    resp.sheets![0]!.data![0]!.rowMetadata = [{ pixelSize: 28 }, { pixelSize: 60 }];
    resp.sheets![0]!.data![0]!.rowData![1]!.values![0]!.effectiveFormat = {
      backgroundColorStyle: { rgbColor: { red: 0.85, green: 0.92, blue: 0.83 } },
      textFormat: { foregroundColorStyle: { rgbColor: { red: 0.07, green: 0.45, blue: 0.2 } }, bold: true },
      wrapStrategy: "WRAP",
      verticalAlignment: "TOP",
    };
    resp.sheets![0]!.data![0]!.rowData![1]!.values![0]!.dataValidation = { condition: { type: "ONE_OF_LIST" } };

    const snap = snapshotOf(resp, resp, "A1:AZ200", "ana@example.com", 1000);
    expect(snap.frozenRows).toBe(2);
    expect(snap.frozenCols).toBe(3);
    expect(snap.merges).toEqual([{ startRow: 0, endRow: 1, startCol: 0, endCol: 4 }]);
    expect(snap.colWidths).toEqual({ 0: 64, 1: 180 });
    expect(snap.rowHeights).toEqual({ 0: 28, 1: 60 });
    expect(snap.cells["A2"]?.display?.wrap).toBe("WRAP");
    expect(snap.cells["A2"]?.display?.vAlign).toBe("TOP");
    expect(snap.cells["A2"]?.display?.color).toBe("#127333");
    expect(snap.cells["A2"]?.display?.fill).toBe("#d9ebd4");
    expect(snap.cells["A2"]?.hasDropdown).toBe(true);
    // Conditional formatting stays in `display`, not `format`, so Send conflict checks stay clean.
    expect(snap.cells["A2"]?.format).toBeUndefined();

    // Empty cells with only Google Sheets default effectiveFormat (OVERFLOW_CELL / LEFT / BOTTOM) are skipped,
    // while empty cells with an explicit background fill keep only their fill.
    resp.sheets![0]!.data![0]!.rowData!.push({
      values: [
        { effectiveFormat: { wrapStrategy: "OVERFLOW_CELL", horizontalAlignment: "LEFT", verticalAlignment: "BOTTOM" } },
        {
          effectiveFormat: {
            backgroundColorStyle: { rgbColor: { red: 1, green: 0.95, blue: 0.8 } },
            wrapStrategy: "WRAP",
            verticalAlignment: "TOP",
          },
        },
      ],
    });
    const trimmed = snapshotOf(resp, resp, "A1:AZ200", "ana@example.com", 1000);
    expect(trimmed.cells["A5"]).toBeUndefined();
    expect(trimmed.cells["B5"]?.display).toEqual({ fill: "#fff2cc" });
  });

  test("unchanged empty cells in a range set are not marked as pending/cleared, and same-tab narrow pulls keep the rest of the sheet", () => {
    let doc = pulledDoc();
    // Set Z2:Z4 where Z2 and Z4 are empty -> "", only Z3 changes.
    doc = applyOperation(doc, { op: "set", range: "Z2:Z4", values: [[""], ["New review"], [""]] }, agent).document;
    const grid = projectGrid(doc.snapshot!, doc.changes);
    expect(cellOverlayAt(doc.snapshot!, grid, doc.changes, 1, 25).valueChange).toBeNull();
    expect(cellOverlayAt(doc.snapshot!, grid, doc.changes, 2, 25).valueChange?.id).toBe("c1");
    expect(cellOverlayAt(doc.snapshot!, grid, doc.changes, 3, 25).valueChange).toBeNull();
    expect(changeTouchedAddresses(doc.changes[0]!, doc)).toEqual(["Z3"]);

    // Narrow pull on Z2:Z4 merges into existing snapshot instead of wiping A1:B4.
    doc = applyOperation(doc, { op: "drop", id: "c1" }, you).document;
    const narrowResp = sampleGoogleResponse();
    narrowResp.sheets![0]!.data = [
      { startRow: 1, startColumn: 25, rowData: [{ values: [{ userEnteredValue: { stringValue: "Header Z2" }, formattedValue: "Header Z2" }] }] },
    ];
    const narrowSnap = snapshotOf(narrowResp, narrowResp, "Z2:Z4", "ana@example.com", 2000);
    doc = applyOperation(doc, { op: "pulled", snapshot: narrowSnap }, agent).document;

    // A2 ("Apples") survived the narrow pull, AND Z2 updated!
    expect(doc.snapshot?.cells["A2"]?.formatted).toBe("Apples");
    expect(doc.snapshot?.cells["Z2"]?.formatted).toBe("Header Z2");
    // describeDocument respects the narrow window Z2:Z4 for the agent.
    const desc = describeDocument(doc);
    expect(desc).toContain("Header Z2");
    expect(desc).not.toContain('A2: "Apples"');

    // visibleGridBounds always starts at A1 and reaches pending edits like J132.
    doc = applyOperation(doc, { op: "set", cell: "J132", value: "Far edit" }, agent).document;
    const g2 = projectGrid(doc.snapshot!, doc.changes);
    const bounds = visibleGridBounds(doc.snapshot!, g2, doc.changes);
    expect(bounds.startRow).toBe(0);
    expect(bounds.startCol).toBe(0);
    expect(bounds.endRow).toBeGreaterThanOrEqual(132);
    expect(bounds.endCol).toBeGreaterThanOrEqual(26);
  });

  test("the agent can't put an earlier, sent or undone state in place, nor drop the user's edits by linking another sheet", () => {
    const doc = applyOperation(pulledDoc(), { op: "set", cell: "B2", value: 1 }, agent).document;
    const approvedByAgent = { ...doc, changes: doc.changes.map((change) => ({ ...change, approved: true })) };
    expect(() => applyOperation(doc, { op: "restore", document: approvedByAgent }, agent)).toThrow("Only the user can bring back an earlier state.");
    expect(() => applyOperation(doc, { op: "pushed", snapshot: doc.snapshot, sent: ["c1"] }, agent)).toThrow("Only the user can send changes.");
    expect(() => applyOperation(doc, { op: "undoneSend", snapshot: doc.snapshot }, agent)).toThrow("Only the user can undo a send.");
    const { inverse } = applyOperation(doc, { op: "drop", id: "c1" }, agent);
    expect(applyOperation(newDocument(), inverse, you).document).toEqual(doc);

    const other = { op: "link", url: "https://docs.google.com/spreadsheets/d/1anotherSpreadsheetIdForMirador/edit" };
    expect(applyOperation(doc, other, agent).document.changes).toEqual([]);
    const withUsers = applyOperation(doc, { op: "set", cell: "B3", value: 2 }, you).document;
    for (const link of [other, { op: "link", file: "budget.xlsx" }]) {
      expect(() => applyOperation(withUsers, link, agent)).toThrow("Change c2 is the user's own edit; linking another sheet would drop it.");
      expect(applyOperation(withUsers, link, you).document.changes).toEqual([]);
    }
    expect(applyOperation(withUsers, { op: "link", url: withUsers.url }, agent).document.changes).toHaveLength(2);
  });

  test("the grid draws what was read and the edits near it, not the thousands of rows up to a far one", () => {
    const drawnOf = (doc: GoogleSheet) => {
      const grid = projectGrid(doc.snapshot!, doc.changes);
      const bounds = visibleGridBounds(doc.snapshot!, grid, doc.changes);
      return { bounds, base: drawnBaseArea(doc.snapshot!, grid, bounds) };
    };
    const edited = applyOperation(pulledDoc(), { op: "set", cell: "A100000", value: "Far edit" }, agent).document;
    expect(drawnOf(edited).bounds).toMatchObject({ startRow: 0, endRow: 600 });
    expect(isDrawn(drawnOf(edited).bounds, "A100000")).toBe(false);

    const far = snapshotOf(sampleGoogleResponse(), null, "A5001:Z5100", "ana@example.com", 2000);
    const read = applyOperation(pulledDoc(), { op: "pulled", snapshot: { ...far, cells: { A5001: { input: { kind: "string", value: "x" }, formatted: "x" } } } }, agent).document;
    expect(drawnOf(read).bounds.startRow).toBe(5000);
    const empty = applyOperation(pulledDoc(), { op: "pulled", snapshot: { ...far, cells: {}, range: parseA1Range("CV5001:DU5100") } }, agent).document;
    expect(drawnOf(empty).bounds, "a range with nothing in it has cells to select and type in").toEqual({ startRow: 5000, endRow: 5016, startCol: 99, endCol: 107 });
    const rowsAbove = applyOperation(read, { op: "deleteRows", startRow: 2, count: 10 }, agent).document;
    expect(drawnOf(rowsAbove).bounds.startRow, "the first loaded row moves up with the deletion above it").toBe(4990);
    const firstLoaded = applyOperation(read, { op: "deleteRows", startRow: 5001, count: 1 }, agent).document;
    expect(drawnOf(firstLoaded).base.startRow, "a deleted first row is drawn crossed out").toBe(5000);

    const lastFilled: Snapshot = { ...far, cells: { A5100: { input: { kind: "string", value: "x" }, formatted: "x" } } };
    const pulled = applyOperation(pulledDoc(), { op: "pulled", snapshot: lastFilled }, agent).document;
    const insertedAbove = applyOperation(pulled, { op: "insertRows", atRow: 2, count: 50 }, agent).document;
    expect(isDrawn(drawnOf(insertedAbove).bounds, "A5150"), "the last filled row moved down with the rows inserted above it").toBe(true);
  });

  test("strips imported Excel threaded-comment boilerplate and tc={guid} author ids", () => {
    const resp = sampleGoogleResponse();
    resp.sheets![0]!.commentAnchors = [
      { anchorId: "a1", range: { sheetId: 42, startRowIndex: 1, endRowIndex: 2, startColumnIndex: 2, endColumnIndex: 3 } },
    ];
    resp.comments = [
      {
        commentId: "doco.xl1",
        anchorId: "a1",
        status: "OPEN",
        headPost: {
          postId: "doco.xl1",
          author: { displayName: "tc={0287cb8a-2f1e-43d9-93c2-37cf6f009550}" },
          content:
            "[Threaded comment] Your version of Excel allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924 Comment: Your name.",
        },
        replies: [],
      },
    ];
    const snap = snapshotOf(resp, resp, "A1:Z100", "ana@example.com", 1000);
    expect(snap.comments?.[0]?.author).toBe("Excel comment");
    expect(snap.comments?.[0]?.content).toBe("Your name.");
  });
});
