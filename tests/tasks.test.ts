import { afterEach, describe, expect, test } from "bun:test";
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import type { AppAuthor, AppTask, AppTaskContext } from "../mirador/api.ts";
import { clearTaskCaches, pull, push, signInTask, switchTab, undoSend } from "../host/tasks.ts";
import { parseA1Range } from "../shared/a1.ts";
import type { GoogleSpreadsheetResponse } from "../shared/convert.ts";
import { describeDocument } from "../shared/describe.ts";
import { newDocument, type GoogleSheet } from "../shared/document.ts";
import { projectGrid, visibleGridBounds } from "../shared/grid.ts";
import { applyOperation } from "../shared/operations.ts";
import { fakeGcloud, fakeSheets, type FakeSheets } from "./fake-sheets.ts";
import { sampleGoogleResponse } from "./sheet.test.ts";

const agent: AppAuthor = { kind: "agent", conversationId: "c1", turnSeq: 1 };
const you: AppAuthor = { kind: "you" };

let activeFake: FakeSheets | null = null;
const origEnv = {
  api: process.env.GOOGLE_SHEETS_API_URL,
  gcloud: process.env.GOOGLE_SHEETS_GCLOUD,
};

afterEach(() => {
  clearTaskCaches();
  activeFake?.stop();
  activeFake = null;
  if (origEnv.api === undefined) delete process.env.GOOGLE_SHEETS_API_URL;
  else process.env.GOOGLE_SHEETS_API_URL = origEnv.api;
  if (origEnv.gcloud === undefined) delete process.env.GOOGLE_SHEETS_GCLOUD;
  else process.env.GOOGLE_SHEETS_GCLOUD = origEnv.gcloud;
});

function runContext(initial: GoogleSheet, author: AppAuthor): { ctx: AppTaskContext<GoogleSheet>; getDoc(): GoogleSheet } {
  let current = initial;
  let seq = 1;
  const ctx: AppTaskContext<GoogleSheet> = {
    get document() {
      return current;
    },
    file: (p) => p,
    documentFolder: "/tmp",
    workspaceFolder: "/tmp",
    pluginFolder: "/tmp",
    author,
    async apply(op) {
      const res = applyOperation(current, op, author);
      current = res.document;
      return { seq: seq++, author, summary: res.summary, touched: res.touched ?? [], at: Date.now() };
    },
    progress() {},
    signal: new AbortController().signal,
  };
  return { ctx, getDoc: () => current };
}

describe("host tasks (pull, push, sign-in)", () => {
  test("pull tries accounts until one can read and skips expired tokens", async () => {
    const gc = fakeGcloud(["expired@example.com", "denied@example.com", "ana@example.com"]);
    writeFileSync(join(gc.folder, "expired"), "expired@example.com\n");
    activeFake = fakeSheets(sampleGoogleResponse(), ["ana@example.com"]);
    process.env.GOOGLE_SHEETS_API_URL = activeFake.url;
    process.env.GOOGLE_SHEETS_GCLOUD = gc.program;

    let doc = newDocument();
    doc = applyOperation(doc, { op: "link", url: "https://docs.google.com/spreadsheets/d/1testSpreadsheetIdForMiradorSheets/edit" }, agent).document;
    const { ctx, getDoc } = runContext(doc, agent);
    const summary = await pull.run(ctx);
    expect(summary).toContain("Q4 Budget");
    expect(summary).toContain("ana@example.com");
    expect(getDoc().snapshot?.account).toBe("ana@example.com");
    expect(getDoc().snapshot?.cells["B4"]?.formatted).toBe("$30.75");
  });

  test("push goes on to the next account when an expired token can't be renewed", async () => {
    const gc = fakeGcloud(["bela@example.com", "ana@example.com"]);
    activeFake = fakeSheets(sampleGoogleResponse(), ["bela@example.com", "ana@example.com"]);
    process.env.GOOGLE_SHEETS_API_URL = activeFake.url;
    process.env.GOOGLE_SHEETS_GCLOUD = gc.program;
    const linked = applyOperation(newDocument(), { op: "link", url: "https://docs.google.com/spreadsheets/d/1testSpreadsheetIdForMiradorSheets/edit" }, agent).document;
    const first = runContext(linked, agent);
    await pull.run(first.ctx);
    expect(first.getDoc().snapshot?.account).toBe("bela@example.com");

    writeFileSync(join(gc.folder, "expired"), "bela@example.com\n");
    activeFake.expireNextToken = "token-for-bela@example.com";
    const changed = applyOperation(applyOperation(first.getDoc(), { op: "set", cell: "B2", value: 99 }, agent).document, { op: "approveAll" }, you).document;
    const sent = runContext(changed, you);
    expect(await push.run(sent.ctx)).toContain("Sent 1 change");
    expect(sent.getDoc().snapshot?.account).toBe("ana@example.com");
  });

  test("push rejects agent, sends safe changes, and keeps conflicted ones pending", async () => {
    const gc = fakeGcloud(["ana@example.com"]);
    const resp = sampleGoogleResponse();
    activeFake = fakeSheets(resp, ["ana@example.com"]);
    process.env.GOOGLE_SHEETS_API_URL = activeFake.url;
    process.env.GOOGLE_SHEETS_GCLOUD = gc.program;

    let doc = newDocument();
    doc = applyOperation(doc, { op: "link", url: "https://docs.google.com/spreadsheets/d/1testSpreadsheetIdForMiradorSheets/edit" }, agent).document;
    const pulled = runContext(doc, agent);
    await pull.run(pulled.ctx);
    doc = pulled.getDoc();

    // Propose two changes and approve both.
    doc = applyOperation(doc, { op: "set", cell: "B2", value: 99 }, agent).document;
    doc = applyOperation(doc, { op: "set", cell: "B3", value: 55 }, agent).document;
    doc = applyOperation(doc, { op: "approveAll" }, you).document;

    // Agent cannot push!
    await expect(push.run(runContext(doc, agent).ctx)).rejects.toThrow(/Only the user/);

    // Collaborator edits B2 on the server before user clicks Send.
    const edited = structuredClone(resp);
    edited.sheets![0]!.data![0]!.rowData![1]!.values![1]!.userEnteredValue = { numberValue: 12 };
    edited.sheets![0]!.data![0]!.rowData![1]!.values![1]!.formattedValue = "$12.00";
    activeFake.spreadsheet = edited;

    const pushed = runContext(doc, you);
    const summary = await push.run(pushed.ctx);
    expect(summary).toContain("Sent 1 change");
    expect(summary).toContain("1 conflicted");
    expect(activeFake.batches).toHaveLength(1);
    expect(activeFake.batches[0]!.requests).toHaveLength(1);

    const after = pushed.getDoc();
    expect(after.changes).toHaveLength(1);
    expect(after.changes[0]!.id).toBe("c1");
    expect(after.changes[0]!.approved).toBe(false);
    expect(after.changes[0]!.problem).toContain("B2 changed in Google Sheets");
  });

  async function pulledLongSheet(change: Record<string, unknown>, tab = "Budget") {
    const gc = fakeGcloud(["ana@example.com"]);
    const resp = sampleGoogleResponse();
    const budget = resp.sheets![0]!;
    budget.properties.gridProperties = { rowCount: 200_000, columnCount: 60 };
    const rows = budget.data![0]!.rowData!;
    while (rows.length < 600) rows.push({ values: [] });
    rows[599] = { values: [{ userEnteredValue: { stringValue: "far down" }, formattedValue: "far down" }] };
    rows[1]!.values![55] = { userEnteredValue: { stringValue: "far right" }, formattedValue: "far right" };
    resp.sheets!.push({ properties: { sheetId: 43, title: "Other", gridProperties: { rowCount: 10, columnCount: 5 } }, data: [] });
    activeFake = fakeSheets(resp, ["ana@example.com"]);
    process.env.GOOGLE_SHEETS_API_URL = activeFake.url;
    process.env.GOOGLE_SHEETS_GCLOUD = gc.program;

    let doc = applyOperation(newDocument(), { op: "link", url: "https://docs.google.com/spreadsheets/d/1testSpreadsheetIdForMiradorSheets/edit" }, agent).document;
    const pulled = runContext(doc, agent);
    await pull.run(pulled.ctx);
    doc = applyOperation(pulled.getDoc(), change, agent).document;
    doc = applyOperation(doc, { op: "approveAll" }, you).document;
    if (tab !== "Budget") {
      doc = applyOperation(doc, { op: "window", tab, range: "A1:E10" }, you).document;
      const switched = runContext(doc, you);
      await switchTab.run(switched.ctx);
      doc = switched.getDoc();
    }
    const pushed = runContext(doc, you);
    return { summary: await push.run(pushed.ctx), after: pushed.getDoc(), sent: activeFake.batches };
  }

  test("push doesn't overwrite or delete content outside the range that was read", async () => {
    for (const [change, tab, found] of [
      [{ op: "set", cell: "A600", value: "mine" }, "Budget", "A600"],
      [{ op: "set", cell: "A600", value: "mine" }, "Other", "A600"],
      [{ op: "clear", range: "A4:A601" }, "Budget", "A600"],
      [{ op: "deleteCols", startCol: "A", count: 1 }, "Budget", "A600"],
      [{ op: "deleteRows", startRow: 2, count: 1 }, "Budget", "BD2"],
    ] as const) {
      const { summary, after, sent } = await pulledLongSheet(change, tab);
      expect([change.op, summary]).toEqual([change.op, expect.stringContaining("Nothing sent")]);
      expect(sent).toEqual([]);
      expect(after.changes[0]!.problem).toContain(`${found}`);
      expect(after.changes[0]!.problem).toContain("outside the range that was read");
      activeFake?.stop();
      clearTaskCaches();
    }
  });

  const approvedOnBudget = (doc: GoogleSheet, ...changes: Record<string, unknown>[]) =>
    applyOperation(changes.reduce((current, change) => applyOperation(current, change, agent).document, doc), { op: "approveAll" }, you).document;

  test("content a conflict found outside the range doesn't count as read when the change is made again", async () => {
    const { after } = await pulledLongSheet({ op: "deleteCols", startCol: "A", count: 1 });
    expect(after.snapshot!.cells.A600).toBeUndefined();
    const dropped = applyOperation(after, { op: "drop", id: after.changes[0]!.id }, you).document;
    const again = runContext(approvedOnBudget(dropped, { op: "deleteCols", startCol: "A", count: 1 }), you);
    expect(await push.run(again.ctx)).toContain("Nothing sent");
    expect(activeFake!.batches).toEqual([]);
  });

  test("push sees content in rows added to the sheet since its size was last read", async () => {
    const gc = fakeGcloud(["ana@example.com"]);
    const resp = sampleGoogleResponse();
    const budget = resp.sheets![0]!;
    budget.properties.gridProperties = { rowCount: 500, columnCount: 26 };
    activeFake = fakeSheets(structuredClone(resp), ["ana@example.com"]);
    process.env.GOOGLE_SHEETS_API_URL = activeFake.url;
    process.env.GOOGLE_SHEETS_GCLOUD = gc.program;
    const linked = applyOperation(newDocument(), { op: "link", url: "https://docs.google.com/spreadsheets/d/1testSpreadsheetIdForMiradorSheets/edit" }, agent).document;
    const pulled = runContext(linked, agent);
    await pull.run(pulled.ctx);

    budget.properties.gridProperties = { rowCount: 1000, columnCount: 26 };
    const rows = budget.data![0]!.rowData!;
    while (rows.length < 599) rows.push({ values: [] });
    rows.push({ values: [{ userEnteredValue: { stringValue: "new row" }, formattedValue: "new row" }] });
    activeFake.spreadsheet = resp;
    const pushed = runContext(approvedOnBudget(pulled.getDoc(), { op: "set", cell: "A600", value: "mine" }), you);
    expect(await push.run(pushed.ctx)).toContain("Nothing sent");
    expect(pushed.getDoc().changes[0]!.problem).toContain('A600 already has "new row"');
  });

  test("push reads far-apart targets on their own, not the millions of cells between them", async () => {
    await pulledLongSheet({ op: "deleteRows", startRow: 2, count: 1 });
    activeFake!.requests.length = 0;
    const doc = runContext(applyOperation(newDocument(), { op: "link", url: "https://docs.google.com/spreadsheets/d/1testSpreadsheetIdForMiradorSheets/edit" }, agent).document, agent);
    await pull.run(doc.ctx);
    activeFake!.requests.length = 0;
    const far = approvedOnBudget(doc.getDoc(), { op: "set", cell: "A100000", value: "a" }, { op: "set", cell: "A100001", value: "b" }, { op: "set", cell: "BH3", value: "c" });
    await push.run(runContext(far, you).ctx);
    const ranges = activeFake!.requests.flatMap(({ search }) => new URLSearchParams(search).get("ranges")?.split("!").at(-1) ?? []);
    expect(ranges.filter((range) => range !== "A1:AZ500").sort()).toEqual(["A100000:A100001", "BH3"]);
  });

  test("push writes to the right row near the end of the range while rows above it are deleted", async () => {
    const { after } = await pulledLongSheet({ op: "set", cell: "B700", value: "mine" });
    const sentBefore = activeFake!.batches.length;
    const both = runContext(approvedOnBudget(after, { op: "deleteRows", startRow: 4, count: 10 }, { op: "set", cell: "A495", value: "last" }), you);
    expect(await push.run(both.ctx)).toContain("Sent 2 changes");
    expect(JSON.stringify(activeFake!.batches[sentBefore])).toContain('"rowIndex":494');

    const pendingDelete = applyOperation(both.getDoc(), { op: "deleteRows", startRow: 4, count: 15 }, agent).document;
    const set = applyOperation(pendingDelete, { op: "set", cell: "A586", value: "mine" }, agent).document;
    const onlySet = applyOperation(set, { op: "approve", id: set.changes.at(-1)!.id }, you).document;
    const third = runContext(onlySet, you);
    expect(await push.run(third.ctx)).toContain("Sent 1 change");
    expect(JSON.stringify(activeFake!.batches.at(-1)), "row 586 is row 601 until the pending deletion is sent").toContain('"rowIndex":600');
  });

  test("push writes to empty cells outside the range that was read", async () => {
    const { summary, sent } = await pulledLongSheet({ op: "set", cell: "B700", value: "mine" });
    expect(summary).toContain("Sent 1 change");
    expect(sent).toHaveLength(1);
  });

  const budgetRows = (sheet: GoogleSpreadsheetResponse) => sheet.sheets![0]!.data![0]!.rowData!;
  const text = (value: string) => ({ userEnteredValue: { stringValue: value }, formattedValue: value });

  /** A tab of 200,000 rows whose A5001 says "far down", read from A1 to Z100. */
  async function bigSheetReadAtItsStart() {
    const gc = fakeGcloud(["ana@example.com"]);
    const sheet = sampleGoogleResponse();
    sheet.sheets![0]!.properties.gridProperties = { rowCount: 200_000, columnCount: 60 };
    const rows = budgetRows(sheet);
    while (rows.length < 5000) rows.push({ values: [] });
    rows.push({ values: [text("far down")] });
    activeFake = fakeSheets(sheet, ["ana@example.com"]);
    process.env.GOOGLE_SHEETS_API_URL = activeFake.url;
    process.env.GOOGLE_SHEETS_GCLOUD = gc.program;
    const linked = applyOperation(newDocument(), { op: "link", url: "https://docs.google.com/spreadsheets/d/1testSpreadsheetIdForMiradorSheets/edit", range: "A1:Z100" }, agent).document;
    return { doc: await ran(pull, linked, agent), sheet };
  }

  async function ran(task: AppTask<GoogleSheet>, doc: GoogleSheet, author: AppAuthor): Promise<GoogleSheet> {
    const { ctx, getDoc } = runContext(doc, author);
    await task.run(ctx);
    return getDoc();
  }

  const pulledWindow = (doc: GoogleSheet, range: string) => ran(pull, applyOperation(doc, { op: "window", range }, agent).document, agent);
  const rangesRead = () => activeFake!.requests.flatMap(({ search }) => new URLSearchParams(search).get("ranges")?.split("!").at(-1) ?? []);

  test("pulling a range near what is loaded keeps that in the user's grid, and the cells between them are read too", async () => {
    const { doc, sheet } = await bigSheetReadAtItsStart();
    budgetRows(sheet)[149] = { values: [text("between")] };
    const near = await pulledWindow(doc, "A200:Z300");
    expect(near.window.range).toBe("A200:Z300");
    expect(near.snapshot!.range).toEqual(parseA1Range("A1:Z300"));
    expect([near.snapshot!.cells.A2?.formatted, near.snapshot!.cells.A150?.formatted]).toEqual(["Apples", "between"]);
    expect(describeDocument(near, {})).toContain("## Cells (Budget)\n(empty)");
    const narrower = await pulledWindow(near, "B2:B4");
    expect(narrower.snapshot!.range).toEqual(parseA1Range("A1:Z300"));
  });

  test("pulling a far range reads only that, and the cells before it aren't taken for empty", async () => {
    const { doc } = await bigSheetReadAtItsStart();
    activeFake!.requests.length = 0;
    const far = await pulledWindow(doc, "A5000:Z5100");
    expect(rangesRead()).toEqual(["A5000:Z5100"]);
    expect(far.snapshot!.range).toEqual(parseA1Range("A5000:Z5100"));
    expect(Object.keys(far.snapshot!.cells)).toEqual(["A5001"]);
    expect(describeDocument(far, { part: "A1:B4" })).toContain("(nothing read here)");
    const drawn = visibleGridBounds(far.snapshot!, projectGrid(far.snapshot!, []), []);
    expect(drawn.startRow).toBe(4999);
    expect(drawn.endRow - drawn.startRow).toBeLessThan(200);
  });

  test("an approved change is checked and sent from its own cells after the agent pulled a far range", async () => {
    const { doc, sheet } = await bigSheetReadAtItsStart();
    const far = await pulledWindow(approvedOnBudget(doc, { op: "set", cell: "B2", value: 99 }, { op: "set", cell: "C2", value: "new" }), "A5000:Z5100");
    const sent = await ran(push, far, you);
    expect(sent.changes).toEqual([]);
    expect(activeFake!.batches).toHaveLength(1);

    budgetRows(sheet)[1]!.values![1] = { userEnteredValue: { numberValue: 12 }, formattedValue: "$12.00" };
    const conflicted = await ran(push, far, you);
    expect(conflicted.changes.map(({ id, problem }) => [id, problem?.includes("B2 changed in Google Sheets")])).toEqual([["c1", true]]);
  });

  test("undoing a send sees what a collaborator wrote in a cleared cell the window has left", async () => {
    const { doc, sheet } = await bigSheetReadAtItsStart();
    const sent = await ran(push, approvedOnBudget(doc, { op: "clear", range: "B2" }), you);
    const far = await pulledWindow(sent, "A5000:Z5100");
    budgetRows(sheet)[1]!.values![1] = { userEnteredValue: { numberValue: 777 }, formattedValue: "777" };
    await expect(undoSend.run(runContext(far, you).ctx)).rejects.toThrow("B2 changed since the send");
    expect(activeFake!.batches).toHaveLength(1);

    budgetRows(sheet)[1]!.values![1] = {};
    const undone = await ran(undoSend, far, you);
    expect(JSON.stringify(activeFake!.batches[1]!.requests)).toContain('"numberValue":10.5');
    expect(undone.snapshot!.range).toEqual(parseA1Range("A5000:Z5100"));
  });

  test("undoing a send keeps an inserted row that gained content outside the range that was read", async () => {
    const { doc, sheet } = await bigSheetReadAtItsStart();
    const sent = await ran(push, approvedOnBudget(doc, { op: "insertRows", atRow: 3, count: 1 }), you);
    budgetRows(sheet).splice(2, 0, { values: [...Array.from({ length: 55 }, () => ({})), text("mine now")] });
    await expect(undoSend.run(runContext(sent, you).ctx)).rejects.toThrow("inserted row 3 gained new content in BD3");
  });

  test("sign-in task runs gcloud auth login and reports signed-in account", async () => {
    const gc = fakeGcloud([]);
    writeFileSync(join(gc.folder, "next-sign-in"), "ana@example.com\n");
    process.env.GOOGLE_SHEETS_GCLOUD = gc.program;

    const { ctx } = runContext(newDocument(), you);
    const summary = await signInTask.run(ctx);
    expect(summary).toContain("ana@example.com");
  });

  test("undo-send is owner-only, restores unchanged cells, and refuses when all cells changed", async () => {
    const gc = fakeGcloud(["ana@example.com"]);
    const resp = sampleGoogleResponse();
    activeFake = fakeSheets(resp, ["ana@example.com"]);
    process.env.GOOGLE_SHEETS_API_URL = activeFake.url;
    process.env.GOOGLE_SHEETS_GCLOUD = gc.program;

    let doc = newDocument();
    doc = applyOperation(doc, { op: "link", url: "https://docs.google.com/spreadsheets/d/1testSpreadsheetIdForMiradorSheets/edit" }, agent).document;
    const pulled = runContext(doc, agent);
    await pull.run(pulled.ctx);
    doc = pulled.getDoc();

    doc = applyOperation(doc, { op: "set", cell: "B2", value: 99 }, agent).document;
    doc = applyOperation(doc, { op: "approveAll" }, you).document;

    const pushed = runContext(doc, you);
    await push.run(pushed.ctx);
    doc = pushed.getDoc();
    expect(doc.lastSend).not.toBeNull();

    // Agent cannot undo.
    await expect(undoSend.run(runContext(doc, agent).ctx)).rejects.toThrow(/Only the user/);

    // Simulate collaborator changing B2 to 777 -> undo refuses without sending a batch!
    const changed = structuredClone(resp);
    changed.sheets![0]!.data![0]!.rowData![1]!.values![1]!.userEnteredValue = { numberValue: 777 };
    activeFake.spreadsheet = changed;
    await expect(undoSend.run(runContext(doc, you).ctx)).rejects.toThrow(/changed in Google Sheets/);
    expect(activeFake.batches).toHaveLength(1); // only the original push

    // Now sheet matches what we sent (99) -> undo succeeds and restores 10.5!
    const matching = structuredClone(resp);
    matching.sheets![0]!.data![0]!.rowData![1]!.values![1]!.userEnteredValue = { numberValue: 99 };
    activeFake.spreadsheet = matching;
    const undone = runContext(doc, you);
    const summary = await undoSend.run(undone.ctx);
    expect(summary).toContain("Undid the last send");
    expect(undone.getDoc().lastSend).toBeNull();
    expect(activeFake.batches).toHaveLength(2);
    expect(JSON.stringify(activeFake.batches[1]!.requests)).toContain('"numberValue":10.5');
  });

  test("switchTab reuses cached auth/metadata on first visit, hits snapshot cache on revisit, and refreshes on 401 or pull", async () => {
    const gc = fakeGcloud(["ana@example.com"]);
    const resp = sampleGoogleResponse();
    resp.sheets!.push({
      properties: { sheetId: 99, title: "Summary", gridProperties: { rowCount: 50, columnCount: 10 } },
      data: [
        {
          startRow: 0,
          startColumn: 0,
          rowData: [{ values: [{ userEnteredValue: { stringValue: "Q4 Summary" }, formattedValue: "Q4 Summary" }] }],
        },
      ],
    });
    activeFake = fakeSheets(resp, ["ana@example.com"]);
    process.env.GOOGLE_SHEETS_API_URL = activeFake.url;
    process.env.GOOGLE_SHEETS_GCLOUD = gc.program;

    const gcloudCalls = () =>
      readFileSync(join(gc.folder, "calls.log"), "utf8")
        .split("\n")
        .filter(Boolean);

    let doc = newDocument();
    doc = applyOperation(
      doc,
      { op: "link", url: "https://docs.google.com/spreadsheets/d/1testSpreadsheetIdForMiradorSheets/edit", range: "A1:Z100" },
      agent,
    ).document;
    const p1 = runContext(doc, agent);
    await pull.run(p1.ctx);
    doc = p1.getDoc();
    expect(doc.snapshot?.tab).toBe("Budget");
    const callsAfterPull = gcloudCalls().length;
    const reqsAfterPull = activeFake.requests.length;
    expect(reqsAfterPull).toBe(2); // metadata + grid

    // Switch to Summary for the first time: 0 gcloud spawns, 1 HTTP request (grid only, reusing cached metadata & token).
    doc = applyOperation(doc, { op: "window", tab: "Summary", range: "A1:J50" }, you).document;
    const s1 = runContext(doc, you);
    await switchTab.run(s1.ctx);
    doc = s1.getDoc();
    expect(doc.snapshot?.tab).toBe("Summary");
    expect(doc.snapshot?.cells["A1"]?.formatted).toBe("Q4 Summary");
    expect(gcloudCalls().length).toBe(callsAfterPull);
    expect(activeFake.requests.length).toBe(reqsAfterPull + 1);

    // Switch back to Budget: 0 gcloud spawns AND 0 HTTP requests (served from tab snapshot cache!).
    doc = applyOperation(doc, { op: "window", tab: "Budget", range: "A1:Z100" }, you).document;
    const s2 = runContext(doc, you);
    await switchTab.run(s2.ctx);
    doc = s2.getDoc();
    expect(doc.snapshot?.tab).toBe("Budget");
    expect(doc.snapshot?.cells["A2"]?.formatted).toBe("Apples");
    expect(gcloudCalls().length).toBe(callsAfterPull);
    expect(activeFake.requests.length).toBe(reqsAfterPull + 1);

    // Explicit pull (Read again) invalidates cached tabs and fetches fresh data.
    const edited = structuredClone(resp);
    edited.sheets![1]!.data![0]!.rowData![0]!.values![0]!.formattedValue = "Updated Summary";
    activeFake.spreadsheet = edited;
    const p2 = runContext(doc, you);
    await pull.run(p2.ctx);
    doc = p2.getDoc();

    // Switching to Summary after explicit pull must fetch the updated Summary (cache was cleared by pull),
    // and recovers automatically if the cached access token triggers HTTP 401.
    activeFake.expireNextToken = "token-for-ana@example.com";
    const callsBefore401 = gcloudCalls().length;
    doc = applyOperation(doc, { op: "window", tab: "Summary", range: "A1:J50" }, you).document;
    const s3 = runContext(doc, you);
    await switchTab.run(s3.ctx);
    doc = s3.getDoc();
    expect(doc.snapshot?.cells["A1"]?.formatted).toBe("Updated Summary");
    // Refreshing after 401 should spawn print-access-token once.
    expect(gcloudCalls().slice(callsBefore401)).toEqual(["auth print-access-token ana@example.com"]);
  });

  test("a change on a tab that isn't open is sent once approved again after a conflict", async () => {
    const gc = fakeGcloud(["ana@example.com"]);
    const resp = sampleGoogleResponse();
    resp.sheets!.push({ properties: { sheetId: 43, title: "Other", gridProperties: { rowCount: 10, columnCount: 5 } }, data: [] });
    activeFake = fakeSheets(resp, ["ana@example.com"]);
    process.env.GOOGLE_SHEETS_API_URL = activeFake.url;
    process.env.GOOGLE_SHEETS_GCLOUD = gc.program;
    const linked = applyOperation(newDocument(), { op: "link", url: "https://docs.google.com/spreadsheets/d/1testSpreadsheetIdForMiradorSheets/edit" }, agent).document;
    const pulled = runContext(linked, agent);
    await pull.run(pulled.ctx);
    const send = async (doc: GoogleSheet) => {
      const pushed = runContext(applyOperation(doc, { op: "approveAll" }, you).document, you);
      await push.run(pushed.ctx);
      return pushed.getDoc();
    };

    const edited = applyOperation(pulled.getDoc(), { op: "set", cell: "B2", value: 99 }, agent).document;
    const switched = runContext(applyOperation(edited, { op: "window", tab: "Other", range: "A1:E10" }, you).document, you);
    await switchTab.run(switched.ctx);
    const theirs = structuredClone(resp);
    theirs.sheets![0]!.data![0]!.rowData![1]!.values![1] = { userEnteredValue: { numberValue: 7 }, formattedValue: "7" };
    activeFake.spreadsheet = theirs;
    const conflicted = await send(switched.getDoc());
    expect(conflicted.changes[0]!.problem).toStartWith('B2 changed in Google Sheets (now "7" instead of "10.5").');

    const sent = await send(conflicted);
    expect({ left: sent.changes, batches: activeFake.batches.length }).toEqual({ left: [], batches: 1 });
  });

  test("undoing a send that moves rows waits until no other change is pending on the tab", async () => {
    const gc = fakeGcloud(["ana@example.com"]);
    const withTheRowInserted = sampleGoogleResponse();
    withTheRowInserted.sheets![0]!.data![0]!.rowData!.splice(1, 0, { values: [] });
    activeFake = fakeSheets(sampleGoogleResponse(), ["ana@example.com"]);
    process.env.GOOGLE_SHEETS_API_URL = activeFake.url;
    process.env.GOOGLE_SHEETS_GCLOUD = gc.program;
    const linked = applyOperation(newDocument(), { op: "link", url: "https://docs.google.com/spreadsheets/d/1testSpreadsheetIdForMiradorSheets/edit" }, agent).document;
    const pulled = runContext(linked, agent);
    await pull.run(pulled.ctx);
    for (const waiting of [{ op: "deleteRows", startRow: 3 }, { op: "insertRows", atRow: 3 }, { op: "set", cell: "B3", value: 99 }]) {
      let doc = applyOperation(applyOperation(pulled.getDoc(), waiting, agent).document, { op: "insertRows", atRow: 2 }, agent).document;
      doc = applyOperation(doc, { op: "approve", id: "c2", approved: true }, you).document;
      const pushed = runContext(doc, you);
      activeFake.spreadsheet = sampleGoogleResponse();
      await push.run(pushed.ctx);
      activeFake.spreadsheet = withTheRowInserted;
      const sentBatches = activeFake.batches.length;
      await expect(undoSend.run(pushed.ctx)).rejects.toThrow("Drop those first, then undo.");
      expect(activeFake.batches).toHaveLength(sentBatches);

      const dropped = runContext(applyOperation(pushed.getDoc(), { op: "drop", id: "c1" }, you).document, you);
      expect(await undoSend.run(dropped.ctx)).toContain("1 row change");
    }
  });

  test("push invalidates tab snapshot cache for sent tabs", async () => {
    const gc = fakeGcloud(["ana@example.com"]);
    const resp = sampleGoogleResponse();
    activeFake = fakeSheets(resp, ["ana@example.com"]);
    process.env.GOOGLE_SHEETS_API_URL = activeFake.url;
    process.env.GOOGLE_SHEETS_GCLOUD = gc.program;

    let doc = newDocument();
    doc = applyOperation(
      doc,
      { op: "link", url: "https://docs.google.com/spreadsheets/d/1testSpreadsheetIdForMiradorSheets/edit", range: "A1:Z100" },
      agent,
    ).document;
    const p1 = runContext(doc, agent);
    await pull.run(p1.ctx);
    doc = p1.getDoc();

    doc = applyOperation(doc, { op: "set", cell: "B2", value: 99 }, agent).document;
    doc = applyOperation(doc, { op: "approveAll" }, you).document;

    // Simulate Google Sheets applying the update on the server.
    const pushed = runContext(doc, you);
    await push.run(pushed.ctx);
    expect(activeFake.batches).toHaveLength(1);
    const reqsAfterPush = activeFake.requests.length;

    // Verify follow-up read refreshed the cache and did not keep pre-push snapshot stale.
    const s = runContext(pushed.getDoc(), you);
    await switchTab.run(s.ctx);
    expect(activeFake.requests.length).toBe(reqsAfterPush);
  });
});
