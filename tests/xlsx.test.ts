import { describe, expect, test } from "bun:test";
import ExcelJS from "exceljs";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import type { AppAuthor, AppTaskContext } from "../mirador/api.ts";
import { pull, push, undoSend } from "../host/tasks.ts";
import { newDocument, sheetDocumentFor, type GoogleSheet } from "../shared/document.ts";
import { applyOperation } from "../shared/operations.ts";

const agent: AppAuthor = { kind: "agent", conversationId: "c1", turnSeq: 1 };
const you: AppAuthor = { kind: "you" };

async function createSampleXlsx(path: string) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("Budget");
  ws.addRow(["Item", "Amount"]);
  ws.getRow(1).getCell(1).font = { bold: true };
  ws.getRow(1).getCell(2).font = { bold: true };
  ws.addRow(["Apples", 10.5]);
  ws.getRow(2).getCell(2).numFmt = "$#,##0.00";
  ws.addRow(["Oranges", 20.25]);
  ws.getRow(3).getCell(2).numFmt = "$#,##0.00";
  ws.addRow(["Total", { formula: "SUM(B2:B3)", result: 30.75 }]);
  ws.getRow(4).getCell(2).note = "Auto-summed";
  ws.getRow(4).getCell(2).numFmt = "$#,##0.00";

  const ws2 = wb.addWorksheet("Notes");
  ws2.addRow(["Owner", "Ana"]);
  await wb.xlsx.writeFile(path);
}

function makeCtx(dir: string, initial: GoogleSheet, author: AppAuthor): { ctx: AppTaskContext<GoogleSheet>; getDoc(): GoogleSheet } {
  let current = initial;
  let seq = 1;
  const ctx: AppTaskContext<GoogleSheet> = {
    get document() {
      return current;
    },
    file: (p) => join(dir, p),
    documentFolder: dir,
    workspaceFolder: dir,
    pluginFolder: dir,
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

describe("local .xlsx workbooks", () => {
  test("maps .xlsx files to .gsheet sidecar documents", () => {
    expect(sheetDocumentFor("budget.xlsx")).toBe("budget.gsheet");
    expect(sheetDocumentFor("sub/Q4.XLSX")).toBe("sub/Q4.gsheet");
    expect(sheetDocumentFor("budget.gsheet")).toBeNull();
    expect(newDocument("budget.xlsx").localFile).toBe("budget.xlsx");
  });

  test("pulls, edits, saves with conflict check, and undoes on a real .xlsx file", async () => {
    const dir = mkdtempSync(join(tmpdir(), "mirador-xlsx-test-"));
    try {
      const xlsxPath = join(dir, "budget.xlsx");
      await createSampleXlsx(xlsxPath);

      let doc = newDocument("budget.xlsx");
      const pulled = makeCtx(dir, doc, agent);
      const pullMsg = await pull.run(pulled.ctx);
      doc = pulled.getDoc();

      expect(pullMsg).toContain("budget.xlsx");
      expect(doc.snapshot?.tabs.map((t) => t.title)).toEqual(["Budget", "Notes"]);
      expect(doc.snapshot?.cells["B2"]?.input).toEqual({ kind: "number", value: 10.5 });
      expect(doc.snapshot?.cells["B4"]?.input).toEqual({ kind: "formula", formula: "=SUM(B2:B3)" });
      expect(doc.snapshot?.cells["B4"]?.note).toBe("Auto-summed");
      expect(doc.snapshot?.cells["A1"]?.format?.bold).toBe(true);

      // Threaded Google comments are rejected on local .xlsx with a helpful hint.
      expect(() => applyOperation(doc, { op: "comment", cell: "B2", content: "Check" }, agent)).toThrow(/use the "note" operation/);

      // Agent proposes set, note, format, and row insert.
      doc = applyOperation(doc, { op: "insertRows", atRow: 3, count: 1 }, agent).document;
      doc = applyOperation(doc, { op: "set", range: "A3:B3", values: [["Bananas", 15.75]] }, agent).document;
      doc = applyOperation(doc, { op: "set", cell: "B5", value: "=SUM(B2:B4)" }, agent).document;
      doc = applyOperation(doc, { op: "note", cell: "B5", note: "Includes bananas" }, agent).document;
      doc = applyOperation(doc, { op: "format", range: "A3:B3", bold: true, fill: "#e6f4ea" }, agent).document;
      doc = applyOperation(doc, { op: "approveAll" }, you).document;

      const saved = makeCtx(dir, doc, you);
      const saveMsg = await push.run(saved.ctx);
      doc = saved.getDoc();
      expect(saveMsg).toContain("Saved 5 changes to budget.xlsx");
      expect(doc.changes).toHaveLength(0);
      expect(doc.lastSend).not.toBeNull();

      // Verify the actual .xlsx file on disk with ExcelJS!
      const checkWb = new ExcelJS.Workbook();
      await checkWb.xlsx.readFile(xlsxPath);
      const ws = checkWb.getWorksheet("Budget")!;
      expect(ws.getRow(3).getCell(1).value).toBe("Bananas");
      expect(ws.getRow(3).getCell(2).value).toBe(15.75);
      expect(ws.getRow(3).getCell(1).font?.bold).toBe(true);
      expect(ws.getRow(5).getCell(2).value).toMatchObject({ formula: "SUM(B2:B4)" });
      expect(ws.getRow(5).getCell(2).note).toBe("Includes bananas");

      // Undo last save -> removes inserted row 3 and restores B4!
      const undone = makeCtx(dir, doc, you);
      const undoMsg = await undoSend.run(undone.ctx);
      expect(undoMsg).toContain("Undid the last send");
      const restoredWb = new ExcelJS.Workbook();
      await restoredWb.xlsx.readFile(xlsxPath);
      const wsRestored = restoredWb.getWorksheet("Budget")!;
      expect(wsRestored.getRow(3).getCell(1).value).toBe("Oranges");
      expect(wsRestored.getRow(4).getCell(2).note).toBe("Auto-summed");

      // Conflict check: edit B2 externally on disk before saving a pending change on B2.
      doc = undone.getDoc();
      doc = applyOperation(doc, { op: "set", cell: "B2", value: 99 }, agent).document;
      doc = applyOperation(doc, { op: "approveAll" }, you).document;
      wsRestored.getRow(2).getCell(2).value = 12;
      await restoredWb.xlsx.writeFile(xlsxPath);

      const conflictSave = makeCtx(dir, doc, you);
      const conflictMsg = await push.run(conflictSave.ctx);
      expect(conflictMsg).toContain("1 change conflicted");
      expect(conflictSave.getDoc().changes[0]?.problem).toContain("B2 changed");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("saving and undoing read the loaded cells again, wherever the agent's window is", async () => {
    const dir = mkdtempSync(join(tmpdir(), "mirador-xlsx-window-"));
    try {
      await createSampleXlsx(join(dir, "budget.xlsx"));
      const pulled = makeCtx(dir, newDocument("budget.xlsx"), agent);
      await pull.run(pulled.ctx);
      const edited = [
        { op: "set", cell: "B2", value: 99 },
        { op: "approveAll" },
        { op: "window", range: "A4:A4" },
      ].reduce((doc, op) => applyOperation(doc, op, you).document, pulled.getDoc());

      const saved = makeCtx(dir, edited, you);
      await push.run(saved.ctx);
      expect(saved.getDoc().snapshot?.range).toEqual(pulled.getDoc().snapshot!.range);
      expect(saved.getDoc().snapshot?.cells.B2?.input).toEqual({ kind: "number", value: 99 });

      const undone = makeCtx(dir, applyOperation(saved.getDoc(), { op: "window", range: "A4:A4" }, agent).document, you);
      await undoSend.run(undone.ctx);
      expect(undone.getDoc().snapshot?.cells.B2?.input).toEqual({ kind: "number", value: 10.5 });
      expect(undone.getDoc().snapshot?.range).toEqual(pulled.getDoc().snapshot!.range);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("supports insertCols and undo-send on a local .xlsx workbook while preserving cell notes", async () => {
    const dir = mkdtempSync(join(tmpdir(), "mirador-xlsx-cols-"));
    try {
      const xlsxPath = join(dir, "cols.xlsx");
      await createSampleXlsx(xlsxPath);

      let doc = newDocument("cols.xlsx");
      const pulled = makeCtx(dir, doc, agent);
      await pull.run(pulled.ctx);
      doc = pulled.getDoc();

      doc = applyOperation(doc, { op: "insertCols", atCol: "B", count: 1 }, agent).document;
      doc = applyOperation(doc, { op: "set", cell: "B1", value: "Category" }, agent).document;
      doc = applyOperation(doc, { op: "approveAll" }, you).document;

      const saved = makeCtx(dir, doc, you);
      await push.run(saved.ctx);
      doc = saved.getDoc();

      const wb1 = new ExcelJS.Workbook();
      await wb1.xlsx.readFile(xlsxPath);
      const ws1 = wb1.getWorksheet("Budget")!;
      expect(ws1.getRow(1).getCell(2).value).toBe("Category");
      expect(ws1.getRow(1).getCell(3).value).toBe("Amount");
      expect(ws1.getRow(4).getCell(3).note).toBe("Auto-summed");

      const undone = makeCtx(dir, doc, you);
      await undoSend.run(undone.ctx);
      const wb2 = new ExcelJS.Workbook();
      await wb2.xlsx.readFile(xlsxPath);
      const ws2 = wb2.getWorksheet("Budget")!;
      expect(ws2.getRow(1).getCell(2).value).toBe("Amount");
      expect(ws2.getRow(4).getCell(2).note).toBe("Auto-summed");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
