import { describe, expect, test } from "bun:test";
import type { AppAuthor } from "../mirador/api.ts";
import { parseA1Range } from "../shared/a1.ts";
import { newDocument, type GoogleSheet } from "../shared/document.ts";
import { projectGrid } from "../shared/grid.ts";
import { applyOperation } from "../shared/operations.ts";
import { rangeWithCell, wholeRangeForTab } from "../shared/ranges.ts";

const agent: AppAuthor = { kind: "agent", conversationId: "c1", turnSeq: 1 };
const tabs = [
  { sheetId: 1, title: "Orders", rowCount: 5000, columnCount: 200 },
  { sheetId: 2, title: "Small", rowCount: 20, columnCount: 4 },
];

const orders: GoogleSheet = {
  ...newDocument(),
  spreadsheetId: "1big",
  window: { tab: "Orders", range: "A1:AZ500" },
  snapshot: { title: "Orders", locale: null, account: "ana@example.com", pulledAt: 1, tabs, sheetId: 1, tab: "Orders", range: parseA1Range("A1:AZ500"), cells: {} },
};

const loadedFor = (cell: string, ...operations: Array<Record<string, unknown>>) => {
  const doc = operations.reduce((changed, operation) => applyOperation(changed, operation, agent).document, orders);
  return rangeWithCell(tabs, "Orders", cell, projectGrid(doc.snapshot!, doc.changes));
};

describe("the range to load", () => {
  test("is the start of a tab, no more than it has", () => {
    expect(wholeRangeForTab(tabs, "Orders")).toBe("A1:AZ500");
    expect(wholeRangeForTab(tabs, "Small")).toBe("A1:D20");
    expect(wholeRangeForTab(tabs, null)).toBe("A1:AZ500");
  });

  test("is the start of the tab for a cell in it or past the tab's end, else what is around the cell", () => {
    expect(loadedFor("C300")).toBe("A1:AZ500");
    expect(loadedFor("C6000")).toBe("A1:AZ500");
    expect(loadedFor("C3000")).toBe("A2900:AZ3399");
    expect(loadedFor("C4990")).toBe("A4890:AZ5000");
    expect(loadedFor("DA10")).toBe("CQ1:EP500");
    expect(rangeWithCell(tabs, "Small", "B2", null)).toBe("A1:D20");
  });

  test("is by the sheet's own rows for a cell below pending row changes", () => {
    expect(loadedFor("C560", { op: "insertRows", atRow: 2, count: 101 }), "row 459 of the sheet").toBe("A1:AZ500");
    expect(loadedFor("C200", { op: "deleteRows", startRow: 2, count: 400 }), "row 600 of the sheet").toContain(":AZ");
    const { startRow, endRow } = parseA1Range(loadedFor("C200", { op: "deleteRows", startRow: 2, count: 400 }));
    expect(startRow).toBeLessThan(599);
    expect(endRow).toBeGreaterThan(599);
    expect(loadedFor("C700", { op: "insertRows", atRow: 700, count: 1 }), "an inserted row has nothing to load, so what is around it is").toMatch(/^A6\d\d:AZ1\d\d\d$/);
  });
});
