import { execFileSync } from "node:child_process";
import { mkdirSync, readFileSync, symlinkSync, writeFileSync } from "node:fs";
import { createServer, type Server } from "node:http";
import type { AddressInfo } from "node:net";
import { join } from "node:path";
import { expect, test, type FrameLocator, type Page } from "@playwright/test";
import type { GoogleSpreadsheetResponse } from "../shared/convert.ts";
import { parseA1Range } from "../shared/a1.ts";
import { cropped, fakeGcloud } from "../tests/fake-sheets.ts";

const miradorDir = process.env.MIRADOR_DIR ?? join(import.meta.dirname, "..", "..", "visualized-claude-sessions");
const pluginDir = process.env.GOOGLE_SHEETS_PLUGIN_DIR ?? join(import.meta.dirname, "..");
const profileName = "sheets";
const URL = "https://docs.google.com/spreadsheets/d/1testSpreadsheetIdForMiradorSheets/edit";

function makeFixture(): GoogleSpreadsheetResponse {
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
                    userEnteredFormat: { textFormat: { bold: true } },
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

type Helpers = typeof import("../../visualized-claude-sessions/e2e/helpers.ts");
type TestHostModule = typeof import("../../visualized-claude-sessions/e2e/test-host.ts");
let mirador: Helpers;
let host: InstanceType<TestHostModule["TestHost"]>;
let gcloud: ReturnType<typeof fakeGcloud>;

const google = {
  batches: [] as { requests: unknown[] }[],
  gets: 0,
  server: null as Server | null,
  spreadsheet: makeFixture(),
};

function startGoogle(): Promise<string> {
  google.server = createServer((request, response) => {
    let body = "";
    request.on("data", (chunk) => (body += chunk));
    request.on("end", () => {
      response.setHeader("Content-Type", "application/json");
      if (request.headers.authorization !== "Bearer token-for-ana@example.com") {
        response.statusCode = 403;
        response.end(JSON.stringify({ error: { message: "The caller does not have permission" } }));
      } else if (request.method === "POST" && request.url?.includes(":batchUpdate")) {
        google.batches.push(JSON.parse(body));
        response.end(JSON.stringify({ spreadsheetId: google.spreadsheet.spreadsheetId, replies: [] }));
      } else {
        google.gets++;
        const parsed = new globalThis.URL(request.url ?? "/", "http://127.0.0.1");
        const ranges = parsed.searchParams.get("ranges");
        if (ranges && google.spreadsheet.sheets) {
          const [range, quotedTab] = ranges.split("!").reverse();
          const rawTab = quotedTab?.replace(/^'|'$/g, "").replace(/''/g, "'");
          const match = google.spreadsheet.sheets.find((s) => rawTab === undefined || s.properties.title === rawTab);
          if (match) {
            response.end(JSON.stringify({ ...google.spreadsheet, sheets: [cropped(match, parseA1Range(range!))] }));
            return;
          }
        }
        response.end(JSON.stringify(google.spreadsheet));
      }
    });
  });
  return new Promise((resolve) =>
    google.server!.listen(0, "127.0.0.1", () => resolve(`http://127.0.0.1:${(google.server!.address() as AddressInfo).port}`)),
  );
}

const APP_FRAME = ".canvas-panel:visible .canvas-frame.app iframe";

/** The sheet's view, once it has painted: a click before that can get lost. */
async function paintedView(page: Page): Promise<FrameLocator> {
  const frame = page.frameLocator(APP_FRAME);
  await expect(frame.locator(".app")).toBeVisible();
  await mirador.untilFramePainted(page, page.locator(APP_FRAME));
  return frame;
}

const tool = (conversation: string, name: string, args: Record<string, unknown>) => mirador.callCanvasTool(host, conversation, name, args);

test.beforeAll(async () => {
  const { TestHost, writeBunProgram } = (await import(join(miradorDir, "e2e", "test-host.ts"))) as TestHostModule;
  mirador = (await import(join(miradorDir, "e2e", "helpers.ts"))) as Helpers;
  const apiUrl = await startGoogle();
  gcloud = fakeGcloud(["ana@example.com"]);
  host = new TestHost({
    fakePrograms: true,
    environment: { GOOGLE_SHEETS_API_URL: apiUrl, GOOGLE_SHEETS_GCLOUD: gcloud.program },
  });
  writeBunProgram(host.fakeProgramsDir, "opencode", join(miradorDir, "e2e", "fake-acp-agent.ts"), {
    FAKE_ACP_PROMPTS: join(host.root, "prompts"),
  });
  writeFileSync(join(host.root, "prompts"), "");
  mkdirSync(join(host.dataDir, "plugins"), { recursive: true });
  symlinkSync(pluginDir, join(host.dataDir, "plugins", "google-sheets"));
  await host.start();
});

test.afterAll(async () => {
  await host?.stop();
  await host?.cleanUp();
  google.server?.close();
});

test.afterEach(() => {
  google.spreadsheet = makeFixture();
  google.batches.length = 0;
  google.gets = 0;
});

let workspaceAdded = false;

async function startWithTheAgent(page: Page) {
  await mirador.signIn(page, host);
  if (!workspaceAdded) {
    await mirador.addWorkspace(page, host.projectDir);
    const profiles = await mirador.createProfile(page, profileName, "", "", "opencode");
    await profiles.getByRole("button", { name: "Close" }).click();
    workspaceAdded = true;
  }
  await page.getByLabel("Agent", { exact: true }).selectOption({ label: `${profileName} · opencode` });
  const previousUrl = page.url();
  await page.getByRole("button", { name: "+ New conversation" }).click();
  await expect(page).not.toHaveURL(previousUrl);
  const conversation = page.url().match(/#\/c\/(.+)$/)![1]!;
  await mirador.sendMessage(page, "Start");
  await expect(page.locator(".chat-header:visible .badge")).toHaveText("idle", { timeout: 60_000 });
  return conversation;
}

test("agent pulls sheet, proposes edits/rows/notes/formats, user types directly, approves and sends", async ({ page }) => {
  const conv = await startWithTheAgent(page);

  await tool(conv, "app_open", { app: "google-sheets", file: "budget.gsheet" });
  await tool(conv, "apply", { op: { op: "link", url: URL } });
  await tool(conv, "app_run", { task: "pull" });

  const stateText = await tool(conv, "app_state", {});
  expect(stateText).toContain("# Q4 Budget");
  expect(stateText).toContain('B4: "$30.75" [formula: =SUM(B2:B3)]');
  expect(stateText).toContain('note:"Auto-summed"');

  const frame = await paintedView(page);
  await expect(frame.locator("h2")).toHaveText("Q4 Budget");
  await expect(frame.locator('[data-cell="A2"]')).toHaveText("Apples");
  await expect(frame.locator('[data-cell="B4"]')).toHaveText("$30.75");

  // Agent proposes insertRows + range set + formula update + note + format.
  await tool(conv, "apply", { op: { op: "insertRows", atRow: 3, count: 1 } });
  await tool(conv, "apply", { op: { op: "set", range: "A3:B3", values: [["Bananas", 15.75]] } });
  await tool(conv, "apply", { op: { op: "set", cell: "B5", value: "=SUM(B2:B4)" } });
  await tool(conv, "apply", { op: { op: "note", cell: "B5", note: "Includes bananas" } });
  await tool(conv, "apply", { op: { op: "format", range: "A3:B3", bold: true, fill: "#e6f4ea" } });

  // Grid shows inserted row and struck-through diff on B5.
  await expect(frame.locator('[data-row="3"]')).toHaveClass(/row-inserted/);
  await expect(frame.locator('[data-cell="B5"] del.diff-old')).toHaveText("=SUM(B2:B3)");
  await expect(frame.locator('[data-cell="B5"] ins.diff-new')).toHaveText("=SUM(B2:B4)");
  await expect(frame.locator(".change-card")).toHaveCount(5);

  // Agent cannot approve or push.
  const badApprove = await tool(conv, "apply", { op: { op: "approve", id: "c1" } });
  expect(badApprove).toContain("Only the user");
  const badPush = await tool(conv, "app_run", { task: "push" });
  expect(badPush).toContain("Only the user");

  // User double-clicks A2 and types directly in the grid.
  await frame.locator('[data-cell="A2"]').dblclick();
  const editor = frame.locator('[data-cell="A2"] input.cell-editor');
  await expect(editor).toBeVisible();
  await editor.fill("Honeycrisp");
  await editor.press("Enter");

  await expect(frame.locator(".change-card")).toHaveCount(6);
  await expect(frame.locator('[data-cell="A2"] ins.diff-new')).toHaveText("Honeycrisp");

  // User approves all and sends.
  await frame.getByRole("button", { name: "Approve all" }).click();
  await frame.getByRole("button", { name: /Send to Google Sheets \(6\)/ }).click();

  await expect(frame.locator(".task.done")).toContainText("Sent 6 changes");
  await expect(frame.locator(".change-card")).toHaveCount(0);

  expect(google.batches).toHaveLength(1);
  const requests = google.batches[0]!.requests as Array<Record<string, unknown>>;
  // insertDimension must come first, before updateCells.
  expect(requests[0]).toHaveProperty("insertDimension");
  const updateReqs = requests.slice(1);
  expect(updateReqs.every((r) => "updateCells" in r)).toBe(true);
  // Typed numberValue for 15.75 (never locale-sensitive string!) and formulaValue for =SUM(B2:B4).
  const serialized = JSON.stringify(updateReqs);
  expect(serialized).toContain('"numberValue":15.75');
  expect(serialized).toContain('"formulaValue":"=SUM(B2:B4)"');
  expect(serialized).toContain('"stringValue":"Honeycrisp"');
  expect(serialized).toContain('"note":"Includes bananas"');
});

test("conflicting cell edit stays pending with a note while non-conflicting change sends, and goes once approved again", async ({ page }) => {
  const conv = await startWithTheAgent(page);

  await tool(conv, "app_open", { app: "google-sheets", file: "conflict.gsheet" });
  await tool(conv, "apply", { op: { op: "link", url: URL } });
  await tool(conv, "app_run", { task: "pull" });

  await tool(conv, "apply", { op: { op: "set", cell: "B2", value: 99 } });
  await tool(conv, "apply", { op: { op: "set", cell: "B3", value: 55 } });

  // Collaborator edits B2 on Google Sheets before user sends.
  google.spreadsheet.sheets![0]!.data![0]!.rowData![1]!.values![1]!.userEnteredValue = { numberValue: 12 };
  google.spreadsheet.sheets![0]!.data![0]!.rowData![1]!.values![1]!.formattedValue = "$12.00";

  const frame = await paintedView(page);
  await frame.getByRole("button", { name: "Approve all" }).click();
  await frame.getByRole("button", { name: /Send to Google Sheets \(2\)/ }).click();

  await expect(frame.locator(".task.done")).toContainText("Sent 1 change; 1 conflicted");
  await expect(frame.locator(".change-card")).toHaveCount(1);
  await expect(frame.locator(".change-card .card-problem")).toContainText("B2 changed in Google Sheets");
  expect(google.batches).toHaveLength(1);
  expect(google.batches[0]!.requests).toHaveLength(1);

  await frame.locator(".change-card").getByRole("button", { name: "Approve", exact: true }).click();
  await frame.getByRole("button", { name: /Send to Google Sheets \(1\)/ }).click();
  await expect(frame.locator(".change-card")).toHaveCount(0);
  expect(google.batches).toHaveLength(2);
  expect(JSON.stringify(google.batches[1]!.requests)).toContain('"numberValue":99');
});

test("expired sign-in shows Sign in button in view, and deleteRows + drop restores row", async ({ page }) => {
  const conv = await startWithTheAgent(page);

  // Mark ana's sign-in as expired and stage a fresh login.
  writeFileSync(join(gcloud.folder, "expired"), "ana@example.com\n");
  writeFileSync(join(gcloud.folder, "next-sign-in"), "ana@example.com\n");

  await tool(conv, "app_open", { app: "google-sheets", file: "reauth.gsheet" });
  await tool(conv, "apply", { op: { op: "link", url: URL } });
  const pullFailed = await tool(conv, "app_run", { task: "pull" });
  expect(pullFailed).toContain("Sign in a Google account");

  const frame = await paintedView(page);
  await expect(frame.locator(".problem")).toContainText("Sign in a Google account");
  await mirador.untilFramePainted(page, page.locator(".canvas-panel:visible .canvas-frame.app iframe"));
  // Clear expired before clicking Sign in so token refresh works after re-login.
  writeFileSync(join(gcloud.folder, "expired"), "");
  await frame.locator(".problem").getByRole("button", { name: "Sign in a Google account" }).click();
  await expect(frame.locator(".task.done")).toContainText("Signed in");

  await frame.getByRole("button", { name: "Read the sheet" }).click();
  await expect(frame.locator("h2")).toHaveText("Q4 Budget");

  // Delete row 3 (Oranges) and verify red struck-through display row, then drop it.
  await tool(conv, "apply", { op: { op: "deleteRows", startRow: 3, count: 1 } });
  await expect(frame.locator("tr.row-deleted")).toHaveCount(1);
  await expect(frame.locator("tr.row-deleted del").first()).toHaveText("Oranges");

  await frame.locator(".change-card").getByRole("button", { name: "Drop" }).click();
  await expect(frame.locator("tr.row-deleted")).toHaveCount(0);
  await expect(frame.locator('[data-cell="A3"]')).toHaveText("Oranges");
});

test("user can undo the last send when nobody changed those cells since", async ({ page }) => {
  const conv = await startWithTheAgent(page);

  await tool(conv, "app_open", { app: "google-sheets", file: "undo.gsheet" });
  await tool(conv, "apply", { op: { op: "link", url: URL } });
  await tool(conv, "app_run", { task: "pull" });

  await tool(conv, "apply", { op: { op: "set", cell: "B2", value: 99 } });
  await tool(conv, "apply", { op: { op: "note", cell: "B4", note: "Updated note" } });

  const frame = await paintedView(page);
  await frame.getByRole("button", { name: "Approve all" }).click();
  await frame.getByRole("button", { name: /Send to Google Sheets \(2\)/ }).click();
  await expect(frame.locator(".task.done")).toContainText("Sent 2 changes");

  // Update fake server state to reflect the sent values before clicking Undo last send.
  google.spreadsheet.sheets![0]!.data![0]!.rowData![1]!.values![1]!.userEnteredValue = { numberValue: 99 };
  google.spreadsheet.sheets![0]!.data![0]!.rowData![1]!.values![1]!.formattedValue = "$99.00";
  google.spreadsheet.sheets![0]!.data![0]!.rowData![3]!.values![1]!.note = "Updated note";

  const undoBtn = frame.getByRole("button", { name: "Undo last send" });
  await expect(undoBtn).toBeVisible();
  await undoBtn.click();

  await expect(frame.locator(".task.done")).toContainText("Undid the last send");
  await expect(undoBtn).toHaveCount(0);
  expect(google.batches).toHaveLength(2);
  const undoJson = JSON.stringify(google.batches[1]!.requests);
  expect(undoJson).toContain('"numberValue":10.5');
  expect(undoJson).toContain('"note":"Auto-summed"');
});

test.describe("phone / narrow layout", () => {
  test.use({ hasTouch: true, viewport: { width: 1000, height: 900 } });

  test("narrow phone layout uses edge-to-edge grid, slim bottom bar, and foldable To send sheet", async ({ page }) => {
    const conv = await startWithTheAgent(page);

    await tool(conv, "app_open", { app: "google-sheets", file: "phone.gsheet" });
    await tool(conv, "apply", { op: { op: "link", url: URL } });
    await tool(conv, "app_run", { task: "pull" });
    await tool(conv, "apply", { op: { op: "set", cell: "B2", value: 42 } });

    const frame = await paintedView(page);
    await expect(frame.locator("h2")).toHaveText("Q4 Budget");

    // Starts folded as a slim bottom bar with counts and Send button.
    await expect(frame.locator(".sidebar.narrow.folded .slim-bar")).toBeVisible();
    await expect(frame.locator(".slim-count")).toContainText("To send");
    await expect(frame.locator(".slim-count .count-badge")).toHaveText("1");
    await expect(frame.locator(".slim-bar").getByRole("button", { name: "Send", exact: true })).toBeDisabled();

    // Tapping the count opens the To send list as a bottom sheet.
    await frame.locator(".slim-count").tap();
    await expect(frame.locator(".sidebar.narrow.sheet-open")).toBeVisible();
    await frame.locator(".change-card").getByRole("button", { name: "Approve" }).tap();

    // Tapping the handle folds the sheet back down, and the slim bar now shows Send (1).
    await frame.getByRole("button", { name: "Fold To send sheet" }).tap();
    await expect(frame.locator(".sidebar.narrow.folded .slim-bar")).toBeVisible();
    await expect(frame.locator(".slim-bar").getByRole("button", { name: "Send (1)" })).toBeEnabled();
  });
});

test("cell-pinned comments: read, reply, resolve, add new comment, approve and send", async ({ page }) => {
  google.spreadsheet.sheets![0]!.commentAnchors = [
    {
      anchorId: "anc-b2",
      range: { sheetId: 42, startRowIndex: 1, endRowIndex: 2, startColumnIndex: 1, endColumnIndex: 2 },
    },
  ];
  google.spreadsheet.comments = [
    {
      commentId: "doco.c1",
      anchorId: "anc-b2",
      status: "OPEN",
      headPost: { postId: "doco.c1", content: "Is $10.50 final?", author: { displayName: "Ben" } },
      replies: [],
    },
  ];

  const conv = await startWithTheAgent(page);
  await tool(conv, "app_open", { app: "google-sheets", file: "comments.gsheet" });
  await tool(conv, "apply", { op: { op: "link", url: URL } });
  await tool(conv, "app_run", { task: "pull" });

  const frame = await paintedView(page);
  await expect(frame.locator('[data-cell="B2"] .comment-corner')).toBeVisible();

  // Open Comments tab, reply to Ben's thread, and resolve it.
  await frame.getByRole("tab", { name: /^Comments/ }).click();
  await expect(frame.locator('[data-comment-id="doco.c1"]')).toContainText("Is $10.50 final?");
  await frame.getByLabel("Reply to B2").fill("Yes, confirmed");
  await frame.locator('[data-comment-id="doco.c1"]').getByRole("button", { name: "Reply" }).click();
  await frame.locator('[data-comment-id="doco.c1"]').getByRole("button", { name: "Resolve" }).click();

  // Agent proposes a new cell-pinned comment on B4.
  await tool(conv, "apply", { op: { op: "comment", cell: "B4", content: "Check total formula" } });

  // Switch back to To send, approve all, and send.
  await frame.getByRole("tab", { name: /^To send/ }).click();
  await expect(frame.locator(".change-card")).toHaveCount(3);
  await frame.getByRole("button", { name: "Approve all" }).click();
  await frame.getByRole("button", { name: /Send to Google Sheets \(3\)/ }).click();
  await expect(frame.locator(".task.done")).toContainText("Sent 3 changes");

  expect(google.batches).toHaveLength(1);
  const sentJson = JSON.stringify(google.batches[0]!.requests);
  expect(sentJson).toContain('"addCommentReply":{"commentId":"doco.c1","post":{"content":"Yes, confirmed"}}');
  expect(sentJson).toContain('"addCommentReply":{"commentId":"doco.c1","post":{"commentAction":"RESOLVE"}}');
  expect(sentJson).toContain('"insertComment":{"content":"Check total formula","coordinate":{"sheetId":42,"rowIndex":3,"columnIndex":1}}');
});

test("local .xlsx workbook opens via documentFor, edits, saves to disk, and undoes last save", async ({ page }) => {
  const xlsxPath = join(host.projectDir, "local-budget.xlsx");
  const runBun = (script: string) =>
    execFileSync("bun", ["-e", script, xlsxPath], { cwd: pluginDir, encoding: "utf8" }).trim();

  runBun(`
    import ExcelJS from "exceljs";
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Budget");
    ws.addRow(["Item", "Amount"]);
    ws.addRow(["Apples", 10.5]);
    ws.addRow(["Total", { formula: "SUM(B2:B2)", result: 10.5 }]);
    await wb.xlsx.writeFile(process.argv[1]);
  `);

  const conv = await startWithTheAgent(page);
  await tool(conv, "app_open", { app: "google-sheets", file: "local-budget.xlsx" });
  await tool(conv, "app_run", { task: "pull" });

  const frame = await paintedView(page);
  await expect(frame.locator("h2")).toHaveText("local-budget.xlsx");
  await expect(frame.locator('[data-cell="A2"]')).toHaveText("Apples");

  // Agent proposes a value edit and note on the local .xlsx workbook.
  await tool(conv, "apply", { op: { op: "set", cell: "B2", value: 25 } });
  await tool(conv, "apply", { op: { op: "note", cell: "B2", note: "Updated locally" } });

  await frame.getByRole("button", { name: "Approve all" }).click();
  await frame.getByRole("button", { name: /Save to \.xlsx \(2\)/ }).click();
  await expect(frame.locator(".task.done")).toContainText("Saved 2 changes to local-budget.xlsx");

  // Verify the file on disk was actually updated.
  const saved = JSON.parse(
    runBun(`
      import ExcelJS from "exceljs";
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.readFile(process.argv[1]);
      const cell = wb.getWorksheet("Budget").getRow(2).getCell(2);
      console.log(JSON.stringify({ value: cell.value, note: cell.note }));
    `),
  );
  expect(saved).toEqual({ value: 25, note: "Updated locally" });

  // Undo last save restores original 10.5 on disk!
  await frame.getByRole("button", { name: "Undo last save" }).click();
  await expect(frame.locator(".task.done")).toContainText("Undid the last send");
  const restored = JSON.parse(
    runBun(`
      import ExcelJS from "exceljs";
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.readFile(process.argv[1]);
      const cell = wb.getWorksheet("Budget").getRow(2).getCell(2);
      console.log(JSON.stringify({ value: cell.value }));
    `),
  );
  expect(restored.value).toBe(10.5);
});

test("multi-cell drag selection formats a range, asks the agent, and inserts a column", async ({ page }) => {
  const conv = await startWithTheAgent(page);
  await tool(conv, "app_open", { app: "google-sheets", file: "drag-cols.gsheet" });
  await tool(conv, "apply", { op: { op: "link", url: URL } });
  await tool(conv, "app_run", { task: "pull" });

  const frame = await paintedView(page);
  await expect(frame.locator('[data-cell="A2"]')).toHaveText("Apples");
  await mirador.untilFramePainted(page, page.locator(".canvas-panel:visible .canvas-frame.app iframe"));

  // Drag-select A2:B3 with real mouse movement -> badge displays A2:B3.
  const a2Box = (await frame.locator('[data-cell="A2"]').boundingBox())!;
  const b3Box = (await frame.locator('[data-cell="B3"]').boundingBox())!;
  await page.mouse.move(a2Box.x + a2Box.width / 2, a2Box.y + a2Box.height / 2);
  await page.mouse.down();
  await page.mouse.move(b3Box.x + b3Box.width / 2, b3Box.y + b3Box.height / 2, { steps: 4 });
  await page.mouse.up();
  await expect(frame.getByTestId("selected-cell")).toHaveText("A2:B3");

  // Formatting toolbar applies Bold to the full A2:B3 selection.
  await frame.getByRole("button", { name: "Bold" }).click();
  await expect(frame.locator(".change-card")).toContainText("Format A2:B3: bold");

  // Ask agent sends the selected range and cell values to the conversation's agent.
  await frame.getByRole("button", { name: "Ask agent" }).click();
  await frame.getByLabel(/Ask the agent about A2:B3/).fill("Check these fruit prices");
  await frame.getByRole("button", { name: "Send to agent" }).click();
  await expect.poll(() => readFileSync(join(host.root, "prompts"), "utf8")).toContain("regarding A2:B3");
  const sentPrompt = readFileSync(join(host.root, "prompts"), "utf8");
  expect(sentPrompt).toContain('"Apples"');
  expect(sentPrompt).toContain("Check these fruit prices");

  // Insert column at A via toolbar button: A2:B3 format re-anchors cleanly to B2:C3!
  await frame.locator('[data-cell="A1"]').click();
  await frame.getByRole("button", { name: "+ Col" }).click();
  await expect(frame.locator("th[data-inserted-col-by]")).toHaveText("+A");
  await expect(frame.locator(".change-card").first()).toContainText("Format B2:C3: bold");
  await expect(frame.locator(".change-card")).toHaveCount(2);

  await frame.getByRole("button", { name: /Send to Google Sheets \(2\)/ }).click();
  await expect(frame.locator(".task.done")).toContainText("Sent 2 changes");
  expect(google.batches).toHaveLength(1);
  const sentJson = JSON.stringify(google.batches[0]!.requests);
  expect(sentJson).toContain('"dimension":"COLUMNS"');
});

test("renders merged headers across frozen panes, column widths, wrapping, conditional colours, dropdowns, and bottom tab bar", async ({ page }) => {
  const sheet = google.spreadsheet.sheets![0]!;
  sheet.properties.gridProperties = { rowCount: 100, columnCount: 30, frozenRowCount: 1, frozenColumnCount: 2 };
  sheet.merges = [{ sheetId: 42, startRowIndex: 0, endRowIndex: 1, startColumnIndex: 0, endColumnIndex: 4 }];
  sheet.data![0]!.columnMetadata = [{ pixelSize: 70 }, { pixelSize: 160 }, { pixelSize: 220 }, { pixelSize: 260 }];
  sheet.data![0]!.rowData![0]!.values![0]!.effectiveFormat = {
    backgroundColorStyle: { rgbColor: { red: 0.11, green: 0.16, blue: 0.29 } },
    textFormat: { bold: true, foregroundColorStyle: { rgbColor: { red: 1, green: 1, blue: 1 } } },
  };
  sheet.data![0]!.rowData![1]!.values![0]!.effectiveFormat = {
    backgroundColorStyle: { rgbColor: { red: 0.85, green: 0.92, blue: 0.83 } },
    textFormat: { foregroundColorStyle: { rgbColor: { red: 0.07, green: 0.45, blue: 0.2 } } },
    wrapStrategy: "WRAP",
  };
  sheet.data![0]!.rowData![1]!.values![0]!.dataValidation = { condition: { type: "ONE_OF_LIST" } };
  google.spreadsheet.sheets!.push({
    properties: { sheetId: 99, title: "Summary", gridProperties: { rowCount: 50, columnCount: 10 } },
    data: [],
  });

  const conv = await startWithTheAgent(page);
  await tool(conv, "app_open", { app: "google-sheets", file: "fidelity.gsheet" });
  await tool(conv, "apply", { op: { op: "link", url: URL } });
  await tool(conv, "app_run", { task: "pull" });

  const frame = await paintedView(page);
  // Merged A1:D1 splits across the 2-col freeze boundary: A1 (colspan=2, sticky) + C1 (colspan=2, inherits navy fill).
  await expect(frame.locator('[data-cell="A1"]')).toHaveAttribute("colspan", "2");
  await expect(frame.locator('[data-cell="A1"]')).toHaveClass(/frozen-corner-cell/);
  await expect(frame.locator('[data-cell="B1"]')).toHaveCount(0);
  await expect(frame.locator('[data-cell="C1"]')).toHaveAttribute("colspan", "2");
  await expect(frame.locator('[data-cell="D1"]')).toHaveCount(0);

  // Wrapped cell with dropdown indicator and effectiveFormat colour.
  await expect(frame.locator('[data-cell="A2"]')).toHaveClass(/cell-wrap/);
  await expect(frame.locator('[data-cell="A2"] .dropdown-arrow')).toBeVisible();

  // Bottom tab bar shows both tabs and dismiss button hides the status banner.
  await expect(frame.locator('[data-sheet-tab="Budget"]')).toHaveAttribute("aria-selected", "true");
  await expect(frame.locator('[data-sheet-tab="Summary"]')).toBeVisible();
  await mirador.untilFramePainted(page, page.locator(".canvas-panel:visible .canvas-frame.app iframe"));
  await frame.getByRole("button", { name: "Dismiss status" }).click();
  await expect(frame.locator(".task.done")).toHaveCount(0);
});

test("clicking a change in To send scrolls it into view, skips fake (cleared) on empty cells, and Whole sheet reloads full tab", async ({ page }) => {
  const conv = await startWithTheAgent(page);
  await tool(conv, "app_open", { app: "google-sheets", file: "scroll-jump.gsheet" });
  await tool(conv, "apply", { op: { op: "link", url: URL } });
  await tool(conv, "app_run", { task: "pull" });

  // Propose a far-off change (M60) and a sparse multi-cell set (Z2:Z4) with empty unchanged rows.
  await tool(conv, "apply", {
    op: { op: "set", cell: "M60", value: "RELATED DOCUMENTATION — long proposed review text that should wrap cleanly" },
  });
  await tool(conv, "apply", {
    op: { op: "set", range: "Z2:Z4", values: [[""], ["VERY SIMILAR — review on Z3"], [""]] },
  });

  const frame = await paintedView(page);
  await expect(frame.locator(".change-card")).toHaveCount(2);

  // Unchanged empty cells Z2 and Z4 must NOT show "(cleared)".
  await expect(frame.locator('[data-cell="Z2"] .diff-cleared')).toHaveCount(0);
  await expect(frame.locator('[data-cell="Z4"] .diff-cleared')).toHaveCount(0);
  await expect(frame.locator('[data-cell="Z3"] ins.diff-new')).toContainText("VERY SIMILAR");

  // Clicking c1 (Set M60) scrolls .table-wrap down and right so M60 is visible and highlighted!
  const thumbAt = async () => (await frame.locator(".h-thumb").boundingBox())!.x;
  const thumbAtTheStart = await thumbAt();
  await frame.locator('[data-change-id="c1"]').click();
  await expect.poll(thumbAt, { message: "the scrollbar follows the grid" }).toBeGreaterThan(thumbAtTheStart + 50);
  const scrollPos = await frame.locator(".table-wrap").evaluate((el) => ({ top: el.scrollTop, left: el.scrollLeft }));
  expect(scrollPos.top).toBeGreaterThan(200);
  expect(scrollPos.left).toBeGreaterThan(200);
  await expect(frame.locator('[data-cell="M60"]')).toHaveClass(/highlighted/);
  await expect(frame.locator('[data-cell="M60"]')).toHaveClass(/cell-wrap/);

  // Dragging the custom horizontal and vertical scrollbar sliders moves scrollLeft and scrollTop smoothly.
  const hThumb = (await frame.locator(".h-thumb").boundingBox())!;
  await page.mouse.move(hThumb.x + hThumb.width / 2, hThumb.y + hThumb.height / 2);
  await page.mouse.down();
  await page.mouse.move(hThumb.x + hThumb.width / 2 + 120, hThumb.y + hThumb.height / 2, { steps: 4 });
  await page.mouse.up();
  const afterHDrag = await frame.locator(".table-wrap").evaluate((el) => el.scrollLeft);
  expect(afterHDrag).toBeGreaterThan(scrollPos.left + 50);

  const vThumb = (await frame.locator(".v-thumb").boundingBox())!;
  await page.mouse.move(vThumb.x + vThumb.width / 2, vThumb.y + vThumb.height / 2);
  await page.mouse.down();
  await page.mouse.move(vThumb.x + vThumb.width / 2, vThumb.y + vThumb.height / 2 - 120, { steps: 4 });
  await page.mouse.up();
  const afterVDrag = await frame.locator(".table-wrap").evaluate((el) => el.scrollTop);
  expect(afterVDrag).toBeLessThan(scrollPos.top - 50);

  // Even after narrowing window to Z2:Z4 and pulling, A2 stays visible and Whole sheet button resets range.
  await tool(conv, "apply", { op: { op: "window", range: "Z2:Z4" } });
  await tool(conv, "app_run", { task: "pull" });
  await expect(frame.locator('[data-cell="A2"]')).toHaveText("Apples");
  await frame.getByRole("button", { name: "Whole sheet" }).click();
  await expect(frame.getByLabel("Window range")).toHaveValue("A1:Z100");
});

test("switching tabs via bottom tab bar or cross-tab change card loads the target tab, and Send pushes across multiple tabs", async ({ page }) => {
  google.spreadsheet.sheets!.push({
    properties: { sheetId: 99, title: "Summary", gridProperties: { rowCount: 50, columnCount: 10 } },
    data: [
      {
        startRow: 0,
        startColumn: 0,
        rowData: [
          { values: [{ userEnteredValue: { stringValue: "Q4 Summary" }, formattedValue: "Q4 Summary" }] },
          { values: [{ userEnteredValue: { stringValue: "Status" }, formattedValue: "Status" }] },
        ],
      },
    ],
  });

  const conv = await startWithTheAgent(page);
  await tool(conv, "app_open", { app: "google-sheets", file: "multi-tab.gsheet" });
  await tool(conv, "apply", { op: { op: "link", url: URL } });
  await tool(conv, "app_run", { task: "pull" });

  // Propose c1 on Budget (B2).
  await tool(conv, "apply", { op: { op: "set", cell: "B2", value: 99 } });

  const frame = await paintedView(page);
  await expect(frame.locator('[data-cell="A2"]')).toHaveText("Apples");

  // Click Summary in the bottom tab bar -> actually switches to Summary with 1 GET (cached metadata + token)!
  const getsBeforeSummary = google.gets;
  await frame.locator('[data-sheet-tab="Summary"]').click();
  await expect(frame.locator('[data-sheet-tab="Summary"]')).toHaveAttribute("aria-selected", "true");
  await expect(frame.locator('[data-cell="A1"]')).toHaveText("Q4 Summary");
  expect(google.gets - getsBeforeSummary).toBe(1);

  // Propose c2 on Summary (B1).
  await tool(conv, "apply", { op: { op: "set", cell: "B1", value: "Green" } });

  // Clicking c1 (on Budget, while viewing Summary) switches back to Budget from cache (0 HTTP GETs!) and highlights B2!
  const getsBeforeReturn = google.gets;
  await expect(frame.locator('[data-change-id="c1"] .tab-chip')).toHaveText("Budget");
  await frame.locator('[data-change-id="c1"]').click();
  await expect(frame.locator('[data-sheet-tab="Budget"]')).toHaveAttribute("aria-selected", "true");
  await expect(frame.locator('[data-cell="A2"]')).toHaveText("Apples");
  await expect(frame.locator('[data-cell="B2"]')).toHaveClass(/highlighted/);
  expect(google.gets).toBe(getsBeforeReturn);

  // Explicit "Read again" still fetches fresh data from Google Sheets.
  await frame.getByRole("button", { name: "Read again" }).click();
  await expect(frame.locator(".task.done")).toContainText("Read");
  expect(google.gets).toBeGreaterThan(getsBeforeReturn);

  // Approve both cross-tab changes and Send -> one batchUpdate sends BOTH sheetId 42 (Budget) and sheetId 99 (Summary)!
  await frame.getByRole("button", { name: "Approve all" }).click();
  await frame.getByRole("button", { name: /Send to Google Sheets \(2\)/ }).click();
  await expect(frame.locator(".task.done")).toContainText("Sent 2 changes");
  expect(google.batches).toHaveLength(1);
  const batchJson = JSON.stringify(google.batches[0]!.requests);
  expect(batchJson).toContain('"sheetId":42');
  expect(batchJson).toContain('"sheetId":99');
  expect(batchJson).toContain('"stringValue":"Green"');
});

test("the agent reads a range far down a big sheet, the grid draws only that, and clicking a change loads the rows around it", async ({ page }) => {
  const budget = google.spreadsheet.sheets![0]!;
  budget.properties.gridProperties = { rowCount: 200_000, columnCount: 26 };
  const rows = budget.data![0]!.rowData!;
  while (rows.length < 5000) rows.push({ values: [] });
  rows.push({ values: [{ userEnteredValue: { stringValue: "far down" }, formattedValue: "far down" }] });

  const conv = await startWithTheAgent(page);
  await tool(conv, "app_open", { app: "google-sheets", file: "far-range.gsheet" });
  await tool(conv, "apply", { op: { op: "link", url: URL } });
  await tool(conv, "app_run", { task: "pull" });
  await tool(conv, "apply", { op: { op: "set", cell: "B2", value: 99 } });
  const unread = await tool(conv, "app_state", { part: "A5001:B5001" });
  expect(unread).toContain("(nothing read here)");
  expect(await tool(conv, "app_state", { part: "A2:B2" })).toContain('Row 2: A2: "Apples" | B2: 99 (99)');

  await tool(conv, "apply", { op: { op: "window", range: "A5000:Z5100" } });
  await tool(conv, "app_run", { task: "pull" });
  expect(await tool(conv, "app_state", { part: "A5001:B5001" })).toContain('A5001: "far down"');
  await tool(conv, "apply", { op: { op: "set", cell: "A5001", value: "changed far down" } });

  const frame = await paintedView(page);
  await expect(frame.locator('[data-cell="A5001"] ins.diff-new')).toHaveText("changed far down");
  await expect(frame.getByText("Only A5000:Z5100 was loaded from Google Sheets.")).toBeVisible();
  await expect(frame.locator('[data-cell="A2"]')).toHaveCount(0);
  expect(await frame.locator("tr[data-row]").count()).toBeLessThan(200);

  await frame.locator('[data-change-id="c1"]').click();
  await expect(frame.locator('[data-cell="B2"]')).toHaveClass(/highlighted/);
  await expect(frame.locator('[data-cell="B2"] del.diff-old')).toHaveText("10.5");
  await expect(frame.getByLabel("Window range")).toHaveValue("A1:Z500");

  await frame.locator('[data-change-id="c2"]').click();
  await expect(frame.locator('[data-cell="A5001"]')).toHaveClass(/highlighted/);
  await expect(frame.locator('[data-cell="A5001"]')).toBeInViewport();
  await expect(frame.getByLabel("Window range")).toHaveValue("A4901:Z5400");
});
