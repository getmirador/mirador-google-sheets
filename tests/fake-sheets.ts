import { chmodSync, mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { type GridRect, parseA1Range } from "../shared/a1.ts";
import type { GoogleSheetData, GoogleSpreadsheetResponse } from "../shared/convert.ts";

export interface FakeSheets {
  url: string;
  batches: { requests: unknown[] }[];
  tokens: string[];
  requests: { method: string; pathname: string; search: string }[];
  readers: Set<string>;
  spreadsheet: GoogleSpreadsheetResponse;
  readsLeft: number | null;
  /** When set, the next request bearing this token gets HTTP 401 once (simulating an expired cached token). */
  expireNextToken: string | null;
  stop(): void;
}

/** The cells of a sheet that lie in the asked range, as the real API answers. */
export function cropped(sheet: GoogleSheetData, range: GridRect): GoogleSheetData {
  return {
    ...sheet,
    data: (sheet.data ?? []).map((grid) => ({
      ...grid,
      startRow: range.startRow,
      startColumn: range.startCol,
      rowData: (grid.rowData ?? []).slice(range.startRow, range.endRow).map((row) => ({ ...row, values: row.values?.slice(range.startCol, range.endCol) })),
    })),
  };
}

/** A fake Google Sheets v4 server serving one spreadsheet to accounts in `readers`, recording every batchUpdate. */
export function fakeSheets(spreadsheet: GoogleSpreadsheetResponse, readers: string[]): FakeSheets {
  const fake: FakeSheets = {
    url: "",
    batches: [],
    tokens: [],
    requests: [],
    readers: new Set(readers),
    spreadsheet,
    readsLeft: null,
    expireNextToken: null,
    stop: () => server.stop(true),
  };

  const server = Bun.serve({
    port: 0,
    async fetch(request) {
      const token = request.headers.get("authorization")?.replace(/^Bearer /, "") ?? "";
      fake.tokens.push(token);
      const url = new URL(request.url);
      fake.requests.push({ method: request.method, pathname: url.pathname, search: url.search });
      if (fake.expireNextToken && token === fake.expireNextToken) {
        fake.expireNextToken = null;
        return Response.json({ error: { message: "Request had invalid authentication credentials." } }, { status: 401 });
      }
      const account = token.replace(/^token-for-/, "");
      if (!fake.readers.has(account)) {
        return Response.json({ error: { message: "The caller does not have permission" } }, { status: 403 });
      }
      if (request.method === "GET" && url.pathname.startsWith("/v4/spreadsheets/")) {
        if (fake.readsLeft !== null && fake.readsLeft-- <= 0) {
          return Response.json({ error: { message: "Backend Error" } }, { status: 500 });
        }
        const ranges = url.searchParams.get("ranges");
        if (ranges && fake.spreadsheet.sheets) {
          const [range, quotedTab] = ranges.split("!").reverse();
          const tab = quotedTab?.replace(/^'|'$/g, "").replace(/''/g, "'");
          const match = fake.spreadsheet.sheets.find((s) => tab === undefined || s.properties.title === tab);
          if (match) return Response.json({ ...fake.spreadsheet, sheets: [cropped(match, parseA1Range(range!))] });
        }
        return Response.json(fake.spreadsheet);
      }
      if (request.method === "POST" && url.pathname.endsWith(":batchUpdate")) {
        const body = (await request.json()) as { requests: unknown[] };
        fake.batches.push(body);
        return Response.json({ spreadsheetId: fake.spreadsheet.spreadsheetId, replies: [] });
      }
      return new Response("not found", { status: 404 });
    },
  });

  fake.url = `http://127.0.0.1:${server.port}`;
  return fake;
}

/** Fake gcloud CLI supporting auth list, print-access-token, expired accounts, and auth login. */
export function fakeGcloud(accounts: string[]) {
  const folder = mkdtempSync(join(tmpdir(), "fake-gcloud-sheets-"));
  writeFileSync(join(folder, "accounts"), accounts.map((a) => `${a}\n`).join(""));
  writeFileSync(join(folder, "expired"), "");
  writeFileSync(join(folder, "next-sign-in"), "");
  writeFileSync(join(folder, "calls.log"), "");
  const program = join(folder, "gcloud");
  writeFileSync(
    program,
    `#!/bin/sh
dir='${folder}'
echo "$*" >> "$dir/calls.log"
case "$1 $2" in
  "auth list") cat "$dir/accounts" ;;
  "auth print-access-token")
    if grep -qx "$3" "$dir/expired"; then echo "ERROR: (gcloud.auth.print-access-token) Reauthentication failed. cannot prompt during non-interactive execution." >&2; exit 1; fi
    if ! grep -qx "$3" "$dir/accounts"; then echo "ERROR: no credentials for $3" >&2; exit 1; fi
    echo "token-for-$3" ;;
  "auth login") cat "$dir/next-sign-in" >> "$dir/accounts" ;;
  *) echo "unexpected: $*" >&2; exit 2 ;;
esac
`,
  );
  chmodSync(program, 0o755);
  return { folder, program };
}
