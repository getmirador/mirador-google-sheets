# Google Sheets for Mirador

A Mirador app plugin (plugin API 28) for editing Google Sheets with your agent. The sheet opens in a canvas tab as a spreadsheet grid. Your agent proposes changes, you edit cells directly and approve each change, and only you send approved changes to Google Sheets.

## What it does

- **Open a sheet:** create or open a `.gsheet` link file (add `*.gsheet` to your repo's `.gitignore` so cached snapshots stay out of git), link a Google Sheets URL and window (tab and A1 range), and run `pull`.
- **Shared Google sign-in:** reuses `~/.mirador/google-docs/gcloud` (`gcloud auth login --enable-gdrive-access`), so one sign-in works for both Google Docs and Google Sheets. When a sign-in lapses, click **Sign in a Google account** directly in the Sheets view.
- **Big sheets:** what the agent reads of the sheet stays under 16 KB, and says where to read on. On a Mirador with plugin API 43 the agent asks for the cells it needs with `app_state({ "part": "A213:Z400" })`, and long lists with the parts `"changes"` and `"comments"`; on an older one it moves its window.
- **Propose changes:** the agent (or you) can `set` a cell or 2D range (values and formulas), `clear` cells, add or remove a cell `note`, `format` cells (bold, italic, number format, fill colour), and `insertRows` / `deleteRows` / `insertCols` / `deleteCols` (pending changes below or to the right re-anchor automatically).
- **Edit, select & ask in place:** double-click or start typing in any cell to edit directly; drag-select (or Shift+click / Shift+arrow) a range to format or clear multiple cells at once, or press **Ask agent** to send the selected range and its cell values to the conversation's agent.
- **Approve & send safely:** Sheets has no suggestion mode, so every pending change remembers the old content of its cells. When you press **Send to Google Sheets**, the plugin re-reads the sheet first, keeps any change whose cells changed meanwhile pending with a conflict note (approve it again to send it anyway), and sends the rest in one `spreadsheets.batchUpdate` (row inserts/deletes first, then `updateCells` with typed `ExtendedValue` so numbers aren't misparsed on non-US sheet locales).
- **Undo last send:** after sending, press **Undo last send** to restore the previous values, notes, formats, and rows if nobody has changed those cells since. An undo that moves rows or columns waits until no other change is pending on that tab.
- **Cell-pinned comments:** reads native Google Sheets v4 comment threads (`commentsViewMode=COMMENTS_VIEW_MODE_INCLUDED`), shows amber comment indicators on pinned cells and a **Comments** tab in the sidebar, and lets you or the agent propose new cell-pinned comments (`insertComment`), replies, and resolve/reopen actions (`addCommentReply`).
- **Local `.xlsx` workbooks:** open any `.xlsx` file directly (`app_open` creates a sidecar `.gsheet` file beside it) to read, propose edits, approve, save back to `.xlsx` with conflict checks, and undo the last save — no Google sign-in needed.
- **Desktop and phone layouts:** on wide panels the grid sits beside the **To send** sidebar; on narrow panels and phones the grid goes edge to edge with a slim bottom bar (counts and **Send**) that opens **To send** as a foldable sheet.

## Development

```bash
bun install
bun run typecheck
bun run test
bun run build
scripts/e2e.sh
```

`GOOGLE_SHEETS_API_URL`, `GOOGLE_SHEETS_GCLOUD`, and `GOOGLE_SHEETS_GCLOUD_CONFIG` override the Sheets API base URL, `gcloud` executable, and `gcloud` config directory for tests.
