import { statSync } from "node:fs";
import type { AppTask, AppTaskContext } from "../mirador/api.ts";
import { cellCount, formatQualifiedRange, formatRect, parseA1Range, rectAround, rectContains, type GridRect } from "../shared/a1.ts";
import { snapshotOf, type GoogleSpreadsheetResponse } from "../shared/convert.ts";
import type { GoogleSheet, LastSend, Snapshot } from "../shared/document.ts";
import { wholeRangeForTab } from "../shared/ranges.ts";
import { planPush, planUndoSend, unreadTargets, unreadUndoTargets, type PushPlan } from "../shared/push.ts";
import type { TabShift } from "../shared/shift.ts";
import { SIGN_IN } from "../shared/sign-in.ts";
import {
  batchUpdate,
  clearAuthCache,
  getMetadata,
  getSpreadsheetRange,
  GoogleError,
  invalidateToken,
  signedInAccounts,
  signIn,
  SignInNeeded,
  tokenFor,
} from "./google.ts";
import { applyBatchToXlsx, readXlsxSnapshot } from "./xlsx.ts";

const NOBODY_SIGNED_IN = `No Google account is signed in yet: sign in with ${SIGN_IN} in the view.`;
const META_TTL_MS = 5 * 60 * 1000;

const metadataCache = new Map<string, { meta: GoogleSpreadsheetResponse; at: number }>();
const tabSnapshotCache = new Map<string, { snapshot: Snapshot; mtimeMs?: number }>();

const apiBaseKey = () => process.env.GOOGLE_SHEETS_API_URL ?? "https://sheets.googleapis.com";
const googleTabPrefix = (spreadsheetId: string) => `g:${apiBaseKey()}\0${spreadsheetId}\0`;
const googleTabKey = (spreadsheetId: string, tab: string) => `${googleTabPrefix(spreadsheetId)}${tab}`;
const localTabPrefix = (absPath: string) => `l:${absPath}\0`;
const localTabKey = (absPath: string, tab: string) => `${localTabPrefix(absPath)}${tab}`;

function clearTabsWithPrefix(prefix: string) {
  for (const key of tabSnapshotCache.keys()) {
    if (key.startsWith(prefix)) tabSnapshotCache.delete(key);
  }
}

export function clearTaskCaches() {
  clearAuthCache();
  metadataCache.clear();
  tabSnapshotCache.clear();
}

function fileMtimeMs(absPath: string): number | undefined {
  try {
    return statSync(absPath).mtimeMs;
  } catch {
    return undefined;
  }
}

async function read(
  document: GoogleSheet,
  signal: AbortSignal,
  tabOverride?: string | null,
  rangeOverride?: string,
  useCache = false,
  keepForTab = true,
): Promise<{ snapshot: Snapshot; token: string }> {
  if (!document.spreadsheetId) {
    throw new Error('No sheet is linked yet: apply { "op": "link", "url": "<the sheet\'s address>" } first.');
  }
  const accounts = await signedInAccounts(!useCache);
  if (!accounts.length) throw new SignInNeeded(NOBODY_SIGNED_IN);
  const last = document.snapshot?.account;
  const ordered = last && accounts.includes(last) ? [last, ...accounts.filter((a) => a !== last)] : accounts;
  const refusals: string[] = [];
  const targetTab = tabOverride !== undefined ? tabOverride : document.window.tab;
  const targetRange = rangeOverride ?? document.window.range;
  const qualifiedRange = formatQualifiedRange(targetTab, targetRange);
  const metaKey = `${apiBaseKey()}\0${document.spreadsheetId}`;

  const fetchWithToken = async (token: string) => {
    const cachedMeta = metadataCache.get(metaKey);
    const metaFresh = useCache && cachedMeta && Date.now() - cachedMeta.at < META_TTL_MS ? cachedMeta.meta : null;
    if (metaFresh) {
      const grid = await getSpreadsheetRange(token, document.spreadsheetId!, qualifiedRange, signal);
      return { meta: metaFresh, grid };
    }
    const [meta, grid] = await Promise.all([
      getMetadata(token, document.spreadsheetId!, signal),
      getSpreadsheetRange(token, document.spreadsheetId!, qualifiedRange, signal),
    ]);
    metadataCache.set(metaKey, { meta, at: Date.now() });
    return { meta, grid };
  };

  for (const account of ordered) {
    let token: string;
    try {
      token = await tokenFor(account, !useCache);
    } catch (error) {
      refusals.push((error as Error).message);
      continue;
    }
    try {
      const { meta, grid } = await fetchWithToken(token);
      const snapshot = snapshotOf(grid, meta, targetRange, account, Date.now());
      if (keepForTab) tabSnapshotCache.set(googleTabKey(document.spreadsheetId, snapshot.tab), { snapshot });
      return { snapshot, token };
    } catch (error) {
      if (error instanceof GoogleError && error.status === 401) {
        // Cached access token may have expired early; refresh once before trying the next account.
        invalidateToken(account);
        try {
          token = await tokenFor(account, true);
        } catch (refreshError) {
          refusals.push((refreshError as Error).message);
          continue;
        }
        try {
          const { meta, grid } = await fetchWithToken(token);
          const snapshot = snapshotOf(grid, meta, targetRange, account, Date.now());
          if (keepForTab) tabSnapshotCache.set(googleTabKey(document.spreadsheetId, snapshot.tab), { snapshot });
          return { snapshot, token };
        } catch (retryError) {
          if (!(retryError instanceof GoogleError) || ![401, 403, 404].includes(retryError.status)) throw retryError;
          refusals.push(`${account} can't open it (${retryError.status}).`);
          continue;
        }
      }
      if (!(error instanceof GoogleError) || ![401, 403, 404].includes(error.status)) throw error;
      refusals.push(`${account} can't open it (${error.status}).`);
    }
  }
  throw new SignInNeeded(
    `None of the signed-in accounts could read ${document.url ?? document.spreadsheetId}: ${refusals.join(" ")} Sign in an account that can open it with ${SIGN_IN}.`,
  );
}

/** Up to this many cells, a range that is asked for is read together with what is loaded, so the user's grid keeps that. */
const READ_TOGETHER_CELLS = 40_000;

function rangeKeepingLoaded({ window, snapshot }: GoogleSheet): string {
  const asked = parseA1Range(window.range);
  if (!snapshot || window.tab !== snapshot.tab || rectContains(snapshot.range, asked)) return window.range;
  const together = rectAround(snapshot.range, asked);
  return cellCount(together) <= READ_TOGETHER_CELLS ? formatRect(together) : window.range;
}

/** A tab's loaded range, or the start of the tab when another one is open. */
const loadedRangeOf = ({ snapshot }: GoogleSheet, tab: string): string =>
  snapshot?.tab === tab ? formatRect(snapshot.range) : wholeRangeForTab(snapshot?.tabs ?? [], tab);

/**
 * What was read, with cells outside its range that a check needs. Only the check sees those: kept in the document, they
 * would pass for read when the user tries again.
 */
async function withCellsOf(ranges: GridRect[], fresh: Snapshot, readRange: (range: string) => Promise<Snapshot>): Promise<Snapshot> {
  const cells = { ...fresh.cells };
  for (const range of ranges) Object.assign(cells, (await readRange(formatRect(range))).cells);
  return { ...fresh, cells };
}

export const pull: AppTask<GoogleSheet> = {
  title: "Read the sheet from Google Sheets or local .xlsx",
  async run({ document, file, apply, progress, signal }: AppTaskContext<GoogleSheet>) {
    progress(null, document.localFile ? `Reading ${document.localFile}` : "Reading the sheet");
    const range = rangeKeepingLoaded(document);
    let snapshot: Snapshot;
    if (document.localFile) {
      const abs = file(document.localFile);
      clearTabsWithPrefix(localTabPrefix(abs));
      snapshot = await readXlsxSnapshot(abs, { tab: document.window.tab, range }, Date.now());
      tabSnapshotCache.set(localTabKey(abs, snapshot.tab), { snapshot, mtimeMs: fileMtimeMs(abs) });
    } else {
      if (document.spreadsheetId) clearTabsWithPrefix(googleTabPrefix(document.spreadsheetId));
      snapshot = (await read(document, signal, undefined, range, false)).snapshot;
    }
    await apply({ op: "pulled", snapshot, window: document.window.range });
    const count = Object.keys(snapshot.cells).length;
    const commentCount = (snapshot.comments ?? []).filter((c) => c.status === "OPEN").length;
    const commentPart = commentCount > 0 ? `, ${commentCount} open comment${commentCount === 1 ? "" : "s"}` : "";
    return `Read “${snapshot.title}” (${snapshot.tab} · ${formatRect(snapshot.range)}) as ${snapshot.account}: ${count} cell${count === 1 ? "" : "s"}${commentPart}.`;
  },
};

export const switchTab: AppTask<GoogleSheet> = {
  title: "Switch to another tab",
  async run({ document, file, apply, progress, signal }: AppTaskContext<GoogleSheet>) {
    const wantedTab = document.window.tab;
    const wantedRect = parseA1Range(document.window.range);

    // Seed the cache with the outgoing tab (e.g. loaded from disk before a restart) so returning to it is instant.
    if (document.snapshot) {
      if (document.localFile) {
        const abs = file(document.localFile);
        const curKey = localTabKey(abs, document.snapshot.tab);
        const mtime = fileMtimeMs(abs);
        if (!tabSnapshotCache.has(curKey) && mtime !== undefined && mtime <= document.snapshot.pulledAt) {
          tabSnapshotCache.set(curKey, { snapshot: document.snapshot, mtimeMs: mtime });
        }
      } else if (document.spreadsheetId) {
        const curKey = googleTabKey(document.spreadsheetId, document.snapshot.tab);
        if (!tabSnapshotCache.has(curKey)) {
          tabSnapshotCache.set(curKey, { snapshot: document.snapshot });
        }
      }
    }

    if (wantedTab) {
      if (document.localFile) {
        const abs = file(document.localFile);
        const cached = tabSnapshotCache.get(localTabKey(abs, wantedTab));
        if (cached && cached.mtimeMs === fileMtimeMs(abs) && rectContains(cached.snapshot.range, wantedRect)) {
          await apply({ op: "pulled", snapshot: cached.snapshot });
          return `Switched to “${cached.snapshot.tab}”.`;
        }
      } else if (document.spreadsheetId) {
        const cached = tabSnapshotCache.get(googleTabKey(document.spreadsheetId, wantedTab));
        if (cached && rectContains(cached.snapshot.range, wantedRect)) {
          await apply({ op: "pulled", snapshot: cached.snapshot });
          return `Switched to “${cached.snapshot.tab}”.`;
        }
      }
    }

    progress(null, `Opening ${wantedTab ?? "tab"}`);
    let snapshot: Snapshot;
    if (document.localFile) {
      const abs = file(document.localFile);
      snapshot = await readXlsxSnapshot(abs, document.window, Date.now());
      tabSnapshotCache.set(localTabKey(abs, snapshot.tab), { snapshot, mtimeMs: fileMtimeMs(abs) });
    } else {
      snapshot = (await read(document, signal, undefined, undefined, true)).snapshot;
    }
    await apply({ op: "pulled", snapshot });
    return `Opened “${snapshot.tab}” (${Object.keys(snapshot.cells).length} cells).`;
  },
};

export const push: AppTask<GoogleSheet> = {
  title: "Send the approved changes to Google Sheets or save to local .xlsx",
  async run({ document, author, file, apply, progress, signal }: AppTaskContext<GoogleSheet>) {
    const dest = document.localFile ? document.localFile : "Google Sheets";
    if (author.kind !== "you") {
      throw new Error(`Only the user sends changes to ${dest}, with Send/Save in the view. Ask them to review and approve the pending changes.`);
    }
    if (!document.changes.some((c) => c.approved)) {
      throw new Error("Nothing is approved yet: approve the changes to send first.");
    }
    if (!document.snapshot) {
      throw new Error("Read the sheet before sending changes.");
    }

    progress(null, `Checking ${dest} for conflicts`);
    const activeTab = document.snapshot.tab;
    const approvedTabs = [...new Set(document.changes.filter((c) => c.approved).map((c) => c.tab))];
    const allRequests: unknown[] = [];
    const perTabXlsx: Array<{ tab: string; requests: unknown[] }> = [];
    const allSent: string[] = [];
    const allProblems: Record<string, string> = {};
    let token: string | null = null;
    let activeFresh: Snapshot | null = null;
    let lastSend: LastSend | null = null;
    const left: PushPlan["left"] = {};
    const shifts: TabShift[] = [];

    for (let i = 0; i < approvedTabs.length; i++) {
      const tabName = approvedTabs[i]!;
      const isCurrentTab = tabName === activeTab;
      const readRange = async (range: string, keepForTab = true): Promise<Snapshot> => {
        if (document.localFile) return readXlsxSnapshot(file(document.localFile), { tab: tabName, range }, Date.now(), tabName);
        const res = await read(document, signal, tabName, range, true, keepForTab);
        token = res.token;
        return res.snapshot;
      };
      const documentOn = (snapshot: Snapshot) => (isCurrentTab ? document : { ...document, snapshot });

      const fresh = await readRange(loadedRangeOf(document, tabName));
      if (isCurrentTab) activeFresh = fresh;
      const checked = await withCellsOf(unreadTargets(documentOn(fresh), fresh), fresh, (range) => readRange(range, false));

      const plan = planPush(documentOn(fresh), checked);
      allSent.push(...plan.sent);
      Object.assign(allProblems, plan.problems);
      Object.assign(left, plan.left);
      shifts.push(plan.shift);
      if (plan.requests.length > 0) {
        allRequests.push(...plan.requests);
        perTabXlsx.push({ tab: tabName, requests: plan.requests });
      }
      if (plan.lastSend && approvedTabs.length === 1) {
        lastSend = plan.lastSend;
      }
    }

    let latest = activeFresh ?? document.snapshot;
    if (allRequests.length > 0) {
      progress(null, `${document.localFile ? "Saving" : "Sending"} ${allSent.length} change${allSent.length === 1 ? "" : "s"}`);
      if (document.localFile) {
        const abs = file(document.localFile);
        for (const item of perTabXlsx) {
          await applyBatchToXlsx(abs, item.tab, item.requests);
          tabSnapshotCache.delete(localTabKey(abs, item.tab));
        }
        progress(null, `Reading updated ${document.localFile}`);
        latest = await readXlsxSnapshot(abs, { tab: activeTab, range: formatRect(document.snapshot.range) }, Date.now());
        tabSnapshotCache.set(localTabKey(abs, latest.tab), { snapshot: latest, mtimeMs: fileMtimeMs(abs) });
      } else {
        await batchUpdate(token!, document.spreadsheetId!, allRequests, signal);
        for (const tabName of approvedTabs) {
          tabSnapshotCache.delete(googleTabKey(document.spreadsheetId!, tabName));
        }
        progress(null, "Reading the updated sheet");
        try {
          ({ snapshot: latest } = await read(document, signal, activeTab, formatRect(document.snapshot.range), true));
        } catch {
          // The batchUpdate succeeded even if the follow-up read failed; keep the last known snapshot.
        }
      }
    }

    await apply({ op: "pushed", snapshot: latest, sent: allSent, problems: allProblems, lastSend, left, shifts });

    const verb = document.localFile ? "Saved" : "Sent";
    const problemCount = Object.keys(allProblems).length;
    if (allSent.length === 0 && problemCount > 0) {
      return `Nothing ${verb.toLowerCase()}: ${problemCount} change${problemCount === 1 ? "" : "s"} conflicted with newer edits in ${dest} and stayed pending.`;
    }
    if (problemCount > 0) {
      return `${verb} ${allSent.length} change${allSent.length === 1 ? "" : "s"}; ${problemCount} conflicted and stayed pending.`;
    }
    return `${verb} ${allSent.length} change${allSent.length === 1 ? "" : "s"} to ${dest}.`;
  },
};

export const undoSend: AppTask<GoogleSheet> = {
  title: "Undo the last send to Google Sheets or local .xlsx",
  async run({ document, author, file, apply, progress, signal }: AppTaskContext<GoogleSheet>) {
    const dest = document.localFile ? document.localFile : "Google Sheets";
    if (author.kind !== "you") {
      throw new Error(`Only the user can undo the last send to ${dest}.`);
    }
    const lastSend = document.lastSend;
    if (!lastSend) {
      throw new Error("There is no recent send to undo.");
    }

    progress(null, "Checking whether those cells changed since the send");
    const tab = lastSend.tab;
    const loadedRange = loadedRangeOf(document, tab);
    let token: string | null = null;
    const readRange = async (range: string, keepForTab = true): Promise<Snapshot> => {
      if (document.localFile) return readXlsxSnapshot(file(document.localFile), { tab, range }, Date.now());
      const res = await read(document, signal, tab, range, true, keepForTab);
      token = res.token;
      return res.snapshot;
    };
    const fresh = await readRange(loadedRange);
    const plan = planUndoSend(lastSend, await withCellsOf(unreadUndoTargets(lastSend, fresh), fresh, (range) => readRange(range, false)));

    if (plan.requests.length === 0) {
      throw new Error(`Couldn't undo the last send because those cells changed in ${dest}: ${plan.skipped.join("; ")}.`);
    }

    const movesRowsOrCols = plan.restoredRowOps > 0 || plan.restoredColOps > 0;
    if (movesRowsOrCols && document.changes.some((change) => change.tab === tab && change.kind !== "reply" && change.kind !== "resolveComment")) {
      throw new Error(`Undoing the last send moves rows or columns on “${tab}”, where changes still wait to be sent and would end up in the wrong cells. Drop those first, then undo.`);
    }

    progress(null, "Restoring previous values, notes and formats");
    let latest = fresh;
    if (document.localFile) {
      const abs = file(document.localFile);
      await applyBatchToXlsx(abs, lastSend.tab, plan.requests);
      tabSnapshotCache.delete(localTabKey(abs, lastSend.tab));
      progress(null, `Reading restored ${document.localFile}`);
      latest = await readRange(loadedRange);
      tabSnapshotCache.set(localTabKey(abs, latest.tab), { snapshot: latest, mtimeMs: fileMtimeMs(abs) });
    } else {
      await batchUpdate(token!, document.spreadsheetId!, plan.requests, signal);
      tabSnapshotCache.delete(googleTabKey(document.spreadsheetId!, lastSend.tab));
      progress(null, "Reading the restored sheet");
      try {
        latest = await readRange(loadedRange);
      } catch {
        // Undo batchUpdate succeeded even if the follow-up read failed.
      }
    }

    await apply({ op: "undoneSend", snapshot: latest });

    const parts: string[] = [];
    if (plan.restoredCells > 0) parts.push(`${plan.restoredCells} cell${plan.restoredCells === 1 ? "" : "s"}`);
    if (plan.restoredRowOps > 0) parts.push(`${plan.restoredRowOps} row change${plan.restoredRowOps === 1 ? "" : "s"}`);
    if (plan.restoredColOps > 0) parts.push(`${plan.restoredColOps} column change${plan.restoredColOps === 1 ? "" : "s"}`);
    const base = `Undid the last send (${parts.join(", ") || "restored"}).`;
    return plan.skipped.length > 0 ? `${base} Skipped: ${plan.skipped.join("; ")}.` : base;
  },
};

export const signInTask: AppTask<GoogleSheet> = {
  title: SIGN_IN,
  async run({ progress, signal }: AppTaskContext<GoogleSheet>) {
    progress(null, "Finish signing in in the browser");
    await signIn(signal);
    const accounts = await signedInAccounts();
    return accounts.length
      ? `Signed in (${accounts.join(", ")}). Click Read the sheet to load it.`
      : "Signed in to Google.";
  },
};
