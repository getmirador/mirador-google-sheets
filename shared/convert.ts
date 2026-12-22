import { formatCell, parseA1Range, type GridRect } from "./a1.ts";
import {
  EMPTY_VALUE,
  type CellDisplayStyle,
  type CellFormat,
  type CellSnapshot,
  type CellValue,
  type CommentThread,
  type NumberFormat,
  type Snapshot,
  type TabMeta,
} from "./document.ts";

export const METADATA_FIELDS = "properties(title,locale),sheets.properties(sheetId,title,gridProperties)";
export const GRID_FIELDS =
  "properties(title,locale),comments,sheets(properties(sheetId,title,gridProperties),merges,commentAnchors,data(startRow,startColumn,rowMetadata.pixelSize,columnMetadata.pixelSize,rowData.values(userEnteredValue,effectiveValue,formattedValue,note,dataValidation.condition.type,userEnteredFormat(textFormat(bold,italic),numberFormat,backgroundColorStyle,backgroundColor),effectiveFormat(textFormat(bold,italic,strikethrough,underline,fontSize,foregroundColorStyle,foregroundColor),backgroundColorStyle,backgroundColor,wrapStrategy,horizontalAlignment,verticalAlignment))))";

export interface GoogleRgbColor {
  red?: number;
  green?: number;
  blue?: number;
}

export interface GoogleExtendedValue {
  numberValue?: number;
  stringValue?: string;
  boolValue?: boolean;
  formulaValue?: string;
}

export interface GoogleCellFormat {
  textFormat?: {
    bold?: boolean;
    italic?: boolean;
    strikethrough?: boolean;
    underline?: boolean;
    fontSize?: number;
    foregroundColorStyle?: { rgbColor?: GoogleRgbColor };
    foregroundColor?: GoogleRgbColor;
  };
  numberFormat?: { type?: string; pattern?: string };
  backgroundColorStyle?: { rgbColor?: GoogleRgbColor };
  backgroundColor?: GoogleRgbColor;
  wrapStrategy?: string;
  horizontalAlignment?: string;
  verticalAlignment?: string;
}

export interface GoogleCellData {
  userEnteredValue?: GoogleExtendedValue;
  effectiveValue?: GoogleExtendedValue;
  formattedValue?: string;
  note?: string;
  dataValidation?: { condition?: { type?: string } };
  userEnteredFormat?: GoogleCellFormat;
  effectiveFormat?: GoogleCellFormat;
}

export interface GoogleCommentAnchor {
  anchorId: string;
  range?: {
    sheetId?: number;
    startRowIndex?: number;
    endRowIndex?: number;
    startColumnIndex?: number;
    endColumnIndex?: number;
  };
}

export interface GoogleCommentPost {
  postId?: string;
  content?: string;
  author?: { displayName?: string; me?: boolean };
  createTime?: string;
}

export interface GoogleCommentThread {
  commentId: string;
  anchorId?: string;
  headPost?: GoogleCommentPost;
  replies?: GoogleCommentPost[];
  status?: string;
}

export interface GoogleGridRange {
  sheetId?: number;
  startRowIndex?: number;
  endRowIndex?: number;
  startColumnIndex?: number;
  endColumnIndex?: number;
}

export interface GoogleSheetData {
  properties: {
    sheetId: number;
    title: string;
    gridProperties?: {
      rowCount?: number;
      columnCount?: number;
      frozenRowCount?: number;
      frozenColumnCount?: number;
    };
  };
  merges?: GoogleGridRange[];
  commentAnchors?: GoogleCommentAnchor[];
  data?: Array<{
    startRow?: number;
    startColumn?: number;
    rowMetadata?: Array<{ pixelSize?: number }>;
    columnMetadata?: Array<{ pixelSize?: number }>;
    rowData?: Array<{ values?: GoogleCellData[] }>;
  }>;
}

export interface GoogleSpreadsheetResponse {
  spreadsheetId?: string;
  properties?: { title?: string; locale?: string };
  sheets?: GoogleSheetData[];
  comments?: GoogleCommentThread[];
}

export function rgbToHex(rgb?: GoogleRgbColor): string | null {
  if (!rgb) return null;
  if (rgb.red === undefined && rgb.green === undefined && rgb.blue === undefined) return null;
  const r = Math.round((rgb.red ?? 0) * 255);
  const g = Math.round((rgb.green ?? 0) * 255);
  const b = Math.round((rgb.blue ?? 0) * 255);
  // Google Sheets uses pure white (#ffffff) as the default unstyled cell background.
  if (r === 255 && g === 255 && b === 255) return null;
  return `#${r.toString(16).padStart(2, "0")}${g.toString(16).padStart(2, "0")}${b.toString(16).padStart(2, "0")}`;
}

/** Converts a text foreground RGB colour (keeping white #ffffff, skipping default black {} / #000000). */
export function textRgbToHex(rgb?: GoogleRgbColor): string | null {
  if (!rgb) return null;
  if (rgb.red === undefined && rgb.green === undefined && rgb.blue === undefined) return null;
  const r = Math.round((rgb.red ?? 0) * 255);
  const g = Math.round((rgb.green ?? 0) * 255);
  const b = Math.round((rgb.blue ?? 0) * 255);
  if (r === 0 && g === 0 && b === 0) return null;
  return `#${r.toString(16).padStart(2, "0")}${g.toString(16).padStart(2, "0")}${b.toString(16).padStart(2, "0")}`;
}

export function hexToRgb(hex: string): GoogleRgbColor {
  const clean = hex.replace(/^#/, "");
  return {
    red: parseInt(clean.slice(0, 2), 16) / 255,
    green: parseInt(clean.slice(2, 4), 16) / 255,
    blue: parseInt(clean.slice(4, 6), 16) / 255,
  };
}

function extendedToCellValue(v?: GoogleExtendedValue): CellValue {
  if (!v) return EMPTY_VALUE;
  if (v.formulaValue !== undefined) return { kind: "formula", formula: v.formulaValue };
  if (v.numberValue !== undefined) return { kind: "number", value: v.numberValue };
  if (v.boolValue !== undefined) return { kind: "bool", value: v.boolValue };
  if (v.stringValue !== undefined) return v.stringValue === "" ? EMPTY_VALUE : { kind: "string", value: v.stringValue };
  return EMPTY_VALUE;
}

function parseCellFormat(fmt?: GoogleCellFormat): CellFormat | undefined {
  if (!fmt) return undefined;
  const out: CellFormat = {};
  if (fmt.textFormat?.bold) out.bold = true;
  if (fmt.textFormat?.italic) out.italic = true;
  if (fmt.numberFormat?.type && fmt.numberFormat.type !== "NUMBER_FORMAT_TYPE_UNSPECIFIED") {
    const nf: NumberFormat = { type: fmt.numberFormat.type };
    if (fmt.numberFormat.pattern) nf.pattern = fmt.numberFormat.pattern;
    out.numberFormat = nf;
  }
  const fill = rgbToHex(fmt.backgroundColorStyle?.rgbColor ?? fmt.backgroundColor);
  if (fill) out.fill = fill;
  return Object.keys(out).length ? out : undefined;
}

function parseDisplayStyle(eff?: GoogleCellFormat, user?: GoogleCellFormat): CellDisplayStyle | undefined {
  const src = eff ?? user;
  if (!src) return undefined;
  const out: CellDisplayStyle = {};
  const fill = rgbToHex(src.backgroundColorStyle?.rgbColor ?? src.backgroundColor ?? user?.backgroundColorStyle?.rgbColor ?? user?.backgroundColor);
  if (fill) out.fill = fill;
  const color = textRgbToHex(src.textFormat?.foregroundColorStyle?.rgbColor ?? src.textFormat?.foregroundColor);
  if (color) out.color = color;
  if (src.textFormat?.bold ?? user?.textFormat?.bold) out.bold = true;
  if (src.textFormat?.italic ?? user?.textFormat?.italic) out.italic = true;
  if (src.textFormat?.underline) out.underline = true;
  if (src.textFormat?.strikethrough) out.strikethrough = true;
  if (src.textFormat?.fontSize && src.textFormat.fontSize !== 10) out.fontSize = src.textFormat.fontSize;
  if (src.wrapStrategy === "WRAP" || src.wrapStrategy === "CLIP") {
    out.wrap = src.wrapStrategy;
  }
  if (
    src.horizontalAlignment === "CENTER" ||
    src.horizontalAlignment === "RIGHT" ||
    (src.horizontalAlignment === "LEFT" && user?.horizontalAlignment === "LEFT")
  ) {
    out.hAlign = src.horizontalAlignment;
  }
  if (src.verticalAlignment === "TOP" || src.verticalAlignment === "MIDDLE" || src.verticalAlignment === "BOTTOM") {
    out.vAlign = src.verticalAlignment;
  }
  return Object.keys(out).length ? out : undefined;
}

export function snapshotOf(
  gridResponse: GoogleSpreadsheetResponse,
  metadataResponse: GoogleSpreadsheetResponse | null,
  requestedRange: string,
  account: string,
  pulledAt: number,
): Snapshot {
  const title = gridResponse.properties?.title ?? metadataResponse?.properties?.title ?? "Untitled spreadsheet";
  const locale = gridResponse.properties?.locale ?? metadataResponse?.properties?.locale ?? null;

  const target = gridResponse.sheets?.[0];
  if (!target) throw new Error("Google Sheets returned no sheet data for the requested tab and range.");

  const metaSheets = metadataResponse?.sheets ?? gridResponse.sheets ?? [];
  const tabs: TabMeta[] = metaSheets.map(({ properties: listed }) => {
    // The list of tabs can be minutes old, where the tab that was read has its size as of now.
    const { sheetId, title: tabTitle, gridProperties } = listed.sheetId === target.properties.sheetId ? target.properties : listed;
    return { sheetId, title: tabTitle, rowCount: gridProperties?.rowCount ?? 1000, columnCount: gridProperties?.columnCount ?? 26 };
  });

  const rect: GridRect = parseA1Range(requestedRange);
  const cells: Record<string, CellSnapshot> = {};
  const colWidths: Record<number, number> = {};
  const rowHeights: Record<number, number> = {};

  for (const grid of target.data ?? []) {
    const startRow = grid.startRow ?? rect.startRow;
    const startCol = grid.startColumn ?? rect.startCol;

    (grid.columnMetadata ?? []).forEach((meta, idx) => {
      if (typeof meta?.pixelSize === "number" && meta.pixelSize > 0) {
        colWidths[startCol + idx] = Math.round(meta.pixelSize);
      }
    });
    (grid.rowMetadata ?? []).forEach((meta, idx) => {
      if (typeof meta?.pixelSize === "number" && meta.pixelSize > 0 && meta.pixelSize !== 21) {
        rowHeights[startRow + idx] = Math.round(meta.pixelSize);
      }
    });

    const rows = grid.rowData ?? [];
    for (let r = 0; r < rows.length; r++) {
      const values = rows[r]?.values ?? [];
      for (let c = 0; c < values.length; c++) {
        const cell = values[c];
        if (!cell) continue;
        const input = extendedToCellValue(cell.userEnteredValue);
        const note = cell.note ? cell.note : undefined;
        const format = parseCellFormat(cell.userEnteredFormat);
        const display = parseDisplayStyle(cell.effectiveFormat, cell.userEnteredFormat);
        const dvType = cell.dataValidation?.condition?.type;
        const hasDropdown = dvType === "ONE_OF_LIST" || dvType === "ONE_OF_RANGE";
        const formatted = cell.formattedValue ?? (input.kind === "empty" ? "" : input.kind === "formula" ? input.formula : String(input.value));
        const effectiveDisplay = input.kind === "empty" ? (display?.fill ? { fill: display.fill } : undefined) : display;
        if (input.kind === "empty" && !note && !format && !effectiveDisplay && !hasDropdown) continue;
        const snap: CellSnapshot = { input, formatted };
        if (note) snap.note = note;
        if (format) snap.format = format;
        if (effectiveDisplay) snap.display = effectiveDisplay;
        if (hasDropdown) snap.hasDropdown = true;
        cells[formatCell(startRow + r, startCol + c)] = snap;
      }
    }
  }

  const merges: GridRect[] = [];
  for (const m of target.merges ?? []) {
    if (
      m.startRowIndex !== undefined &&
      m.endRowIndex !== undefined &&
      m.startColumnIndex !== undefined &&
      m.endColumnIndex !== undefined &&
      (m.endRowIndex - m.startRowIndex > 1 || m.endColumnIndex - m.startColumnIndex > 1)
    ) {
      merges.push({
        startRow: m.startRowIndex,
        endRow: m.endRowIndex,
        startCol: m.startColumnIndex,
        endCol: m.endColumnIndex,
      });
    }
  }

  const anchorToCell = new Map<string, string>();
  for (const anchor of target.commentAnchors ?? []) {
    if (anchor.anchorId && anchor.range?.startRowIndex !== undefined && anchor.range?.startColumnIndex !== undefined) {
      anchorToCell.set(anchor.anchorId, formatCell(anchor.range.startRowIndex, anchor.range.startColumnIndex));
    }
  }

const EXCEL_THREADED_PREFIX =
  /^\[Threaded comment\]\s*Your version of Excel allows you to read this threaded comment;[\s\S]*?Comment:\s*/i;

function cleanCommentText(raw: string): string {
  return raw.replace(EXCEL_THREADED_PREFIX, "").trim();
}

function cleanCommentAuthor(raw: string): string {
  if (/^tc=\{[0-9a-f-]+\}$/i.test(raw.trim())) return "Excel comment";
  return raw;
}

  const comments: CommentThread[] = [];
  for (const thread of gridResponse.comments ?? []) {
    if (!thread.commentId || !thread.headPost) continue;
    const cell = thread.anchorId ? (anchorToCell.get(thread.anchorId) ?? null) : null;
    if (thread.anchorId && anchorToCell.size > 0 && !anchorToCell.has(thread.anchorId)) continue;
    comments.push({
      commentId: thread.commentId,
      cell,
      content: cleanCommentText(thread.headPost.content ?? ""),
      author: cleanCommentAuthor(thread.headPost.author?.displayName ?? (thread.headPost.author?.me ? account : "Unknown")),
      status: thread.status === "RESOLVED" ? "RESOLVED" : "OPEN",
      createTime: thread.headPost.createTime,
      replies: (thread.replies ?? []).map((r, i) => ({
        postId: r.postId ?? `${thread.commentId}-r${i + 1}`,
        content: cleanCommentText(r.content ?? ""),
        author: cleanCommentAuthor(r.author?.displayName ?? (r.author?.me ? account : "Unknown")),
        createTime: r.createTime,
      })),
    });
  }

  const frozenRows = target.properties.gridProperties?.frozenRowCount ?? 0;
  const frozenCols = target.properties.gridProperties?.frozenColumnCount ?? 0;

  return {
    title,
    locale,
    account,
    pulledAt,
    tabs,
    sheetId: target.properties.sheetId,
    tab: target.properties.title,
    range: rect,
    cells,
    comments,
    ...(merges.length > 0 ? { merges } : {}),
    ...(frozenRows > 0 ? { frozenRows } : {}),
    ...(frozenCols > 0 ? { frozenCols } : {}),
    ...(Object.keys(colWidths).length > 0 ? { colWidths } : {}),
    ...(Object.keys(rowHeights).length > 0 ? { rowHeights } : {}),
  };
}
