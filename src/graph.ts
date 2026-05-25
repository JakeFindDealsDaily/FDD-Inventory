/**
 * graph.ts — Microsoft Graph API client stubs.
 *
 * Full implementation in Phase 3. This file defines the function signatures
 * and return types so tools.ts can reference them without circular imports.
 *
 * Base URL: https://graph.microsoft.com/v1.0
 * Workbook API path: /drives/{drive-id}/items/{item-id}/workbook
 * or equivalently:   /me/drive/items/{item-id}/workbook  (for files in the user's own drive)
 */

import type {
  ReadRangeOutput,
  AppendRowsOutput,
  UpdateRowByKeyOutput,
  GetMaxValueOutput,
  CellValue,
} from "./types.js";

export const GRAPH_BASE = "https://graph.microsoft.com/v1.0";

/**
 * Parse a workbook_id parameter into a Graph API workbook base URL.
 *
 * Accepts:
 *  - A full Graph API URL (passed through as-is up to /workbook)
 *  - A bare OneDrive item ID (treated as /me/drive/items/{id}/workbook)
 *  - A SharePoint web URL (converted via the /shares endpoint)
 */
export function resolveWorkbookUrl(workbookId: string): string {
  // STUB — Phase 3 will handle all three forms.
  if (workbookId.startsWith("https://graph.microsoft.com")) {
    // Already a Graph URL; ensure it ends with /workbook
    const base = workbookId.replace(/\/workbook.*$/, "");
    return `${base}/workbook`;
  }
  // Bare item ID
  return `${GRAPH_BASE}/me/drive/items/${workbookId}/workbook`;
}

// ─── Read ────────────────────────────────────────────────────────────────────

export async function graphReadRange(
  _accessToken: string,
  _workbookUrl: string,
  _sheet: string | undefined,
  _range: string | undefined
): Promise<ReadRangeOutput> {
  throw new Error("Not implemented: Phase 3");
}

// ─── Append ──────────────────────────────────────────────────────────────────

export async function graphAppendRows(
  _accessToken: string,
  _workbookUrl: string,
  _sheet: string | undefined,
  _table: string | undefined,
  _rows: CellValue[][]
): Promise<AppendRowsOutput> {
  throw new Error("Not implemented: Phase 3");
}

// ─── Update by key ───────────────────────────────────────────────────────────

export async function graphUpdateRowByKey(
  _accessToken: string,
  _workbookUrl: string,
  _sheet: string | undefined,
  _keyColumn: string,
  _keyValue: string | number,
  _updates: Record<string, CellValue>
): Promise<UpdateRowByKeyOutput> {
  throw new Error("Not implemented: Phase 3");
}

// ─── Max value ───────────────────────────────────────────────────────────────

export async function graphGetMaxValue(
  _accessToken: string,
  _workbookUrl: string,
  _sheet: string | undefined,
  _column: string,
  _startRow: number
): Promise<GetMaxValueOutput> {
  throw new Error("Not implemented: Phase 3");
}
