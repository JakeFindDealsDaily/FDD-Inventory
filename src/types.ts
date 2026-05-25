/**
 * types.ts — shared TypeScript types for the Excel MCP server.
 *
 * Tool input schemas are also expressed as Zod schemas in tools.ts so they
 * can be validated at runtime and surfaced to the MCP client as JSON Schema.
 */

// ─── Workbook addressing ─────────────────────────────────────────────────────

/**
 * Identifies a workbook in OneDrive / SharePoint.
 * The agent always passes the full drive-item URL from the OneDrive share link
 * (e.g. https://graph.microsoft.com/v1.0/me/drive/items/{item-id}).
 * Alternatively, the raw item ID is accepted directly.
 */
export type WorkbookRef =
  | { kind: "url"; url: string }
  | { kind: "itemId"; itemId: string };

/**
 * An A1-notation address within a worksheet.
 * Examples: "A1", "A1:D10", "Sheet2!B2:C5"
 */
export type A1Range = string;

// ─── Tool inputs ─────────────────────────────────────────────────────────────

/**
 * excel_read_range — read a rectangular range from a worksheet.
 */
export interface ReadRangeInput {
  /** OneDrive item ID or full Graph URL for the workbook. */
  workbook_id: string;
  /** Worksheet name (defaults to the first visible sheet if omitted). */
  sheet?: string;
  /** A1-notation range, e.g. "A1:F50". Defaults to the used range. */
  range?: A1Range;
}

/**
 * excel_append_rows — append one or more rows to the bottom of a table or
 * used range in a worksheet.
 */
export interface AppendRowsInput {
  workbook_id: string;
  sheet?: string;
  /**
   * Named Excel Table to append to. When provided, Microsoft Graph's
   * "add rows" endpoint is used, which keeps the table range updated.
   * If omitted, rows are appended below the current used range.
   */
  table?: string;
  /**
   * Rows to append. Each row is an array of cell values (string | number | boolean | null).
   * All rows must have the same number of columns.
   */
  rows: CellValue[][];
}

/**
 * excel_update_row_by_key — find a row whose key column matches a given value
 * and overwrite specified cells in that row.
 */
export interface UpdateRowByKeyInput {
  workbook_id: string;
  sheet?: string;
  /** A1 column letter (e.g. "A") that holds the key to search in. */
  key_column: string;
  /** Value to match in the key column. */
  key_value: string | number;
  /**
   * Map of column letter → new cell value for the matched row.
   * Example: { "C": 42, "D": "Done" }
   */
  updates: Record<string, CellValue>;
}

/**
 * excel_get_max_value — return the maximum numeric value in a column
 * (useful for finding the current highest order number, price, etc.).
 */
export interface GetMaxValueInput {
  workbook_id: string;
  sheet?: string;
  /**
   * A1-notation column or range to inspect.
   * Single column: "B" (reads the whole used column).
   * Explicit range: "B2:B500".
   */
  column: string;
  /**
   * Row index (1-based) to start reading from, allowing the caller to skip
   * a header row. Defaults to 2 (skip row 1).
   */
  start_row?: number;
}

// ─── Tool outputs ────────────────────────────────────────────────────────────

export type CellValue = string | number | boolean | null;

export interface ReadRangeOutput {
  /** 2-D array of cell values, row-major order. */
  values: CellValue[][];
  /** The actual A1 address that was read (useful when range was defaulted). */
  address: string;
  rowCount: number;
  columnCount: number;
}

export interface AppendRowsOutput {
  /** Number of rows successfully appended. */
  rowsAppended: number;
  /** A1 address of the newly written range. */
  newRangeAddress: string;
}

export interface UpdateRowByKeyOutput {
  /** true if a matching row was found and updated. */
  updated: boolean;
  /** 1-based row number that was updated (if found). */
  rowNumber?: number;
  /** A1 address of the updated range (if found). */
  updatedRangeAddress?: string;
}

export interface GetMaxValueOutput {
  /** The maximum numeric value found, or null if no numeric cells exist. */
  maxValue: number | null;
  /** A1 address of the cell that contains the maximum value. */
  maxCellAddress: string | null;
}

// ─── OAuth / auth ────────────────────────────────────────────────────────────

/**
 * A stored OAuth credential set for one end-user.
 * Refresh tokens are encrypted at rest (AES-256-GCM via TOKEN_ENCRYPTION_KEY).
 */
export interface StoredToken {
  userId: string;          // opaque identifier, e.g. the Entra Object ID from the ID token
  encryptedRefreshToken: string;
  accessToken: string;
  accessTokenExpiresAt: number;  // Unix ms
  scope: string;
  createdAt: number;
  updatedAt: number;
}

/**
 * The live, decrypted token used to make Graph API calls.
 */
export interface LiveToken {
  accessToken: string;
  expiresAt: number;  // Unix ms
}

// ─── Database schema (reflected from better-sqlite3 rows) ───────────────────

export interface TokenRow {
  user_id: string;
  encrypted_refresh_token: string;
  access_token: string;
  access_token_expires_at: number;
  scope: string;
  created_at: number;
  updated_at: number;
}

// ─── MCP tool result helpers ─────────────────────────────────────────────────

export interface McpToolResult<T> {
  // Index signature required for compatibility with the MCP SDK's CallToolResult type.
  [key: string]: unknown;
  content: Array<{ type: "text"; text: string }>;
  isError?: boolean;
  _data?: T;  // structured data attached for testing; not sent to client
}
