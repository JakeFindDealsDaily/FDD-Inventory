/**
 * tools.ts — MCP tool definitions: JSON Schema input validation (via Zod) and
 * stub handlers for all four Excel tools.
 *
 * Each exported object has:
 *   name        — exact tool name the agent prompt references
 *   description — shown to the LLM as the tool docstring
 *   inputSchema — JSON Schema (derived from Zod) for MCP client validation
 *   handler     — async function called by the MCP server
 *
 * Phase 1: handlers call through to graph.ts stubs and return a structured error.
 * Phase 3: graph.ts stubs are replaced with real Graph API calls.
 */

import { z } from "zod";
import type {
  ReadRangeInput,
  AppendRowsInput,
  UpdateRowByKeyInput,
  GetMaxValueInput,
  McpToolResult,
} from "./types.js";
import {
  graphReadRange,
  graphAppendRows,
  graphUpdateRowByKey,
  graphGetMaxValue,
  resolveWorkbookUrl,
} from "./graph.js";
import { getValidAccessToken } from "./auth.js";

// ─── Zod schemas (single source of truth for validation + JSON Schema) ───────

export const ReadRangeSchema = z.object({
  workbook_id: z
    .string()
    .min(1)
    .describe(
      "OneDrive item ID or full Microsoft Graph URL for the workbook file."
    ),
  sheet: z
    .string()
    .optional()
    .describe("Worksheet name. Defaults to the first visible sheet if omitted."),
  range: z
    .string()
    .optional()
    .describe(
      'A1-notation range, e.g. "A1:F50". Defaults to the entire used range.'
    ),
});

export const AppendRowsSchema = z.object({
  workbook_id: z.string().min(1).describe("OneDrive item ID or Graph URL."),
  sheet: z.string().optional().describe("Worksheet name."),
  table: z
    .string()
    .optional()
    .describe(
      "Named Excel Table to append to. Preferred when the sheet has a Table object " +
        "because Graph will auto-expand the table range."
    ),
  rows: z
    .array(z.array(z.union([z.string(), z.number(), z.boolean(), z.null()])))
    .min(1)
    .describe(
      "Rows to append. Each element is an array of cell values. " +
        "All rows must have the same column count."
    ),
});

export const UpdateRowByKeySchema = z.object({
  workbook_id: z.string().min(1).describe("OneDrive item ID or Graph URL."),
  sheet: z.string().optional().describe("Worksheet name."),
  key_column: z
    .string()
    .regex(/^[A-Z]{1,3}$/i)
    .describe('Column letter(s) that contain the key, e.g. "A" or "AB".'),
  key_value: z
    .union([z.string(), z.number()])
    .describe("Value to match in the key column (strict equality after type coercion)."),
  updates: z
    .record(
      z.string().regex(/^[A-Z]{1,3}$/i),
      z.union([z.string(), z.number(), z.boolean(), z.null()])
    )
    .describe(
      'Map of column letter → new cell value for the matched row. E.g. { "C": 42, "D": "Done" }'
    ),
});

export const GetMaxValueSchema = z.object({
  workbook_id: z.string().min(1).describe("OneDrive item ID or Graph URL."),
  sheet: z.string().optional().describe("Worksheet name."),
  column: z
    .string()
    .describe(
      'Column letter ("B") or explicit A1 range ("B2:B500") to inspect for the max value.'
    ),
  start_row: z
    .number()
    .int()
    .min(1)
    .optional()
    .default(2)
    .describe("1-based row to start from. Default 2 skips a header row."),
});

// ─── Tool type ───────────────────────────────────────────────────────────────

/** ZodRawShape — a plain object whose values are Zod types. */
export type ZodRawShape = Record<string, z.ZodTypeAny>;

export interface McpTool<TInput, TOutput, TShape extends ZodRawShape = ZodRawShape> {
  name: string;
  description: string;
  /**
   * Zod raw shape passed directly to server.tool() in the MCP SDK.
   * This is the `.shape` property of a z.object() schema.
   */
  zodShape: TShape;
  handler: (input: TInput, userId: string) => Promise<McpToolResult<TOutput>>;
}

// ─── Helper ──────────────────────────────────────────────────────────────────

function ok<T>(data: T): McpToolResult<T> {
  return {
    content: [{ type: "text", text: JSON.stringify(data, null, 2) }],
    _data: data,
  };
}

function err(message: string): McpToolResult<never> {
  return {
    content: [{ type: "text", text: `Error: ${message}` }],
    isError: true,
  };
}

async function withToken<T>(
  userId: string,
  fn: (accessToken: string) => Promise<T>
): Promise<McpToolResult<T>> {
  try {
    const live = await getValidAccessToken(userId);
    const result = await fn(live.accessToken);
    return ok(result);
  } catch (e) {
    const message = e instanceof Error ? e.message : String(e);
    return err(message);
  }
}

// ─── Tool definitions ─────────────────────────────────────────────────────────

export const excelReadRange: McpTool<ReadRangeInput, Awaited<ReturnType<typeof graphReadRange>>, typeof ReadRangeSchema.shape> = {
  name: "excel_read_range",
  description:
    "Read a rectangular range of cells from an Excel workbook stored in OneDrive or SharePoint. " +
    "Returns a 2-D array of cell values (row-major) plus the resolved A1 address. " +
    "Use this to inspect existing data before appending or updating rows.",
  zodShape: ReadRangeSchema.shape,
  handler: async (input, userId) =>
    withToken(userId, (token) =>
      graphReadRange(token, resolveWorkbookUrl(input.workbook_id), input.sheet, input.range)
    ),
};

export const excelAppendRows: McpTool<AppendRowsInput, Awaited<ReturnType<typeof graphAppendRows>>, typeof AppendRowsSchema.shape> = {
  name: "excel_append_rows",
  description:
    "Append one or more rows to an Excel worksheet. " +
    "If a named Table is specified, rows are added via the Graph table/rows endpoint (preferred, " +
    "keeps the Table range in sync). Otherwise rows are written below the current used range. " +
    "Returns the number of rows appended and the A1 address of the new range.",
  zodShape: AppendRowsSchema.shape,
  handler: async (input, userId) =>
    withToken(userId, (token) =>
      graphAppendRows(
        token,
        resolveWorkbookUrl(input.workbook_id),
        input.sheet,
        input.table,
        input.rows
      )
    ),
};

export const excelUpdateRowByKey: McpTool<UpdateRowByKeyInput, Awaited<ReturnType<typeof graphUpdateRowByKey>>, typeof UpdateRowByKeySchema.shape> = {
  name: "excel_update_row_by_key",
  description:
    "Find the first row whose key column contains a given value and overwrite specific cells " +
    "in that row. Returns whether a match was found and the updated range address. " +
    "Useful for updating a status column once an order is fulfilled, for example.",
  zodShape: UpdateRowByKeySchema.shape,
  handler: async (input, userId) =>
    withToken(userId, (token) =>
      graphUpdateRowByKey(
        token,
        resolveWorkbookUrl(input.workbook_id),
        input.sheet,
        input.key_column,
        input.key_value,
        input.updates
      )
    ),
};

export const excelGetMaxValue: McpTool<GetMaxValueInput, Awaited<ReturnType<typeof graphGetMaxValue>>, typeof GetMaxValueSchema.shape> = {
  name: "excel_get_max_value",
  description:
    "Return the maximum numeric value found in a column (or explicit range) of an Excel worksheet. " +
    "Useful for finding the current highest order number, sequence ID, or price. " +
    "Returns null if no numeric cells are found.",
  zodShape: GetMaxValueSchema.shape,
  handler: async (input, userId) =>
    withToken(userId, (token) =>
      graphGetMaxValue(
        token,
        resolveWorkbookUrl(input.workbook_id),
        input.sheet,
        input.column,
        input.start_row ?? 2
      )
    ),
};

export const ALL_TOOLS = [
  excelReadRange,
  excelAppendRows,
  excelUpdateRowByKey,
  excelGetMaxValue,
] as const;
