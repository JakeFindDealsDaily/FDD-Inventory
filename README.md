# excel-mcp-server

An MCP server that lets Cowork agents read and write Microsoft Excel workbooks
stored in OneDrive or SharePoint via the Microsoft Graph API.

---

## Tool signatures

### `excel_read_range`
Read a rectangular range of cells from an Excel workbook.

| Parameter | Type | Required | Description |
|-----------|------|----------|-------------|
| `workbook_id` | string | ✅ | OneDrive item ID **or** full Graph URL for the workbook |
| `sheet` | string | — | Worksheet name (defaults to first visible sheet) |
| `range` | string | — | A1-notation range, e.g. `"A1:F50"` (defaults to used range) |

Returns: `{ values: CellValue[][], address: string, rowCount: number, columnCount: number }`

---

### `excel_append_rows`
Append one or more rows to a worksheet.

| Parameter | Type | Required | Description |
|-----------|------|----------|-------------|
| `workbook_id` | string | ✅ | OneDrive item ID or Graph URL |
| `sheet` | string | — | Worksheet name |
| `table` | string | — | Named Excel Table to append to (preferred when available) |
| `rows` | `(string\|number\|boolean\|null)[][]` | ✅ | Rows to append; all rows must have equal column count |

Returns: `{ rowsAppended: number, newRangeAddress: string }`

---

### `excel_update_row_by_key`
Find the first row whose key column matches a value and overwrite specific cells.

| Parameter | Type | Required | Description |
|-----------|------|----------|-------------|
| `workbook_id` | string | ✅ | OneDrive item ID or Graph URL |
| `sheet` | string | — | Worksheet name |
| `key_column` | string | ✅ | Column letter to search in, e.g. `"A"` |
| `key_value` | string \| number | ✅ | Value to match |
| `updates` | `Record<string, CellValue>` | ✅ | Map of column letter → new value, e.g. `{ "C": 42, "D": "Done" }` |

Returns: `{ updated: boolean, rowNumber?: number, updatedRangeAddress?: string }`

---

### `excel_get_max_value`
Return the maximum numeric value in a column.

| Parameter | Type | Required | Description |
|-----------|------|----------|-------------|
| `workbook_id` | string | ✅ | OneDrive item ID or Graph URL |
| `sheet` | string | — | Worksheet name |
| `column` | string | ✅ | Column letter (`"B"`) or explicit range (`"B2:B500"`) |
| `start_row` | number | — | 1-based starting row (default `2` to skip header) |

Returns: `{ maxValue: number \| null, maxCellAddress: string \| null }`

---

## Environment variables

| Variable | Required | Description |
|----------|----------|-------------|
| `ENTRA_CLIENT_ID` | ✅ | Application (client) ID from your Entra app registration |
| `ENTRA_CLIENT_SECRET` | ✅ | Client secret value (not the secret ID) |
| `ENTRA_TENANT_ID` | — | Directory (tenant) ID. Use `common` for multi-tenant (default) |
| `ENTRA_REDIRECT_URI` | ✅ | Must match a Redirect URI added in Entra, e.g. `https://your-app.azurecontainerapps.io/oauth/callback` |
| `TOKEN_ENCRYPTION_KEY` | ✅ | 64-char hex string (32 bytes). Generate: `openssl rand -hex 32` |
| `PORT` | — | HTTP port (default `3000`) |
| `DB_PATH` | — | Path to SQLite file (default `./excel-mcp.db`). Mount a persistent volume here on Container Apps |
| `NODE_ENV` | — | Set to `production` in Container Apps |

---

## Entra ID app registration (shared app setup)

> You register **one** app in your Azure tenant. Bruce, Rich, and any future users
> OAuth through it. No per-user app registrations needed.

### 1 — Create the app

1. Go to [Entra ID → App registrations](https://portal.azure.com/#view/Microsoft_AAD_IAM/ActiveDirectoryMenuBlade/~/RegisteredApps) → **New registration**.
2. Name: `Excel MCP Server` (internal name, users never see it).
3. Supported account types: **"Accounts in any organizational directory (Any Microsoft Entra ID tenant) and personal Microsoft accounts"** — this covers @hotmail / @outlook users too.
4. Redirect URI: **Web** → `https://<your-app-fqdn>/oauth/callback`. Add a `http://localhost:3000/oauth/callback` entry for local dev.
5. Click **Register**.
6. Note the **Application (client) ID** and **Directory (tenant) ID** — these go in `ENTRA_CLIENT_ID` and `ENTRA_TENANT_ID`.

### 2 — Add a client secret

1. App → **Certificates & secrets** → **New client secret**.
2. Description: `excel-mcp-prod`, Expiry: 24 months.
3. Copy the **Value** immediately (it's hidden after you leave the page) → `ENTRA_CLIENT_SECRET`.

### 3 — Add API permissions

1. App → **API permissions** → **Add a permission** → **Microsoft Graph** → **Delegated permissions**.
2. Add: `Files.ReadWrite`, `offline_access`, `openid`, `profile`.
3. Click **Grant admin consent for \<your tenant\>** (required for `offline_access`).

### 4 — Skip Publisher Verification for trusted testers (Bruce & Rich)

Microsoft shows an "unverified publisher" warning to users until you complete
[Publisher Verification](https://learn.microsoft.com/en-us/entra/identity-platform/publisher-verification-overview).
For a small closed group you can bypass this entirely:

1. App → **Authentication** → scroll to **Advanced settings**.
2. Enable **"Allow public client flows"**: No (leave off — you're using a client secret).
3. Instead: App → **Users and groups** → **Add user/group** → add Bruce and Rich's Microsoft accounts.
   Their consent screen will show "unverified" but will be pre-authorized, so the flow works immediately.

> For production rollout to external clients, complete Publisher Verification
> (requires a verified Microsoft Partner Network account — takes ~1-3 business days).

---

## Deployment (Azure Container Apps)

> Full step-by-step instructions added in Phase 4. Placeholder below.

```bash
# 1. Build & push image
az acr build --registry <your-registry> --image excel-mcp-server:latest .

# 2. Create a persistent Azure Files share for SQLite
az containerapp env storage set \
  --name <env-name> --resource-group <rg> \
  --storage-name sqlite-data \
  --azure-file-account-name <storage-account> \
  --azure-file-account-key <key> \
  --azure-file-share-name excel-mcp-sqlite \
  --access-mode ReadWrite

# 3. Deploy
az containerapp create --resource-group <rg> --name excel-mcp \
  --environment <env-name> --yaml azure/containerapp.yaml
```

---

## Smoke-test checklist (Phase 3)

> To be filled in during Phase 3. Each test case maps to one tool.

- [ ] **excel_read_range** — Read `A1:D5` from the test workbook; confirm 5 rows returned
- [ ] **excel_append_rows** — Append 2 rows; re-read and confirm row count increased by 2
- [ ] **excel_update_row_by_key** — Update column C where column A = "ORDER-42"; confirm `updated: true`
- [ ] **excel_get_max_value** — Get max of column B (numeric); confirm result matches manual check in Excel
- [ ] **error path** — Pass an invalid workbook_id; confirm structured error response (not a 500 crash)

---

## Local development

```bash
cp .env.example .env
# Fill in ENTRA_CLIENT_ID, ENTRA_CLIENT_SECRET, etc.
npm install
npm run dev
# Visit http://localhost:3000/oauth/start to begin OAuth
# Visit http://localhost:3000/health to confirm server is up
```
