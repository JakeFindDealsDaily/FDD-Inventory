/**
 * index.ts — MCP server entry point.
 *
 * Transport: Streamable HTTP (POST /mcp) with a fallback SSE endpoint (/sse)
 * for older MCP clients. Both transports require a "x-user-id" header that
 * Cowork injects after the user has completed the OAuth flow.
 *
 * OAuth endpoints (not part of the MCP protocol):
 *   GET  /oauth/start    → redirect to Entra ID authorize URL
 *   GET  /oauth/callback → exchange code, store token, redirect to success page
 *   GET  /health         → liveness probe
 */

import express from "express";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StreamableHTTPServerTransport } from "@modelcontextprotocol/sdk/server/streamableHttp.js";
import { SSEServerTransport } from "@modelcontextprotocol/sdk/server/sse.js";
import { z } from "zod";
import { ALL_TOOLS } from "./tools.js";
import {
  buildAuthorizationUrl,
  generatePkce,
  exchangeCodeForTokens,
} from "./auth.js";
import { getDb } from "./db.js";

const PORT = Number(process.env["PORT"] ?? 3000);

// ─── Express app ─────────────────────────────────────────────────────────────

const app = express();
app.use(express.json());

// Health probe (Azure Container Apps liveness check)
app.get("/health", (_req, res) => {
  res.json({ status: "ok", version: "0.1.0" });
});

// ─── OAuth flow ───────────────────────────────────────────────────────────────

app.get("/oauth/start", (req, res) => {
  try {
    const { verifier, challenge } = generatePkce();
    const state = crypto.randomUUID();

    // Persist PKCE state (TTL: 10 minutes)
    const db = getDb();
    db.prepare(
      "INSERT INTO oauth_state (state, code_verifier, created_at) VALUES (?, ?, ?)"
    ).run(state, verifier, Date.now());

    // Clean up stale state entries (older than 10 minutes)
    db.prepare("DELETE FROM oauth_state WHERE created_at < ?").run(
      Date.now() - 10 * 60 * 1000
    );

    const authUrl = buildAuthorizationUrl(state, challenge);
    res.redirect(authUrl);
  } catch (e) {
    const msg = e instanceof Error ? e.message : String(e);
    res.status(500).json({ error: msg });
  }
});

app.get("/oauth/callback", async (req, res) => {
  try {
    const { code, state, error, error_description } = req.query as Record<string, string>;

    if (error) {
      res.status(400).send(`OAuth error: ${error} — ${error_description ?? ""}`);
      return;
    }

    if (!code || !state) {
      res.status(400).send("Missing code or state parameter");
      return;
    }

    const db = getDb();
    const row = db
      .prepare<[string], { code_verifier: string }>(
        "SELECT code_verifier FROM oauth_state WHERE state = ?"
      )
      .get(state);

    if (!row) {
      res.status(400).send("Unknown or expired OAuth state. Please restart the authorization flow.");
      return;
    }

    db.prepare("DELETE FROM oauth_state WHERE state = ?").run(state);

    // STUB in Phase 1 — Phase 2 will implement exchangeCodeForTokens fully.
    await exchangeCodeForTokens(code, row.code_verifier);

    res.send(
      "<html><body><h2>✅ Excel MCP connected!</h2>" +
        "<p>You can close this window and return to Cowork.</p></body></html>"
    );
  } catch (e) {
    const msg = e instanceof Error ? e.message : String(e);
    res.status(500).send(`Token exchange failed: ${msg}`);
  }
});

// ─── MCP Server factory ───────────────────────────────────────────────────────

function buildMcpServer(): McpServer {
  const server = new McpServer({
    name: "excel-mcp-server",
    version: "0.1.0",
  });

  for (const tool of ALL_TOOLS) {
    // Register each tool with its Zod raw shape.
    // The MCP SDK's server.tool() accepts a ZodRawShape (plain object of Zod types)
    // and derives the JSON Schema for the client automatically.
    server.tool(
      tool.name,
      tool.description,
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      tool.zodShape as any,
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      async (args: any, extra: any) => {
        // The user ID is injected by Cowork in the request headers and
        // forwarded through extra.requestContext. In Phase 2 this is fully wired.
        const userId: string =
          (extra?.requestContext as Record<string, string> | undefined)?.[
            "x-user-id"
          ] ?? "anonymous";

        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        return tool.handler(args as never, userId) as any;
      }
    );
  }

  return server;
}

// ─── Streamable HTTP transport (primary) ─────────────────────────────────────

app.post("/mcp", async (req, res) => {
  const userId =
    (req.headers["x-user-id"] as string | undefined) ?? "anonymous";

  const server = buildMcpServer();
  const transport = new StreamableHTTPServerTransport({
    sessionIdGenerator: () => crypto.randomUUID(),
    // Inject user ID into request context so tool handlers can retrieve it.
    // (Full implementation in Phase 2 when auth is wired)
    onsessioninitialized: (_sessionId) => {
      // TODO Phase 2: attach userId to session context
      void userId;
    },
  });

  res.on("close", () => void transport.close());
  await server.connect(transport);
  await transport.handleRequest(req, res, req.body);
});

// ─── SSE transport (fallback for older MCP clients) ──────────────────────────

const sseTransports = new Map<string, SSEServerTransport>();

app.get("/sse", async (req, res) => {
  const transport = new SSEServerTransport("/messages", res);
  sseTransports.set(transport.sessionId, transport);
  res.on("close", () => sseTransports.delete(transport.sessionId));

  const server = buildMcpServer();
  await server.connect(transport);
});

app.post("/messages", async (req, res) => {
  const sessionId = req.query["sessionId"] as string;
  const transport = sseTransports.get(sessionId);
  if (!transport) {
    res.status(404).json({ error: "Session not found" });
    return;
  }
  await transport.handlePostMessage(req, res);
});

// ─── Start ────────────────────────────────────────────────────────────────────

// Initialize DB on startup
getDb();

app.listen(PORT, () => {
  console.log(`Excel MCP server listening on port ${PORT}`);
  console.log(`  POST /mcp         — Streamable HTTP transport`);
  console.log(`  GET  /sse         — SSE transport (legacy)`);
  console.log(`  GET  /oauth/start — Begin OAuth flow`);
  console.log(`  GET  /health      — Liveness probe`);
});

// Graceful shutdown
process.on("SIGTERM", () => {
  console.log("SIGTERM received, shutting down");
  process.exit(0);
});
