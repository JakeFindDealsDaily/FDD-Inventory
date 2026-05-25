/**
 * auth.ts — OAuth 2.0 PKCE flow against Microsoft Entra ID (shared app).
 *
 * Endpoints used:
 *   authorize  → https://login.microsoftonline.com/{tenant}/oauth2/v2.0/authorize
 *   token      → https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token
 *
 * Refresh tokens are encrypted at rest with AES-256-GCM using TOKEN_ENCRYPTION_KEY.
 *
 * NOTE: Implementation stubs only in Phase 1 — full implementation in Phase 2.
 */

import crypto from "node:crypto";
import type { LiveToken, StoredToken, TokenRow } from "./types.js";
import { getDb } from "./db.js";

// ─── Config helpers ──────────────────────────────────────────────────────────

function requireEnv(name: string): string {
  const v = process.env[name];
  if (!v) throw new Error(`Missing required environment variable: ${name}`);
  return v;
}

export function getEntraConfig() {
  return {
    clientId: requireEnv("ENTRA_CLIENT_ID"),
    clientSecret: requireEnv("ENTRA_CLIENT_SECRET"),
    tenantId: process.env["ENTRA_TENANT_ID"] ?? "common",
    redirectUri: requireEnv("ENTRA_REDIRECT_URI"),
  } as const;
}

// Scopes needed for Files.ReadWrite (workbook read+write) and User.Read (ID token sub claim).
export const GRAPH_SCOPES = [
  "https://graph.microsoft.com/Files.ReadWrite",
  "offline_access",
  "openid",
  "profile",
].join(" ");

// ─── Token encryption ────────────────────────────────────────────────────────

function getEncryptionKey(): Buffer {
  const hex = requireEnv("TOKEN_ENCRYPTION_KEY");
  if (hex.length !== 64) {
    throw new Error(
      "TOKEN_ENCRYPTION_KEY must be a 64-character hex string (32 bytes). " +
        "Generate with: openssl rand -hex 32"
    );
  }
  return Buffer.from(hex, "hex");
}

export function encryptToken(plaintext: string): string {
  const key = getEncryptionKey();
  const iv = crypto.randomBytes(12); // 96-bit IV for GCM
  const cipher = crypto.createCipheriv("aes-256-gcm", key, iv);
  const encrypted = Buffer.concat([
    cipher.update(plaintext, "utf8"),
    cipher.final(),
  ]);
  const tag = cipher.getAuthTag();
  // Format: iv(12 bytes) + tag(16 bytes) + ciphertext — all hex-encoded
  return [iv.toString("hex"), tag.toString("hex"), encrypted.toString("hex")].join(".");
}

export function decryptToken(encoded: string): string {
  const key = getEncryptionKey();
  const parts = encoded.split(".");
  if (parts.length !== 3) throw new Error("Invalid encrypted token format");
  const [ivHex, tagHex, ciphertextHex] = parts as [string, string, string];
  const iv = Buffer.from(ivHex, "hex");
  const tag = Buffer.from(tagHex, "hex");
  const ciphertext = Buffer.from(ciphertextHex, "hex");
  const decipher = crypto.createDecipheriv("aes-256-gcm", key, iv);
  decipher.setAuthTag(tag);
  return decipher.update(ciphertext).toString("utf8") + decipher.final("utf8");
}

// ─── PKCE helpers ────────────────────────────────────────────────────────────

export function generatePkce(): { verifier: string; challenge: string } {
  const verifier = crypto.randomBytes(32).toString("base64url");
  const challenge = crypto
    .createHash("sha256")
    .update(verifier)
    .digest("base64url");
  return { verifier, challenge };
}

// ─── Authorization URL ───────────────────────────────────────────────────────

export function buildAuthorizationUrl(state: string, codeChallenge: string): string {
  // STUB — Phase 2 will implement fully.
  const { clientId, tenantId, redirectUri } = getEntraConfig();
  const params = new URLSearchParams({
    client_id: clientId,
    response_type: "code",
    redirect_uri: redirectUri,
    scope: GRAPH_SCOPES,
    state,
    code_challenge: codeChallenge,
    code_challenge_method: "S256",
    prompt: "select_account",
  });
  return `https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/authorize?${params}`;
}

// ─── Token exchange ──────────────────────────────────────────────────────────

export async function exchangeCodeForTokens(
  _code: string,
  _codeVerifier: string
): Promise<StoredToken> {
  // STUB — Phase 2 will call the token endpoint and persist the result.
  throw new Error("Not implemented: Phase 2");
}

// ─── Token refresh ───────────────────────────────────────────────────────────

export async function getValidAccessToken(_userId: string): Promise<LiveToken> {
  // STUB — Phase 2: load from DB, decrypt, refresh if expired, persist updated tokens.
  throw new Error("Not implemented: Phase 2");
}

// ─── Token persistence helpers ───────────────────────────────────────────────

export function upsertToken(token: StoredToken): void {
  const db = getDb();
  db.prepare<StoredToken>(`
    INSERT INTO tokens
      (user_id, encrypted_refresh_token, access_token, access_token_expires_at,
       scope, created_at, updated_at)
    VALUES
      (@userId, @encryptedRefreshToken, @accessToken, @accessTokenExpiresAt,
       @scope, @createdAt, @updatedAt)
    ON CONFLICT(user_id) DO UPDATE SET
      encrypted_refresh_token  = excluded.encrypted_refresh_token,
      access_token             = excluded.access_token,
      access_token_expires_at  = excluded.access_token_expires_at,
      scope                    = excluded.scope,
      updated_at               = excluded.updated_at
  `).run(token);
}

export function loadToken(userId: string): StoredToken | null {
  const db = getDb();
  const row = db
    .prepare<[string], TokenRow>("SELECT * FROM tokens WHERE user_id = ?")
    .get(userId);
  if (!row) return null;
  return {
    userId: row.user_id,
    encryptedRefreshToken: row.encrypted_refresh_token,
    accessToken: row.access_token,
    accessTokenExpiresAt: row.access_token_expires_at,
    scope: row.scope,
    createdAt: row.created_at,
    updatedAt: row.updated_at,
  };
}
