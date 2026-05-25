/**
 * db.ts — SQLite database setup via better-sqlite3.
 *
 * Schema (v1):
 *   tokens — one row per authenticated Cowork user; refresh token encrypted at rest.
 *   oauth_state — ephemeral PKCE / CSRF state entries for in-flight OAuth flows.
 */

import Database from "better-sqlite3";
import type { Database as DB } from "better-sqlite3";

let _db: DB | null = null;

export function getDb(): DB {
  if (_db) return _db;

  const dbPath = process.env["DB_PATH"] ?? "./excel-mcp.db";
  _db = new Database(dbPath);

  // WAL mode for better concurrent read performance (still single-writer).
  _db.pragma("journal_mode = WAL");
  _db.pragma("foreign_keys = ON");

  applyMigrations(_db);
  return _db;
}

function applyMigrations(db: DB): void {
  db.exec(`
    CREATE TABLE IF NOT EXISTS schema_version (
      version INTEGER NOT NULL
    );

    INSERT INTO schema_version (version)
    SELECT 0 WHERE NOT EXISTS (SELECT 1 FROM schema_version);
  `);

  const { version } = db
    .prepare<[], { version: number }>("SELECT version FROM schema_version")
    .get()!;

  if (version < 1) {
    db.exec(`
      CREATE TABLE IF NOT EXISTS tokens (
        user_id                   TEXT PRIMARY KEY,
        encrypted_refresh_token   TEXT NOT NULL,
        access_token              TEXT NOT NULL,
        access_token_expires_at   INTEGER NOT NULL,
        scope                     TEXT NOT NULL DEFAULT '',
        created_at                INTEGER NOT NULL,
        updated_at                INTEGER NOT NULL
      );

      CREATE TABLE IF NOT EXISTS oauth_state (
        state        TEXT PRIMARY KEY,
        code_verifier TEXT NOT NULL,
        created_at   INTEGER NOT NULL
      );

      UPDATE schema_version SET version = 1;
    `);
  }
}
