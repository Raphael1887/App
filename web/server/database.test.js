import test from 'node:test'
import assert from 'node:assert/strict'
import Database from 'better-sqlite3'
import { initializeDatabase } from './database.js'

test('database migration preserves existing Google accounts and allows another provider', () => {
  const database = new Database(':memory:')
  database.exec(`
    CREATE TABLE accounts (
      email TEXT PRIMARY KEY COLLATE NOCASE,
      refresh_token TEXT NOT NULL,
      connected_at TEXT NOT NULL
    );
    INSERT INTO accounts VALUES ('person@example.com', 'encrypted-google-token', '2026-01-01T00:00:00.000Z');
    CREATE TABLE oauth_states (
      state_hash TEXT PRIMARY KEY,
      session_hash TEXT NOT NULL,
      target_email TEXT,
      expires_at INTEGER NOT NULL
    );
    CREATE TABLE sessions (session_hash TEXT PRIMARY KEY, expires_at INTEGER NOT NULL);
    INSERT INTO oauth_states VALUES ('state-hash', 'session-hash', NULL, 9999999999999);
  `)

  initializeDatabase(database)
  initializeDatabase(database)

  assert.deepEqual(
    database.prepare('SELECT provider, email, refresh_token FROM accounts').get(),
    { provider: 'google', email: 'person@example.com', refresh_token: 'encrypted-google-token' },
  )
  assert.equal(database.prepare('SELECT provider FROM oauth_states').get().provider, 'google')
  database.prepare('INSERT INTO accounts VALUES (?, ?, ?, ?)').run(
    'microsoft',
    'person@example.com',
    'encrypted-microsoft-token',
    '2026-01-02T00:00:00.000Z',
  )
  assert.equal(database.prepare('SELECT count(*) AS count FROM accounts').get().count, 2)
  database.close()
})
