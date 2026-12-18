export function initializeDatabase(database) {
  database.exec(`
    CREATE TABLE IF NOT EXISTS accounts (
      email TEXT PRIMARY KEY COLLATE NOCASE,
      refresh_token TEXT NOT NULL,
      connected_at TEXT NOT NULL
    );
    CREATE TABLE IF NOT EXISTS oauth_states (
      state_hash TEXT PRIMARY KEY,
      session_hash TEXT NOT NULL,
      target_email TEXT,
      expires_at INTEGER NOT NULL
    );
    CREATE TABLE IF NOT EXISTS sessions (
      session_hash TEXT PRIMARY KEY,
      expires_at INTEGER NOT NULL
    );
  `)

  const accountColumns = database.prepare('PRAGMA table_info(accounts)').all()
  if (!accountColumns.some((column) => column.name === 'provider')) {
    database.transaction(() => {
      database.exec(`
        ALTER TABLE accounts RENAME TO accounts_legacy;
        CREATE TABLE accounts (
          provider TEXT NOT NULL,
          email TEXT NOT NULL COLLATE NOCASE,
          refresh_token TEXT NOT NULL,
          connected_at TEXT NOT NULL,
          PRIMARY KEY (provider, email)
        );
        INSERT INTO accounts (provider, email, refresh_token, connected_at)
          SELECT 'google', email, refresh_token, connected_at FROM accounts_legacy;
        DROP TABLE accounts_legacy;
      `)
    })()
  }

  const oauthStateColumns = database.prepare('PRAGMA table_info(oauth_states)').all()
  if (!oauthStateColumns.some((column) => column.name === 'provider')) {
    database.exec("ALTER TABLE oauth_states ADD COLUMN provider TEXT NOT NULL DEFAULT 'google'")
  }
}
