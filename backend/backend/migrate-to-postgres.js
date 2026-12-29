const fs = require('fs');
const path = require('path');
const { Pool } = require('pg');

require('dotenv').config();

const databaseUrl = process.env.EDC_DATABASE_URL;
if (!databaseUrl) {
  console.error('Set EDC_DATABASE_URL before running PostgreSQL migration.');
  process.exit(1);
}

const dbFile = process.env.EDC_DB_FILE || path.join(__dirname, 'database.json');
if (!fs.existsSync(dbFile)) {
  console.error(`EDC database file not found: ${dbFile}`);
  process.exit(1);
}

const pool = new Pool({
  connectionString: databaseUrl,
  ssl: process.env.EDC_POSTGRES_SSL === 'true' ? { rejectUnauthorized: false } : undefined
});

(async () => {
  await pool.query(`
    CREATE TABLE IF NOT EXISTS edc_app_state (
      id SMALLINT PRIMARY KEY,
      data JSONB NOT NULL,
      updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    );
    CREATE TABLE IF NOT EXISTS edc_sessions (
      token_hash TEXT PRIMARY KEY,
      user_id TEXT NOT NULL,
      expires_at TIMESTAMPTZ NOT NULL,
      rotated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    );
    CREATE TABLE IF NOT EXISTS edc_login_attempts (
      id BIGSERIAL PRIMARY KEY,
      ip_address TEXT NOT NULL,
      username TEXT NOT NULL,
      successful BOOLEAN NOT NULL,
      attempted_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    );
  `);
  const data = JSON.parse(fs.readFileSync(dbFile, 'utf8'));
  await pool.query(
    'INSERT INTO edc_app_state (id, data) VALUES (1, $1::jsonb) ON CONFLICT (id) DO UPDATE SET data = EXCLUDED.data, updated_at = NOW()',
    [JSON.stringify(data)]
  );
  console.log(`Migrated ${dbFile} into PostgreSQL edc_app_state.`);
  await pool.end();
})().catch(async error => {
  console.error('PostgreSQL migration failed:', error.message);
  await pool.end();
  process.exit(1);
});
