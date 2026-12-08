const fs = require("node:fs");
const path = require("node:path");
const { DatabaseSync } = require("node:sqlite");

const configuredDatabasePath = process.env.DATABASE_PATH
  ? path.isAbsolute(process.env.DATABASE_PATH)
    ? process.env.DATABASE_PATH
    : path.join(process.cwd(), process.env.DATABASE_PATH)
  : path.join(process.cwd(), "data", "vote-portal.sqlite");
const dataDirectory = path.dirname(configuredDatabasePath);
const databasePath = configuredDatabasePath;

fs.mkdirSync(dataDirectory, { recursive: true });

const db = new DatabaseSync(databasePath);

db.exec(`
  PRAGMA journal_mode = WAL;
  PRAGMA foreign_keys = ON;
  PRAGMA synchronous = NORMAL;
`);

function nowIso() {
  return new Date().toISOString();
}

function createNominationIndexes() {
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_nominations_voter_id ON nominations (voter_id);
    CREATE INDEX IF NOT EXISTS idx_nominations_access_code_id ON nominations (access_code_id);
    CREATE INDEX IF NOT EXISTS idx_nominations_access_code ON nominations (access_code);
    CREATE UNIQUE INDEX IF NOT EXISTS idx_nominations_application_number ON nominations (application_number);
    CREATE INDEX IF NOT EXISTS idx_nominations_staff_id ON nominations (staff_id);
    CREATE INDEX IF NOT EXISTS idx_nominations_position_id ON nominations (position_id);
    CREATE INDEX IF NOT EXISTS idx_nominations_status ON nominations (status);
  `);
}

function migrateNominationsTable() {
  const tableExists = db
    .prepare("SELECT name FROM sqlite_master WHERE type = 'table' AND name = 'nominations'")
    .get();

  if (!tableExists) {
    return;
  }

  const columns = db.prepare("PRAGMA table_info(nominations)").all();
  const columnMap = new Map(columns.map((column) => [column.name, column]));
  const voterIdColumn = columnMap.get("voter_id");
  const needsRebuild =
    !columnMap.has("access_code_id") ||
    !columnMap.has("access_code") ||
    voterIdColumn?.notnull === 1;

  if (!needsRebuild) {
    return;
  }

  db.exec(`
    ALTER TABLE nominations RENAME TO nominations_legacy;

    CREATE TABLE nominations (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      voter_id INTEGER,
      access_code_id INTEGER,
      access_code TEXT NOT NULL DEFAULT '',
      application_number TEXT NOT NULL DEFAULT '',
      position_id INTEGER NOT NULL,
      staff_id TEXT NOT NULL,
      full_name TEXT NOT NULL,
      phone_number TEXT NOT NULL,
      department TEXT NOT NULL DEFAULT '',
      photo_path TEXT NOT NULL DEFAULT '',
      bio TEXT NOT NULL DEFAULT '',
      manifesto TEXT NOT NULL DEFAULT '',
      proposer_name TEXT NOT NULL DEFAULT '',
      seconder_name TEXT NOT NULL DEFAULT '',
      declaration_accepted INTEGER NOT NULL DEFAULT 0 CHECK (declaration_accepted IN (0, 1)),
      status TEXT NOT NULL DEFAULT 'pending',
      admin_notes TEXT NOT NULL DEFAULT '',
      reviewed_at TEXT,
      reviewed_by TEXT NOT NULL DEFAULT '',
      published_candidate_id INTEGER,
      submitted_at TEXT NOT NULL,
      created_at TEXT NOT NULL,
      updated_at TEXT NOT NULL,
      UNIQUE(access_code_id),
      FOREIGN KEY (voter_id) REFERENCES voters (id) ON DELETE RESTRICT,
      FOREIGN KEY (position_id) REFERENCES positions (id) ON DELETE RESTRICT,
      FOREIGN KEY (published_candidate_id) REFERENCES candidates (id) ON DELETE SET NULL
    );
  `);

  db.exec(`
    INSERT INTO nominations (
      id,
      voter_id,
      access_code_id,
      access_code,
      application_number,
      position_id,
      staff_id,
      full_name,
      phone_number,
      department,
      photo_path,
      bio,
      manifesto,
      proposer_name,
      seconder_name,
      declaration_accepted,
      status,
      admin_notes,
      reviewed_at,
      reviewed_by,
      published_candidate_id,
      submitted_at,
      created_at,
      updated_at
    )
    SELECT
      id,
      voter_id,
      NULL,
      '',
      'APP-LEGACY-' || printf('%05d', id),
      position_id,
      staff_id,
      full_name,
      phone_number,
      department,
      photo_path,
      bio,
      manifesto,
      proposer_name,
      seconder_name,
      declaration_accepted,
      status,
      admin_notes,
      reviewed_at,
      reviewed_by,
      published_candidate_id,
      submitted_at,
      created_at,
      updated_at
    FROM nominations_legacy;

    DROP TABLE nominations_legacy;
  `);

}

function migrateNominationApplicationNumbers() {
  const tableExists = db
    .prepare("SELECT name FROM sqlite_master WHERE type = 'table' AND name = 'nominations'")
    .get();

  if (!tableExists) {
    return;
  }

  const columns = db.prepare("PRAGMA table_info(nominations)").all();
  const columnMap = new Map(columns.map((column) => [column.name, column]));

  if (!columnMap.has("application_number")) {
    db.exec(`
      ALTER TABLE nominations
      ADD COLUMN application_number TEXT NOT NULL DEFAULT '';
    `);
  }

  db.exec(`
    UPDATE nominations
    SET application_number = 'APP-LEGACY-' || printf('%05d', id)
    WHERE application_number = '';
  `);
}

function initDatabase(defaultElectionName) {
  db.exec(`
    CREATE TABLE IF NOT EXISTS settings (
      key TEXT PRIMARY KEY,
      value TEXT NOT NULL,
      updated_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS voters (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      staff_id TEXT NOT NULL UNIQUE,
      phone_number TEXT NOT NULL,
      first_name TEXT NOT NULL DEFAULT '',
      full_name TEXT NOT NULL DEFAULT '',
      department TEXT NOT NULL DEFAULT '',
      has_voted INTEGER NOT NULL DEFAULT 0 CHECK (has_voted IN (0, 1)),
      voted_at TEXT,
      created_at TEXT NOT NULL,
      updated_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS positions (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      name TEXT NOT NULL UNIQUE,
      sort_order INTEGER NOT NULL DEFAULT 0,
      is_active INTEGER NOT NULL DEFAULT 1 CHECK (is_active IN (0, 1)),
      created_at TEXT NOT NULL,
      updated_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS candidates (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      position_id INTEGER NOT NULL,
      name TEXT NOT NULL,
      photo_path TEXT NOT NULL DEFAULT '',
      bio TEXT NOT NULL DEFAULT '',
      sort_order INTEGER NOT NULL DEFAULT 0,
      is_active INTEGER NOT NULL DEFAULT 1 CHECK (is_active IN (0, 1)),
      created_at TEXT NOT NULL,
      updated_at TEXT NOT NULL,
      UNIQUE(position_id, name),
      FOREIGN KEY (position_id) REFERENCES positions (id) ON DELETE RESTRICT
    );

    CREATE TABLE IF NOT EXISTS ballots (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      voter_id INTEGER NOT NULL UNIQUE,
      submitted_at TEXT NOT NULL,
      ip_address TEXT NOT NULL DEFAULT '',
      user_agent TEXT NOT NULL DEFAULT '',
      created_at TEXT NOT NULL,
      FOREIGN KEY (voter_id) REFERENCES voters (id) ON DELETE RESTRICT
    );

    CREATE TABLE IF NOT EXISTS ballot_entries (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      ballot_id INTEGER NOT NULL,
      position_id INTEGER NOT NULL,
      candidate_id INTEGER NOT NULL,
      created_at TEXT NOT NULL,
      UNIQUE(ballot_id, position_id),
      FOREIGN KEY (ballot_id) REFERENCES ballots (id) ON DELETE CASCADE,
      FOREIGN KEY (position_id) REFERENCES positions (id) ON DELETE RESTRICT,
      FOREIGN KEY (candidate_id) REFERENCES candidates (id) ON DELETE RESTRICT
    );

    CREATE TABLE IF NOT EXISTS audit_logs (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      actor_type TEXT NOT NULL,
      actor_identifier TEXT NOT NULL,
      action TEXT NOT NULL,
      details_json TEXT NOT NULL DEFAULT '{}',
      ip_address TEXT NOT NULL DEFAULT '',
      user_agent TEXT NOT NULL DEFAULT '',
      created_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS admin_notifications (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      category TEXT NOT NULL DEFAULT 'system',
      priority TEXT NOT NULL DEFAULT 'normal',
      title TEXT NOT NULL,
      body TEXT NOT NULL DEFAULT '',
      link_url TEXT NOT NULL DEFAULT '',
      source_type TEXT NOT NULL DEFAULT '',
      source_id TEXT NOT NULL DEFAULT '',
      created_by TEXT NOT NULL DEFAULT '',
      read_at TEXT,
      created_at TEXT NOT NULL,
      updated_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS election_archives (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      election_name TEXT NOT NULL,
      phase TEXT NOT NULL DEFAULT 'closed',
      opens_at TEXT NOT NULL DEFAULT '',
      closes_at TEXT NOT NULL DEFAULT '',
      archived_at TEXT NOT NULL,
      total_voters INTEGER NOT NULL DEFAULT 0,
      votes_cast INTEGER NOT NULL DEFAULT 0,
      turnout_rate REAL NOT NULL DEFAULT 0,
      settings_json TEXT NOT NULL DEFAULT '{}',
      metrics_json TEXT NOT NULL DEFAULT '{}',
      results_json TEXT NOT NULL DEFAULT '[]'
    );

    CREATE TABLE IF NOT EXISTS observer_accounts (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      observer_id TEXT NOT NULL UNIQUE,
      full_name TEXT NOT NULL,
      organization TEXT NOT NULL,
      accreditation_number TEXT NOT NULL DEFAULT '',
      email TEXT NOT NULL DEFAULT '',
      phone_number TEXT NOT NULL DEFAULT '',
      password_hash TEXT NOT NULL,
      must_change_password INTEGER NOT NULL DEFAULT 1 CHECK (must_change_password IN (0, 1)),
      is_active INTEGER NOT NULL DEFAULT 1 CHECK (is_active IN (0, 1)),
      access_expires_at TEXT NOT NULL DEFAULT '',
      failed_login_attempts INTEGER NOT NULL DEFAULT 0,
      locked_until TEXT NOT NULL DEFAULT '',
      last_login_at TEXT,
      password_changed_at TEXT,
      created_by TEXT NOT NULL DEFAULT '',
      created_at TEXT NOT NULL,
      updated_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS observer_incidents (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      observer_account_id INTEGER NOT NULL,
      category TEXT NOT NULL DEFAULT 'general',
      title TEXT NOT NULL,
      details TEXT NOT NULL,
      status TEXT NOT NULL DEFAULT 'submitted',
      admin_notes TEXT NOT NULL DEFAULT '',
      submitted_at TEXT NOT NULL,
      reviewed_at TEXT,
      reviewed_by TEXT NOT NULL DEFAULT '',
      created_at TEXT NOT NULL,
      updated_at TEXT NOT NULL,
      FOREIGN KEY (observer_account_id) REFERENCES observer_accounts (id) ON DELETE CASCADE
    );

    CREATE INDEX IF NOT EXISTS idx_voters_has_voted ON voters (has_voted);
    CREATE INDEX IF NOT EXISTS idx_candidates_position_id ON candidates (position_id);
    CREATE INDEX IF NOT EXISTS idx_ballot_entries_candidate_id ON ballot_entries (candidate_id);
    CREATE INDEX IF NOT EXISTS idx_ballot_entries_position_id ON ballot_entries (position_id);
    CREATE INDEX IF NOT EXISTS idx_audit_logs_created_at ON audit_logs (created_at DESC);
    CREATE INDEX IF NOT EXISTS idx_admin_notifications_unread
      ON admin_notifications (read_at, created_at DESC);
    CREATE INDEX IF NOT EXISTS idx_admin_notifications_created
      ON admin_notifications (created_at DESC);
    CREATE INDEX IF NOT EXISTS idx_election_archives_archived_at
      ON election_archives (archived_at DESC);
    CREATE INDEX IF NOT EXISTS idx_observer_accounts_active
      ON observer_accounts (is_active, access_expires_at);
    CREATE INDEX IF NOT EXISTS idx_observer_accounts_last_login
      ON observer_accounts (last_login_at DESC);
    CREATE INDEX IF NOT EXISTS idx_observer_incidents_status
      ON observer_incidents (status, submitted_at DESC);
    CREATE INDEX IF NOT EXISTS idx_observer_incidents_account
      ON observer_incidents (observer_account_id, submitted_at DESC);
  `);

  db.exec(`
    CREATE TABLE IF NOT EXISTS nominations (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      voter_id INTEGER,
      access_code_id INTEGER,
      access_code TEXT NOT NULL DEFAULT '',
      application_number TEXT NOT NULL DEFAULT '',
      position_id INTEGER NOT NULL,
      staff_id TEXT NOT NULL,
      full_name TEXT NOT NULL,
      phone_number TEXT NOT NULL,
      department TEXT NOT NULL DEFAULT '',
      photo_path TEXT NOT NULL DEFAULT '',
      bio TEXT NOT NULL DEFAULT '',
      manifesto TEXT NOT NULL DEFAULT '',
      proposer_name TEXT NOT NULL DEFAULT '',
      seconder_name TEXT NOT NULL DEFAULT '',
      declaration_accepted INTEGER NOT NULL DEFAULT 0 CHECK (declaration_accepted IN (0, 1)),
      status TEXT NOT NULL DEFAULT 'pending',
      admin_notes TEXT NOT NULL DEFAULT '',
      reviewed_at TEXT,
      reviewed_by TEXT NOT NULL DEFAULT '',
      published_candidate_id INTEGER,
      submitted_at TEXT NOT NULL,
      created_at TEXT NOT NULL,
      updated_at TEXT NOT NULL,
      UNIQUE(access_code_id),
      FOREIGN KEY (voter_id) REFERENCES voters (id) ON DELETE RESTRICT,
      FOREIGN KEY (position_id) REFERENCES positions (id) ON DELETE RESTRICT,
      FOREIGN KEY (published_candidate_id) REFERENCES candidates (id) ON DELETE SET NULL
    );

    CREATE TABLE IF NOT EXISTS nomination_access_codes (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      code TEXT NOT NULL UNIQUE,
      status TEXT NOT NULL DEFAULT 'unused',
      linked_nomination_id INTEGER,
      used_at TEXT,
      notes TEXT NOT NULL DEFAULT '',
      created_at TEXT NOT NULL,
      updated_at TEXT NOT NULL
    );

    CREATE INDEX IF NOT EXISTS idx_nomination_access_codes_status
      ON nomination_access_codes (status);
    CREATE INDEX IF NOT EXISTS idx_nomination_access_codes_linked_nomination_id
      ON nomination_access_codes (linked_nomination_id);
  `);

  migrateNominationsTable();
  migrateNominationApplicationNumbers();
  createNominationIndexes();

  const voterColumns = db.prepare("PRAGMA table_info(voters)").all();
  if (!voterColumns.some((column) => column.name === "first_name")) {
    db.exec("ALTER TABLE voters ADD COLUMN first_name TEXT NOT NULL DEFAULT ''");
  }
  db.exec("UPDATE voters SET first_name = trim(substr(full_name, 1, instr(trim(full_name) || ' ', ' ') - 1)) WHERE trim(first_name) = '' AND trim(full_name) <> ''");

  const defaults = [
    ["election_name", defaultElectionName || "Organization Election Portal"],
    ["election_phase", "setup"],
    ["opens_at", ""],
    ["closes_at", ""],
    ["results_visibility", "after_close"],
    ["theme_name", "heritage"],
    ["declaration_title", "Official Declaration Block"],
    ["committee_name", "Election Committee"],
    ["chairman_name", ""],
    ["secretary_name", ""],
    ["chairman_signature_path", ""],
    ["secretary_signature_path", ""],
    ["nomination_phase", "setup"],
    ["nomination_opens_at", ""],
    ["nomination_closes_at", ""],
    ["admin_2fa_enabled", "false"],
    ["admin_2fa_secret", ""],
    ["otp_provider", ""],
    ["otp_ttl_minutes", "10"],
    ["otp_resend_cooldown_seconds", "30"],
    ["arkesel_api_key", ""],
    ["arkesel_sender_id", ""],
    ["arkesel_otp_message", "Your OTP code is %otp_code%. It expires in %expiry% minutes."],
    ["results_sms_auto_enabled", "false"],
    ["results_sms_auto_last_attempt_at", ""],
    ["results_sms_auto_last_attempt_fingerprint", ""],
    ["results_sms_last_sent_at", ""],
    ["results_sms_last_fingerprint", ""],
    ["results_sms_last_success_count", "0"],
    ["results_sms_last_failure_count", "0"],
    ["captcha_enabled", "false"],
    ["captcha_site_key", ""],
    ["captcha_secret_key", ""],
    ["captcha_protect_voter_login", "true"],
    ["captcha_protect_admin_login", "true"],
    ["captcha_protect_observer_login", "true"],
    ["captcha_protect_nomination", "true"],
  ];

  for (const [key, value] of defaults) {
    const existing = db.prepare("SELECT key FROM settings WHERE key = ?").get(key);
    if (!existing) {
      const timestamp = nowIso();
      db.prepare(
        "INSERT INTO settings (key, value, updated_at) VALUES (?, ?, ?)",
      ).run(key, String(value), timestamp);
    }
  }
}

function getAllSettings() {
  const rows = db.prepare("SELECT key, value FROM settings").all();
  return rows.reduce((accumulator, row) => {
    accumulator[row.key] = row.value;
    return accumulator;
  }, {});
}

function setSetting(key, value) {
  const timestamp = nowIso();
  db.prepare(`
    INSERT INTO settings (key, value, updated_at)
    VALUES (?, ?, ?)
    ON CONFLICT(key) DO UPDATE SET
      value = excluded.value,
      updated_at = excluded.updated_at
  `).run(key, String(value ?? ""), timestamp);
}

function runTransaction(callback) {
  db.exec("BEGIN IMMEDIATE");

  try {
    const result = callback(db);
    db.exec("COMMIT");
    return result;
  } catch (error) {
    db.exec("ROLLBACK");
    throw error;
  }
}

module.exports = {
  databasePath,
  db,
  getAllSettings,
  initDatabase,
  nowIso,
  runTransaction,
  setSetting,
};
