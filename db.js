const fs = require('fs');
const path = require('path');
const Database = require('better-sqlite3');
const { config } = require('./config');

const STATES = Object.freeze({
  DRAFT_CREATED: 'DRAFT_CREATED',
  WAITING_A: 'WAITING_A',
  WAITING_B: 'WAITING_B',
  DONE: 'DONE',
});

let dbInstance = null;

function ensureDbDir(dbPath) {
  if (dbPath === ':memory:') return;
  const dir = path.dirname(dbPath);
  if (!fs.existsSync(dir)) {
    fs.mkdirSync(dir, { recursive: true });
  }
}

function initDb(dbPath = config.paths.dbPath) {
  if (dbInstance) {
    return dbInstance;
  }

  ensureDbDir(dbPath);
  const db = new Database(dbPath);
  db.pragma('journal_mode = WAL');

  db.exec(`
    CREATE TABLE IF NOT EXISTS runs (
      run_id TEXT PRIMARY KEY,
      week_date TEXT NOT NULL,
      state TEXT NOT NULL CHECK (state IN ('DRAFT_CREATED', 'WAITING_A', 'WAITING_B', 'DONE')),
      current_pptx_path TEXT NOT NULL,
      change_log TEXT NOT NULL DEFAULT '[]',
      created_at TEXT NOT NULL DEFAULT (datetime('now')),
      updated_at TEXT NOT NULL DEFAULT (datetime('now'))
    );
  `);

  dbInstance = db;
  return dbInstance;
}

function getDb() {
  if (!dbInstance) {
    return initDb();
  }
  return dbInstance;
}

function closeDb() {
  if (dbInstance) {
    dbInstance.close();
    dbInstance = null;
  }
}

function mapRunRow(row) {
  if (!row) return null;
  let parsedLog = [];
  try {
    parsedLog = JSON.parse(row.change_log || '[]');
  } catch {
    parsedLog = [];
  }
  return {
    runId: row.run_id,
    weekDate: row.week_date,
    state: row.state,
    currentPptxPath: row.current_pptx_path,
    changeLog: parsedLog,
    createdAt: row.created_at,
    updatedAt: row.updated_at,
  };
}

function createRun({ runId, weekDate, state = STATES.DRAFT_CREATED, currentPptxPath, changeLog = [] }) {
  if (!Object.values(STATES).includes(state)) {
    throw new Error(`Invalid state: ${state}`);
  }
  const db = getDb();
  const stmt = db.prepare(`
    INSERT INTO runs (run_id, week_date, state, current_pptx_path, change_log)
    VALUES (@runId, @weekDate, @state, @currentPptxPath, @changeLog)
  `);
  stmt.run({
    runId,
    weekDate,
    state,
    currentPptxPath,
    changeLog: JSON.stringify(changeLog),
  });
  return getRun(runId);
}

function getRun(runId) {
  const db = getDb();
  const row = db.prepare('SELECT * FROM runs WHERE run_id = ?').get(runId);
  return mapRunRow(row);
}

function getActiveRuns() {
  const db = getDb();
  const rows = db
    .prepare('SELECT * FROM runs WHERE state != ? ORDER BY created_at ASC')
    .all(STATES.DONE);
  return rows.map(mapRunRow);
}

function getAllRuns() {
  const db = getDb();
  const rows = db.prepare('SELECT * FROM runs ORDER BY created_at DESC').all();
  return rows.map(mapRunRow);
}

function updateRun(runId, { state, currentPptxPath, changeLog }) {
  const existing = getRun(runId);
  if (!existing) {
    throw new Error(`Run not found: ${runId}`);
  }

  const nextState = state ?? existing.state;
  if (!Object.values(STATES).includes(nextState)) {
    throw new Error(`Invalid state: ${nextState}`);
  }

  const nextPath = currentPptxPath ?? existing.currentPptxPath;
  const nextLog = changeLog ?? existing.changeLog;

  const db = getDb();
  db.prepare(`
    UPDATE runs
    SET state = @state,
        current_pptx_path = @currentPptxPath,
        change_log = @changeLog,
        updated_at = datetime('now')
    WHERE run_id = @runId
  `).run({
    runId,
    state: nextState,
    currentPptxPath: nextPath,
    changeLog: JSON.stringify(nextLog),
  });

  return getRun(runId);
}

function appendChangeLog(runId, entry) {
  const existing = getRun(runId);
  if (!existing) {
    throw new Error(`Run not found: ${runId}`);
  }
  const nextLog = [...existing.changeLog, entry];
  return updateRun(runId, { changeLog: nextLog });
}

module.exports = {
  STATES,
  initDb,
  getDb,
  closeDb,
  createRun,
  getRun,
  getActiveRuns,
  getAllRuns,
  updateRun,
  appendChangeLog,
};

