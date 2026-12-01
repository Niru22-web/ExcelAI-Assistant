-- Excel AI Assistant local database, schema version 1.
-- The database stores settings, metadata about operations and the formula library.
-- It never stores workbook cell values.
CREATE TABLE IF NOT EXISTS settings (
    key         TEXT PRIMARY KEY NOT NULL,
    value       TEXT,
    updated_at  TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS history (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    ts          TEXT NOT NULL,
    kind        TEXT NOT NULL,          -- analysis | formula | pivot | refresh
    title       TEXT NOT NULL,
    detail      TEXT,
    workbook    TEXT,
    sheet       TEXT,
    success     INTEGER NOT NULL DEFAULT 1
);
CREATE INDEX IF NOT EXISTS ix_history_ts ON history(ts DESC);
CREATE INDEX IF NOT EXISTS ix_history_kind ON history(kind, ts DESC);

CREATE TABLE IF NOT EXISTS formula_library (
    name        TEXT PRIMARY KEY NOT NULL,
    category    TEXT NOT NULL,
    min_level   INTEGER NOT NULL,
    volatile    INTEGER NOT NULL DEFAULT 0,
    arguments   TEXT,
    description TEXT NOT NULL,
    example     TEXT,
    source      TEXT NOT NULL DEFAULT 'builtin'   -- builtin | user
);

CREATE TABLE IF NOT EXISTS saved_formulas (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    ts          TEXT NOT NULL,
    request     TEXT,
    title       TEXT,
    formula     TEXT NOT NULL
);
