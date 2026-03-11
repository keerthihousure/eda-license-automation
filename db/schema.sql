-- ============================================================
-- EDA License Management Database Schema
-- Author: Keerthi Housure Srinivas
-- Description: Stores EDA tool license records, expiry tracking,
--              alert history, and procurement action logs
-- ============================================================

CREATE TABLE IF NOT EXISTS licenses (
    license_id      TEXT PRIMARY KEY,
    tool_name       TEXT NOT NULL,
    vendor          TEXT NOT NULL,
    feature         TEXT NOT NULL,
    total_seats     INTEGER NOT NULL,
    used_seats      INTEGER DEFAULT 0,
    assigned_user   TEXT,
    assigned_team   TEXT,
    expiry_date     DATE NOT NULL,
    region          TEXT,
    status          TEXT DEFAULT 'Active',
    last_updated    TIMESTAMP DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS alert_log (
    alert_id        INTEGER PRIMARY KEY AUTOINCREMENT,
    license_id      TEXT NOT NULL,
    alert_type      TEXT NOT NULL,   -- 'CRITICAL', 'WARNING', 'INFO'
    days_to_expiry  INTEGER,
    alerted_on      TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    email_sent      BOOLEAN DEFAULT 0,
    recipients      TEXT,
    FOREIGN KEY (license_id) REFERENCES licenses(license_id)
);

CREATE TABLE IF NOT EXISTS procurement_actions (
    action_id       INTEGER PRIMARY KEY AUTOINCREMENT,
    license_id      TEXT NOT NULL,
    action_type     TEXT NOT NULL,   -- 'RENEWAL_REQUESTED', 'RENEWED', 'DECOMMISSIONED'
    action_date     TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    actioned_by     TEXT,
    notes           TEXT,
    FOREIGN KEY (license_id) REFERENCES licenses(license_id)
);

CREATE INDEX IF NOT EXISTS idx_expiry ON licenses(expiry_date);
CREATE INDEX IF NOT EXISTS idx_status ON licenses(status);
CREATE INDEX IF NOT EXISTS idx_vendor ON licenses(vendor);
