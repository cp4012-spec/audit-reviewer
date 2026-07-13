"""SQLite 스키마·연결 (ERD / 설계서 §7 기준, Phase 1 저장소).

Phase 1 운영 테이블만 생성한다. procedure_check / procedure_checklist(Phase 2),
평가 저장소(6.10)는 범위 밖.
"""
import os
import sqlite3

DDL = """
CREATE TABLE IF NOT EXISTS engagement (
  engagement_id    TEXT PRIMARY KEY,
  company_id       TEXT,
  fiscal_year      TEXT,
  pm               REAL,
  amount_threshold REAL,
  rate_threshold   REAL,
  tolerance        REAL,
  framework        TEXT,
  industry         TEXT,
  created_at       TEXT,
  updated_at       TEXT
);

CREATE TABLE IF NOT EXISTS engagement_param_history (
  id            INTEGER PRIMARY KEY AUTOINCREMENT,
  engagement_id TEXT,
  changed_at    TEXT,
  params_json   TEXT
);

CREATE TABLE IF NOT EXISTS review_run (
  run_id        TEXT PRIMARY KEY,
  engagement_id TEXT NOT NULL,
  seq           INTEGER,
  executed_at   TEXT,
  input_file    TEXT,
  status        TEXT,
  FOREIGN KEY (engagement_id) REFERENCES engagement(engagement_id)
);

CREATE TABLE IF NOT EXISTS account_map (
  company_id            TEXT NOT NULL,
  original_account_name TEXT NOT NULL,
  std_account_code      TEXT,
  confidence            REAL,
  PRIMARY KEY (company_id, original_account_name)
);

CREATE TABLE IF NOT EXISTS evidence_ref (
  evidence_ref_id TEXT PRIMARY KEY,
  engagement_id   TEXT,
  source_doc_type TEXT,
  source_file     TEXT,
  sheet_name      TEXT,
  cell_addr       TEXT,
  cell_range      TEXT,
  raw_value       TEXT,
  parsed_at       TEXT
);

CREATE TABLE IF NOT EXISTS account_figure (
  account_figure_id  INTEGER PRIMARY KEY AUTOINCREMENT,
  engagement_id      TEXT NOT NULL,
  run_id             TEXT NOT NULL,
  source_doc_type    TEXT,
  source_file        TEXT,
  std_account_code   TEXT,
  account_name       TEXT,
  period             TEXT,
  amount             REAL,
  unit               TEXT,
  note               TEXT,
  qual_material_flag INTEGER DEFAULT 0,
  account_level      TEXT,
  evidence_ref_id    TEXT,
  FOREIGN KEY (evidence_ref_id) REFERENCES evidence_ref(evidence_ref_id),
  FOREIGN KEY (run_id) REFERENCES review_run(run_id),
  FOREIGN KEY (engagement_id) REFERENCES engagement(engagement_id)
);

CREATE TABLE IF NOT EXISTS finding (
  finding_id       TEXT PRIMARY KEY,
  engagement_id    TEXT NOT NULL,
  run_id           TEXT,
  finding_type     TEXT,
  std_account_code TEXT,
  review_comment   TEXT,
  basis            TEXT,
  recommendation   TEXT,
  severity         TEXT,
  evidence_ref_id  TEXT,
  source_engine    TEXT,
  is_finding       INTEGER DEFAULT 1,
  status           TEXT DEFAULT '미검토',
  reviewer         TEXT,
  reviewed_at      TEXT,
  reject_reason    TEXT,
  created_at       TEXT,
  FOREIGN KEY (engagement_id) REFERENCES engagement(engagement_id),
  FOREIGN KEY (run_id) REFERENCES review_run(run_id),
  FOREIGN KEY (evidence_ref_id) REFERENCES evidence_ref(evidence_ref_id)
);

CREATE INDEX IF NOT EXISTS ix_figure_run ON account_figure(engagement_id, run_id);
CREATE INDEX IF NOT EXISTS ix_finding_run ON finding(engagement_id, run_id);

CREATE TABLE IF NOT EXISTS checklist_input (
  engagement_id    TEXT NOT NULL,
  run_id           TEXT,
  account_code     TEXT NOT NULL,
  account_name     TEXT,
  procedures_json  TEXT,
  evidence_json    TEXT,
  created_at       TEXT,
  PRIMARY KEY (engagement_id, run_id, account_code)
);

CREATE TABLE IF NOT EXISTS procedure_check (
  engagement_id    TEXT NOT NULL,
  run_id           TEXT,
  account_code     TEXT NOT NULL,
  part             INTEGER,
  no               INTEGER,
  title            TEXT,
  assertions       TEXT,
  status           TEXT,
  note             TEXT,
  created_at       TEXT,
  PRIMARY KEY (engagement_id, run_id, account_code, part, no)
);
"""


def connect(db_path: str) -> sqlite3.Connection:
    parent = os.path.dirname(os.path.abspath(db_path))
    if parent:
        os.makedirs(parent, exist_ok=True)
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def init_db(conn: sqlite3.Connection) -> None:
    conn.executescript(DDL)
    conn.commit()
