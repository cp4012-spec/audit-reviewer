"""데이터 접근 계층 (설계서 §7). run_id는 서버가 '현재 run'으로 자동 귀속한다(6.3)."""
import json
import uuid
from datetime import datetime, timezone

from . import db as _db
from .models import DEFAULT_RATE_THRESHOLD, DEFAULT_AMOUNT_RATIO, DEFAULT_FRAMEWORK


def _now() -> str:
    return datetime.now(timezone.utc).isoformat()


def _uid() -> str:
    return uuid.uuid4().hex


class Store:
    def __init__(self, db_path: str):
        self.db_path = db_path
        self.conn = _db.connect(db_path)
        _db.init_db(self.conn)

    def close(self):
        self.conn.close()

    def commit(self):
        self.conn.commit()

    # ------- Engagement / 파라미터 (4.3) -------
    def set_engagement_params(self, engagement_id, pm, amount_threshold=None,
                              rate_threshold=DEFAULT_RATE_THRESHOLD, tolerance=0.0,
                              framework=DEFAULT_FRAMEWORK, industry="",
                              company_id="", fiscal_year=""):
        if amount_threshold is None:
            amount_threshold = float(pm) * DEFAULT_AMOUNT_RATIO
        company_id = company_id or engagement_id  # MVP: 미지정 시 engagement를 회사 범위로
        now = _now()
        exists = self.conn.execute(
            "SELECT 1 FROM engagement WHERE engagement_id=?", (engagement_id,)
        ).fetchone()
        if exists:
            self.conn.execute(
                """UPDATE engagement SET company_id=?, fiscal_year=?, pm=?, amount_threshold=?,
                   rate_threshold=?, tolerance=?, framework=?, industry=?, updated_at=?
                   WHERE engagement_id=?""",
                (company_id, fiscal_year, pm, amount_threshold, rate_threshold,
                 tolerance, framework, industry, now, engagement_id))
        else:
            self.conn.execute(
                """INSERT INTO engagement(engagement_id, company_id, fiscal_year, pm,
                   amount_threshold, rate_threshold, tolerance, framework, industry,
                   created_at, updated_at) VALUES(?,?,?,?,?,?,?,?,?,?,?)""",
                (engagement_id, company_id, fiscal_year, pm, amount_threshold, rate_threshold,
                 tolerance, framework, industry, now, now))
        params = dict(engagement_id=engagement_id, company_id=company_id, fiscal_year=fiscal_year,
                      pm=pm, amount_threshold=amount_threshold, rate_threshold=rate_threshold,
                      tolerance=tolerance, framework=framework, industry=industry)
        self.conn.execute(
            "INSERT INTO engagement_param_history(engagement_id, changed_at, params_json) VALUES(?,?,?)",
            (engagement_id, now, json.dumps(params, ensure_ascii=False)))
        self.conn.commit()
        return params

    def get_engagement(self, engagement_id):
        row = self.conn.execute(
            "SELECT * FROM engagement WHERE engagement_id=?", (engagement_id,)).fetchone()
        return dict(row) if row else None

    def company_of(self, engagement_id):
        e = self.get_engagement(engagement_id)
        return (e or {}).get("company_id") or engagement_id

    # ------- ReviewRun (재검토 차수) -------
    def create_review_run(self, engagement_id, input_file):
        seq = self.conn.execute(
            "SELECT COUNT(*) c FROM review_run WHERE engagement_id=?", (engagement_id,)
        ).fetchone()["c"] + 1
        run_id = _uid()
        self.conn.execute(
            "INSERT INTO review_run(run_id, engagement_id, seq, executed_at, input_file, status) VALUES(?,?,?,?,?,?)",
            (run_id, engagement_id, seq, _now(), input_file, "ingested"))
        self.conn.commit()
        return run_id, seq

    def current_run(self, engagement_id):
        row = self.conn.execute(
            "SELECT run_id FROM review_run WHERE engagement_id=? ORDER BY seq DESC LIMIT 1",
            (engagement_id,)).fetchone()
        return row["run_id"] if row else None

    # ------- EvidenceRef / AccountFigure -------
    def add_evidence_ref(self, engagement_id, source_doc_type, source_file, sheet_name, cell_addr, raw_value):
        eid = _uid()
        self.conn.execute(
            """INSERT INTO evidence_ref(evidence_ref_id, engagement_id, source_doc_type, source_file,
               sheet_name, cell_addr, cell_range, raw_value, parsed_at) VALUES(?,?,?,?,?,?,?,?,?)""",
            (eid, engagement_id, source_doc_type, source_file, sheet_name, cell_addr, cell_addr,
             str(raw_value), _now()))
        return eid

    def add_account_figure(self, engagement_id, run_id, rec, amount_norm, evidence_ref_id):
        self.conn.execute(
            """INSERT INTO account_figure(engagement_id, run_id, source_doc_type, source_file,
               std_account_code, account_name, period, amount, unit, note, qual_material_flag,
               account_level, evidence_ref_id) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (engagement_id, run_id, rec["source_doc_type"], rec["source_file"], rec["std_account_code"],
             rec["account_name"], rec["period"], amount_norm, rec["unit"], rec["note"],
             1 if rec["qual_material_flag"] else 0, rec["account_level"], evidence_ref_id))

    def get_figures(self, engagement_id, run_id):
        rows = self.conn.execute(
            "SELECT * FROM account_figure WHERE engagement_id=? AND run_id=?",
            (engagement_id, run_id)).fetchall()
        return [dict(r) for r in rows]

    # ------- AccountMap (4.2) -------
    def confirm_account_map(self, company_id, original_account_name, std_account_code, confidence=1.0):
        self.conn.execute(
            """INSERT INTO account_map(company_id, original_account_name, std_account_code, confidence)
               VALUES(?,?,?,?)
               ON CONFLICT(company_id, original_account_name)
               DO UPDATE SET std_account_code=excluded.std_account_code, confidence=excluded.confidence""",
            (company_id, original_account_name, std_account_code, confidence))
        self.conn.commit()
        return f"{company_id}:{original_account_name} -> {std_account_code}"

    def get_std_code(self, company_id, original_account_name):
        row = self.conn.execute(
            "SELECT std_account_code FROM account_map WHERE company_id=? AND original_account_name=?",
            (company_id, original_account_name)).fetchone()
        return row["std_account_code"] if row else None

    # ------- Finding -------
    def save_finding(self, source_engine, engagement_id, account, finding_type, severity,
                     review_comment, basis, recommendation, evidence_ref_id,
                     is_finding=True, run_id=None):
        run_id = run_id or self.current_run(engagement_id)
        if run_id is None:
            raise ValueError("현재 ReviewRun이 없습니다. 먼저 ingest_standard_sheet로 적재하세요(6.3/§7).")
        fid = _uid()
        self.conn.execute(
            """INSERT INTO finding(finding_id, engagement_id, run_id, finding_type, std_account_code,
               review_comment, basis, recommendation, severity, evidence_ref_id, source_engine,
               is_finding, status, created_at) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (fid, engagement_id, run_id, finding_type, account, review_comment, basis, recommendation,
             severity, evidence_ref_id, source_engine, 1 if is_finding else 0, "미검토", _now()))
        self.conn.commit()
        return fid

    def record_ai_finding(self, engagement_id, account, finding_type, severity,
                          review_comment, basis, recommendation, evidence_ref_id=None):
        """record_finding(6.5) 도구 로직: 스키마 검증 + source_engine='ai' + '없음' 제외.

        MCP 서버와 테스트가 공유한다(mcp 미설치 환경에서도 검증 가능).
        """
        from .schemas import validate_finding
        payload = dict(engagement_id=engagement_id, account=account, finding_type=finding_type,
                       severity=severity, review_comment=review_comment, basis=basis,
                       recommendation=recommendation, evidence_ref_id=evidence_ref_id)
        validate_finding(payload)
        is_finding = finding_type != "없음"
        return self.save_finding(source_engine="ai", is_finding=is_finding, **payload)

    def get_findings(self, engagement_id, run_id=None, only_findings=True):
        run_id = run_id or self.current_run(engagement_id)
        q = "SELECT * FROM finding WHERE engagement_id=? AND run_id=?"
        if only_findings:
            q += " AND is_finding=1"
        q += " ORDER BY severity, finding_id"
        rows = self.conn.execute(q, (engagement_id, run_id)).fetchall()
        return [dict(r) for r in rows]

    def update_finding_status(self, finding_id, status, reviewer, reject_reason=""):
        self.conn.execute(
            "UPDATE finding SET status=?, reviewer=?, reviewed_at=?, reject_reason=? WHERE finding_id=?",
            (status, reviewer, _now(), reject_reason, finding_id))
        self.conn.commit()
        return finding_id

    def workpaper_note(self, engagement_id, run_id, account):
        """증감사유 재료는 조서(총괄표 롤포워드·Memo 서술)에서 온다. 정산표는 대사용이라 note가
        비어 있으므로, 조서 원천의 note를 우선 싣는다(5.3, 판단은 AI가)."""
        row = self.conn.execute(
            """SELECT note FROM account_figure
               WHERE engagement_id=? AND run_id=? AND std_account_code=? AND source_doc_type='조서'
                 AND note IS NOT NULL AND TRIM(note)<>''
               ORDER BY CASE period WHEN '당기' THEN 0 ELSE 1 END LIMIT 1""",
            (engagement_id, run_id, account)).fetchone()
        return row["note"] if row else None

    # ------- 계정 맥락 (AI 호스트 입력, 5.3) -------
    def account_context(self, engagement_id, account):
        from .analysis import account_variances
        run_id = self.current_run(engagement_id)
        if run_id is None:
            return {"engagement_id": engagement_id, "account": account, "found": False,
                    "reason": "적재된 run 없음"}
        figs = self.get_figures(engagement_id, run_id)
        rec = next((v for v in account_variances(figs) if v["std_account_code"] == account), None)
        if not rec:
            return {"engagement_id": engagement_id, "account": account, "found": False}
        note = self.workpaper_note(engagement_id, run_id, account) or rec.get("note")
        return {
            "engagement_id": engagement_id, "account": account, "found": True,
            "account_name": rec.get("account_name"),
            "prev": rec.get("prev"), "curr": rec.get("curr"),
            "delta": rec.get("delta"), "rate": rec.get("rate"),
            "direction": rec.get("direction"), "kind": rec.get("kind"),
            "note": note, "qual_material_flag": bool(rec.get("qual_material_flag")),
            "evidence_ref_id": rec.get("evidence_ref_id"),
        }

    # ------- 감사절차 체크리스트 (한공회 4000, 계산·정리는 코드가·판단은 AI가) -------
    def save_checklist_input(self, engagement_id, run_id, account_code, account_name, procedures, evidence):
        """계정별 절차목록 + 조서증거를 취입 시 저장(호스트가 판정할 입력)."""
        run_id = run_id or self.current_run(engagement_id)
        if not run_id:  # run_id NULL은 PK 중복제거가 안 돼 유령행이 쌓인다 — 명시적으로 차단
            raise ValueError("run_id가 없습니다 — ingest 성공 후 저장하세요.")
        self.conn.execute(
            """INSERT OR REPLACE INTO checklist_input
               (engagement_id, run_id, account_code, account_name, procedures_json, evidence_json, created_at)
               VALUES(?,?,?,?,?,?,?)""",
            (engagement_id, run_id, account_code, account_name,
             json.dumps(procedures, ensure_ascii=False), json.dumps(evidence, ensure_ascii=False), _now()))
        self.conn.commit()

    def get_checklist_input(self, engagement_id, account_code, run_id=None):
        run_id = run_id or self.current_run(engagement_id)
        row = self.conn.execute(
            "SELECT * FROM checklist_input WHERE engagement_id=? AND run_id=? AND account_code=?",
            (engagement_id, run_id, account_code)).fetchone()
        if not row:
            return None
        return {"account_code": account_code, "account_name": row["account_name"],
                "procedures": json.loads(row["procedures_json"] or "[]"),
                "evidence": json.loads(row["evidence_json"] or "{}")}

    def list_checklist_accounts(self, engagement_id, run_id=None):
        run_id = run_id or self.current_run(engagement_id)
        rows = self.conn.execute(
            "SELECT account_code, account_name FROM checklist_input WHERE engagement_id=? AND run_id=? ORDER BY rowid",
            (engagement_id, run_id)).fetchall()
        return [dict(r) for r in rows]

    def save_procedure_checks(self, engagement_id, account_code, checks, run_id=None):
        """호스트의 절차별 판정(수행/미수행/해당없음) 저장.

        같은 (part,no)를 다시 저장하면 상태·비고는 갱신하되, title·경영진주장은
        새 값이 비어 있으면 기존 값을 보존한다(부분 재저장 시 유실 방지, COALESCE).
        """
        run_id = run_id or self.current_run(engagement_id)
        if not run_id:  # run_id NULL은 PK 중복제거가 안 돼 유령행이 쌓인다 — 명시적으로 차단
            raise ValueError("run_id가 없습니다 — ingest 성공 후 저장하세요.")
        now = _now()
        for c in checks:
            self.conn.execute(
                """INSERT INTO procedure_check
                   (engagement_id, run_id, account_code, part, no, title, assertions, status, note, created_at)
                   VALUES(?,?,?,?,?,?,?,?,?,?)
                   ON CONFLICT(engagement_id, run_id, account_code, part, no) DO UPDATE SET
                     title=COALESCE(excluded.title, procedure_check.title),
                     assertions=COALESCE(excluded.assertions, procedure_check.assertions),
                     status=excluded.status, note=excluded.note, created_at=excluded.created_at""",
                (engagement_id, run_id, account_code, c.get("part"), c.get("no"),
                 c.get("title"), c.get("assertions"), c.get("status"), c.get("note"), now))
        self.conn.commit()
        return len(checks)

    def get_procedure_checks(self, engagement_id, run_id=None):
        run_id = run_id or self.current_run(engagement_id)
        rows = self.conn.execute(
            "SELECT * FROM procedure_check WHERE engagement_id=? AND run_id=? ORDER BY account_code, part, no",
            (engagement_id, run_id)).fetchall()
        return [dict(r) for r in rows]
