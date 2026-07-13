"""의존성 주입 (설계서 6.6). mcp_server가 사용하는 단일 인스턴스 묶음.

DB·리포트 경로는 환경변수(AUDIT_DB, AUDIT_REPORTS)로 재정의할 수 있다.
"""
import os

from .store import Store
from .rule_engine import RuleEngine
from .reporter import Reporter

_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DB_PATH = os.environ.get("AUDIT_DB", os.path.join(_ROOT, "data", "audit.db"))
REPORT_DIR = os.environ.get("AUDIT_REPORTS", os.path.join(_ROOT, "reports"))

store = Store(DB_PATH)
rule_engine = RuleEngine(store)
reporter = Reporter(store, REPORT_DIR)
kb = None  # 체크리스트 지식베이스는 Phase 2
