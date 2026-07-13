"""도메인 상수·열거값 (설계서 6.5 / 5.6 / 4.3 근거)."""

# record_finding.finding_type (6.5 enum)
FINDING_TYPES = (
    "숫자_불일치", "합계_오류", "증감사유_부족",
    "절차_누락", "절차_불충분", "프롬프트_인젝션_의심", "없음",
)
# evidence_ref_id 생략(null) 허용 유형 (6.5)
EVIDENCE_OPTIONAL_FINDING_TYPES = ("없음", "절차_누락")

SEVERITIES = ("High", "Medium", "Low")
SOURCE_ENGINES = ("rule", "ai")
FINDING_STATUSES = ("미검토", "채택", "반려")        # update_finding_status
PROCEDURE_STATUSES = ("수행확인", "불충분", "누락")   # Phase 2

PERIODS = ("당기", "전기")
SOURCE_DOC_TYPES = ("조서", "정산표", "PBC", "재무제표")

# 금액 단위 → '원' 환산 배수 (4.5)
UNIT_MULTIPLIERS = {
    "원": 1, "천원": 1_000, "천 원": 1_000,
    "백만원": 1_000_000, "백만 원": 1_000_000,
}

# 파라미터 기본값 (4.3)
DEFAULT_RATE_THRESHOLD = 0.05      # 변동률 임계치 5%
DEFAULT_AMOUNT_RATIO = 0.25        # 금액 임계치 = PM × 25%
DEFAULT_FRAMEWORK = "K-IFRS"

# 변동 분석 기준 원천 우선순위 (5.2 — 정산표를 기준 금액으로)
PRIMARY_SOURCE_PREFERENCE = ("정산표", "조서", "재무제표", "PBC")
