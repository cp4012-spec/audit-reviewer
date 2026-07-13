"""record_finding 입력 스키마 (설계서 6.5) + 검증.

jsonschema가 설치돼 있으면 구조 검증에 사용하고, 없으면 내장 폴백 검증을 쓴다.
어느 경로든 '없음'·'절차_누락'을 제외한 유형은 evidence_ref_id를 필수로 강제한다.
"""
from .models import FINDING_TYPES, SEVERITIES, EVIDENCE_OPTIONAL_FINDING_TYPES

FINDING_SCHEMA = {
    "type": "object",
    "properties": {
        "engagement_id": {"type": "string"},
        "account": {"type": "string"},          # std_account_code
        "finding_type": {"type": "string", "enum": list(FINDING_TYPES)},
        "severity": {"type": "string", "enum": list(SEVERITIES)},
        "review_comment": {"type": "string"},
        "basis": {"type": "string"},
        "recommendation": {"type": "string"},
        # '없음'·'절차_누락'은 근거 위치가 없어 null 가능 (조건부 필수는 아래 validate_finding)
        "evidence_ref_id": {"type": ["string", "null"]},
    },
    "required": ["engagement_id", "account", "finding_type", "severity",
                 "review_comment", "basis", "recommendation"],
    "additionalProperties": False,
}

try:
    import jsonschema as _jsonschema
except ImportError:  # 폴백 (설치 불필요)
    _jsonschema = None


def validate_finding(payload: dict) -> bool:
    """FINDING_SCHEMA로 구조 검증 + evidence_ref_id 조건부 필수 검증. 위반 시 예외."""
    if _jsonschema is not None:
        _jsonschema.validate(payload, FINDING_SCHEMA)
    else:
        _fallback_validate(payload)

    ft = payload.get("finding_type")
    if ft not in EVIDENCE_OPTIONAL_FINDING_TYPES and not payload.get("evidence_ref_id"):
        raise ValueError(f"evidence_ref_id는 finding_type='{ft}'에서 필수입니다(6.5).")
    return True


def _fallback_validate(payload: dict) -> None:
    if not isinstance(payload, dict):
        raise ValueError("payload는 object여야 합니다.")
    allowed = set(FINDING_SCHEMA["properties"])
    extra = set(payload) - allowed
    if extra:
        raise ValueError(f"허용되지 않은 필드: {sorted(extra)} (additionalProperties=false)")
    for req in FINDING_SCHEMA["required"]:
        if req not in payload:
            raise ValueError(f"필수 필드 누락: {req}")
    for fld in ("engagement_id", "account", "review_comment", "basis",
                "recommendation", "finding_type", "severity"):
        if fld in payload and not isinstance(payload[fld], str):
            raise ValueError(f"{fld}는 문자열이어야 합니다.")
    if payload["finding_type"] not in FINDING_TYPES:
        raise ValueError(f"finding_type enum 위반: {payload['finding_type']!r}")
    if payload["severity"] not in SEVERITIES:
        raise ValueError(f"severity enum 위반: {payload['severity']!r}")
    er = payload.get("evidence_ref_id")
    if er is not None and not isinstance(er, str):
        raise ValueError("evidence_ref_id는 string 또는 null이어야 합니다.")
