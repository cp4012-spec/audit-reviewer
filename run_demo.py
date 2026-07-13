"""엔드투엔드 데모 (MCP 없이 결정적 엔진만으로 전체 흐름 확인).

실행: py -3 run_demo.py
호스트(Claude)가 하는 증감사유 판단은 여기서 '가상'으로 record_finding 한 건을 넣어 시연한다.
"""
import os

from audit_reviewer.store import Store
from audit_reviewer.rule_engine import RuleEngine
from audit_reviewer.reporter import Reporter
from audit_reviewer.schemas import validate_finding

HERE = os.path.dirname(os.path.abspath(__file__))
DB = os.path.join(HERE, "data", "demo.db")
SAMPLE = os.path.join(HERE, "samples", "standard_E-001.csv")
REPORTS = os.path.join(HERE, "reports")


def main():
    if os.path.exists(DB):
        os.remove(DB)
    store = Store(DB)
    engine = RuleEngine(store)
    reporter = Reporter(store, REPORTS)

    print("== 1) 파라미터 입력 ==")
    print(store.set_engagement_params("E-001", pm=1_000_000_000, framework="K-IFRS",
                                      industry="제조업", company_id="C-01", fiscal_year="FY25"))

    print("\n== 2) 표준시트 적재 ==")
    print(engine.ingest("E-001", SAMPLE))

    print("\n== 3) 숫자 불일치(5.1) ==")
    for x in engine.inconsistencies("E-001"):
        print(f"  - {x['std_account_code']} {x['period']}: 최대차이 {x['max_diff']:,.0f} → {x['severity']}")

    print("\n== 4) 유의적 변동(5.2) ==")
    sv = engine.significant_variances("E-001")
    for v in sv:
        print(f"  - {v['std_account_code']}: {v['reason']} (전기 {v['prev']:,} → 당기 {v['curr']:,})"
              if v.get("prev") is not None else f"  - {v['std_account_code']}: {v['reason']}")

    print("\n== 5) 계정 맥락(get_account_context) INV ==")
    ctx = store.account_context("E-001", "INV")
    print("  ", ctx)

    print("\n== 6) (가상) AI 증감사유 지적 저장 ==")
    payload = dict(
        engagement_id="E-001", account="INV", finding_type="증감사유_부족", severity="High",
        review_comment="재고자산이 전기 대비 크게 증가했으나 원인 설명이 부족합니다.",
        basis="전기 50억 → 당기 94.8억(+44.8억)으로 중요성 기준(PM×25%)을 초과합니다.",
        recommendation="재고 증가 원인·재고실사 결과·평가충당금 검토 여부를 확인하여 보완하십시오.",
        evidence_ref_id=ctx.get("evidence_ref_id"))
    validate_finding(payload)
    fid = store.save_finding(source_engine="ai", is_finding=True, **payload)
    print("  saved finding:", fid)

    print("\n== 7) 리포트 생성 ==")
    print("  md  :", reporter.build("E-001", "md"))
    print("  xlsx:", reporter.build("E-001", "xlsx"))
    store.close()
    print("\n완료.")


if __name__ == "__main__":
    main()
