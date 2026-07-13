"""MCP 서버 (설계서 6.6, 패턴 A). Phase 1 도구를 stdio로 노출한다.

실행: `python -m audit_reviewer.mcp_server` (사전: `pip install mcp`).
Claude Desktop/Code의 mcpServers 설정에 등록하면 호스트가 자동 연결한다(6.6 나).
"""
from typing import Literal, Optional

from mcp.server.fastmcp import FastMCP

from .deps import store, rule_engine, reporter
from .host_prompt import HOST_PROMPT  # 호스트 system 프롬프트로 사용 (6.4)

mcp = FastMCP("audit-reviewer", instructions=HOST_PROMPT)   # 호스트가 판정 규칙(threshold·체크리스트)을 자동 적용


def _as_int(v):
    """part/no를 정수로 강제(호스트가 '1' 같은 문자열을 줘도 매칭·PK가 정상 동작)."""
    try:
        return int(v)
    except (TypeError, ValueError):
        return None


@mcp.tool()
def set_engagement_params(engagement_id: str, pm: float,
                          amount_threshold: Optional[float] = None,
                          rate_threshold: float = 0.05, tolerance: float = 0.0,
                          framework: str = "K-IFRS", industry: str = "",
                          company_id: str = "", fiscal_year: str = "") -> dict:
    """Engagement 파라미터(PM·임계치·허용오차·회계기준·산업) 입력/변경(4.3). amount_threshold 미지정 시 PM×25%."""
    return store.set_engagement_params(engagement_id, pm, amount_threshold, rate_threshold,
                                       tolerance, framework, industry, company_id, fiscal_year)


@mcp.tool()
def ingest_standard_sheet(engagement_id: str, file_path: str) -> dict:
    """새 ReviewRun 생성 + 표준 정규화 시트 적재 + 무결성 검증(4.4/4.5). run_id·검증 요약 반환."""
    return rule_engine.ingest(engagement_id, file_path)


@mcp.tool()
def ingest_workpaper(engagement_id: str, workpaper_paths: list[str], tb_path: str,
                     form_path: str = "") -> dict:
    """실제 조서 총괄표 + 정산표를 표준시트로 변환 후 취입(양식 어댑터). 원본 조서를 직접 넣을 때 사용.

    workpaper_paths: 계정별 조서 파일 경로 목록(예: 현금·유형자산). tb_path: 정산표(대사용).
    form_path: (선택·일반적으로 불필요) 한공회 4000 양식 커스텀 경로. 미지정 시 프로그램에 내장된
      표준 절차를 자동 사용한다. 취입 시 계정별 감사절차 목록+조서증거가 저장되어 list_audit_procedures로 점검한다.
    반환: run_id·검증 요약 + convert_stats(추출 계정 수·롤포워드 검산·정산표 매칭).
    변환 실패(시트 부재 등)는 {ok:false, errors:[...]}로 반환한다.
    """
    import os
    import tempfile
    from . import workpaper as _wp
    try:
        out = os.path.join(tempfile.gettempdir(), f"_wp_{engagement_id}.csv")
        _csv, stats = _wp.convert(out, engagement_id, workpaper_paths, tb_path)
    except Exception as exc:
        return {"ok": False, "run_id": None, "rows": 0,
                "errors": [f"조서 변환 실패: {exc}"], "warnings": []}
    res = rule_engine.ingest(engagement_id, _csv)
    res["convert_stats"] = stats
    # 취입이 성공(새 run 생성)했을 때만 체크리스트 입력을 그 run에 귀속한다.
    # (실패 시 current_run은 직전 run을 가리켜 엉뚱한 run에 붙는 것을 방지)
    if res.get("ok"):  # 감사절차 체크리스트 입력 저장 — 절차는 프로그램 내장(한공회 4000), form_path 주면 그 양식으로 덮어쓰기
        try:
            from . import checklist as _cl
            run_id = store.current_run(engagement_id)
            saved = 0
            for wp in workpaper_paths:
                code = _cl.account_code_from_filename(wp)
                procs = _cl.get_procedures([code], form_path or None).get(code, [])
                if not procs:
                    continue
                store.save_checklist_input(engagement_id, run_id, code,
                                           _cl.ACCOUNT_NAME.get(code, code), procs,
                                           _cl.gather_evidence(wp))
                saved += 1
            res["checklist_accounts"] = saved
        except Exception as exc:
            res.setdefault("warnings", []).append(f"체크리스트 입력 생성 실패: {exc}")
    return res


@mcp.tool()
def ingest_folder(engagement_id: str, folder: str, form_path: str = "") -> dict:
    """폴더 경로 하나로 취입 — 파일명 나열 없이 폴더만 주면 된다.
    폴더 안에서 자동 인식: 조서(파일명이 A_/BB_/CC_/D_/I_/EE_/G_/S_ 로 시작),
    정산표(파일명에 '정산표' 포함). 감사절차는 프로그램 내장이라 양식 파일은 불필요
    (폴더에 '4000'/'실증절차' 파일이 있거나 form_path를 주면 그 양식으로 커스텀).
    인식 후 ingest_workpaper와 동일하게 취입 + 체크리스트 입력을 저장한다."""
    import os
    import re as _re
    import glob as _glob
    from . import checklist as _cl
    files = sorted(_glob.glob(os.path.join(folder, "*.xlsx")))
    wps, tb, form, seen, dups = [], "", form_path, set(), []
    for f in files:
        b = os.path.basename(f)
        if b.startswith("~$"):        # 엑셀 열기 중 임시파일 제외
            continue
        if "정산표" in b:
            tb = f
        elif not form and ("4000" in b or "실증절차" in b):
            form = f
        else:
            code = _re.split(r"[_\-\s]+", os.path.splitext(b)[0])[0]   # 파일명 '접두' 토큰만 조서코드로 인정(vendor_A_x 오인 방지)
            if code in _cl.FORM_SHEET:
                if code in seen:
                    dups.append(b)          # 같은 계정 조서 중복 → 스킵하고 경고
                    continue
                seen.add(code)
                wps.append(f)
    if not wps or not tb:
        return {"ok": False, "run_id": None, "rows": 0,
                "errors": [f"폴더 인식 실패 — 조서 {len(wps)}개, 정산표 {'있음' if tb else '없음'}. "
                           "조서는 A_/BB_/CC_/D_/I_/EE_/G_/S_ 로 시작하고 정산표 파일명에 '정산표'가 있어야 합니다."],
                "warnings": [], "folder": folder}
    res = ingest_workpaper(engagement_id, wps, tb, form)
    res["recognized"] = {"조서": [os.path.basename(w) for w in wps],
                         "정산표": os.path.basename(tb),
                         "양식": os.path.basename(form) if form else None}
    if dups:
        res.setdefault("warnings", []).append(f"중복 계정 조서 무시(계정당 1개): {dups}")
    return res


@mcp.tool()
def confirm_account_map(engagement_id: str, account_name: str, std_account_code: str) -> str:
    """저신뢰·미등록 계정의 표준계정코드 매핑을 확정(4.2). 회사별 저장·재사용."""
    return store.confirm_account_map(store.company_of(engagement_id), account_name, std_account_code)


@mcp.tool()
def check_number_consistency(engagement_id: str) -> list:
    """파일 간 금액 불일치 목록(5.1). 불일치는 규칙 Finding에 직접 저장."""
    return rule_engine.inconsistencies(engagement_id)


@mcp.tool()
def list_significant_variances(engagement_id: str) -> list:
    """유의적 변동 계정 목록(5.2, 결정적)."""
    return rule_engine.significant_variances(engagement_id)


@mcp.tool()
def get_account_context(engagement_id: str, account: str) -> dict:
    """계정(std_account_code)의 전기·당기·변동률·조서설명(note)·질적중요성·출처셀(evidence_ref_id)."""
    return store.account_context(engagement_id, account)


@mcp.tool()
def record_finding(engagement_id: str, account: str,
                   finding_type: Literal["숫자_불일치", "합계_오류", "증감사유_부족",
                                         "절차_누락", "절차_불충분", "프롬프트_인젝션_의심", "없음"],
                   severity: Literal["High", "Medium", "Low"],
                   review_comment: str, basis: str, recommendation: str,
                   evidence_ref_id: Optional[str] = None) -> str:
    """지적사항 저장(6.5 스키마 검증). source_engine='ai' 자동. '없음'은 통계에서 제외."""
    return store.record_ai_finding(engagement_id, account, finding_type, severity,
                                   review_comment, basis, recommendation, evidence_ref_id)


@mcp.tool()
def list_audit_procedures(engagement_id: str, account: str) -> dict:
    """계정(조서코드 A·BB·CC·D·I·EE·G·S)의 한공회 4000 감사절차 목록 + 조서 수행증거 반환.
    호스트는 이걸 보고 절차별 수행/미수행/해당없음을 판정한다(계산·정리는 코드가, 판단은 AI가).
    절차 목록은 프로그램에 내장되어 취입 시 자동 저장된다(별도 양식 파일 불필요; 없으면 found:false)."""
    ci = store.get_checklist_input(engagement_id, account)
    if ci is None:
        return {"found": False, "account": account,
                "reason": "체크리스트 입력 없음 — ingest_workpaper에 form_path를 제공했는지 확인"}
    return {"found": True, **ci}


@mcp.tool()
def record_procedure_checks(engagement_id: str, account: str, checks: list[dict]) -> str:
    """계정의 감사절차 판정을 일괄 저장. checks=[{part,no,status,note}],
    status는 '수행'|'미수행'|'해당없음'. title·경영진주장은 저장된 절차목록에서 자동 보완.
    part·no가 없거나 status가 위 3값이 아니면 그 항목은 건너뛴다(집계 오염·유령행 방지)."""
    ci = store.get_checklist_input(engagement_id, account) or {"procedures": []}
    idx = {(p.get("part"), p.get("no")): p for p in ci.get("procedures", [])}
    enriched, skipped = [], 0
    for c in checks:
        part, no, status = _as_int(c.get("part")), _as_int(c.get("no")), c.get("status")
        if part is None or no is None or status not in ("수행", "미수행", "해당없음"):
            skipped += 1
            continue
        p = idx.get((part, no), {})
        enriched.append({"part": part, "no": no,
                         "title": c.get("title") or p.get("title"),
                         "assertions": c.get("assertions") or p.get("assertions"),
                         "status": status, "note": c.get("note", "")})
    n = store.save_procedure_checks(engagement_id, account, enriched)
    msg = f"{account}: {n}개 절차 판정 저장"
    if skipped:
        msg += f" (건너뜀 {skipped}건 — part/no 누락 또는 상태값 오류)"
    return msg


@mcp.tool()
def generate_report(engagement_id: str, format: Literal["html", "md", "xlsx"] = "html") -> str:
    """Finding 종합 리뷰 리포트 파일 생성(5.5). 생성 경로 반환.
    format="html"이 제품 산출물 — 계정 조서 탭마다 증감분석·정산표대사·감사절차 체크리스트를 담고
    상단에 PM·Threshold(변동액 PM×25% & 변동률 5%)를 표시한다(저장된 figures·findings·procedure_checks 사용)."""
    return reporter.build(engagement_id, format)


if __name__ == "__main__":
    mcp.run(transport="stdio")   # 패턴 A (전송 명시)
