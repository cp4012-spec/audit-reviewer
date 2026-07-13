# AI 감사조서 Reviewer (Phase 1)

MCP 서버 기반 감사조서 **1차 리뷰** 도구. 핵심 원칙은 **"계산은 코드가, 판단은 AI가"**(패턴 A).

조서·정산표(엑셀)를 넣으면 서버(코드)가 금액 대사·증감을 결정적으로 계산하고, MCP 호스트(Claude
Desktop/Code)가 `host_prompt` 규칙대로 증감사유 충분성과 감사절차 수행 여부를 판단해 **HTML 리뷰 리포트**를 만든다.
숫자·대사는 전부 코드에서 끝나므로 환각 위험이 없고, AI는 도구 결과를 사실로 받아 정성 판단만 수행한다.

## 핵심 기능
- **증감 분석** — 유의적 변동(변동액 ≥ PM×25% **AND** 변동률 ≥ 5%) 중 증감사유 충분/부족 판정
- **정산표 대사** — 조서 금액 vs 정산표 금액 일치/불일치 (계정·조서 단위, 허수 0 라인 자동 제외)
- **감사절차 체크리스트** — 한공회 4000 계정별 실증절차(**프로그램 내장, 별도 양식 불필요**) 대비 수행/미수행/해당없음
- **HTML 리포트** — 계정 조서 탭마다 위 3섹션 + 상단 PM·Threshold 표시 (md/xlsx도 지원)

## 다른 환경/사용자 설치 (GitHub 배포 후)
> ⚠️ **아직 GitHub에 올리기 전 — 아래 명령은 배포(push) 후에 동작한다.** 현재는 로컬 커밋만 된 상태이며,
> GitHub 저장소를 만들어 push한 뒤 `<your-id>` 를 실제 계정/저장소로 바꾸면 그대로 쓸 수 있다.

GitHub에 올린 뒤, 다른 컴퓨터에서는 명령어 두 줄로 설치·등록한다.
```bash
# 1) 패키지 설치 — pyproject 기반, 감사절차 데이터(procedures_4000.json)까지 함께 설치됨
pip install "git+https://github.com/<your-id>/audit-reviewer.git"

# 2) MCP 등록 — Claude Code(CLI)
claude mcp add audit-reviewer -- python -m audit_reviewer.mcp_server
#    또는 Claude Desktop: config/claude_desktop_mcp.example.json 참고
```
pip 설치 시 패키지가 파이썬 경로에 들어가므로 `PYTHONPATH`·`cwd` 설정이 필요 없다
(로컬 개발용 예시 config에는 소스 경로가 들어있지만, 배포판 설치에는 `command`/`args`만 있으면 된다).

## 빠른 시작 (로컬 개발/테스트)
Python 3.10+.
```bash
pip install -e .                                       # 또는: pip install openpyxl mcp
python -m unittest discover -s tests -p "test_*.py"    # 46 케이스
```

## Claude Desktop / Code 등록 (실사용)
1. `pip install mcp`
2. `config/claude_desktop_mcp.example.json` 을 Claude Desktop의 `claude_desktop_config.json` 의
   `mcpServers` 에 병합한다(경로는 본 프로젝트 절대경로). 서버는 `host_prompt` 를 instructions로 노출하므로
   호스트가 판정 규칙(threshold·체크리스트)을 자동 적용한다.
3. Claude에서 **폴더 하나**로 지시:
   ```
   C:\...\감사조서폴더 의 감사조서를 리뷰해줘. PM은 2억원이야.
   증감분석 · 정산표 대사 · 감사절차 체크리스트 하고, HTML 리포트로 만들어줘.
   ```
   호스트가 `ingest_folder` → `check_number_consistency` → `list_significant_variances`/`record_finding`
   → `list_audit_procedures`/`record_procedure_checks` → `generate_report(html)` 를 자동 수행한다.

폴더에는 **조서**(파일명이 `A_`/`BB_`/`CC_`/`D_`/`I_`/`EE_`/`G_`/`S_` 로 시작)와 **정산표**(파일명에 `정산표`)가
있으면 된다. 한공회 4000 감사절차는 내장이라 **양식 파일은 넣지 않아도 된다**(넣으면 커스텀으로 사용).

## MCP 도구
| 도구 | 성격 |
| --- | --- |
| `set_engagement_params` | 쓰기 — PM·임계치·회계기준(amount_threshold 미지정 시 PM×25%) |
| `ingest_folder` | 결정적·쓰기 — **폴더 하나**로 조서·정산표 자동 인식·취입 (+ 체크리스트 입력) |
| `ingest_workpaper` | 결정적·쓰기 — 조서 파일 목록을 직접 지정해 취입 |
| `check_number_consistency` | 결정적·쓰기 — 정산표 대사(불일치는 규칙 Finding) |
| `list_significant_variances` / `get_account_context` | 결정적 — 유의적 변동·계정 맥락(전기·당기·변동률·조서 note) |
| `record_finding` | 쓰기 — 증감 지적 저장(스키마 검증, source_engine='ai') |
| `list_audit_procedures` / `record_procedure_checks` | 감사절차 목록(내장)·판정 저장 |
| `confirm_account_map` | 쓰기 — 계정 매핑 확정 |
| `generate_report` | 쓰기 — **html(기본)** / md / xlsx |

## 지적·판정 기준 (host_prompt)
- **증감 지적**: 변동액 ≥ PM×25% **그리고** 변동률 ≥ 5% 일 때만. 둘 중 하나라도 이내면 '충분'.
  판단근거는 'PM의 N배'가 아니라 **'threshold 초과'** 로 적는다(기준은 PM 자체가 아니라 PM×25%).
- **감사절차**: **수행 우선**(조서가 그 계정을 다루면 통상 수행) · **미수행은 소수 핵심 누락만**(계정당 0~2건,
  손상검토·외부조회·이사회 승인 증거 부재 등) · 애매하면 미수행이 아니라 수행/해당없음(과다지적 엄금).

## 양식 요건 (v1)
v1은 **'가나다라' 조서 양식**(Lead Sheet + 롤포워드/명세 하위시트)과 **조서코드 A/BB/CC/D/I/EE/G/S** 를
전제한다. 회사명·금액·PM·연도는 **데이터·파라미터**에서 오므로, **동일 양식이면 회사와 무관하게 작동**한다.
완전히 다른 회계법인 템플릿 등은 향후 **양식 어댑터**로 확장(현재 범위 밖).

## 파일 구성
```
audit_reviewer/
  models.py / schemas.py   도메인 상수·Finding 스키마
  db.py / store.py         SQLite DDL·데이터 접근 (계정도형·Finding·체크리스트·절차판정)
  analysis.py              변동·불일치·중대도 (순수)
  ingest.py / workpaper.py 표준시트·원본 조서(가나다라 양식) 파싱
  rule_engine.py           적재·대사·유의적 변동
  checklist.py             한공회 4000 절차 추출 + 내장(get_procedures) + 조서 증거 수집
  reporter.py              HTML(계정 탭·3섹션)/md/xlsx 리포트
  host_prompt.py           호스트 판정 규칙 (서버 instructions로 노출)
  mcp_server.py            FastMCP 서버 (stdio)
  data/procedures_4000.json  한공회 4000 감사절차(내장 데이터)
tests/                     unittest (46)
config/                    Claude Desktop MCP 설정 예시
```

## 검증 상태
- `unittest` **46 케이스** 통과.
- 제품 `generate_report(html)` end-to-end 검증(계정 탭·3섹션·threshold·대사·체크리스트).
- 골든셋(더미 회사) 실사용 확인 — 회사·PM·연도 파라미터 반영, PII 없음.
- 주요 변경은 **Claude + Codex(gpt-5.6-sol) dual-review** 통과.

## 범위·한계
- **AI 리뷰 품질**은 실데이터·골든셋 검증 전에는 보장 대상 아님. 결정적 부분(대사·변동·리포트)은 테스트로 검증됨.
- 저장소는 SQLite(Phase 1). 원본 자유양식 직접 파싱, PDF 분석, 웹 대시보드는 Phase 2~3.
- 실제 클라이언트 데이터는 로컬에만 두고, 배포/공유 전 반드시 마스킹·스크럽한다.
