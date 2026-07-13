"""AI 감사조서 Reviewer — Phase 1 (패턴 A) MVP.

설계서 `AI 조서 reviewer.md` v3.3 기준. 핵심 원칙: '계산은 코드가, 판단은 AI가'.
결정적 엔진(적재·불일치·변동·리포트·저장)은 이 패키지가, 정성 판단은
MCP 호스트(Claude Desktop/Code)가 도구를 호출하며 수행한다.
"""

__version__ = "0.1.0"
