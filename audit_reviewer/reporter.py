"""리뷰 리포트 생성 (설계서 5.5). Phase 1: Markdown / Excel 최소 리포트."""
import os
from datetime import datetime, timezone


class Reporter:
    def __init__(self, store, out_dir="reports"):
        self.store = store
        self.out_dir = out_dir

    def build(self, engagement_id, format="md"):
        os.makedirs(self.out_dir, exist_ok=True)
        run_id = self.store.current_run(engagement_id)
        findings = self.store.get_findings(engagement_id, run_id, only_findings=False)
        checks = self.store.get_procedure_checks(engagement_id, run_id)   # 감사절차 체크리스트
        ts = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
        if format == "md":
            path = os.path.join(self.out_dir, f"review_{engagement_id}_{ts}.md")
            self._build_md(path, engagement_id, run_id, findings, checks)
        elif format == "xlsx":
            path = os.path.join(self.out_dir, f"review_{engagement_id}_{ts}.xlsx")
            self._build_xlsx(path, engagement_id, run_id, findings, checks)
        elif format == "html":
            path = os.path.join(self.out_dir, f"review_{engagement_id}_{ts}.html")
            self._build_html(path, engagement_id, run_id, findings, checks)
        else:
            raise ValueError("format은 'md'·'xlsx'·'html' 중 하나여야 합니다.")
        return path

    def _summary(self, findings):
        total = len(findings)
        rule = sum(1 for f in findings if f["source_engine"] == "rule")
        ai = total - rule
        variance = sum(1 for f in findings if f["finding_type"] == "증감사유_부족")
        by_sev = {}
        for f in findings:
            by_sev[f["severity"]] = by_sev.get(f["severity"], 0) + 1
        return {"total": total, "rule": rule, "ai": ai, "variance": variance, "by_sev": by_sev}

    def _build_md(self, path, engagement_id, run_id, findings, checks=None):
        checks = checks or []
        issues = [f for f in findings if f["is_finding"]]
        reviewed = [f for f in findings if not f["is_finding"]]   # finding_type="없음"(충분) 등
        s = self._summary(issues)
        sev_line = ", ".join(f"{k} {v}" for k, v in s["by_sev"].items()) or "없음"
        n_miss = sum(1 for c in checks if c.get("status") == "미수행")
        lines = [
            f"# 감사조서 1차 리뷰 리포트 — {engagement_id}", "",
            f"- 차수(run): `{run_id}`",
            f"- 총 지적: **{s['total']}건** (규칙기반 {s['rule']} · AI {s['ai']})",
            f"- 증감사유 부족 지적: {s['variance']}건",
            f"- 검토·지적 없음(충분): {len(reviewed)}건",
            f"- 감사절차: {len(checks)}개 (미수행 {n_miss}건)",
            f"- 중대도 분포: {sev_line}", "",
            "## 지적사항", "",
            "| 지적유형 | 계정 | 중대도 | 출처 | 리뷰 코멘트 | 판단근거 | 보완방향 | 채택/반려 |",
            "| --- | --- | --- | --- | --- | --- | --- | --- |",
        ]
        for f in issues:
            lines.append("| {ft} | {acct} | {sev} | {eng} | {rc} | {basis} | {rec} | {st} |".format(
                ft=f["finding_type"], acct=f["std_account_code"], sev=f["severity"],
                eng=f["source_engine"], rc=_esc(f["review_comment"]), basis=_esc(f["basis"]),
                rec=_esc(f["recommendation"]), st=f["status"]))
        if not issues:
            lines.append("| (지적 없음) |  |  |  |  |  |  |  |")
        if reviewed:
            lines += ["", "## 검토·지적 없음 (충분)", "",
                      "유의적 변동이나 조서상 증감사유가 충분히 설명되어 지적하지 않은 계정입니다.", "",
                      "| 계정 | 판정 | 리뷰 코멘트 | 판단근거 |", "| --- | --- | --- | --- |"]
            for f in reviewed:
                verdict = "증감사유 충분" if f["finding_type"] == "없음" else f["finding_type"]
                lines.append("| {acct} | {v} | {rc} | {basis} |".format(
                    acct=f["std_account_code"], v=verdict,
                    rc=_esc(f["review_comment"]), basis=_esc(f["basis"])))
        if checks:
            lines += ["", "## 감사절차 수행 체크리스트 (한공회 4000)", ""]
            by_acct = {}
            for c in checks:
                by_acct.setdefault(c["account_code"], []).append(c)
            for code, cs in by_acct.items():
                cnt = {"수행": 0, "미수행": 0, "해당없음": 0}
                for c in cs:
                    cnt[c.get("status")] = cnt.get(c.get("status"), 0) + 1
                lines += [f"### {code} — 수행 {cnt['수행']} · 미수행 {cnt['미수행']} · 해당없음 {cnt['해당없음']}", "",
                          "| Part | # | 감사절차 | 수행여부 | 근거 |", "| --- | --- | --- | --- | --- |"]
                for c in sorted(cs, key=lambda x: (x.get("part") or 0, x.get("no") or 0)):
                    lines.append("| {p} | {n} | {t} | {st} | {nt} |".format(
                        p=c.get("part"), n=c.get("no"), t=_esc(c.get("title")),
                        st=c.get("status"), nt=_esc(c.get("note"))))
                lines.append("")
        lines.append("")
        lines.append("> 본 리포트는 AI 1차 리뷰 제안이며, 최종 판단은 인차지/파트너가 수행합니다.")
        with open(path, "w", encoding="utf-8") as fh:
            fh.write("\n".join(lines) + "\n")

    def _build_xlsx(self, path, engagement_id, run_id, findings, checks=None):
        from openpyxl import Workbook
        checks = checks or []
        issues = [f for f in findings if f["is_finding"]]
        reviewed = [f for f in findings if not f["is_finding"]]
        wb = Workbook()
        ws = wb.active
        ws.title = "Findings"
        headers = ["finding_id", "finding_type", "std_account_code", "severity", "source_engine",
                   "review_comment", "basis", "recommendation", "status", "evidence_ref_id"]
        ws.append(headers)
        for f in issues:
            ws.append([f.get(h) for h in headers])

        if reviewed:
            ws3 = wb.create_sheet("검토·지적없음")
            ws3.append(["std_account_code", "finding_type", "review_comment", "basis"])
            for f in reviewed:
                ws3.append([f.get("std_account_code"), f.get("finding_type"),
                            f.get("review_comment"), f.get("basis")])

        if checks:
            ws4 = wb.create_sheet("감사절차체크리스트")
            ws4.append(["account_code", "part", "no", "title", "assertions", "status", "note"])
            for c in checks:
                ws4.append([c.get("account_code"), c.get("part"), c.get("no"),
                            c.get("title"), c.get("assertions"), c.get("status"), c.get("note")])

        s = self._summary(issues)
        ws2 = wb.create_sheet("Summary")
        ws2.append(["engagement_id", engagement_id])
        ws2.append(["run_id", run_id])
        ws2.append(["총 지적", s["total"]])
        ws2.append(["규칙기반", s["rule"]])
        ws2.append(["AI", s["ai"]])
        ws2.append(["증감사유_부족", s["variance"]])
        ws2.append(["검토·지적없음(충분)", len(reviewed)])
        for k, v in s["by_sev"].items():
            ws2.append([f"중대도 {k}", v])
        wb.save(path)

    def _build_html(self, path, engagement_id, run_id, findings, checks):
        """제품 HTML 리포트 (계정 조서 탭 · 증감분석/정산표대사/감사절차 체크리스트).
        저장된 데이터만 사용: get_figures(조서↔계정·대사)·findings(증감)·procedure_checks(체크리스트)."""
        import html as _html
        from . import checklist as _cl
        E = lambda s: _html.escape(str(s if s is not None else ""))
        findings = findings or []
        checks = checks or []
        eng = self.store.get_engagement(engagement_id) or {}
        pm = eng.get("pm") or 0
        at = eng.get("amount_threshold") or (pm * 0.25)
        rt = eng.get("rate_threshold") or 0.05
        company = eng.get("company_id") or engagement_id
        fy = eng.get("fiscal_year") or ""
        figs = self.store.get_figures(engagement_id, run_id) or []

        def won(x):
            return f"{x:,.0f}" if isinstance(x, (int, float)) else "-"

        def pctf(r):
            return f"{r*100:.1f}%" if isinstance(r, (int, float)) else "n/a"

        # account_figure → 조서↔계정 · 전기/당기 · 정산표(대사)
        name_of = {}
        prev_of, curr_of, tb_of, js_of, accts_by_code = {}, {}, {}, {}, {}
        for f in figs:
            a = f.get("std_account_code")
            if not a:
                continue
            name_of.setdefault(a, f.get("account_name") or a)
            sdt, per, amt = f.get("source_doc_type"), f.get("period"), f.get("amount")
            if sdt == "조서":
                code = _cl.account_code_from_filename(f.get("source_file")) if f.get("source_file") else "기타"
                if per == "전기":
                    prev_of[a] = amt
                elif per == "당기":
                    curr_of.setdefault(a, amt)
                    js_of.setdefault((code, a), []).append(amt)   # 대사는 조서(code) 단위 — pooling 금지
                    accts_by_code.setdefault(code, [])
                    if a not in accts_by_code[code]:
                        accts_by_code[code].append(a)
            elif sdt == "정산표" and per == "당기":
                tb_of.setdefault(a, amt)

        # 계정 대표 조서 = 당기 절대금액이 가장 큰(유의미) 조서. 0값 허수 라인 조서는 대표로 안 잡는다.
        code_of, _best = {}, {}
        for (code, a), vals in js_of.items():
            m = max((abs(x) for x in vals if isinstance(x, (int, float))), default=0)
            if a not in _best or m > _best[a]:
                _best[a] = m
                code_of[a] = code

        def code_of_acct(a):
            return code_of.get(a) or "기타"

        def recon_stat(code, a):
            js = [x for x in js_of.get((code, a), []) if isinstance(x, (int, float))]
            tb = tb_of.get(a)
            if not js or not isinstance(tb, (int, float)):
                return None
            # 이 조서가 계정을 미보유(당기 전부 0)인데 정산표엔 유의미 → 대사 대상 아님(허수 라인)
            if all(abs(x) < 1 for x in js) and abs(tb) >= 1:
                return None
            stat = "일치" if all(abs(x - tb) < 1 for x in js) else "불일치"
            return (stat, js, tb)

        issues = [f for f in findings if f.get("is_finding") and f.get("finding_type") != "숫자_불일치"]
        reviewed = [f for f in findings if not f.get("is_finding")]

        ck_by = {}
        for c in checks:
            ck_by.setdefault(c.get("account_code"), []).append(c)
        grp = {}
        for f in issues:
            grp.setdefault(code_of_acct(f.get("std_account_code")), {"i": [], "r": []})["i"].append(f)
        for f in reviewed:
            grp.setdefault(code_of_acct(f.get("std_account_code")), {"i": [], "r": []})["r"].append(f)

        order = []
        def _add(code):
            if code and code not in order:
                order.append(code)
        for f in figs:                       # 실제 등장한 모든 조서코드 → 비대표 조서도 탭 생성(대사 누락 방지)
            if f.get("source_doc_type") == "조서":
                _add(_cl.account_code_from_filename(f.get("source_file")) if f.get("source_file") else "기타")
        for code in ck_by:
            _add(code)
        for code in grp:
            _add(code)

        sevc = {"High": "hi", "Medium": "me", "Low": "lo"}

        def card(f):
            return ('<div class="fd"><div class="fh">'
                    f'<span class="acct">{E(f.get("std_account_code"))}</span>'
                    f'<span class="sev {sevc.get(f.get("severity"),"lo")}">{E(f.get("severity"))}</span>'
                    f'<span class="ft">{E(f.get("finding_type"))}</span></div>'
                    f'<p class="cm">{E(f.get("review_comment"))}</p>'
                    f'<div class="kv"><b>판단근거</b> {E(f.get("basis"))}</div>'
                    f'<div class="kv"><b>보완방향</b> {E(f.get("recommendation"))}</div></div>')

        def revrow(f):
            v = "증감사유 충분" if f.get("finding_type") == "없음" else E(f.get("finding_type"))
            return (f'<tr><td class="a">{E(f.get("std_account_code"))}</td>'
                    f'<td><span class="pill">{v}</span></td>'
                    f'<td>{E(f.get("review_comment"))}</td></tr>')

        def recon_section(code):
            rows = []
            for a in accts_by_code.get(code, []):
                st = recon_stat(code, a)
                if not st:
                    continue
                stat, js, tb = st
                jss = " / ".join(won(x) for x in sorted(set(round(y) for y in js)))
                rows.append((stat, a, jss, won(tb)))
            if not rows:
                return ""
            rows.sort(key=lambda r: (0 if r[0] != "일치" else 1, r[1]))
            nbad = sum(1 for r in rows if r[0] != "일치")
            chip = (f'<span class="chip miss">불일치 {nbad}</span>' if nbad
                    else '<span class="chip done">전체 일치</span>')
            trs = "".join(
                f'<tr><td class="a">{E(a)}</td><td class="num">{E(js)}</td>'
                f'<td class="num">{E(tb)}</td>'
                f'<td><span class="bdg {"miss" if s != "일치" else "done"}">{s}</span></td></tr>'
                for s, a, js, tb in rows)
            return ('<section class="sec"><div class="sechd"><h3>정산표 대사</h3>'
                    f'<span class="chipwrap">{chip}</span></div>'
                    '<div class="tw"><table class="ck"><thead><tr><th>계정</th>'
                    '<th>조서 금액(당기)</th><th>정산표 금액(당기)</th><th>대사</th></tr></thead>'
                    f'<tbody>{trs}</tbody></table></div></section>')

        def checklist_section(code):
            cs = ck_by.get(code, [])
            if not cs:
                return ""
            cnt = {"수행": 0, "미수행": 0, "해당없음": 0}
            for c in cs:
                cnt[c.get("status")] = cnt.get(c.get("status"), 0) + 1
            color = {"수행": "done", "미수행": "miss", "해당없음": "na"}
            plabel = {1: "Part 1 · 절차 예시", 2: "Part 2 · 추가 고려", 3: "Part 3"}
            trs, cur = [], None
            for c in sorted(cs, key=lambda x: ((x.get("part") or 0), (x.get("no") or 0))):
                p = c.get("part")
                if p != cur:
                    trs.append(f'<tr class="pt"><td colspan="4">{E(plabel.get(p, ""))}</td></tr>')
                    cur = p
                st = c.get("status")
                trs.append(f'<tr><td class="a">{E(c.get("no"))}</td>'
                           f'<td class="pc">{E(c.get("title"))}</td>'
                           f'<td><span class="bdg {color.get(st, "na")}">{E(st)}</span></td>'
                           f'<td class="rs">{E(c.get("note"))}</td></tr>')
            chips = (f'<span class="chip done">수행 {cnt["수행"]}</span>'
                     f'<span class="chip miss">미수행 {cnt["미수행"]}</span>'
                     f'<span class="chip na">해당없음 {cnt["해당없음"]}</span>')
            return ('<section class="sec"><div class="sechd"><h3>감사절차 수행 체크리스트</h3>'
                    f'<span class="chipwrap">{chips}</span></div>'
                    '<div class="tw"><table class="ck"><thead><tr><th>#</th>'
                    '<th>감사절차 (한공회 4000)</th><th>수행</th><th>근거(조서)</th></tr></thead>'
                    f'<tbody>{"".join(trs)}</tbody></table></div></section>')

        tabs, panels = [], []
        for i, code in enumerate(order):
            d = grp.get(code, {"i": [], "r": []})
            iss, rev = d["i"], d["r"]
            cs = ck_by.get(code, [])
            miss = sum(1 for c in cs if c.get("status") == "미수행")
            label = _cl.ACCOUNT_NAME.get(code, code)
            badge = f'<span class="cnt">{len(rev)}</span>'
            if iss:
                badge += f'<span class="cnt miss">{len(iss)}</span>'
            tabs.append(f'<button class="tab{" active" if i == 0 else ""}" role="tab" '
                        f'aria-selected="{"true" if i == 0 else "false"}" data-t="p{i}">{E(label)}{badge}</button>')
            small = f'지적 {len(iss)} · 충분 {len(rev)}'
            if cs:
                small += f' · 절차 미수행 {miss}'
            body = [f'<h2 class="ch">{E(label)} <small>{small}</small></h2>',
                    '<section class="sec"><div class="sechd"><h3>증감 분석</h3></div>']
            if iss:
                body.append("".join(card(f) for f in iss))
            else:
                body.append('<p class="none">유의적 변동 중 지적사항 없음.</p>')
            if rev:
                body.append('<div class="tw"><table><thead><tr><th>계정</th><th>판정</th>'
                            '<th>리뷰 코멘트</th></tr></thead><tbody>'
                            + "".join(revrow(f) for f in rev) + '</tbody></table></div>')
            body.append('</section>')
            body.append(recon_section(code))
            body.append(checklist_section(code))
            panels.append(f'<section class="panel{" hidden" if i else ""}" id="p{i}" role="tabpanel">'
                          + "".join(body) + '</section>')

        if not order:
            panels.append('<section class="panel" role="tabpanel"><p class="none">'
                          '적재된 계정·지적·절차 데이터가 없습니다.</p></section>')

        tot_i, tot_r = len(issues), len(reviewed)
        proc_total = len(checks)
        miss_total = sum(1 for c in checks if c.get("status") == "미수행")
        recon_bad = sum(1 for (code, a) in js_of if (recon_stat(code, a) or ("",))[0] == "불일치")

        css = """<style>
:root{--ground:#FFFFFF;--surface:#F7F7F8;--ink:#0D0D0D;--ink-soft:#353740;--muted:#6E6E80;--faint:#9A9AA6;--hair:#E6E6E8;--accent:#0D0D0D;--accent-soft:#F0F0F2;--pass:#0E8C6A;--pass-soft:#E6F4EF;--warn:#946200;--warn-soft:#F6EFDC;--crit:#C7383C;--crit-soft:#FAEAEA;--sans:-apple-system,BlinkMacSystemFont,"Segoe UI","Helvetica Neue",Arial,"Malgun Gothic","Apple SD Gothic Neo",sans-serif;--mono:ui-monospace,"SF Mono","Cascadia Code",Consolas,monospace;}
@media (prefers-color-scheme:dark){:root{--ground:#1E1E20;--surface:#292A2C;--ink:#ECECEC;--ink-soft:#CFCFD2;--muted:#A0A0A8;--faint:#7A7A83;--hair:#3A3A3D;--accent:#ECECEC;--accent-soft:#2E2E31;--pass:#19C37D;--pass-soft:#15302A;--warn:#E0A83E;--warn-soft:#332B12;--crit:#F2555A;--crit-soft:#3A1E1F;}}
:root[data-theme="dark"]{--ground:#1E1E20;--surface:#292A2C;--ink:#ECECEC;--ink-soft:#CFCFD2;--muted:#A0A0A8;--faint:#7A7A83;--hair:#3A3A3D;--accent:#ECECEC;--accent-soft:#2E2E31;--pass:#19C37D;--pass-soft:#15302A;--warn:#E0A83E;--warn-soft:#332B12;--crit:#F2555A;--crit-soft:#3A1E1F;}
:root[data-theme="light"]{--ground:#FFFFFF;--surface:#F7F7F8;--ink:#0D0D0D;--ink-soft:#353740;--muted:#6E6E80;--faint:#9A9AA6;--hair:#E6E6E8;--accent:#0D0D0D;--accent-soft:#F0F0F2;--pass:#0E8C6A;--pass-soft:#E6F4EF;--warn:#946200;--warn-soft:#F6EFDC;--crit:#C7383C;--crit-soft:#FAEAEA;}
*{box-sizing:border-box}body{background:var(--ground);color:var(--ink);font-family:var(--sans);line-height:1.6;margin:0;-webkit-font-smoothing:antialiased;font-size:15px}
.doc{max-width:1000px;margin:0 auto;padding:clamp(28px,5vw,56px) clamp(18px,4vw,44px)}
.eyebrow{font-family:var(--mono);font-size:12px;letter-spacing:.02em;color:var(--muted);margin:0 0 12px;display:flex;align-items:center;gap:8px}
.eyebrow::before{content:"";width:8px;height:8px;border-radius:50%;background:var(--pass);flex:none}
h1{font-family:var(--sans);font-weight:600;font-size:clamp(24px,4vw,33px);line-height:1.15;letter-spacing:-.021em;margin:0 0 18px;text-wrap:balance}
.meta{display:flex;flex-wrap:wrap;gap:6px 18px;font-size:13px;color:var(--muted);padding-bottom:20px;border-bottom:1px solid var(--hair);margin-bottom:24px}
.meta b{color:var(--ink);font-weight:600}
.stats{display:grid;grid-template-columns:repeat(auto-fit,minmax(112px,1fr));gap:10px;margin:0 0 30px}
.stat{background:var(--surface);border:1px solid var(--hair);border-radius:12px;padding:14px 16px}
.stat .k{font-size:11px;letter-spacing:.03em;text-transform:uppercase;color:var(--muted);font-family:var(--mono);margin-bottom:6px}
.stat .num{font-size:22px;font-weight:650;font-variant-numeric:tabular-nums;letter-spacing:-.01em}.stat .num.hi{color:var(--crit)}.stat .num.pass{color:var(--pass)}
.tabs{display:flex;flex-wrap:wrap;gap:4px;border-bottom:1px solid var(--hair);margin:0 0 22px}
.tab{appearance:none;background:none;border:none;cursor:pointer;font-family:var(--sans);font-size:13.5px;font-weight:500;color:var(--muted);padding:9px 13px;border-radius:8px 8px 0 0;border-bottom:2px solid transparent;margin-bottom:-1px;display:inline-flex;align-items:center;gap:6px}
.tab:hover{color:var(--ink);background:var(--surface)}.tab.active{color:var(--ink);font-weight:600;border-bottom-color:var(--accent)}
.tab .cnt{font-family:var(--mono);font-size:11px;background:var(--pass-soft);color:var(--pass);padding:1px 7px;border-radius:999px;font-weight:600}
.tab .cnt.miss{background:var(--crit-soft);color:var(--crit)}
.tab:focus-visible{outline:2px solid var(--accent);outline-offset:2px}
.panel.hidden{display:none}
.ch{font-family:var(--sans);font-size:19px;font-weight:600;letter-spacing:-.015em;margin:6px 0 2px}.ch small{font-family:var(--mono);font-size:12px;color:var(--muted);font-weight:400;margin-left:8px;letter-spacing:0}
.sec{margin-top:34px;padding-top:28px;border-top:1px solid var(--hair)}.sec:first-of-type{margin-top:16px;padding-top:0;border-top:none}
.sechd{display:flex;align-items:center;gap:10px;margin:0 0 15px}.sechd::before{content:"";width:3px;height:16px;border-radius:2px;background:var(--pass);flex:none}
.sechd h3{font-family:var(--sans);font-size:15.5px;font-weight:600;letter-spacing:-.01em;color:var(--ink);margin:0}.sechd .chipwrap{margin-left:auto}
.none{color:var(--muted);font-size:13.5px;background:var(--surface);border:1px solid var(--hair);border-radius:8px;padding:11px 14px}
.fd{background:var(--surface);border:1px solid var(--hair);border-radius:12px;padding:14px 16px;margin:0 0 10px}
.fh{display:flex;align-items:center;gap:9px;flex-wrap:wrap;margin-bottom:8px}.fh .acct{font-weight:600;font-size:14.5px}
.sev{font-size:11px;font-weight:600;padding:2px 9px;border-radius:999px}.sev.hi{background:var(--crit-soft);color:var(--crit)}.sev.me{background:var(--warn-soft);color:var(--warn)}.sev.lo{background:var(--accent-soft);color:var(--muted)}
.ft{font-family:var(--mono);font-size:11px;color:var(--faint)}
.cm{margin:0 0 8px;font-size:13.5px;color:var(--ink-soft)}.kv{font-size:12.5px;color:var(--muted);margin-top:3px}.kv b{color:var(--ink);font-weight:600;margin-right:5px;font-size:12px}
.tw{overflow-x:auto;border:1px solid var(--hair);border-radius:12px}
table{border-collapse:collapse;width:100%;font-size:13px;min-width:520px}
th,td{text-align:left;padding:10px 14px;border-bottom:1px solid var(--hair);vertical-align:top}
thead th{background:var(--surface);color:var(--muted);font-size:11px;text-transform:uppercase;letter-spacing:.03em;font-weight:600}
tbody tr:last-child td{border-bottom:none}td.a{font-weight:600;white-space:nowrap}
.pill{display:inline-flex;align-items:center;gap:5px;font-size:12px;font-weight:600;padding:3px 10px;border-radius:999px;white-space:nowrap;background:var(--pass-soft);color:var(--pass)}.pill::before{content:"";width:6px;height:6px;border-radius:50%;background:currentColor}
table.ck{min-width:600px}table.ck td.pc{font-size:12.5px;max-width:340px}
tr.pt td{background:var(--surface);color:var(--muted);font-weight:600;font-size:11px;letter-spacing:.04em;text-transform:uppercase;padding:7px 14px}
.bdg{display:inline-block;font-size:11px;font-weight:600;padding:2px 9px;border-radius:6px;white-space:nowrap}
.bdg.done{background:var(--pass-soft);color:var(--pass)}.bdg.miss{background:var(--crit-soft);color:var(--crit)}.bdg.na{background:var(--accent-soft);color:var(--muted)}
td.rs{color:var(--muted);font-size:12px;max-width:280px}
td.num{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap;font-size:12px}
.chipwrap{font-weight:400;white-space:nowrap}.chip{display:inline-block;font-size:10.5px;font-weight:600;padding:2px 8px;border-radius:999px;margin-left:4px;font-family:var(--mono)}
.chip.done{background:var(--pass-soft);color:var(--pass)}.chip.miss{background:var(--crit-soft);color:var(--crit)}.chip.na{background:var(--accent-soft);color:var(--muted)}
footer{border-top:1px solid var(--hair);padding-top:18px;margin-top:34px;font-size:12.5px;color:var(--muted)}
.disc{background:var(--surface);border:1px solid var(--hair);border-radius:8px;padding:12px 15px;font-size:12.5px;color:var(--ink-soft);line-height:1.65}
</style>"""
        stats = (f'<div class="stat"><div class="k">유의적 변동</div><div class="num">{tot_i + tot_r}건</div></div>'
                 f'<div class="stat"><div class="k">증감 지적</div><div class="num hi">{tot_i}건</div></div>'
                 f'<div class="stat"><div class="k">증감 충분</div><div class="num pass">{tot_r}건</div></div>'
                 f'<div class="stat"><div class="k">감사절차</div><div class="num">{proc_total}개</div></div>'
                 f'<div class="stat"><div class="k">절차 미수행</div><div class="num hi">{miss_total}건</div></div>'
                 f'<div class="stat"><div class="k">대사 불일치</div><div class="num hi">{recon_bad}건</div></div>')
        disc = ('본 리포트는 <b>AI 1차 리뷰 제안</b>이며 최종 판단은 감사인이 수행합니다. '
                '각 탭(계정 조서)은 <b>① 증감 분석</b>(유의적 변동의 증감사유 충분/부족)과 '
                '<b>② 감사절차 수행 체크리스트</b>(수행/미수행/해당없음)로 구성됩니다. '
                '체크리스트 판정 기준 — <b>수행</b> 조서에 증거 있음 · <b>미수행</b> 해당되나 증거 미발견(확인 필요) · '
                '<b>해당없음</b> 회사 상황상 불필요/별도 조서(공시사항점검표 등) 소관. '
                'Part 2 추가 고려절차는 상황별 선택절차입니다.')
        meta_fy = f' · {E(fy)}' if fy else ''
        script = ("<script>(function(){var t=[].slice.call(document.querySelectorAll('.tab')),"
                  "p=[].slice.call(document.querySelectorAll('.panel'));"
                  "t.forEach(function(x){x.addEventListener('click',function(){"
                  "t.forEach(function(y){y.classList.remove('active');y.setAttribute('aria-selected','false');});"
                  "p.forEach(function(q){q.classList.add('hidden');});"
                  "x.classList.add('active');x.setAttribute('aria-selected','true');"
                  "var el=document.getElementById(x.getAttribute('data-t'));if(el)el.classList.remove('hidden');"
                  "});});})();</script>")
        doc = (f'<title>감사조서 리뷰 리포트 — {E(company)}</title>\n{css}\n'
               f'<div class="doc"><p class="eyebrow">감사조서 1차 리뷰 · 증감분석 + 절차 체크리스트</p>'
               f'<h1>계정별 리뷰 리포트 — {E(company)}</h1>'
               f'<div class="meta"><span><b>대상</b> {E(company)}{meta_fy}</span>'
               f'<span><b>PM</b> {won(pm)}원</span>'
               f'<span><b>Threshold</b> 변동액 ≥ {won(at)} · 변동률 ≥ {pctf(rt)}</span></div>'
               f'<div class="stats">{stats}</div>'
               f'<div class="tabs" role="tablist">{"".join(tabs)}</div>'
               f'{"".join(panels)}'
               f'<footer><div class="disc">{disc}</div></footer></div>\n{script}')
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(doc)


def _esc(v):
    return str(v or "").replace("|", "\\|").replace("\n", " ")
