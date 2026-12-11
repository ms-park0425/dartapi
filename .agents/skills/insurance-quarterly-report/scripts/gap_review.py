"""Read-only quarterly workbook gap inventory and remaining-reason coverage check."""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys

STATUSES = {
    "source_not_obtained", "not_disclosed", "basis_conflict",
    "provisional_only", "not_applicable",
}


def read_json(path):
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))


def resolution_index(document, companies, fields):
    if not isinstance(document, dict) or not isinstance(document.get("items"), list):
        raise ValueError("사유 목록은 items 배열을 포함하는 객체여야 합니다.")
    result = {}
    for item in document["items"]:
        if not isinstance(item, dict) or item.get("short") not in companies:
            raise ValueError("사유 목록의 회사 약칭이 실행 대상과 일치하지 않습니다.")
        selected = item.get("fields")
        if not isinstance(selected, list) or not selected:
            raise ValueError("사유별 fields에 항목 번호를 지정해야 합니다.")
        if item.get("status") not in STATUSES:
            raise ValueError("비공시·자료 미확보·기준 충돌 등을 구분해야 합니다.")
        reason = item.get("reason")
        if not isinstance(reason, str) or not reason.strip() or reason.strip() in {"미확인", "확인 불가", "unknown"}:
            raise ValueError("남은 빈칸의 구체적인 재검토 사유가 필요합니다.")
        searched = item.get("sources_searched")
        if not isinstance(searched, list) or not searched or not all(isinstance(s, str) and s.strip() for s in searched):
            raise ValueError("실제로 확인한 출처 또는 검색 위치를 기록해야 합니다.")
        for field in selected:
            if isinstance(field, bool) or not isinstance(field, int) or field not in fields:
                raise ValueError("사유 목록에 대상이 아닌 항목 번호가 있습니다.")
            key = (item["short"], field)
            if key in result:
                raise ValueError("같은 회사·항목의 사유가 중복됐습니다.")
            result[key] = {k: item[k] for k in ("status", "reason", "sources_searched")}
    return result


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--repo", type=Path, required=True)
    parser.add_argument("--run", type=Path, required=True)
    parser.add_argument("--workbook", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--resolutions", type=Path)
    args = parser.parse_args(argv)
    repo, run, workbook, output = (p.resolve() for p in (args.repo, args.run, args.workbook, args.output))
    if not (repo / "quarter_pipeline.py").is_file() or not (repo / "quarterly").is_dir():
        raise ValueError("Dartapi 구현 저장소를 지정해야 합니다.")
    sys.path.insert(0, str(repo))
    from quarterly.core import Period, digest, numeric
    from quarterly.review import CHECKS
    from quarterly.workbook import DataBook

    state, catalog = read_json(run / "state.json"), read_json(run / "field_catalog.json")
    fields = {int(k): v for k, v in catalog.items()
              if int(k) not in CHECKS and "CHECK" not in v["label"].upper()
              and "CALC" not in v["label"].upper()}
    companies = dict(state["companies"])
    shorts = set(companies.values())
    period = Period.parse(state["period"])
    prior = Period(period.year, period.quarter - 1) if period.quarter > 1 else Period(period.year - 1, 4)
    reasons = resolution_index(read_json(args.resolutions), shorts, fields) if args.resolutions else {}
    book = DataBook(workbook, protect_through=state.get("config", {}).get("protect_through", "2512"))
    input_hash = digest(workbook)
    report, gaps, missing_reasons = [], [], []
    for company, short in state["companies"]:
        if (period.code, short) not in book.rows:
            raise ValueError(f"대상 분기 행이 없습니다: {period.code} {short}")
        target = book.values(period.code, short)
        previous_present = (prior.code, short) in book.rows
        previous = book.values(prior.code, short) if previous_present else {}
        counts = dict(company=company, short=short, previous_row_present=previous_present,
                      previous_direct_inputs=0, target_direct_inputs=0, target_formulas=0,
                      target_blanks=0, prior_filled_now_blank=0, unexpected_values=0)
        for field, meta in fields.items():
            old, value = previous.get(field), target.get(field)
            if numeric(old):
                counts["previous_direct_inputs"] += 1
            if isinstance(value, str) and value.startswith("="):
                counts["target_formulas"] += 1
                continue
            if numeric(value):
                counts["target_direct_inputs"] += 1
                continue
            if value is not None:
                counts["unexpected_values"] += 1
            else:
                counts["target_blanks"] += 1
                counts["prior_filled_now_blank"] += int(numeric(old))
            key = (short, field)
            gap = dict(company=company, short=short, field=field, label=meta["label"],
                       cell=book.ws.cell(book.rows[(period.code, short)], book.columns[field]).coordinate,
                       priority="prior_filled_now_blank" if numeric(old) and value is None else "other",
                       previous_numeric_value=old if numeric(old) else None, current_value=value,
                       status="blank" if value is None else "unexpected_value",
                       resolution=reasons.get(key))
            gaps.append(gap)
            if key not in reasons:
                missing_reasons.append(dict(short=short, field=field, cell=gap["cell"]))
        report.append(counts)
    totals = {key: sum(row[key] for row in report) for key in (
        "previous_direct_inputs", "target_direct_inputs", "target_formulas", "target_blanks",
        "prior_filled_now_blank", "unexpected_values")}
    result = dict(period=period.code, previous_period=prior.code, workbook=str(workbook),
                  workbook_sha256=input_hash, companies=report, totals=totals, gaps=gaps,
                  reason_coverage_checked=args.resolutions is not None,
                  reason_coverage_complete=not missing_reasons if args.resolutions else None,
                  missing_reasons=missing_reasons,
                  limitation="Checks gap inventory and reason coverage only; does not verify actual source inspection or financial accuracy.")
    protected = {workbook, (run / "state.json").resolve(), (run / "field_catalog.json").resolve()}
    protected.update(Path(state[k]).resolve() for k in ("input", "reference") if state.get(k))
    if output in protected or output.suffix.lower() != ".json":
        raise ValueError("입력·정답·실행 정의를 덮어쓰지 않는 별도 JSON 출력 경로가 필요합니다.")
    if args.resolutions and output == args.resolutions.resolve():
        raise ValueError("사유 목록과 출력 파일은 달라야 합니다.")
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(json.dumps(result, ensure_ascii=False, indent=2, allow_nan=False), encoding="utf-8")
    if digest(workbook) != input_hash:
        raise ValueError("점검 도중 작업 엑셀이 변경됐습니다. 최신 파일로 재점검하십시오.")
    print(json.dumps(dict(period=period.code, previous_period=prior.code, totals=totals,
                          reason_coverage_complete=result["reason_coverage_complete"],
                          missing_reason_count=len(missing_reasons), output=str(output)), ensure_ascii=False))
    return 2 if args.resolutions and missing_reasons else 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (ValueError, KeyError, FileNotFoundError) as exc:
        print(str(exc), file=sys.stderr)
        raise SystemExit(1)
