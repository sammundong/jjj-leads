"""저장해 둔 리드 파일로 엑셀을 다시 만든다. 계약 API를 부르지 않아 하루 한도와 상관없다.

실행: python -m leads.demo 2026-12-13
결과: output/call_list_날짜_demo.xlsx, .md

저장분(leads_날짜.json)은 점수 상위 일부라서 "전체" 시트는 그만큼만 들어간다.
현장지역·업종은 계약 API가 필요해 비어 있고, 기업 전화번호는 조달업체 API로 채운다.
"""
import json
import sys
from datetime import date

from . import calllist, corp, labor, notion, select
from .collect import api_key
from .run import OUT, ROOT


def main(stamp):
    today = date.fromisoformat(stamp)
    leads = json.loads((OUT / f"leads_{stamp}.json").read_text(encoding="utf-8"))
    everything = select.score(labor.add_estimates(leads), today=today)
    to_call = calllist.candidates(everything, today)
    chosen = notion.pick(to_call, [], today)

    cached, fetched, api = corp.fill(api_key(), chosen, ROOT / "corp_phones.csv", today)
    with_phone = sum(1 for x in chosen if x.get("기업전화"))
    calllist.write(OUT, f"{stamp}_demo", chosen, to_call, everything)
    print(
        f"데모: 저장분 {len(everything)}건, 금액 범위 {len(to_call)}건, 전화 목록 {len(chosen)}곳"
    )
    print(
        f"기업 전화번호: {len(chosen)}곳 중 {with_phone}곳 "
        f"(저장분 {cached}, API 신규 {fetched}, 조달업체 API {api})"
    )
    print(f"파일: output/call_list_{stamp}_demo.xlsx")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1]))
