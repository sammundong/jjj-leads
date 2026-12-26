"""저장해 둔 리드 파일로 엑셀을 다시 만든다. 계약 API를 부르지 않아 하루 한도와 상관없다.

실행: python -m leads.demo 2026-12-13
결과: output/call_list_날짜_demo.xlsx, .md, output/images_날짜_demo.zip

저장분(leads_날짜.json)은 점수 상위 일부라서 "전체(참고)" 시트는 그만큼만 들어간다.
현장지역·업종은 계약 API가 필요해 비어 있고, 부울경 여부는 기관 이름·현장명으로 짐작한다.
기업 전화번호는 저장분에 사업자번호가 있거나 corp_phones.csv에 그 회사가 있을 때만 채워진다
(2026-12-13 저장분에는 사업자번호가 없다).
이미 만든 엑셀의 줄을 그대로 두고 양식만 새로 바꾸려면 leads.migrate를 쓴다.
"""
import json
import sys
from datetime import date

from . import calllist, config, corp, labor, postable, select
from .collect import api_key
from .run import OUT, ROOT


def main(stamp):
    today = date.fromisoformat(stamp)
    leads = json.loads((OUT / f"leads_{stamp}.json").read_text(encoding="utf-8"))
    everything = select.score(labor.add_estimates(leads), today=today)
    in_range = calllist.candidates(everything, today)
    chosen = postable.keep(in_range, today)[:config.SHEET_MAX]

    cached, fetched, api = corp.fill(api_key(), chosen, ROOT / "corp_phones.csv", today)
    with_phone = sum(1 for x in chosen if x.get("기업전화"))
    # 엑셀을 만들 때 현장 이미지도 함께 넣는다. 그림을 못 만들어도 엑셀은 만들어진다.
    images = calllist.write(OUT, f"{stamp}_demo", chosen, everything)
    print(
        f"데모: 저장분 {len(everything)}건, 금액 범위 {len(in_range)}건, "
        f"공고를 올릴 수 있는 현장(부울경, 준공 전) {len(chosen)}곳"
    )
    print(
        f"기업 전화번호: {len(chosen)}곳 중 {with_phone}곳 "
        f"(저장분 {cached}, API 신규 {fetched}, 조달업체 API {api})"
    )
    print(f"현장 이미지: {images['그림 줄']}줄에 그림, zip에 {images['이미지']}장")
    print(f"파일: output/call_list_{stamp}_demo.xlsx")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1]))
