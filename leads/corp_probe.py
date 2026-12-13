"""조달업체 기본정보 API가 되는지 회사 한 곳으로 확인한다. 값은 찍지 않고 있는지만 알린다.

실행: python -m leads.corp_probe
"""
import json
import sys
from datetime import date
from pathlib import Path

import requests

from . import config, corp
from .build import parse_prime_bizno, parse_prime_corp
from .collect import _get_json, _items, api_key

FIXTURE = Path(__file__).resolve().parent.parent / "tests" / "fixtures" / "g2b_cnstwk_list.json"


def main():
    key = api_key()
    body = json.loads(FIXTURE.read_text(encoding="utf-8"))
    number = parse_prime_bizno(body["response"]["body"]["items"][0]["corpList"])
    url = config.CORP_BASE + config.CORP_BASIC_INFO
    session = requests.Session()
    for div in config.CORP_INQRY_DIVS:
        params = {
            "serviceKey": key, "inqryDiv": div, "bizno": number,
            "type": "json", "numOfRows": 5, "pageNo": 1,
        }
        try:
            total, items = _items(_get_json(session, url, params, key, retries=2))
        except (RuntimeError, requests.RequestException) as exc:
            status = getattr(getattr(exc, "response", None), "status_code", None)
            print(f"조회구분 {div}: 실패 ({type(exc).__name__}, HTTP {status})")
            continue
        same = [it for it in items if str(it.get("bizno", "")).replace("-", "") == number]
        fields = sorted(items[0].keys()) if items else []
        print(f"조회구분 {div}: total={total}, 항목 {len(items)}건, 같은 사업자번호 {len(same)}건")
        if fields:
            print(f"  필드: {', '.join(fields)}")
    # 회사 이름으로도 찾을 수 있는지: 조회구분과 기간 조건을 바꿔 가며 건수만 본다.
    name = parse_prime_corp(body["response"]["body"]["items"][0]["corpList"])
    short = name.replace("주식회사", "").strip()
    ranges = {"기간 없음": {}, "2000~오늘": {
        "inqryBgnDt": "200001010000", "inqryEndDt": date.today().strftime("%Y%m%d") + "2359",
    }}
    for label, extra in ranges.items():
        for div in config.CORP_INQRY_DIVS:
            for word in (name, short):
                params = {
                    "serviceKey": key, "inqryDiv": div, "corpNm": word,
                    "type": "json", "numOfRows": 5, "pageNo": 1, **extra,
                }
                try:
                    total, items = _items(_get_json(session, url, params, key, retries=1))
                except (RuntimeError, requests.RequestException) as exc:
                    print(f"이름 조회 [{label}] 조회구분 {div} '{word}': 실패 ({type(exc).__name__})")
                    continue
                hit = sum(1 for it in items if str(it.get("bizno", "")) == number)
                print(
                    f"이름 조회 [{label}] 조회구분 {div} '{word}': total={total}, "
                    f"항목 {len(items)}건, 찾던 회사 {hit}건"
                )
    row = corp.fetch(key, {"사업자번호": number, "원청": ""}, session, date.today())
    if not row:
        print("결과: 회사 정보를 받지 못했다.")
        return 1
    filled = [c for c in ("기업전화", "회사주소", "홈페이지") if row[c]]
    print(f"결과: 성공. 값이 있는 칸: {', '.join(filled) or '없음'}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
