"""계약별 공사서비스정보(공사현장지역명, 업종명)를 받아 리드에 붙인다.

계약 1건에 호출 1번이라 점수 높은 리드 일부에만 쓴다. 실패해도 전체 실행은 멈추지 않는다.
관련업체명 등 다른 칸은 저장하지 않는다.
"""
import time

import requests

from . import config
from .collect import _get_json, _items

_MAX_FAILS = 5  # 연달아 이만큼 실패하면 그만둔다


def pick_site(items):
    """응답 항목에서 (현장지역, 업종)을 고른다. 대표 항목이 있으면 그것을 쓴다."""
    if not items:
        return "", ""
    main = next((it for it in items if it.get("rprsntYn") == "Y"), items[0])
    region = main.get("cnstrtsiteRgnNm") or ""
    if not region:
        region = next((it.get("cnstrtsiteRgnNm") for it in items if it.get("cnstrtsiteRgnNm")), "")
    return str(region).strip(), str(main.get("indstrytyNm") or "").strip()


def add_site_info(key, leads, limit=config.SITE_INFO_MAX):
    """앞에서부터 limit건에 현장지역·업종을 채운다. (조회한 건수, 채운 건수)를 돌려준다."""
    url = config.G2B_BASE + config.G2B_CNSTWK_SERVC
    session = requests.Session()
    asked = filled = fails = 0
    for lead in leads[:limit]:
        number = lead.get("untyCntrctNo")
        if not number:
            continue
        params = {
            "serviceKey": key, "untyCntrctNo": number,
            "type": "json", "numOfRows": 20, "pageNo": 1,
        }
        asked += 1
        try:
            _, items = _items(_get_json(session, url, params, key, retries=2))
        except (RuntimeError, requests.RequestException) as exc:
            response = getattr(exc, "response", None)
            if response is not None and response.status_code == 429:
                break  # 하루 호출 한도를 다 썼다. 더 불러도 소용없다.
            fails += 1
            if fails >= _MAX_FAILS:
                break
            continue
        fails = 0
        region, trade = pick_site(items)
        if region or trade:
            filled += 1
            lead["현장지역"], lead["업종"] = region, trade
        time.sleep(config.PAGE_DELAY)
    return asked, filled
