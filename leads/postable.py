"""직직직에 구인 공고를 올릴 수 있는 현장만 남긴다.

남기는 기준(사용자가 2026-12-13에 정함):
  1. 부울경(부산·울산·경남) 현장
  2. 아직 준공하지 않은 공사(공사 중이거나 곧 착공)
  3. 일용 인력이 드는 공사(감리·용역·구매·납품·임차 계약은 뺀다)
"""
from datetime import date

from . import config

IN, OUT, UNKNOWN = "부울경", "다른 지역", "모름"


def region_of(lead):
    """현장이 부울경인지. 현장지역(API 값)이 있으면 그것만 믿고, 없으면 이름으로 짐작한다."""
    site = lead.get("현장지역") or ""
    if site:
        return IN if any(w in site for w in config.REGION_WORDS) else OUT
    name = lead.get("현장명") or ""
    if any(w in name for w in config.REGION_WORDS + config.REGION_CITIES):
        return IN
    guess = lead.get("지역") or ""
    if guess in config.REGION_SIDO:
        return IN
    return OUT if guess else UNKNOWN


def is_open(lead, today):
    """준공일이 지나지 않았으면 참. 준공일을 모르면 남긴다."""
    try:
        return date.fromisoformat(lead.get("준공일") or "") >= today
    except ValueError:
        return True


def needs_labor(lead):
    text = " ".join(str(lead.get(k) or "") for k in ("현장명", "공종", "업종"))
    return not any(w in text for w in config.NO_LABOR_WORDS)


def lookup_order(leads, today):
    """현장지역을 조회할 순서. 부울경으로 짐작되는 것 먼저, 그다음 지역을 모르는 것.

    다른 지역으로 짐작되는 것, 준공한 것, 인력이 안 드는 것은 조회하지 않는다.
    """
    ok = [x for x in leads if is_open(x, today) and needs_labor(x)]
    first = [x for x in ok if region_of(x) == IN]
    later = [x for x in ok if region_of(x) == UNKNOWN]
    return first + later


def keep(leads, today):
    """공고를 올릴 수 있는 현장만. 순서는 그대로 둔다."""
    return [
        x for x in leads
        if region_of(x) == IN and is_open(x, today) and needs_labor(x)
    ]
