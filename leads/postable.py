"""직직직에 구인 공고를 올릴 수 있는 현장만 남긴다.

남기는 기준:
  1. 지역. config.REGION_ALL이 참이면 전국(사용자가 2026-12-20에 정함),
     거짓이면 부울경(부산·울산·경남)만 남긴다(2026-12-13 기준).
  2. 아직 준공하지 않은 공사(공사 중이거나 곧 착공). 준공이 2주 안 남은 현장은 뺀다.
  3. 일용 인력이 드는 공사(감리·용역·구매·납품·임차 계약은 뺀다)
같은 회사의 같은 현장이 차수별로 여러 계약이면 한 줄만 남긴다.
"""
import re
from datetime import date

from . import config

IN, OUT, UNKNOWN = "부울경", "다른 지역", "모름"

# 현장명에서 차수를 나타내는 말. 괄호 밖에 적힌 "3차", "제2차분", "총괄"도 같은 현장으로 본다.
# "2차선", "1차로"는 차수가 아니라 도로 폭이라 건드리지 않는다.
_PHASE = re.compile(r"(제\s*)?\d+\s*차(분|년도)?(?![선로])|총괄|장기계속")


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


def in_scope(lead):
    """현장 목록에 남길 지역인지. REGION_ALL이면 전국이 대상이다."""
    return config.REGION_ALL or region_of(lead) == IN


def is_open(lead, today):
    """준공까지 MIN_DAYS_LEFT일 넘게 남았으면 참. 준공일을 모르면 남긴다."""
    try:
        end = date.fromisoformat(lead.get("준공일") or "")
    except ValueError:
        return True
    return (end - today).days >= config.MIN_DAYS_LEFT


def site_key(lead):
    """같은 현장의 차수 계약을 한 줄로 묶는 열쇠: 회사 + 괄호와 차수를 뺀 현장명."""
    name = re.sub(r"\([^)]*\)|\[[^\]]*\]", "", lead.get("현장명") or "")
    name = _PHASE.sub("", name)
    return lead.get("원청") or "", re.sub(r"\s+", "", name)


def needs_labor(lead):
    text = " ".join(str(lead.get(k) or "") for k in ("현장명", "공종", "업종"))
    return not any(w in text for w in config.NO_LABOR_WORDS)


def lookup_order(leads, today):
    """현장지역을 조회할 순서.

    전국이 대상이면 받은 순서(점수 높은 순) 그대로다.
    부울경만이면 부울경으로 짐작되는 것 먼저, 그다음 지역을 모르는 것이고
    다른 지역으로 짐작되는 것은 조회하지 않는다.
    준공한 것과 인력이 안 드는 것은 어느 쪽이든 조회하지 않는다.
    """
    ok = [x for x in leads if is_open(x, today) and needs_labor(x)]
    if config.REGION_ALL:
        return ok
    first = [x for x in ok if region_of(x) == IN]
    later = [x for x in ok if region_of(x) == UNKNOWN]
    return first + later


def keep(leads, today):
    """공고를 올릴 수 있는 현장만. 순서는 그대로 두고, 같은 현장은 앞의 한 줄만 남긴다."""
    seen, out = set(), []
    for x in leads:
        if not (in_scope(x) and is_open(x, today) and needs_labor(x)):
            continue
        key = site_key(x)
        if key in seen:
            continue
        seen.add(key)
        out.append(x)
    return out
