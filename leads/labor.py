"""현장에 필요한 인력을 계약 정보로 추정한다.

필요 인원을 알려 주는 공공 API는 없다. 여기 숫자는 모두 계산으로 낸 추정이며
업체에 확인하기 전에는 구인 인원으로 쓰지 않는다.

  연인원 = 계약금액 ÷ 1.1(부가세) × 노무비율 ÷ 하루 평균 노임
  하루 인원 = 연인원 ÷ (공사 달력일수 × 작업일 비율)
"""
import math
from datetime import date

from . import config

# (공종·업종·현장명에서 찾는 말, 그 공사에서 주로 쓰는 직종)
_TRADES = [
    (("철근", "콘크리트"), ["형틀목공", "철근공", "콘크리트공"]),
    (("건축", "신축", "증축", "리모델링", "개축"), ["형틀목공", "철근공", "미장공", "보통인부"]),
    (("전기",), ["내선전공"]),
    (("통신",), ["통신내선공"]),
    (("소방",), ["배관공"]),
    (("기계설비", "설비", "배관", "냉난방"), ["배관공", "용접공"]),
    (("상수도", "하수", "관로", "관거"), ["배관공", "보통인부"]),
    (("포장", "도로", "아스콘"), ["포장공", "보통인부"]),
    (("조경", "식재", "공원"), ["조경공", "보통인부"]),
    (("도장",), ["도장공"]),
    (("방수",), ["방수공"]),
    (("철거", "해체"), ["할석공", "보통인부"]),
    (("토목", "토공", "하천", "정비", "준설", "사방"), ["보통인부", "형틀목공", "철근공"]),
]
_MAX_TRADES = 5


def guess_trades(*texts):
    """공종·업종·현장명에 나오는 말로 필요한 직종을 짐작한다. 모르면 보통인부."""
    text = " ".join(t for t in texts if t)
    found = []
    for words, trades in _TRADES:
        if any(w in text for w in words):
            found += [t for t in trades if t not in found]
    return (found or ["보통인부"])[:_MAX_TRADES]


def _days(start, end):
    try:
        return (date.fromisoformat(end) - date.fromisoformat(start)).days + 1
    except (TypeError, ValueError):
        return 0


def estimate(lead):
    """리드 하나의 추정값을 돌려준다. 계산할 수 없는 값은 빈 문자열이다."""
    won = lead.get("규모") or 0
    person_days = round(won / 1.1 * config.LABOR_RATE / config.AVG_DAILY_WAGE)
    days = _days(lead.get("착공일"), lead.get("준공일"))
    per_day = ""
    if person_days > 0 and days > 0:
        per_day = max(1, math.ceil(person_days / (days * config.WORKDAY_RATIO)))
    trades = guess_trades(lead.get("공종"), lead.get("업종"), lead.get("현장명"))
    return {
        "공사일수": days if days > 0 else "",
        "연인원": person_days if person_days > 0 else "",
        "하루인원": per_day,
        "직종": ", ".join(trades),
    }


def add_estimates(leads):
    for lead in leads:
        lead.update(estimate(lead))
    return leads
