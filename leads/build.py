"""redact된 계약 항목을 리드 레코드로 바꾼다."""
import re

# corpList 안에서 업체명이 아닌 칸 (역할·국가·계약 형태 등)
_NON_NAME = {
    "주계약업체", "부계약업체", "단독", "공동", "분담",
    "공동이행", "분담이행", "대한민국", "",
}
# redact가 남긴 가림 표시. 대괄호가 떨어져 나간 "가림"도 함께 거른다.
_MASKED = re.compile(r"^\[?가림\]?$")


def _is_name(field):
    return (
        field not in _NON_NAME
        and not _MASKED.match(field)
        and not re.fullmatch(r"[\d.]+", field)
    )


def parse_prime_corp(corp_list):
    """corpList 문자열에서 주계약업체(원청) 업체명을 뽑는다. 알 수 없으면 빈 문자열.

    예: '[1^주계약업체^단독^대호건설 주식회사^[가림]^대한민국^100^...],[2^...]'
    """
    if not corp_list or not isinstance(corp_list, str):
        return ""
    entries = re.split(r"\],\s*\[", corp_list.strip())
    best = ""
    for entry in entries:
        fields = [f.strip(" []") for f in entry.split("^")]
        role = fields[1] if len(fields) > 1 else ""
        # 업체명 후보: 숫자만/가림/역할어가 아닌 칸 중 첫 번째
        names = [f for f in fields if _is_name(f)]
        name = names[0] if names else ""
        if role == "주계약업체" and name:
            return name
        if name and not best:
            best = name
    return best


def _amount(value):
    if value is None:
        return 0
    digits = re.sub(r"[^\d]", "", str(value))
    return int(digits) if digits else 0


def to_lead(item):
    """계약 항목 하나를 리드 레코드로 변환한다."""
    return {
        "untyCntrctNo": item.get("untyCntrctNo", ""),
        "현장명": item.get("cnstwkNm", ""),
        "날짜": (item.get("cntrctCnclsDate") or item.get("cntrctDate") or "")[:10],
        "규모": _amount(item.get("totCntrctAmt")),
        "원청": parse_prime_corp(item.get("corpList", "")),
        "발주기관": item.get("cntrctInsttNm", ""),
        "출처": item.get("cntrctDtlInfoUrl") or item.get("cntrctInfoUrl") or "",
    }


def build_leads(items):
    return [to_lead(it) for it in items]
