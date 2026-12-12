"""redact된 계약 항목을 리드 레코드로 바꾼다."""
import re

# corpList 안에서 업체명이 아닌 칸 (가려졌거나 역할·국가·형태 등)
_NON_NAME = {"[가림]", "주계약업체", "부계약업체", "단독", "공동", "분담", "대한민국", ""}


def parse_prime_corp(corp_list):
    """corpList 문자열에서 주계약업체(원청) 업체명을 뽑는다.

    예: '[1^주계약업체^단독^대호건설 주식회사^[가림]^대한민국^100^...],[2^...]'
    """
    if not corp_list or not isinstance(corp_list, str):
        return ""
    entries = re.split(r"\],\s*\[", corp_list.strip())
    best = ""
    for entry in entries:
        fields = [f.strip(" []") for f in entry.split("^")]
        role = fields[1] if len(fields) > 1 else ""
        # 업체명 후보: 숫자만/가림/역할어가 아닌 칸 중 가장 그럴듯한 것
        names = [
            f for f in fields
            if f and f not in _NON_NAME and not re.fullmatch(r"[\d.]+", f)
        ]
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
