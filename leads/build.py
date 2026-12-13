"""redact된 계약 항목을 리드 레코드로 바꾼다."""
import re

# corpList 안에서 업체명이 아닌 칸 (역할·국가·계약 형태 등)
_NON_NAME = {
    "주계약업체", "부계약업체", "단독", "공동", "분담",
    "공동이행", "분담이행", "대한민국", "",
}
# redact가 남긴 가림 표시. 대괄호가 떨어져 나간 "가림"도 함께 거른다.
_MASKED = re.compile(r"^\[?가림\]?$")

# 기관 이름에서 시도를 짐작할 때 찾는 말과 표시할 이름
_SIDO = [
    ("서울", "서울"), ("부산", "부산"), ("대구", "대구"), ("인천", "인천"),
    ("광주", "광주"), ("대전", "대전"), ("울산", "울산"), ("세종", "세종"),
    ("경기", "경기"), ("강원", "강원"), ("제주", "제주"),
    ("충청북도", "충북"), ("충북", "충북"), ("충청남도", "충남"), ("충남", "충남"),
    ("전라북도", "전북"), ("전북", "전북"), ("전라남도", "전남"), ("전남", "전남"),
    ("경상북도", "경북"), ("경북", "경북"), ("경상남도", "경남"), ("경남", "경남"),
]


def _is_name(field):
    return (
        field not in _NON_NAME
        and not _MASKED.match(field)
        and not re.fullmatch(r"[\d.]+", field)
    )


def _entries(list_text):
    """'[a^b^c],[d^e^f]' 꼴 목록을 칸 목록의 목록으로 나눈다."""
    if not list_text or not isinstance(list_text, str):
        return []
    return [
        [f.strip(" []") for f in entry.split("^")]
        for entry in re.split(r"\],\s*\[", list_text.strip())
    ]


def parse_prime_corp(corp_list):
    """corpList 문자열에서 주계약업체(원청) 업체명을 뽑는다. 알 수 없으면 빈 문자열.

    예: '[1^주계약업체^단독^대호건설 주식회사^[가림]^대한민국^100^...],[2^...]'
    """
    best = ""
    for fields in _entries(corp_list):
        role = fields[1] if len(fields) > 1 else ""
        # 업체명 후보: 숫자만/가림/역할어가 아닌 칸 중 첫 번째
        names = [f for f in fields if _is_name(f)]
        name = names[0] if names else ""
        if role == "주계약업체" and name:
            return name
        if name and not best:
            best = name
    return best


def parse_prime_bizno(corp_list):
    """주계약업체(없으면 첫 업체)의 사업자등록번호 10자리. 없으면 빈 문자열.

    corpList 항목의 마지막 칸이 사업자등록번호다.
    """
    best = ""
    for fields in _entries(corp_list):
        number = fields[-1] if fields else ""
        if not re.fullmatch(r"\d{10}", number):
            continue
        if len(fields) > 1 and fields[1] == "주계약업체":
            return number
        best = best or number
    return best


def parse_demand_instt(dminstt_list):
    """dminsttList에서 첫 수요기관 이름을 뽑는다.

    예: '[1^4261000^강원특별자치도 횡성군^지방자치단체^^^]'
    """
    entries = _entries(dminstt_list)
    if not entries or len(entries[0]) < 3:
        return ""
    name = entries[0][2]
    return "" if _MASKED.match(name) else name


def guess_region(*org_names):
    """기관 이름에 가장 먼저 나오는 시도를 돌려준다. 현장 위치가 아니라 추정이다."""
    text = " ".join(n for n in org_names if n)
    hits = [(text.find(word), short) for word, short in _SIDO if word in text]
    return min(hits)[1] if hits else ""


def _amount(value):
    if value is None:
        return 0
    digits = re.sub(r"[^\d]", "", str(value))
    return int(digits) if digits else 0


def to_lead(item):
    """계약 항목 하나를 리드 레코드로 변환한다."""
    demand = parse_demand_instt(item.get("dminsttList", ""))
    buyer = item.get("cntrctInsttNm", "")
    return {
        "untyCntrctNo": item.get("untyCntrctNo", ""),
        "현장명": item.get("cnstwkNm", ""),
        "날짜": (item.get("cntrctCnclsDate") or item.get("cntrctDate") or "")[:10],
        "규모": _amount(item.get("totCntrctAmt")),
        "원청": parse_prime_corp(item.get("corpList", "")),
        "사업자번호": parse_prime_bizno(item.get("corpList", "")),
        "발주기관": buyer,
        "수요기관": demand,
        "지역": guess_region(demand, buyer),
        "계약구분": item.get("lngtrmCtnuDivNm") or "",
        "공종": item.get("pubPrcrmntClsfcNm") or "",
        "착공일": (item.get("cbgnDate") or "")[:10],
        "준공일": (item.get("ttalCcmpltDate") or item.get("thtmCcmpltDate") or "")[:10],
        "계약방법": item.get("cntrctCnclsMthdNm") or "",
        "출처": item.get("cntrctDtlInfoUrl") or item.get("cntrctInfoUrl") or "",
    }


def build_leads(items):
    return [to_lead(it) for it in items]
