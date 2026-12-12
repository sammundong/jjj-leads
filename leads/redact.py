"""개인정보 제거. API 응답을 디스크에 쓰기 전에 반드시 거친다."""
import re

# 응답에서 통째로 버리는 필드 (담당자 이름·전화·팩스)
DROP_KEYS = {
    "cntrctInsttOfclNm",
    "cntrctInsttOfclTelNo",
    "cntrctInsttOfclFaxNo",
}

PHONE = re.compile(r"(?<!\d)0\d{1,2}[-.) ]?\d{3,4}[-. ]?\d{4}(?!\d)")
EMAIL = re.compile(r"[\w.+-]+@[\w-]+\.[\w.-]+")
# 한글 2~4자만으로 된 값은 사람 이름일 수 있다고 본다
NAME_LIKE = re.compile(r"^[가-힣]{2,4}$")
# 이름처럼 보이지만 이름이 아닌 값
NOT_NAMES = {"단독", "공동", "분담", "대한민국", "주계약", "부계약", "해당없음"}
# 짧은 업체명·기관명 (예: ○○건설, ○○시청)은 이름으로 보지 않는다
ORG_SUFFIX = re.compile(
    r"(건설|건업|산업|개발|토건|전기|전력|조경|종합|기업|기술|공사|공단|시청|군청|구청|도청)$"
)
# 여러 값이 구분자로 묶여 오는 목록 필드
LIST_KEYS = {"corpList", "dminsttList"}

MASK = "[가림]"


def _mask_text(text):
    text = PHONE.sub(MASK, text)
    return EMAIL.sub(MASK, text)


def _mask_list_field(text):
    """'[1^주계약업체^단독^㈜○○건설^홍길동^...]' 같은 값에서 이름처럼 보이는 칸을 가린다."""
    parts = re.split(r"(\^|\[|\]|,)", text)
    out = []
    for part in parts:
        token = part.strip()
        if (
            NAME_LIKE.match(token)
            and token not in NOT_NAMES
            and not ORG_SUFFIX.search(token)
        ):
            out.append(MASK)
        else:
            out.append(_mask_text(part))
    return "".join(out)


def redact(obj):
    """dict·list·문자열을 재귀로 돌며 개인정보를 지운 새 객체를 돌려준다."""
    if isinstance(obj, dict):
        clean = {}
        for key, value in obj.items():
            if key in DROP_KEYS:
                continue
            if key in LIST_KEYS and isinstance(value, str):
                clean[key] = _mask_list_field(value)
            else:
                clean[key] = redact(value)
        return clean
    if isinstance(obj, list):
        return [redact(v) for v in obj]
    if isinstance(obj, str):
        return _mask_text(obj)
    return obj
