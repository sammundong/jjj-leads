from leads.redact import MASK, redact


def test_drops_official_contact_fields():
    row = {
        "cnstwkNm": "○○ 도로 보수공사",
        "cntrctInsttOfclNm": "홍길동",
        "cntrctInsttOfclTelNo": "051-123-4567",
        "cntrctInsttOfclFaxNo": "051-123-4568",
    }
    assert redact(row) == {"cnstwkNm": "○○ 도로 보수공사"}


def test_masks_name_like_tokens_in_corp_list():
    row = {"corpList": "[1^주계약업체^단독^주식회사 가나건설^홍길동^대한민국^100]"}
    out = redact(row)["corpList"]
    assert "홍길동" not in out
    assert "주식회사 가나건설" in out
    assert "단독" in out and "대한민국" in out


def test_masks_phone_and_email_anywhere():
    data = {"items": [{"memo": "문의 010-1234-5678, a.b@example.com"}]}
    memo = redact(data)["items"][0]["memo"]
    assert "010-1234-5678" not in memo
    assert "example.com" not in memo
    assert MASK in memo


def test_keeps_dates_amounts_and_numbers():
    row = {"cntrctCnclsDate": "2026-12-01", "totCntrctAmt": "1234567890", "n": 3}
    assert redact(row) == row
