from datetime import date

import pytest

from leads import corp
from leads.build import parse_prime_bizno

TODAY = date(2026, 12, 14)


def test_parse_prime_bizno_prefers_prime_contractor():
    text = (
        "[1^부계약업체^공동^나라건설^[가림]^대한민국^40^나라건설^^1111111111],"
        "[2^주계약업체^공동^대호건설 주식회사^[가림]^대한민국^60^대호건설 주식회사^^2248159523]"
    )
    assert parse_prime_bizno(text) == "2248159523"
    assert parse_prime_bizno("[1^주계약업체^단독^대호건설^[가림]^대한민국^100^대호건설^^]") == ""
    assert parse_prime_bizno(None) == ""


def test_clean_phone_drops_mobile_and_junk():
    assert corp.clean_phone("051-123-4567") == "051-123-4567"
    assert corp.clean_phone("1588-1234") == "1588-1234"
    assert corp.clean_phone("010-1234-5678") == ""
    assert corp.clean_phone("01012345678") == ""
    assert corp.clean_phone("없음") == ""
    assert corp.clean_phone(None) == ""


def test_to_row_never_keeps_representative_name():
    item = {
        "telNo": "051-123-4567", "adrs": "부산광역시 사하구", "dtlAdrs": "1층",
        "hmpgAdrs": "www.example.com", "ceoNm": "홍길동", "faxNo": "051-000-0000",
    }
    row = corp.to_row({"사업자번호": "2248159523", "원청": "대호건설"}, item, TODAY)
    assert row["기업전화"] == "051-123-4567"
    assert row["회사주소"] == "부산광역시 사하구 1층"
    assert set(row) == set(corp.COLS)
    assert "홍길동" not in row.values()


def test_fetch_tries_inquiry_codes_and_ignores_other_companies(monkeypatch):
    seen = []

    def fake_get(session, url, params, key, retries=0):
        seen.append(params["inqryDiv"])
        if params["inqryDiv"] == "3":
            items = [{"bizno": "9999999999", "telNo": "02-000-0000"}]  # 다른 회사
        else:
            items = [{"bizno": "2248159523", "telNo": "033-111-2222", "ceoNm": "홍길동"}]
        return {"response": {"body": {"items": items, "totalCount": 1}}}

    monkeypatch.setattr(corp, "_get_json", fake_get)
    monkeypatch.setattr(corp, "_working_div", [])
    lead = {"사업자번호": "2248159523", "원청": "대호건설"}
    row = corp.fetch("key", lead, None, TODAY)
    assert row["기업전화"] == "033-111-2222"
    assert seen == ["3", "1"]
    corp.fetch("key", lead, None, TODAY)
    assert seen == ["3", "1", "1"]  # 되는 값을 기억한다


def test_fetch_by_name_needs_exactly_one_company(monkeypatch):
    def fake_get(session, url, params, key, retries=0):
        items = {
            "가나건설 주식회사": [
                {"corpNm": "(주)가나건설", "bizno": "1234567890", "telNo": "051-123-4567", "ceoNm": "홍길동"},
                {"corpNm": "가나건설산업", "bizno": "5555555555", "telNo": "02-555-5555"},
            ],
            "흔한건설": [
                {"corpNm": "흔한건설", "bizno": "1111111111", "telNo": "02-111-1111"},
                {"corpNm": "흔한건설", "bizno": "2222222222", "telNo": "02-222-2222"},
            ],
        }[params["corpNm"]]
        return {"response": {"body": {"items": items, "totalCount": len(items)}}}

    monkeypatch.setattr(corp, "_get_json", fake_get)
    row = corp.fetch_by_name("key", {"원청": "가나건설 주식회사"}, None, TODAY)
    assert (row["사업자번호"], row["기업전화"]) == ("1234567890", "051-123-4567")
    assert "홍길동" not in row.values()
    assert corp.fetch_by_name("key", {"원청": "흔한건설"}, None, TODAY) is None


def test_fill_uses_saved_rows_by_number_then_by_name(tmp_path, monkeypatch):
    path = tmp_path / "corp_phones.csv"
    corp.save(path, [
        dict.fromkeys(corp.COLS, "") | {"사업자번호": "2248159523", "회사": "대호건설", "기업전화": "033-111-2222"},
        dict.fromkeys(corp.COLS, "") | {"회사": "검색건설", "기업전화": "010-9999-8888", "홈페이지": "a.example"},
    ])
    monkeypatch.setattr(corp, "fetch", lambda *a, **k: pytest.fail("저장분이 있으면 API를 부르지 않는다"))
    leads = [
        {"원청": "이름이 바뀐 대호", "사업자번호": "2248159523"},
        {"원청": "검색건설", "사업자번호": ""},
    ]
    cached, fetched, _ = corp.fill("key", leads, path, TODAY)
    assert (cached, fetched) == (2, 0)
    assert leads[0]["기업전화"] == "033-111-2222"
    # 손으로 적은 줄이라도 휴대전화는 쓰지 않는다.
    assert leads[1]["기업전화"] == "" and leads[1]["홈페이지"] == "a.example"


def test_fill_stops_calling_api_after_failure_and_saves_new_rows(tmp_path, monkeypatch):
    path = tmp_path / "corp_phones.csv"
    calls = []

    def fake_fetch(key, lead, session, today):
        calls.append(lead["원청"])
        if lead["원청"] == "둘째":
            raise RuntimeError("활용신청 안 됨")
        return corp.to_row(lead, {"telNo": "02-123-4567"}, today)

    monkeypatch.setattr(corp, "fetch", fake_fetch)
    monkeypatch.setattr(corp.time, "sleep", lambda s: None)
    leads = [{"원청": n, "사업자번호": str(i) * 10} for i, n in enumerate(["첫째", "둘째", "셋째"], 1)]
    cached, fetched, api = corp.fill("key", leads, path, TODAY)
    assert calls == ["첫째", "둘째"]
    assert (cached, fetched, api) == (0, 1, "실패")
    assert leads[0]["기업전화"] == "02-123-4567" and "기업전화" not in leads[2]
    assert [r["회사"] for r in corp.load(path)] == ["첫째"]
