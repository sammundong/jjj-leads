from datetime import date

from leads import select
from leads.build import parse_prime_corp, to_lead


# --- corpList 파싱 ---
def test_parse_prime_corp_picks_main_contractor():
    corp = "[1^주계약업체^단독^대호건설 주식회사^[가림]^대한민국^100^대호건설 주식회사^^2248159523]"
    assert parse_prime_corp(corp) == "대호건설 주식회사"


def test_parse_prime_corp_prefers_role_over_order():
    corp = (
        "[1^부계약업체^공동^나중건설^[가림]^대한민국^40^],"
        "[2^주계약업체^공동^먼저건설^[가림]^대한민국^60^]"
    )
    assert parse_prime_corp(corp) == "먼저건설"


def test_parse_prime_corp_empty():
    assert parse_prime_corp("") == ""
    assert parse_prime_corp(None) == ""


def test_to_lead_maps_fields():
    item = {
        "untyCntrctNo": "A1",
        "cnstwkNm": "○○아파트 신축공사",
        "cntrctCnclsDate": "2026-12-10",
        "totCntrctAmt": "1,000,000",
        "corpList": "[1^주계약업체^단독^대호건설^[가림]^대한민국^100^]",
        "cntrctInsttNm": "부산광역시",
    }
    lead = to_lead(item)
    assert lead["규모"] == 1000000
    assert lead["원청"] == "대호건설"
    assert lead["날짜"] == "2026-12-10"


# --- exclude ---
def test_drop_excluded():
    leads = [{"원청": "A"}, {"원청": "B"}, {"원청": "C"}]
    assert select.drop_excluded(leads, {"B"}) == [{"원청": "A"}, {"원청": "C"}]


# --- dedup ---
def test_dedup_by_contract_no():
    leads = [
        {"untyCntrctNo": "1", "원청": "A", "현장명": "X"},
        {"untyCntrctNo": "1", "원청": "A", "현장명": "X dup"},
        {"untyCntrctNo": "2", "원청": "B", "현장명": "Y"},
    ]
    out = select.dedup(leads)
    assert [x["untyCntrctNo"] for x in out] == ["1", "2"]


def test_dedup_by_pair_when_no_number():
    leads = [
        {"untyCntrctNo": "", "원청": "A", "현장명": "X"},
        {"untyCntrctNo": "", "원청": "A", "현장명": "X"},
    ]
    assert len(select.dedup(leads)) == 1


def test_drop_recent():
    leads = [{"현장명": "옛현장"}, {"현장명": "새현장"}]
    assert select.drop_recent(leads, {"옛현장"}) == [{"현장명": "새현장"}]


# --- score ---
def test_score_orders_by_size_and_recency():
    today = date(2026, 12, 12)
    leads = [
        {"규모": 100, "날짜": "2026-12-12"},   # 큼 + 최신
        {"규모": 10, "날짜": "2026-12-06"},    # 작음 + 오래
    ]
    out = select.score(leads, today=today)
    assert out[0]["규모"] == 100
    assert out[0]["점수"] >= out[1]["점수"]


def test_score_handles_bad_date():
    out = select.score([{"규모": 0, "날짜": ""}], today=date(2026, 12, 12))
    assert out[0]["점수"] == 0.0


# --- top_n ---
def test_top_n_zero_keeps_all():
    leads = [{"점수": i} for i in range(5)]
    assert select.top_n(leads, 0) == leads


def test_top_n_limits():
    leads = [{"점수": i} for i in range(5)]
    assert len(select.top_n(leads, 2)) == 2
