from datetime import date

import pytest

from leads import config, postable

TODAY = date(2026, 12, 14)


def _lead(**over):
    base = {"현장명": "도로 정비공사", "지역": "부산", "공종": "토목공사", "준공일": "2027-06-30"}
    return dict(base, **over)


@pytest.fixture
def bulgyeong_only(monkeypatch):
    """2026-12-13 기준(부울경만)으로 돌린다."""
    monkeypatch.setattr(config, "REGION_ALL", False)


def test_site_region_wins_over_guess():
    assert postable.region_of(_lead(현장지역="경상남도 창원시")) == postable.IN
    # 발주기관은 부산이지만 실제 현장은 경북이다.
    assert postable.region_of(_lead(현장지역="경상북도 포항시")) == postable.OUT


def test_region_guess_from_names():
    assert postable.region_of(_lead(지역="서울", 현장명="김해 신축공사")) == postable.IN
    assert postable.region_of(_lead(지역="서울")) == postable.OUT
    assert postable.region_of(_lead(지역="")) == postable.UNKNOWN


def test_keep_drops_finished_other_region_and_no_labor(bulgyeong_only):
    leads = [
        _lead(현장명="가"),
        _lead(현장명="나", 준공일="2026-12-01"),
        _lead(현장명="다", 지역="서울"),
        _lead(현장명="라 감리"),
        _lead(현장명="마", 준공일=""),
        _lead(현장명="바", 지역=""),
    ]
    assert [x["현장명"] for x in postable.keep(leads, TODAY)] == ["가", "마"]


def test_keep_drops_sites_about_to_finish_and_repeated_phases(bulgyeong_only):
    leads = [
        _lead(현장명="곧 끝남", 준공일="2026-12-20"),
        _lead(원청="가", 현장명="하천 정비사업(총괄,1차분)"),
        _lead(원청="가", 현장명="하천 정비사업 (3차분)"),
        _lead(원청="나", 현장명="하천 정비사업(기계)"),
        _lead(지역="광주", 현장명="2026년 익산청 국도ITS 구축공사"),
    ]
    out = postable.keep(leads, TODAY)
    assert [(x.get("원청"), x["현장명"]) for x in out] == [
        ("가", "하천 정비사업(총괄,1차분)"), ("나", "하천 정비사업(기계)"),
    ]


def test_lookup_order_asks_region_first_then_unknown(bulgyeong_only):
    leads = [
        _lead(현장명="모름", 지역=""),
        _lead(현장명="서울", 지역="서울"),
        _lead(현장명="부산"),
        _lead(현장명="끝남", 준공일="2026-01-01"),
    ]
    assert [x["현장명"] for x in postable.lookup_order(leads, TODAY)] == ["부산", "모름"]


def test_nationwide_keeps_every_region(monkeypatch):
    """전국이 대상이면 지역으로는 거르지 않고, 준공한 것과 인력이 안 드는 것만 뺀다."""
    monkeypatch.setattr(config, "REGION_ALL", True)
    leads = [
        _lead(현장명="가"),
        _lead(현장명="나", 준공일="2026-12-01"),
        _lead(현장명="다", 지역="서울"),
        _lead(현장명="라 감리"),
        _lead(현장명="바", 지역=""),
    ]
    assert [x["현장명"] for x in postable.keep(leads, TODAY)] == ["가", "다", "바"]
    assert [x["현장명"] for x in postable.lookup_order(leads, TODAY)] == ["가", "다", "바"]
