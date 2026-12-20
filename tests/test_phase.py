"""같은 현장의 차수 계약 묶기와, 묶은 뒤 엑셀에 보이는 추정 지역."""
from datetime import date

from leads import calllist, postable

TODAY = date(2026, 12, 14)


def _lead(corp, site, **over):
    base = {"원청": corp, "현장명": site, "지역": "경북", "공종": "토목공사", "준공일": "2027-06-30"}
    return dict(base, **over)


def test_phase_written_outside_brackets_is_same_site():
    # 2026-12-13 저장분에서 두 줄로 나왔던 실제 이름이다.
    leads = [
        _lead("대림이앤씨 주식회사", "오류 자연재해 위험개선지구 정비사업(총괄)"),
        _lead("대림이앤씨 주식회사", "오류 자연재해 위험개선지구 정비사업 3차"),
        _lead("대림이앤씨 주식회사", "오류 자연재해 위험개선지구 정비사업 제2차분"),
    ]
    out = postable.keep(leads, TODAY)
    assert [x["현장명"] for x in out] == ["오류 자연재해 위험개선지구 정비사업(총괄)"]


def test_different_sections_and_lane_counts_stay_separate():
    leads = [
        _lead("가", "도시철도 2호선 9공구 건설공사"),
        _lead("가", "도시철도 2호선 10공구 건설공사"),
        _lead("가", "국도 2차로 확장공사"),
        _lead("가", "국도 4차로 확장공사"),
        _lead("나", "도시철도 2호선 9공구 건설공사"),
    ]
    assert len(postable.keep(leads, TODAY)) == 5


def test_sheet_region_uses_place_in_site_name():
    lead = _lead("가", "논산천권역 제방보강 정비공사", 지역="대전", 규모=20_000_000_000)
    assert calllist._value(lead, "현장위치") == "충남(추정)"
    assert calllist._value(lead, "지역") == "충남"
    assert calllist._value(dict(lead, 현장지역="충청남도 논산시"), "현장위치") == "충청남도 논산시"
