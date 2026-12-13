from leads import config, labor, site


def test_estimate_person_days_and_daily_crew():
    lead = {
        "규모": 1_100_000_000, "착공일": "2026-01-01", "준공일": "2026-01-30",
        "공종": "건축공사", "현장명": "어린이집 신축공사",
    }
    out = labor.estimate(lead)
    expected = round(1_000_000_000 * config.LABOR_RATE / config.AVG_DAILY_WAGE)
    assert out["공사일수"] == 30
    assert out["연인원"] == expected
    assert out["하루인원"] >= expected / 30
    assert "형틀목공" in out["직종"]


def test_estimate_without_dates_leaves_daily_crew_blank():
    out = labor.estimate({"규모": 500_000_000, "착공일": "", "준공일": "", "공종": ""})
    assert out["하루인원"] == "" and out["공사일수"] == ""
    assert out["직종"] == "보통인부"


def test_estimate_ignores_reversed_dates():
    out = labor.estimate({"규모": 500_000_000, "착공일": "2026-05-01", "준공일": "2026-01-01"})
    assert out["하루인원"] == ""


def test_guess_trades_uses_industry_name():
    assert labor.guess_trades("", "전기공사업", "청사 보수") == ["내선전공"]


def test_pick_site_prefers_representative_item():
    items = [
        {"rprsntYn": "N", "cnstrtsiteRgnNm": "경상남도 김해시", "indstrytyNm": "전기공사업"},
        {"rprsntYn": "Y", "cnstrtsiteRgnNm": "부산광역시 사하구", "indstrytyNm": "토목공사업"},
    ]
    assert site.pick_site(items) == ("부산광역시 사하구", "토목공사업")
    assert site.pick_site([]) == ("", "")
