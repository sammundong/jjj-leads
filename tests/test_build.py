from leads.build import guess_region, parse_demand_instt, to_lead


def test_parse_demand_instt():
    assert parse_demand_instt("[1^4261000^강원특별자치도 횡성군^지방자치단체^^^]") == "강원특별자치도 횡성군"
    assert parse_demand_instt("[1^1^[가림]^[가림]^^^]") == ""
    assert parse_demand_instt("") == ""
    assert parse_demand_instt(None) == ""


def test_guess_region_takes_first_sido():
    assert guess_region("경상남도교육청 경상남도창원교육지원청") == "경남"
    assert guess_region("경기도 광주시") == "경기"
    assert guess_region("", "조달청 경남지방조달청") == "경남"
    assert guess_region("", "조달청") == ""


def test_to_lead_adds_detail_fields():
    lead = to_lead({
        "cnstwkNm": "도로 보수공사",
        "cntrctInsttNm": "조달청",
        "dminsttList": "[1^1^부산광역시 사하구^지방자치단체^^^]",
        "lngtrmCtnuDivNm": "신규",
        "pubPrcrmntClsfcNm": "철근콘크리트공사",
        "cbgnDate": "2026-12-15",
        "thtmCcmpltDate": "2027-03-01",
        "cntrctCnclsMthdNm": "수의계약",
    })
    assert lead["수요기관"] == "부산광역시 사하구"
    assert lead["지역"] == "부산"
    assert (lead["계약구분"], lead["공종"], lead["계약방법"]) == ("신규", "철근콘크리트공사", "수의계약")
    assert (lead["착공일"], lead["준공일"]) == ("2026-12-15", "2027-03-01")
