from leads import region


def test_site_name_beats_agency_guess():
    # 대전지방국토관리청이 발주했지만 현장은 충남 논산이다.
    assert region.of({"현장명": "논산천권역 제방보강 정비공사(3차)", "지역": "대전"}) == "충남"
    assert region.of({"현장명": "익산 공공하수(북부권) 차집관로 정비사업", "지역": "서울"}) == "전북"
    assert region.of({"현장명": "경상북도 봉화 도로공사", "지역": "부산"}) == "경북"


def test_falls_back_to_agency_guess():
    assert region.of({"현장명": "도로 정비공사", "지역": "부산"}) == "부산"
    assert region.of({"현장명": "", "지역": ""}) == ""
    assert region.of({}) == ""


def test_agency_nicknames_and_look_alikes_are_not_places():
    assert region.guess("2026년 익산청 국도ITS 구축공사") == ""
    assert region.guess("건설 부산물 처리공사") == ""
    assert region.guess("종합경기장 보수공사") == ""
    assert region.guess("대구경 상수도관 및 상수원 여수로 정비공사") == ""
    # 다른 낱말 속에 든 지명은 세지 않는다(당포항은 통영에 있다).
    assert region.guess("당포항 정비공사(2차)") == ""
    assert region.guess("남양주 왕숙 조성공사") == "경기"


def test_first_place_in_name_wins():
    assert region.guess("김해~부산 도로 확장공사") == "경남"
