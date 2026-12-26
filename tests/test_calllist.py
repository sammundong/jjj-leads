from datetime import date

import pytest
from openpyxl import load_workbook

from leads import calllist, config, site_images

TODAY = date(2026, 12, 14)


@pytest.fixture(autouse=True)
def _image_dirs(tmp_path, monkeypatch):
    """테스트가 저장소의 assets/ 와 site_photos/ 를 건드리지 않게 한다."""
    monkeypatch.setattr(site_images, "ASSETS", tmp_path / "_assets")
    monkeypatch.setattr(site_images, "PHOTOS", tmp_path / "_photos")


def _lead(corp, won, site="현장"):
    return {
        "원청": corp, "현장명": site, "규모": won, "날짜": "2026-12-11", "점수": 0.9,
        "발주기관": "부산광역시", "수요기관": "부산광역시 사하구", "지역": "부산",
        "계약구분": "신규", "공종": "건축공사", "착공일": "2026-12-15", "준공일": "",
        "계약방법": "제한경쟁", "직종": "형틀목공, 철근공", "출처": "https://example.com/a?b=1", "untyCntrctNo": corp,
    }


def _rows(ws):
    """'현장 목록' 시트: 2행이 열 이름, 3행부터 자료."""
    headers = [c.value for c in ws[2]]
    return headers, [dict(zip(headers, ws[r])) for r in range(3, ws.max_row + 1)]


def test_candidates_keep_only_call_range_and_rescore():
    low, high = config.CALL_MIN_WON, config.CALL_MAX_WON
    leads = [_lead("대형", high + 1), _lead("하한", low), _lead("상한", high), _lead("소액", low - 1)]
    out = calllist.candidates(leads, TODAY)
    assert [x["원청"] for x in out] == ["상한", "하한"]
    assert all(x["점수"] == 0.9 for x in leads)


def test_markdown_escapes_pipe_and_newline():
    md = calllist.to_markdown([_lead("가나건설", 1_250_000_000, "A|B\n공사")], "2026-12-14")
    row = md.splitlines()[-1]
    assert "A\\|B 공사" in row
    assert "12.5" in row and "부산(추정)" in row
    assert "[계약 보기](<https://example.com/a?b=1>)" in row


def test_trades_use_jjj_names():
    assert calllist.jjj_trades("형틀목공, 철근공, 내선전공, 방수공, 할석공, 없는직종") == [
        "형틀목공(거푸집)", "철근공", "전기공", "지붕&방수공", "해체공",
    ]
    assert calllist.jjj_trades("") == [] and calllist.jjj_trades(None) == []
    assert len(calllist.JJJ_TRADES) == len(set(calllist.JJJ_TRADES))
    # 직직직 화면의 세부 직종은 71개다.
    assert len(calllist.JJJ_TRADES) == 71


def test_columns_follow_the_two_register_windows():
    """①은 6칸, ②는 26칸(등록 창의 24칸 + 이미지 파일·이미지 종류)이 등록 창과 같은 이름·순서로 있다."""
    names = calllist.SHEET_NAMES
    assert len(names) == len(set(names))
    assert calllist.PROJECT_FORM == [
        "프로젝트명", "주소(도로명)", "상세주소", "시작일", "종료일", "프로젝트 설명",
    ]
    assert len(calllist.POST_FORM) == 26
    start = names.index("프로젝트명")
    assert names[start:start + 6] == calllist.PROJECT_FORM
    assert [n for n, _, _, g in calllist.SHEET_COLS if g == calllist.PROJECT] == calllist.PROJECT_FORM
    post = [n for n, _, _, g in calllist.SHEET_COLS if g == calllist.POST]
    assert [n for n in post if n not in calllist.HELPER_COLS] == calllist.POST_FORM
    # 보조 칸 2개는 '추가 사항' 바로 왼쪽에 있다.
    extra = names.index("추가 사항")
    assert names[extra - 2:extra] == ["작업 내용·준비물", "휴게시간(분)"]
    # ①이 ②보다 왼쪽에 있고, 통화 기록에 판단용 칸이 더해졌다.
    assert names.index("프로젝트 설명") < names.index("모집공고 제목")
    call = [n for n, _, _, g in calllist.SHEET_COLS if g == calllist.CALL]
    assert call == [
        "통화 상태", "통화일", "업체 확인", "게재 동의", "동의한 날", "동의 방법", "실제 고용 회사",
        "사업자등록번호", "등록할 계정", "번호 공개 동의", "사업자 상태", "체불·산재 명단",
    ]
    assert set(calllist.REQUIRED_COLS) <= set(names)
    assert set(calllist.DROPDOWNS) <= set(names)
    assert calllist.DROPDOWNS["타 팀 합류 허용"] == ["허용", "불허"]
    assert calllist.DROPDOWNS["이미지 종류"] == ["업체 사진", "AI 예상 이미지", "없음"]


def test_write_puts_everything_on_one_sheet(tmp_path):
    big = _lead("큰건설", config.CALL_MAX_WON * 2)
    chosen = [_lead("가나건설", 1_250_000_000, "=1+1\x0b"), _lead("다라건설", 900_000_000)]
    calllist.write(tmp_path, "2026-12-14", chosen, [big] + chosen, images=False)
    assert (tmp_path / "call_list_2026-12-14.md").exists()
    assert not (tmp_path / "images_2026-12-14.zip").exists()

    wb = load_workbook(tmp_path / "call_list_2026-12-14.xlsx")
    main, trades, gallery = wb[calllist.SHEET_TITLE], wb[calllist.TRADE_SHEET], wb[calllist.GALLERY_SHEET]
    full, notes = wb[calllist.FULL_SHEET], wb[calllist.NOTES_SHEET]
    assert wb.sheetnames[-5:] == [
        calllist.SHEET_TITLE, calllist.FULL_SHEET, calllist.NOTES_SHEET, calllist.TRADE_SHEET, calllist.GALLERY_SHEET,
    ]
    assert main.title == calllist.SHEET_TITLE
    assert main["A1"].value == calllist.AUTO
    assert trades.title == calllist.TRADE_SHEET and trades["A2"].value == "보통인부"
    assert gallery.title == calllist.GALLERY_SHEET
    headers, rows = _rows(main)
    assert headers == calllist.SHEET_NAMES and len(rows) == 2

    row = rows[0]
    assert row["순위"].value == 1
    assert row["현장명"].value == "=1+1" and row["현장명"].data_type == "s"
    assert row["프로젝트명"].value == "=1+1" and row["프로젝트명"].data_type == "s"
    assert row["규모(억원)"].value == 12.5
    assert row["근무 위치"].value == "부산(추정)"
    assert row["직종(추정)"].value == "형틀목공(거푸집), 철근공"
    assert row["시작일"].value.date() == date(2026, 12, 15)
    assert row["종료일"].value in ("", None)
    assert row["프로젝트 설명"].value.startswith("시공 가나건설")
    assert "건축공사" in row["프로젝트 설명"].value
    assert "12.5억 원" in row["프로젝트 설명"].value
    assert row["계약일"].value.date() == date(2026, 12, 11)
    assert row["출처"].hyperlink.target == "https://example.com/a?b=1"
    for name, value in calllist.HUMAN_DEFAULTS.items():
        assert row[name].value == value
    # 통화 칸은 비어 있어야 한다. 프로그램이 추정값(인원, 일급, 작업일, 근무시간, 주소)을 넣지 않는다.
    for blank in set(calllist.FORM_COLS) - set(calllist.HUMAN_DEFAULTS):
        assert row[blank].value is None
    for name in ["주소(도로명)", "세부 직종", "모집 인원", "일급(원)", "작업일", "근무 시작시간", "담당자 이름", "담당자 전화번호"]:
        assert name in calllist.FORM_COLS
    assert row["기업 전화번호"].value is None
    assert row["근무 시작시간"].number_format == "@"
    assert row["담당자 전화번호"].number_format == "@"
    assert row["작업일"].number_format == "@"
    assert row["모집 시작"].number_format == "yyyy-mm-dd hh:mm"
    assert row["모집 마감"].number_format == "yyyy-mm-dd hh:mm"
    # 그림을 만들지 않으면 이미지 종류는 '없음'이고 파일 이름은 비어 있다.
    assert row["이미지 종류"].value == "없음" and row["이미지 파일"].value is None
    # 수식 칸: 근무위치는 프로젝트 주소에서, 추가 사항은 계산용 칸에서 만든다. 제목은 사람이 적는 빈칸이다.
    for name in ["근무위치 주소", "추가 사항", "등록 점검"]:
        assert row[name].data_type == "f"
    assert "모집공고 제목" in calllist.FORM_COLS and row["모집공고 제목"].value is None
    assert row["근무위치 주소"].value == f'=IF({_ref("주소(도로명)")}="","",{_ref("주소(도로명)")})'

    assert full.max_row == 4 and full["B2"].value == "큰건설"
    text = "\n".join(c.value or "" for c in notes["A"])
    assert "추정" in text and "직업안정법" in text
    assert "인력사무소 배치로만" in text and "이미지 파일" in text and "관리자 계정에서 올린다" in text


def _ref(name, row=3):
    return calllist.get_column_letter(calllist.SHEET_NAMES.index(name) + 1) + str(row)


def test_check_formula_blocks_in_order(tmp_path):
    calllist.write(tmp_path, "2026-12-14", [_lead("가나건설", 1_250_000_000)], [], images=False)
    _, rows = _rows(load_workbook(tmp_path / "call_list_2026-12-14.xlsx")[calllist.SHEET_TITLE])
    cell = rows[0]["등록 점검"]
    formula = cell.value
    assert cell.data_type == "f" and formula.startswith("=IF(")
    assert formula == calllist.check_formula(3)
    assert formula.count("(") == formula.count(")")
    assert formula.endswith(f'"{calllist.READY}"' + ")" * 21)
    # 6절의 순서대로 막는다.
    texts = [
        "업체 확인 전", "게재 동의 필요", "고용 회사 확인", "등록할 계정 확인", "빈칸: ",
        "빈칸: 타 팀 합류 허용", "지급 기준일 필요", "직종은 목록에서 고르기", "보통인부는 개인, 주급·월급만 가능",
        "프로젝트 날짜 확인", "근무시간 확인", "휴게시간 확인", "작업일 확인", "야간 근무는 따로 확인",
        "최저임금 미달: ", "번호 공개 동의 필요", "사업자 상태 확인", "체불·산재 명단 확인",
        "쓰지 않는 말: ", "이미지 파일 확인", "이미지 직종 확인", calllist.READY,
    ]
    places = [formula.index(f'"{text}') for text in texts]
    assert places == sorted(places)
    # 필수 칸은 계산용 칸이 하나씩 본다.
    made = calllist.formulas(3)
    for name in calllist.REQUIRED_COLS:
        assert f'{_ref(name)}="","{name}"' in made[calllist.C_BLANK]
    for year, won in config.MIN_HOURLY_BY_YEAR.items():
        assert f"={year},{won}," in made[calllist.C_HOURLY]
    for word in config.BANNED_WORDS:
        assert f'"{word}"' in made[calllist.C_BANNED]
    # 엑셀의 제한: IF 중첩 64단계, 수식 8,192자.
    for name, text in made.items():
        assert len(text) < 8192, name
        depth = deepest = 0
        for ch in text:
            depth += (ch == "(") - (ch == ")")
            deepest = max(deepest, depth)
        assert depth == 0 and deepest < 64, name


def test_region_first_puts_gyeongnam_on_top():
    """회사 주소 기준 경남 → 부산 → 울산 → 경북 → 전남 → 전북 → 그 밖. 지역 안에서는 시·군·구끼리 묶는다."""
    homes = [
        "서울특별시 마포구 가상로 1",        # 0 그 밖
        "전북특별자치도 전주시 덕진구 가상로 2",  # 1 전북
        "경상남도 진주시 가상로 3",          # 2 경남 진주시
        "부산광역시 사하구 가상로 4",        # 3 부산
        "경남 창원시 성산구 가상로 5",        # 4 경남 창원시
        "",                              # 5 확인 필요
        "경상남도 진주시 가상로 6",          # 6 경남 진주시(2번과 묶인다)
        "경상북도 포항시 남구 가상로 7",      # 7 경북
        "전라남도 여수시 가상로 8",          # 8 전남
        "울산광역시 남구 가상로 9",          # 9 울산
        "경기도 수원시 가상로 10",          # 10 그 밖
        "서울특별시 강남구 가상로 11",       # 11 그 밖(서울끼리 묶인다)
    ]
    rows = [{"_표시": {"회사 주소": home, "근무 위치": "", "현장명": str(i)}} for i, home in enumerate(homes)]
    got = [row["_표시"]["현장명"] for row in calllist.region_first(rows)]
    assert got == ["2", "6", "4", "3", "9", "7", "8", "1", "0", "11", "10", "5"]
    assert "경남" in "\n".join(calllist.notes())


def test_lookup_first_asks_home_region_contracts_first():
    """회사 주소는 발주·수요기관이 경남인 계약부터 묻는다. 같은 순위 안에서는 받은 순서 그대로다."""
    leads = [{"지역": sido, "현장명": str(i)} for i, sido in enumerate(["서울", "부산", "", "경남", "전북", "경남", "울산"])]
    assert [x["현장명"] for x in calllist.lookup_first(leads)] == ["3", "5", "1", "6", "4", "0", "2"]
    assert config.CORP_LOOKUP_MAX > config.SHEET_MAX


def test_region_columns_are_never_blank():
    """지역 칸은 주소에서 뽑고, 뽑지 못하면 '확인 필요'라고 적는다."""
    cols = calllist.region_cols
    assert cols("경상남도 진주시 진주대로 1", "부산광역시 사하구") == {
        "회사 지역": "경남", "회사 시·군·구": "진주시", "현장 지역": "부산", "현장 시·군·구": "사하구",
        "회사·현장": calllist.REL_OUT,
    }
    got = cols("서울특별시 마포구 월드컵북로 1", "경남(추정)")
    assert got["회사 지역"] == "서울" and got["회사 시·군·구"] == "마포구"
    assert got["현장 지역"] == "경남" and got["현장 시·군·구"] == calllist.GUESSED
    assert got["회사·현장"] == calllist.REL_IN
    assert cols("경남 창원시 성산구 1", "경상남도 양산시")["회사·현장"] == calllist.REL_BOTH
    assert cols("전북특별자치도 전주시 덕진구 1", "전라남도 여수시")["회사·현장"] == calllist.REL_NONE
    assert cols("세종특별자치시 한누리대로 1", "세종(추정)")["회사 시·군·구"] == "세종시"
    assert cols("(51234) 경상남도 김해시 가상로 1", "경상남도")["회사 지역"] == "경남"
    assert cols("경상남도", "어딘가 일원")["현장 지역"] == calllist.UNKNOWN
    assert set(cols("", None).values()) == {calllist.UNKNOWN}
    assert set(calllist.REGION_COLS) <= set(calllist.SHEET_NAMES)
    assert calllist.region_group("경북") == "경북" and calllist.region_group("서울") == "기타"
    assert calllist.region_group(calllist.UNKNOWN) == "기타"


def test_extra_note_has_no_line_break():
    made = calllist.formulas(3)
    assert "\n" not in made[calllist.C_EXTRA] and "CHAR(10)" not in made[calllist.C_EXTRA]
    assert '" / "' in made[calllist.C_EXTRA]
    assert "구인 업체: " in made[calllist.C_EXTRA] and "사업자등록번호 " in made[calllist.C_EXTRA]
    assert calllist.AI_NOTE in made[calllist.C_EXTRA]


def test_min_wage_table_and_banned_words():
    assert config.MIN_HOURLY_BY_YEAR[2026] == 10_320
    assert config.MIN_HOURLY_BY_YEAR[2027] == 10_700
    assert config.MIN_DAILY_WAGE == 85_600
    for word in ["취업추천", "알선", "인력공급", "수수료", "고수익", "남성", "여성", "20대", "60대", "연령", "외국인", "국적"]:
        assert word in config.BANNED_WORDS
    assert "취업 추천" in config.BANNED_WORDS and "나이 제한" in config.BANNED_WORDS
    # "경남 성산구"가 "남성"으로 걸리지 않게, 글자 사이를 띄운 꼴은 넣지 않는다.
    assert "남 성" not in config.BANNED_WORDS


def test_site_region_and_company_phone_are_shown(tmp_path):
    lead = dict(
        _lead("가나건설", 1_250_000_000),
        현장지역="부산광역시 사하구", 업종="건축공사업",
        기업전화="051-123-4567", 홈페이지="https://example.com",
    )
    mail = dict(lead, 홈페이지="office@example.com")
    calllist.write(tmp_path, "2026-12-14", [lead, mail], [lead], images=False)
    _, rows = _rows(load_workbook(tmp_path / "call_list_2026-12-14.xlsx")[calllist.SHEET_TITLE])
    row = rows[0]
    assert row["근무 위치"].value == "부산광역시 사하구"
    assert row["공종·업종"].value == "건축공사 / 건축공사업"
    assert row["기업 전화번호"].value == "051-123-4567"
    assert row["홈페이지"].value == "https://example.com"
    assert row["담당자 전화번호"].value is None
    # 홈페이지 칸에 이메일 주소가 들어오면 비운다.
    assert rows[1]["홈페이지"].value is None


def test_write_handles_empty_list(tmp_path):
    calllist.write(tmp_path, "2026-12-14", [], [])
    assert (tmp_path / "call_list_2026-12-14.xlsx").exists()


def test_excel_is_written_even_when_pictures_fail(tmp_path, monkeypatch):
    def broken(*args, **kwargs):
        raise RuntimeError("그림을 만들 수 없다")

    monkeypatch.setattr(site_images, "prepare", broken)
    summary = calllist.write(tmp_path, "2026-12-14", [_lead("가나건설", 1_250_000_000)], [])
    assert summary == {"그림 줄": 0, "이미지": 0, "업체 사진": 0}
    _, rows = _rows(load_workbook(tmp_path / "call_list_2026-12-14.xlsx")[calllist.SHEET_TITLE])
    assert rows[0]["이미지 종류"].value == "없음"
