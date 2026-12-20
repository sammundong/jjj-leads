from datetime import date

from openpyxl import load_workbook

from leads import calllist, config

TODAY = date(2026, 12, 14)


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
    # 2026-12-20 직직직 화면의 세부 직종은 71개다.
    assert len(calllist.JJJ_TRADES) == 71


def test_write_puts_everything_on_one_sheet(tmp_path):
    big = _lead("큰건설", config.CALL_MAX_WON * 2)
    chosen = [_lead("가나건설", 1_250_000_000, "=1+1\x0b"), _lead("다라건설", 900_000_000)]
    calllist.write(tmp_path, "2026-12-14", chosen, [big] + chosen)
    assert (tmp_path / "call_list_2026-12-14.md").exists()

    wb = load_workbook(tmp_path / "call_list_2026-12-14.xlsx")
    main, full, notes, trades = wb.worksheets
    assert main.title == calllist.SHEET_TITLE
    assert main["A1"].value == calllist.AUTO
    assert trades.title == calllist.TRADE_SHEET and trades["A2"].value == "보통인부"
    headers, rows = _rows(main)
    assert headers == calllist.SHEET_NAMES and len(rows) == 2
    assert len(headers) == len(set(headers))
    # 직직직 기업 웹의 '새 프로젝트 등록'과 '새 모집공고 등록' 칸이 모두 있어야 한다.
    form = [
        "프로젝트명", "주소(도로명)", "상세주소", "시작일", "종료일", "프로젝트 설명",
        "모집공고 제목", "모집 시작", "모집 마감", "근무 시작시간", "근무 종료시간",
        "근무위치 주소", "근무위치 상세주소", "세부 직종", "모집 인원", "일급(원)", "채용 유형",
        "작업일", "임금 지급일시", "지급 기준일", "픽업서비스", "식사", "주차", "추가 사항",
        "담당자 이름", "담당자 전화번호", "기업 전화번호",
    ]
    assert set(form) <= set(headers)
    assert set(calllist.REQUIRED_COLS) <= set(headers)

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
    assert row["통화 상태"].value == "전화 전"
    assert row["업체 확인"].value == "미확인"
    assert row["게재 동의"].value == "미확인"
    # 사람이 채우는 칸은 비어 있어야 한다. 담당자 칸은 프로그램이 절대 채우지 않는다.
    for blank in set(calllist.FORM_COLS) - set(calllist.HUMAN_DEFAULTS):
        assert row[blank].value is None
    assert row["기업 전화번호"].value is None
    assert row["근무 시작시간"].number_format == "@"
    assert row["담당자 전화번호"].number_format == "@"

    assert full.max_row == 4 and full["B2"].value == "큰건설"
    assert any("추정" in (c.value or "") for c in notes["A"])
    assert any("직업안정법" in (c.value or "") for c in notes["A"])


def test_check_formula_blocks_until_confirmed(tmp_path):
    calllist.write(tmp_path, "2026-12-14", [_lead("가나건설", 1_250_000_000)], [])
    _, rows = _rows(load_workbook(tmp_path / "call_list_2026-12-14.xlsx")[calllist.SHEET_TITLE])
    cell = rows[0]["등록 점검"]
    formula = cell.value
    assert cell.data_type == "f" and formula.startswith("=IF(")
    assert formula == calllist.check_formula(3)
    # 업체 확인, 게재 동의, 필수 칸, 최저임금, 지급 기준일을 모두 본다.
    names = calllist.SHEET_NAMES
    letter = lambda name: calllist.get_column_letter(names.index(name) + 1) + "3"
    for name in ["업체 확인", "게재 동의", "일급(원)", "임금 지급일시", "지급 기준일"] + calllist.REQUIRED_COLS:
        assert letter(name) in formula
    assert str(config.MIN_DAILY_WAGE) in formula
    assert formula.count("(") == formula.count(")")
    assert formula.endswith(f'"{calllist.READY}")))))')


def test_site_region_and_company_phone_are_shown(tmp_path):
    lead = dict(
        _lead("가나건설", 1_250_000_000),
        현장지역="부산광역시 사하구", 업종="건축공사업",
        기업전화="051-123-4567", 홈페이지="https://example.com",
    )
    calllist.write(tmp_path, "2026-12-14", [lead], [lead])
    _, rows = _rows(load_workbook(tmp_path / "call_list_2026-12-14.xlsx")[calllist.SHEET_TITLE])
    row = rows[0]
    assert row["근무 위치"].value == "부산광역시 사하구"
    assert row["공종·업종"].value == "건축공사 / 건축공사업"
    assert row["기업 전화번호"].value == "051-123-4567"
    assert row["홈페이지"].value == "https://example.com"
    assert row["담당자 전화번호"].value is None


def test_write_handles_empty_list(tmp_path):
    calllist.write(tmp_path, "2026-12-14", [], [])
    assert (tmp_path / "call_list_2026-12-14.xlsx").exists()
