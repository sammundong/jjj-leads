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
    assert "12.5" in row and "신규" in row and "부산" in row
    assert "[계약 보기](<https://example.com/a?b=1>)" in row


def test_write_creates_readable_excel(tmp_path):
    big = _lead("큰건설", config.CALL_MAX_WON * 2)
    pool = [_lead("가나건설", 1_250_000_000, "=1+1\x0b"), _lead("다라건설", 900_000_000)]
    calllist.write(tmp_path, "2026-12-14", pool[:1], pool, [big] + pool)
    assert (tmp_path / "call_list_2026-12-14.md").exists()

    wb = load_workbook(tmp_path / "call_list_2026-12-14.xlsx")
    call, ranged, full, draft, notes = wb.worksheets
    # 직종 하나에 한 줄. _lead의 직종은 "형틀목공, 철근공" 두 개다.
    assert draft.title == calllist.DRAFT_TITLE and draft.max_row == 3
    draft_headers = [c.value for c in draft[1]]
    first, second = (dict(zip(draft_headers, draft[r])) for r in (2, 3))
    assert (first["직종"].value, second["직종"].value) == ("형틀목공", "철근공")
    assert first["근무 위치"].value == "부산"
    assert first["업체 확인"].value == "미확인"
    # 직직직 공고 양식의 칸이 모두 있어야 한다.
    form = [
        "근무일 시작", "근무일 종료", "근무 시간", "모집 인원", "직종", "일급(원)", "지급일",
        "근무 위치", "픽업서비스", "식사", "주차", "준비물", "추가사항",
        "담당자 이름", "담당자 전화번호", "기업 전화번호",
    ]
    assert set(form) <= set(draft_headers)
    # 프로그램이 채우는 직종·근무 위치 말고는 사람이 채우는 칸이라 비어 있어야 한다.
    for blank in set(form) - {"직종", "근무 위치"}:
        assert first[blank].value is None
    assert any("추정" in (c.value or "") for c in notes["A"])
    headers = [c.value for c in call[1]]
    assert headers == calllist.COLS + calllist.CALL_COLS + ["기업 전화번호", "회사 주소", "홈페이지"]
    assert (call.max_row, ranged.max_row, full.max_row) == (2, 3, 4)
    assert full["B2"].value == "큰건설"

    row = dict(zip(headers, call[2]))
    assert row["현장명"].value == "=1+1" and row["현장명"].data_type == "s"
    assert row["규모(억원)"].value == 12.5
    assert row["계약일"].value.date() == date(2026, 12, 11)
    assert row["착공일"].value.date() == date(2026, 12, 15)
    assert row["준공일"].value in ("", None)
    assert row["계약구분"].value == "신규"
    assert row["출처"].hyperlink.target == "https://example.com/a?b=1"
    assert row["통화 상태"].value == "전화 전"
    assert row["기업 전화번호"].value is None


def test_company_phone_goes_to_call_and_draft_sheets(tmp_path):
    lead = dict(_lead("가나건설", 1_250_000_000), 기업전화="051-123-4567", 홈페이지="https://example.com")
    calllist.write(tmp_path, "2026-12-14", [lead], [lead], [lead])
    wb = load_workbook(tmp_path / "call_list_2026-12-14.xlsx")
    call, draft = wb["전화 목록"], wb[calllist.DRAFT_TITLE]
    call_row = dict(zip([c.value for c in call[1]], call[2]))
    draft_row = dict(zip([c.value for c in draft[1]], draft[2]))
    assert call_row["기업 전화번호"].value == "051-123-4567"
    assert call_row["홈페이지"].value == "https://example.com"
    assert draft_row["기업 전화번호"].value == "051-123-4567"
    assert draft_row["담당자 전화번호"].value is None


def test_write_handles_empty_list(tmp_path):
    calllist.write(tmp_path, "2026-12-14", [], [], [])
    assert (tmp_path / "call_list_2026-12-14.xlsx").exists()
