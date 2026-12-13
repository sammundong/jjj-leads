from datetime import date

from openpyxl import load_workbook

from leads import calllist, config

TODAY = date(2026, 12, 14)


def _lead(corp, won, site="현장"):
    return {
        "원청": corp, "현장명": site, "규모": won, "날짜": "2026-12-11", "점수": 0.9,
        "발주기관": "부산광역시", "출처": "https://example.com/a?b=1", "untyCntrctNo": corp,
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
    assert "12.5" in row
    assert "[계약 보기](<https://example.com/a?b=1>)" in row


def test_write_creates_readable_excel(tmp_path):
    pool = [_lead("가나건설", 1_250_000_000, "=1+1\x0b"), _lead("다라건설", 900_000_000)]
    calllist.write(tmp_path, "2026-12-14", pool[:1], pool)
    assert (tmp_path / "call_list_2026-12-14.md").exists()

    wb = load_workbook(tmp_path / "call_list_2026-12-14.xlsx")
    call, full = wb.worksheets
    assert [c.value for c in call[1]] == calllist.COLS + calllist.CALL_COLS
    assert (call.max_row, full.max_row) == (2, 3)
    assert call["C2"].value == "=1+1" and call["C2"].data_type == "s"
    assert call["D2"].value == 12.5
    assert call["E2"].value.date() == date(2026, 12, 11)
    assert call["G2"].hyperlink.target == "https://example.com/a?b=1"
    assert call["H2"].value == "전화 전"


def test_write_handles_empty_list(tmp_path):
    calllist.write(tmp_path, "2026-12-14", [], [])
    assert (tmp_path / "call_list_2026-12-14.xlsx").exists()
