from datetime import date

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


def test_write_creates_both_files(tmp_path):
    calllist.write(tmp_path, "2026-12-14", [_lead("가나건설", 1_000_000_000)])
    assert (tmp_path / "call_list_2026-12-14.md").exists()
    text = (tmp_path / "call_list_2026-12-14.csv").read_text(encoding="utf-8-sig")
    assert text.splitlines()[0] == ",".join(calllist.COLS)
