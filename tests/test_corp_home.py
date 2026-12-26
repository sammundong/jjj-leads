from datetime import date

from leads import corp


def _write(path, homes):
    rows = [
        {"사업자번호": str(1000000000 + i), "회사": f"가상건설{i}", "기업전화": "051-000-0000",
         "회사주소": "부산광역시 가상로 1, 2층", "홈페이지": home, "출처": "시험", "확인일": "2026-12-26"}
        for i, home in enumerate(homes)
    ]
    corp.save(path, rows)


def test_scrub_removes_email_and_keeps_homepage(tmp_path):
    path = tmp_path / "corp_phones.csv"
    _write(path, ["www.example.co.kr", "someone@example.com", ""])
    assert corp.scrub(path) == ["가상건설1"]
    rows = corp.load(path)
    assert [r["홈페이지"] for r in rows] == ["www.example.co.kr", "", ""]
    assert rows[1]["회사주소"] == "부산광역시 가상로 1, 2층"
    assert "@" not in path.read_text(encoding="utf-8-sig")
    assert corp.scrub(path) == []


def test_fill_scrubs_saved_file_every_run(tmp_path):
    path = tmp_path / "corp_phones.csv"
    _write(path, ["someone@example.com"])
    lead = {"원청": "가상건설0", "사업자번호": "1000000000"}
    assert corp.fill("", [lead], path, date(2026, 12, 26)) == (1, 0, "쓰지 않음")
    assert lead["홈페이지"] == "" and lead["기업전화"] == "051-000-0000"
    assert "@" not in path.read_text(encoding="utf-8-sig")


def test_api_row_drops_email_homepage():
    row = corp.to_row({"원청": "가상건설", "사업자번호": "1"}, {"hmpgAdrs": "a@b.kr", "telNo": "051-000-0000"}, date(2026, 12, 26))
    assert row["홈페이지"] == ""
