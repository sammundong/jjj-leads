"""통화용 양식: 출력 시트, '공고 올리기' 시트, 주 단위 요약."""
from datetime import date, timedelta

import pytest
from openpyxl import load_workbook

from leads import calllist, callsheet, config, verify

TODAY = date.today()
START = TODAY + timedelta(days=7)


def _lead(i):
    return {
        "원청": f"가상건설{i}", "현장명": f"가상 현장 {i}", "규모": 1_250_000_000, "날짜": str(TODAY),
        "점수": 0.9, "발주기관": "부산광역시", "수요기관": "부산광역시 사하구", "지역": "부산",
        "계약구분": "신규", "공종": "건축공사", "착공일": str(TODAY - timedelta(days=30)),
        "준공일": str(TODAY + timedelta(days=300)), "계약방법": "제한경쟁", "직종": "철근공",
        "출처": "https://example.com/a", "untyCntrctNo": str(i), "기업전화": "051-000-0000",
        "회사주소": HOMES[i % 3],
    }


# 회사 주소: 줄 번호를 3으로 나눈 나머지가 0이면 경남, 1이면 부산, 2면 서울(기타)
HOMES = ["경상남도 창원시 성산구 가상로 1", "부산광역시 사하구 가상로 2", "서울특별시 마포구 가상로 3"]


def _book(tmp_path, count=3):
    path = tmp_path / "call_list_sheet.xlsx"
    calllist.write_xlsx(path, [_lead(i) for i in range(count)], [], images=False)
    return path


def test_script_has_no_banned_wording():
    """직직직이 사람을 구해 주거나 소개하는 것처럼 들리는 말은 통화 문장에 없다."""
    text = " ".join(line for _, line in callsheet.SCRIPT) + callsheet.NOT_SAID + callsheet.LEGEND
    for word in callsheet.SCRIPT_BANNED:
        assert word not in text, word
    titles = [title for title, _ in callsheet.SCRIPT]
    assert titles[0] == "첫 인사" and "게재 동의" in titles and titles[-1] == "거절당했을 때"
    script = dict(callsheet.SCRIPT)
    assert "그대로 앱에 게시" in script["용건"] and "기능공이 업체에 직접 전화" in script["용건"]
    assert "동의합니다" in script["게재 동의"]
    assert "파쇄" in callsheet.KEEP and "자동으로 모으지 않는다" in callsheet.KEEP


def test_post_columns_follow_the_paper_order():
    """'공고 올리기'에서 사람이 적는 앞쪽 칸은 출력 양식의 칸과 같은 순서다."""
    names = callsheet.POST_NAMES
    assert len(names) == len(set(names))
    first = names.index(callsheet.PAPER_FIELDS[0])
    assert names[first:first + len(callsheet.PAPER_FIELDS)] == callsheet.PAPER_FIELDS
    asked = [
        "통화 결과", "직종", "인원", "작업 시작일", "시작 시간", "일당(원)", "지급일", "경력", "이수증", "팀 단위",
        "준비물", "숙소", "식사", "픽업", "현장 주소", "통화 가능 시간", "담당자 이름", "담당자 번호",
        "사업자등록번호", "게재 동의",
    ]
    assert set(asked) <= set(callsheet.PAPER_FIELDS)
    assert set(callsheet.REQUIRED) <= set(callsheet.MUST_FIELDS)
    assert not set(callsheet.MORE_FIELDS) & set(callsheet.REQUIRED)
    tracking = ["올린 날", "마지막 확인한 날", "다시 확인할 날", "전화 온 횟수", "실제 나온 사람 수"]
    places = [names.index(name) for name in tracking]
    assert places == sorted(places) and places[0] > names.index(callsheet.GO)
    assert set(callsheet.DROPDOWNS) <= set(callsheet.HUMAN_COLS)


def test_paper_sheet_prints_on_a4_landscape(tmp_path):
    wb = load_workbook(_book(tmp_path))
    ws = wb[callsheet.PRINT_SHEET]
    assert ws.page_setup.orientation == "landscape" and int(ws.page_setup.paperSize) == 9
    assert ws.sheet_properties.pageSetUpPr.fitToPage and not int(ws.page_setup.fitToHeight or 0)
    head = callsheet.PAPER_HEAD
    assert [ws.cell(row=head, column=c).value for c in (1, 2, 3)] == callsheet.PAPER_LEFT
    assert ws.cell(row=head, column=callsheet.PAPER_COLS).value == callsheet.SHOW
    assert str(head) in (ws.print_title_rows or "")
    top = " ".join(str(ws.cell(row=r, column=1).value) for r in range(1, head))
    assert "첫 인사" in top and "거절당했을 때" in top and "보관·폐기" in top and "★" in top
    # 지역 고르기 칸: 처음에는 '전체'이고 선택지는 전체, 여섯 지역, 기타다.
    pick = ws[callsheet.PAPER_PICK.replace("$", "")]
    assert pick.value == "전체"
    assert callsheet.REGION_CHOICES == ["전체", "경남", "부산", "울산", "경북", "전남", "전북", "기타"]
    lists = [dv.formula1 for dv in ws.data_validations.dataValidation]
    assert '"' + ",".join(callsheet.REGION_CHOICES) + '"' in lists
    # 머리글에 자동 필터가 걸려 있고, 보기 칸은 O인 줄만 보이게 되어 있다.
    assert ws.auto_filter.ref.startswith(f"A{head}:")
    assert ws.auto_filter.filterColumn[0].colId == callsheet.PAPER_COLS - 1
    # 한 업체가 한 줄이고, 미리 인쇄되는 것은 공공데이터뿐이다.
    row = [ws.cell(row=head + 1, column=c).value for c in range(1, callsheet.PAPER_COLS + 1)]
    assert row[0] == 1 and row[1] == "경남"
    assert "가상건설0" in row[2] and "051-000-0000" in row[2] and "가상 현장 0" in row[2]
    assert "현장 위치: " in row[2] and "회사 소재지: 경남 창원시" in row[2] and "직종(추정): 철근공" in row[2]
    assert row[3:-1] == [text for _, _, text, _ in callsheet.PAPER]
    assert "□ 컨택 성공" in row[3] and "□ 예" in row[8]
    assert row[-1].startswith("=IF(") and ws.cell(row=head + 1, column=callsheet.PAPER_COLS).data_type == "f"
    assert ws.cell(row=head + 2, column=2).value == "부산" and ws.cell(row=head + 3, column=2).value == "서울"
    assert ws.cell(row=head + 3, column=1).value == 3 and ws.cell(row=head + 4, column=1).value is None
    assert "파쇄" in ws.oddFooter.center.text


def test_guide_sheet_comes_first_and_links_to_region_sheets(tmp_path):
    """맨 앞 '시작하기' 시트에 지역마다 업체 수와 그 지역 인쇄 시트로 가는 바로 가기가 있다."""
    wb = load_workbook(_book(tmp_path, 7))  # 경남 3, 부산 2, 기타(서울) 2
    assert wb.sheetnames[:7] == [
        callsheet.GUIDE_SHEET, "통화용 경남", "통화용 부산", "통화용 기타",
        callsheet.PRINT_SHEET, callsheet.POST_SHEET, callsheet.SUMMARY_SHEET,
    ]
    assert wb.active.title == callsheet.GUIDE_SHEET
    assert [ws.title for ws in wb.worksheets if ws.sheet_view.tabSelected] == [callsheet.GUIDE_SHEET]
    guide = wb[callsheet.GUIDE_SHEET]
    assert guide["B1"].value == callsheet.GUIDE_TITLE and "매크로도 설정도 없다" in guide["B2"].value
    table = {guide.cell(row=r, column=2).value: r for r in range(6, 14)}
    assert list(table) == ["경남", "부산", "울산", "경북", "전남", "전북", "기타", "전체"]
    counts = {name: guide.cell(row=r, column=3).value for name, r in table.items()}
    assert counts == {"경남": 3, "부산": 2, "울산": 0, "경북": 0, "전남": 0, "전북": 0, "기타": 2, "전체": 7}
    links = {name: guide.cell(row=r, column=4).hyperlink for name, r in table.items()}
    assert links["경남"].location == "'통화용 경남'!A1" and links["기타"].location == "'통화용 기타'!A1"
    assert links["전체"].location == f"'{callsheet.PRINT_SHEET}'!A1"
    assert links["울산"] is None and guide.cell(row=table["울산"], column=4).value == "이번 주에는 없다"
    text = " ".join(str(c.value) for row in guide.iter_rows() for c in row if c.value)
    assert "Ctrl+P" in text and "파쇄" in text and callsheet.GO in text
    for word in callsheet.SCRIPT_BANNED:
        assert word not in text, word


def test_region_sheet_holds_only_that_region(tmp_path):
    """지역 시트는 고를 것 없이 그대로 인쇄한다. 번호는 '공고 올리기'의 순위와 같다."""
    wb = load_workbook(_book(tmp_path, 7))
    head = callsheet.PAPER_HEAD
    post = wb[callsheet.POST_SHEET]
    names = {post.cell(row=r, column=1).value: post.cell(row=r, column=2).value for r in range(3, 10)}
    seen = []
    for region, count in (("경남", 3), ("부산", 2), ("기타", 2)):
        ws = wb[callsheet.region_sheet(region)]
        assert ws.page_setup.orientation == "landscape" and int(ws.page_setup.paperSize) == 9
        assert str(head) in (ws.print_title_rows or "") and not ws.auto_filter.ref
        assert region in ws.cell(row=1, column=1).value and "이대로 인쇄" in ws.cell(row=head - 1, column=1).value
        assert ws.cell(row=head, column=callsheet.PAPER_COLS).value is None  # '보기' 칸이 없다
        rows = [r for r in range(head + 1, ws.max_row + 1) if ws.cell(row=r, column=1).value is not None]
        assert len(rows) == count
        for r in rows:
            number = ws.cell(row=r, column=1).value
            assert names[number] in ws.cell(row=r, column=3).value
            assert ws.cell(row=r, column=2).value == ("서울" if region == "기타" else region)
            assert ws.cell(row=r, column=4).value == callsheet.PAPER[0][2]
            seen.append(number)
    assert sorted(seen) == list(range(1, 8))
    assert callsheet.region_sheet("울산") not in wb.sheetnames


def test_new_post_sheet_is_blank(tmp_path):
    wb = load_workbook(_book(tmp_path))
    ws = wb[callsheet.POST_SHEET]
    assert [c.value for c in ws[2]] == callsheet.POST_NAMES
    col = {name: i for i, name in enumerate(callsheet.POST_NAMES, 1)}
    assert ws.cell(row=3, column=col["업체명"]).value == "가상건설0"
    assert ws.cell(row=3, column=col["대표번호"]).value == "051-000-0000"
    for name in callsheet.HUMAN_COLS:
        assert ws.cell(row=3, column=col[name]).value is None, name
    for name, text in callsheet.post_formulas(3).items():
        assert len(text) < 8192 and text.count("(") == text.count(")"), name
        assert ws.cell(row=3, column=col[name]).data_type == "f"
    notes = "\n".join(c.value or "" for c in wb[calllist.NOTES_SHEET]["A"])
    assert callsheet.PRINT_SHEET in notes and "동의합니다" in notes and "파쇄" in notes
    assert wb[callsheet.SUMMARY_SHEET]["A3"].value == callsheet.SUMMARY_HEADS[0]


GOOD = {
    "통화 결과": "컨택 성공", "통화일": TODAY, "직종": "철근공", "인원": 3, "팀 단위": "개인",
    "작업 시작일": START, "작업 종료일": START + timedelta(days=2), "시작 시간": "07:00", "종료 시간": "16:00",
    "휴게(분)": 60, "일당(원)": 150_000, "지급": "일급", "현장 주소": "부산광역시 사하구 가상로 1",
    "담당자 이름": "가상담당", "담당자 번호": "0510000000", "실제 고용 회사": "가상건설 주식회사",
    "사업자등록번호": "1234567891", "게재 동의": "예", "번호 공개 동의": "예", "준비물": "안전화",
    "문자 보낸 날": TODAY, "동의 답 받은 날": TODAY, "사업자 상태·명단": "확인함",
}
HOURLY = config.MIN_HOURLY_BY_YEAR[START.year]
# (바꿀 칸, '올려도 됨' 칸에 나와야 하는 글)
CASES = [
    ({}, "올려도 됨"),
    ({"통화 결과": "부재"}, "컨택 안 됨"),
    ({"통화 결과": "거절"}, "컨택 안 됨"),
    ({"통화 결과": "다시 전화"}, "컨택 안 됨"),
    ({"담당자 번호": None}, "빈칸: 담당자 번호"),
    ({"사업자등록번호": "12345"}, "사업자등록번호 확인"),
    ({"게재 동의": "아니오"}, "게재 동의 없음"),
    ({"번호 공개 동의": None}, "번호 공개 동의 없음"),
    ({"종료 시간": "4시"}, "작업일·시간 확인"),
    ({"일당(원)": HOURLY * 8 - 1}, f"최저임금 미달: {HOURLY * 8:,}원부터"),
    ({"문자 보낸 날": None}, "확인 문자 보내기"),
    ({"동의 답 받은 날": None}, "동의 답 기다리는 중"),
    ({"사업자 상태·명단": "미확인"}, "사업자 상태·명단 확인"),
    ({"올린 날": TODAY, "마지막 확인한 날": TODAY, "다시 확인할 날": TODAY - timedelta(days=1),
      "전화 온 횟수": 4, "실제 나온 사람 수": 2}, "올려도 됨"),
    ({"올린 날": TODAY, "마지막 확인한 날": TODAY, "다시 확인할 날": TODAY + timedelta(days=7),
      "전화 온 횟수": 0, "실제 나온 사람 수": 0}, "올려도 됨"),
]


@pytest.fixture(scope="module")
def calc(tmp_path_factory):
    if verify.soffice() is None:
        pytest.skip("LibreOffice가 없다")
    tmp = tmp_path_factory.mktemp("callsheet")
    path = _book(tmp, len(CASES) + 1)
    wb = load_workbook(path)
    ws = wb[callsheet.POST_SHEET]
    col = {name: i for i, name in enumerate(callsheet.POST_NAMES, 1)}
    for r, (change, _) in enumerate(CASES, 3):
        row = dict(GOOD)
        row.update(change)
        for name, value in row.items():
            ws.cell(row=r, column=col[name]).value = value
    wb[callsheet.PRINT_SHEET][callsheet.PAPER_PICK.replace("$", "")].value = "기타"
    wb.save(path)
    done = load_workbook(verify.convert(path, tmp / "calc", "xlsx"), data_only=True)
    sheet = done[callsheet.POST_SHEET]
    rows = [
        {name: sheet.cell(row=r, column=i).value for name, i in col.items()}
        for r in range(3, len(CASES) + 4)
    ]
    summary = [[c.value for c in row[:7]] for row in done[callsheet.SUMMARY_SHEET].iter_rows(min_row=4, max_row=12)]
    top = callsheet.REGION_TABLE_ROW
    REGIONS["표"] = [[c.value for c in row[:5]] for row in done[callsheet.SUMMARY_SHEET].iter_rows(min_row=top + 1, max_row=top + 8)]
    paper = done[callsheet.PRINT_SHEET]
    REGIONS["보기"] = [
        paper.cell(row=r, column=callsheet.PAPER_COLS).value or ""
        for r in range(callsheet.PAPER_HEAD + 1, callsheet.PAPER_HEAD + len(CASES) + 2)
    ]
    return rows, summary


REGIONS = {}


def test_region_summary_table(calc):
    """지역마다 업체 수, 전화한 곳, 컨택 성공, 공고로 올린 곳."""
    assert REGIONS["표"] == [
        ["경남", 6, 5, 4, 0],
        ["부산", 5, 5, 4, 1],
        ["울산", 0, 0, 0, 0],
        ["경북", 0, 0, 0, 0],
        ["전남", 0, 0, 0, 0],
        ["전북", 0, 0, 0, 0],
        ["기타", 5, 5, 4, 1],
        ["합계", 16, 15, 12, 2],
    ]


def test_region_choice_marks_rows_to_show(calc):
    """지역 고르기 칸에서 '기타'를 고르면 여섯 지역이 아닌 회사의 줄에만 O가 뜬다."""
    assert REGIONS["보기"] == ["O" if i % 3 == 2 else "" for i in range(len(CASES) + 1)]


@pytest.mark.parametrize("index", range(len(CASES)))
def test_ok_to_post(calc, index):
    rows, _ = calc
    change, want = CASES[index]
    assert rows[index][callsheet.GO] == want, change
    for name, value in rows[index].items():
        assert not (isinstance(value, str) and (value.startswith("#") or value.startswith("Err:"))), name


def test_texts_made_from_the_call(calc):
    rows, _ = calc
    good = rows[0]
    days = f"{START}~{START + timedelta(days=2)}"
    assert good["확인 문자 문안"] == (
        "[직직직] 가상건설0 담당자님, 통화에서 말씀하신 구인 조건입니다. 직종 철근공, 3명(개인), "
        f"작업 {days}, 07:00~16:00, 일당 150,000원(일급 지급), 현장 부산광역시 사하구 가상로 1, "
        "문의 가상담당 0510000000. 이 내용 그대로 직직직 앱에 게시하고 성함과 번호를 함께 싣는 데 동의하시면 "
        "'동의합니다'라고 답해 주세요. 답을 받은 뒤 게시합니다. 내용이 다르면 알려 주세요."
    )
    assert good["외부 공고 원문"] == (
        "회사: 가상건설 주식회사 (사업자등록번호 1234567891) / 현장: 가상 현장 0 / 직종: 철근공 / 모집 인원: 3명"
        f" / 채용 유형: 개인 / 근무지: 부산광역시 사하구 가상로 1 / 작업일: {days}"
        " / 근무시간: 07:00~16:00, 휴게 60분 / 임금: 일당 150,000원 / 임금 지급: 일급 / 준비물: 안전화"
        " / 문의: 가상담당 0510000000"
    )
    for row, (_, want) in zip(rows, CASES):
        text = row["외부 공고 원문"] or ""
        assert (text != "") == (want == "올려도 됨")
    # 컨택이 안 된 줄에는 확인 문자 문안이 없다. 통화 전인 줄은 모두 비어 있다.
    assert (rows[1]["확인 문자 문안"] or "") == ""
    blank = rows[-1]
    assert (blank[callsheet.GO] or "") == "" and (blank["확인 문자 문안"] or "") == ""


def test_overdue_rows_are_flagged(calc):
    rows, _ = calc
    assert rows[-3]["다시 확인"] == callsheet.OVERDUE
    assert (rows[-2]["다시 확인"] or "") == ""
    assert (rows[0]["다시 확인"] or "") == ""


def test_weekly_summary_counts(calc):
    _, summary = calc
    this_week, total = summary[0], summary[-1]
    # 전화한 곳 15, 받은 곳 14(부재 1곳 빼고), 컨택 성공 12, 올린 곳 2, 전화가 왔다고 답한 곳 1, 나온 사람 2
    assert this_week[1:] == [15, 14, 12, 2, 1, 2]
    assert total[1:] == [15, 14, 12, 2, 1, 2]
    assert all(v == 0 for v in summary[1][1:])
