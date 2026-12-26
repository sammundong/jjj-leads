"""'등록 점검' 수식을 LibreOffice로 실제로 계산해 본다.

가상 업체로 모두 채운 줄은 '등록 가능'이 되고, 조건을 하나씩 어긴 줄은 그 이유가 나와야 한다.
LibreOffice(soffice)가 없는 곳에서는 건너뛴다. '기업 웹 엑셀 검증' 워크플로에서 돈다.
"""
from datetime import date, timedelta

import pytest
from openpyxl import load_workbook

from leads import calllist, config, site_images, verify

pytestmark = pytest.mark.skipif(verify.soffice() is None, reason="LibreOffice가 없다")

TODAY = date.today()
WORK = f"{TODAY + timedelta(days=7)}~{TODAY + timedelta(days=9)}"
HOURLY = max(
    config.MIN_HOURLY_BY_YEAR[(TODAY + timedelta(days=7)).year],
    config.MIN_HOURLY_BY_YEAR[(TODAY + timedelta(days=9)).year],
)

# 가상 업체로 모두 채운 줄. 이름·번호는 지어낸 것이다.
GOOD = {
    "업체 확인": "확인됨", "게재 동의": "동의함", "동의한 날": TODAY, "동의 방법": "문자",
    "실제 고용 회사": "가상건설 주식회사", "사업자등록번호": "1234567891", "등록할 계정": "관리자 계정",
    "번호 공개 동의": "동의함", "사업자 상태": "계속사업자", "체불·산재 명단": "두 명단에 없음",
    "주소(도로명)": "부산광역시 사하구 가상로 1", "모집공고 제목": "철근 조립",
    "이미지 파일": "건축공사_철근공.jpg", "이미지 종류": "AI 예상 이미지",
    "근무 시작시간": "07:00", "근무 종료시간": "16:00", "세부 직종": "철근공", "모집 인원": 3,
    "일급(원)": 150_000, "채용 유형": "개인", "작업일": WORK, "임금 지급일시": "일급",
    "작업 내용·준비물": "철근 조립, 안전화 지참", "휴게시간(분)": 60,
    "담당자 이름": "가상담당", "담당자 전화번호": "0510000000",
}
PAY_8H = f"{HOURLY * 8:,}"
PAY_10H = f"{HOURLY * 11:,}"  # 10시간 근무: 8시간 + 2시간 × 1.5

# (바꿀 칸, 나와야 하는 글)
CASES = [
    ({}, "등록 가능"),
    ({"업체 확인": "미확인"}, "업체 확인 전"),
    ({"게재 동의": "미확인"}, "게재 동의 필요"),
    ({"동의 방법": None}, "게재 동의 필요"),
    ({"동의한 날": None}, "게재 동의 필요"),
    ({"실제 고용 회사": None}, "고용 회사 확인"),
    ({"사업자등록번호": "1234567890"}, "고용 회사 확인"),
    ({"사업자등록번호": "123456789"}, "고용 회사 확인"),
    ({"사업자등록번호": "123-45-67891"}, "등록 가능"),
    ({"등록할 계정": "미정"}, "등록할 계정 확인"),
    ({"주소(도로명)": None}, "빈칸: 주소(도로명)"),
    ({"모집공고 제목": None}, "빈칸: 모집공고 제목"),
    ({"담당자 이름": None}, "빈칸: 담당자 이름"),
    ({"모집 인원": None}, "빈칸: 모집 인원"),
    ({"채용 유형": "팀"}, "빈칸: 타 팀 합류 허용"),
    ({"채용 유형": "팀", "타 팀 합류 허용": "불허"}, "등록 가능"),
    ({"임금 지급일시": "주급"}, "지급 기준일 필요"),
    ({"임금 지급일시": "월급", "지급 기준일": TODAY + timedelta(days=30)}, "등록 가능"),
    ({"세부 직종": "없는직종"}, "직종은 목록에서 고르기"),
    ({"세부 직종": "보통인부"}, "보통인부는 개인, 주급·월급만 가능"),
    ({"세부 직종": "보통인부", "임금 지급일시": "주급", "지급 기준일": TODAY, "채용 유형": "팀", "타 팀 합류 허용": "허용"},
     "보통인부는 개인, 주급·월급만 가능"),
    ({"세부 직종": "보통인부", "임금 지급일시": "주급", "지급 기준일": TODAY, "이미지 파일": "건축공사_보통인부.jpg"},
     "등록 가능"),
    ({"_준공일": TODAY - timedelta(days=1)}, "프로젝트 날짜 확인"),
    ({"_착공일": TODAY + timedelta(days=400)}, "프로젝트 날짜 확인"),
    ({"근무 종료시간": "16:10"}, "근무시간 확인"),
    ({"근무 종료시간": "06:00"}, "근무시간 확인"),
    ({"근무 종료시간": "4시"}, "근무시간 확인"),
    ({"휴게시간(분)": None}, "휴게시간 확인"),
    ({"휴게시간(분)": 30}, "휴게시간 확인"),
    ({"근무 종료시간": "11:30", "휴게시간(분)": 0}, "휴게시간 확인"),
    ({"근무 종료시간": "11:00", "휴게시간(분)": 0}, "휴게시간 확인"),
    ({"근무 종료시간": "10:30", "휴게시간(분)": 0}, "등록 가능"),
    ({"작업일": "내일부터 사흘"}, "작업일 확인"),
    ({"작업일": f"{TODAY - timedelta(days=2)}~{TODAY + timedelta(days=3)}"}, "작업일 확인"),
    ({"작업일": f"{TODAY + timedelta(days=7)}, {TODAY + timedelta(days=9)}"}, "등록 가능"),
    ({"근무 시작시간": "05:00", "근무 종료시간": "14:00"}, "야간 근무는 따로 확인"),
    ({"근무 시작시간": "14:00", "근무 종료시간": "23:00"}, "야간 근무는 따로 확인"),
    ({"일급(원)": HOURLY * 8 - 1}, f"최저임금 미달: {PAY_8H}원부터"),
    ({"일급(원)": HOURLY * 8}, "등록 가능"),
    ({"근무 종료시간": "18:00", "일급(원)": HOURLY * 11 - 1}, f"최저임금 미달: {PAY_10H}원부터"),
    ({"근무 종료시간": "18:00", "일급(원)": HOURLY * 11}, "등록 가능"),
    ({"번호 공개 동의": "미확인"}, "번호 공개 동의 필요"),
    ({"사업자 상태": "휴업·폐업"}, "사업자 상태 확인"),
    ({"체불·산재 명단": "미확인"}, "체불·산재 명단 확인"),
    ({"작업 내용·준비물": "남성 우대"}, "쓰지 않는 말: 남성"),
    ({"작업 내용·준비물": "취업 추천 가능"}, "쓰지 않는 말: 취업 추천"),
    ({"모집공고 제목": "철근공 모집 (외국인 가능)"}, "쓰지 않는 말: 외국인"),
    ({"작업 내용·준비물": "경남 성산구 현장, 안전화 지참"}, "등록 가능"),
    ({"이미지 파일": None}, "이미지 파일 확인"),
    ({"이미지 파일": "건축공사_미장공.jpg"}, "이미지 직종 확인"),
    ({"이미지 파일": None, "이미지 종류": "없음"}, "등록 가능"),
    ({"이미지 파일": "1.jpg", "이미지 종류": "업체 사진"}, "등록 가능"),
]


def _lead(i, start, end):
    return {
        "원청": f"가상건설{i}", "현장명": f"가상 현장 {i}", "규모": 1_250_000_000, "날짜": str(TODAY),
        "점수": 0.9, "발주기관": "부산광역시", "수요기관": "부산광역시 사하구", "지역": "부산",
        "계약구분": "신규", "공종": "건축공사", "착공일": str(start), "준공일": str(end),
        "계약방법": "제한경쟁", "직종": "철근공", "출처": "https://example.com/a", "untyCntrctNo": str(i),
    }


@pytest.fixture(scope="module")
def results(tmp_path_factory):
    tmp = tmp_path_factory.mktemp("scenarios")
    leads = []
    for i, (change, _) in enumerate(CASES):
        start = change.get("_착공일", TODAY - timedelta(days=30))
        end = change.get("_준공일", TODAY + timedelta(days=300))
        leads.append(_lead(i, start, end))
    path = tmp / "call_list_scenarios.xlsx"
    calllist.write_xlsx(path, leads, [], images=False)
    wb = load_workbook(path)
    ws = wb[calllist.SHEET_TITLE]
    col = {name: i for i, name in enumerate(calllist.SHEET_NAMES, 1)}
    for r, (change, _) in enumerate(CASES, 3):
        row = dict(GOOD)
        row.update({k: v for k, v in change.items() if not k.startswith("_")})
        for name, value in row.items():
            ws.cell(row=r, column=col[name]).value = value
    wb.save(path)
    calc = load_workbook(verify.convert(path, tmp / "calc", "xlsx"), data_only=True)[calllist.SHEET_TITLE]
    return [
        {name: calc.cell(row=r, column=i).value for name, i in col.items()}
        for r in range(3, len(CASES) + 3)
    ]


@pytest.mark.parametrize("index", range(len(CASES)))
def test_check_message(results, index):
    change, want = CASES[index]
    assert results[index]["등록 점검"] == want, change


def test_formula_cells_fill_the_form(results):
    good = results[0]
    assert good["모집공고 제목"] == "철근 조립"
    assert good["근무위치 주소"] == "부산광역시 사하구 가상로 1"
    assert good["추가 사항"] == (
        "구인 업체: 가상건설 주식회사 (사업자등록번호 1234567891) / 작업 내용: 철근 조립, 안전화 지참 / 휴게 60분 / "
        + calllist.AI_NOTE
    )
    assert "\n" not in good["추가 사항"]
    # 업체 사진을 쓰는 줄에는 예상 이미지 안내가 붙지 않는다.
    photo = results[-1]
    assert photo["이미지 종류"] == site_images.PHOTO and calllist.AI_NOTE not in photo["추가 사항"]
    assert photo["추가 사항"].endswith("휴게 60분")


def test_external_post_text(results):
    """외부 공고 원문: 통과한 줄에는 세부 내용이 모두 이어져 나오고, 막힌 줄은 비어 있다."""
    lead = _lead(0, TODAY - timedelta(days=30), TODAY + timedelta(days=300))
    assert results[0][calllist.EXT_TEXT] == (
        "회사: 가상건설 주식회사 (사업자등록번호 1234567891) / 현장: 가상 현장 0 / 공고 제목: 철근 조립"
        f" / 직종: 철근공 / 모집 인원: 3명 / 근무지: 부산광역시 사하구 가상로 1 / 작업일: {WORK}"
        " / 근무시간: 07:00~16:00, 휴게 60분 / 임금: 일급 150,000원 / 임금 지급: 일급 / 채용 유형: 개인"
        f" / 작업 내용: 철근 조립, 안전화 지참 / 공사: {calllist.project_note(lead)}"
        f" / 공사 기간: {lead['착공일']}~{lead['준공일']} / 문의: 가상담당 0510000000"
    )
    for row, (change, want) in zip(results, CASES):
        text = row[calllist.EXT_TEXT] or ""
        assert "\n" not in text
        if want in calllist.EXT_PASS:
            assert text.startswith("회사: 가상건설 주식회사"), change
        else:
            assert text == "", change
    monthly = next(r for r, (c, _) in zip(results, CASES) if c.get("임금 지급일시") == "월급")
    assert f"임금 지급: 월급, 지급 기준일 {TODAY + timedelta(days=30)}" in monthly[calllist.EXT_TEXT]
    team = next(r for r, (c, _) in zip(results, CASES) if c.get("타 팀 합류 허용") == "불허")
    assert "채용 유형: 팀, 타 팀 합류 불허" in team[calllist.EXT_TEXT]


def test_no_formula_errors(results):
    for row in results:
        for name, value in row.items():
            assert not (isinstance(value, str) and (value.startswith("#") or value.startswith("Err:"))), name
