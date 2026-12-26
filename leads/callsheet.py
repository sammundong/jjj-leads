"""통화용 양식: 출력해서 전화하면서 체크하는 시트와, 통화 뒤에 옮겨 적는 시트, 주 단위 요약.

순서: 엑셀 내려받기 → '통화용(출력)' 출력 → 업체에 전화하면서 체크 → 컨택이 된 줄만 '공고 올리기'에 옮겨 적기
→ 확인 문자를 보내 "동의합니다" 답 받기 → '올려도 됨'이 뜬 줄만 올리기 → 올린 뒤 추적 → '요약'에서 주 단위로 보기.

'통화용(출력)'에 미리 인쇄되는 것은 공공데이터의 사실(업체명, 대표번호, 공사 이름, 위치)뿐이다.
통화에서 듣는 값은 프로그램이 채우지 않는다. 담당자 이름·번호는 사람이 한 곳씩 직접 걸어 들은 것만 적는다.
'공고 올리기'의 칸 순서는 출력 양식의 순서와 같다(테스트가 견준다). 보고 그대로 치면 된다.
"""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.page import PageMargins
from openpyxl.worksheet.properties import PageSetupProperties

from . import calllist

PRINT_SHEET = "통화용(출력)"
POST_SHEET = "공고 올리기"
SUMMARY_SHEET = "요약"

RESULTS = ["부재", "거절", "다시 전화", "컨택 성공"]
CONTACTED = "컨택 성공"
GO = "올려도 됨"
OVERDUE = "다시 확인할 날 지남"
LISTS_OK = "확인함"

# 통화에서 쓰지 않는 표현. 직직직은 직업정보제공사업자라서 사람을 구해 주거나 소개하는 것처럼 말하면 안 된다.
# 통화 문장에 이 말이 들어가면 테스트가 막는다.
SCRIPT_BANNED = ["구해 드", "구해드", "보내 드", "보내드", "추천", "수수료", "만들어 드", "만들어드", "알선", "소개"]

# 시트 맨 위에 인쇄하는 통화 문장. (제목, 문장)
SCRIPT = [
    ("첫 인사", "안녕하세요, 건설 일자리 공고를 싣는 앱 직직직의 ○○○입니다. 나라장터에서 [공사 이름] 계약하신 것을 보고 회사 대표번호로 연락드렸습니다. 현장 인력 구하는 일을 맡으신 분과 3분만 통화할 수 있을까요?"),
    ("용건", "직직직은 업체가 말씀하신 구인 조건을 그대로 앱에 게시합니다. 공고를 본 기능공이 업체에 직접 전화하고, 채용은 업체가 직접 정하십니다. 지금 이 현장에서 직접 구하시는 직종이 있으면 조건을 여쭤봐도 되겠습니까?"),
    ("묻는 순서 ★", "① 직종과 인원, 개인인지 팀인지 → ② 작업 기간과 시간 → ③ 일당과 지급일 → ④ 현장 주소, 기능공이 전화할 담당자 성함과 번호 → ⑤ 임금을 주는 회사와 사업자등록번호. 시간이 남으면 경력·이수증, 준비물, 숙식·픽업, 통화하기 좋은 시간을 묻는다."),
    ("게재 동의", "말씀하신 조건을 그대로 직직직 앱에 게시해도 되겠습니까? 담당자님 성함과 번호도 공고에 함께 실립니다. 통화가 끝나면 조건을 정리한 확인 문자를 드리겠습니다. 내용이 맞으면 \"동의합니다\"라고 답해 주세요. 답을 받은 뒤에 게시합니다."),
    ("직접 구하지 않는다고 하면", "협력업체가 구한다고 하시면 여기까지만 여쭙겠습니다. 시간 내 주셔서 감사합니다. (협력업체 담당자의 개인 번호는 묻지 않는다)"),
    ("거절당했을 때", "알겠습니다. 바쁘신데 받아 주셔서 감사합니다. 이 건으로는 다시 전화드리지 않겠습니다. 좋은 하루 보내세요."),
]
LEGEND = (
    "★ = 3분 안에 꼭 묻는 칸. 맨 오른쪽 칸은 여유가 있을 때만 묻는다. □에 체크하고 선택지에는 동그라미를 친다. "
    "미리 인쇄된 값은 공공데이터이고, '추정'이나 '확인'이 붙은 값은 통화에서 맞는지 확인한다."
)
KEEP = (
    "보관·폐기: 이 종이에는 담당자 이름과 번호가 적힌다. 잠기는 서랍에 보관하고, 엑셀에 옮겨 적은 뒤 파쇄한다. "
    "사진으로 찍거나 메신저로 보내지 않는다. 번호는 담당자가 한 곳씩 직접 걸어 들은 것만 적는다(자동으로 모으지 않는다)."
)
NOT_SAID = "쓰지 않는 말: 사람을 대신 구하거나 골라 준다는 뜻의 말, 비용·대가 이야기, 공고를 대신 지어 준다는 말. 비용을 물으면 대표가 정한 문장으로만 답한다."

# 출력 양식의 칸: (머리글, 너비, 칸 안에 인쇄할 글, '공고 올리기'에 옮겨 적을 칸들)
# 옮겨 적을 칸의 순서가 곧 '공고 올리기' 시트의 칸 순서다.
PAPER = [
    ("통화 결과 ★", 18,
     "□ 부재   □ 거절\n□ 다시 전화   □ 컨택 성공\n통화일:    월    일\n다시 걸 때:    월    일    시",
     ["통화 결과", "통화일", "다시 전화할 때"]),
    ("① 직종·인원 ★", 15,
     "직종:\n\n인원:          명\n개인  /  팀",
     ["직종", "인원", "팀 단위"]),
    ("② 기간·시간 ★", 18,
     "작업:    /    ~    /   \n시간:    :    ~    :   \n휴게:        분",
     ["작업 시작일", "작업 종료일", "시작 시간", "종료 시간", "휴게(분)"]),
    ("③ 일당·지급 ★", 19,
     "일당:                  원\n지급:  일급 / 주급 / 월급\n지급일:",
     ["일당(원)", "지급", "지급일"]),
    ("④ 주소·담당자 ★", 24,
     "현장 주소:\n\n담당자:\n번호:",
     ["현장 주소", "담당자 이름", "담당자 번호"]),
    ("⑤ 회사·동의 ★", 27,
     "임금 주는 회사: 위와 같음 / 다름\n  (                              )\n사업자번호:\n게재 동의:  □ 예   □ 아니오\n이름·번호 공개:  □ 예   □ 아니오",
     ["실제 고용 회사", "사업자등록번호", "게재 동의", "번호 공개 동의"]),
    ("여유 있을 때", 31,
     "경력:  무관 / 1년↑ / 3년↑ / (        )\n이수증:  기초안전교육 / (            )\n준비물:\n숙소 유·무    식사 유·무    픽업 유·무\n통화 가능 시간:",
     ["경력", "이수증", "준비물", "숙소", "식사", "픽업", "통화 가능 시간"]),
]
PAPER_FIELDS = [name for _, _, _, fields in PAPER for name in fields]
MUST_FIELDS = [name for head, _, _, fields in PAPER[1:] if "★" in head for name in fields]
MORE_FIELDS = PAPER[-1][3]

G_AUTO = "미리 채운 것 (공공데이터)"
G_CALL = "통화 결과"
G_MUST = "꼭 묻는 칸 ★ (종이의 ①~⑤)"
G_MORE = "여유 있을 때"
G_SMS = "확인 문자와 올리기 전 확인"
G_GO = "올리기"
G_TRACK = "올린 뒤 추적"
G_CALC = "계산용 (고치지 않는다)"
_GROUP_COLOR = {
    G_AUTO: "1F4E78", G_CALL: "7F6000", G_MUST: "C55A11", G_MORE: "806000", G_SMS: "375623",
    G_GO: "7030A0", G_TRACK: "0B5394", G_CALC: "7F7F7F",
}
FORMULA = "수식"
C_BLANK = "빈칸(계산)"
C_START = "시작 분(계산)"
C_END = "종료 분(계산)"
C_FLOOR = "최저 일당(계산)"

_WIDTH = {
    "통화 결과": 11, "통화일": 12, "다시 전화할 때": 16, "직종": 16, "인원": 7, "팀 단위": 8,
    "작업 시작일": 12, "작업 종료일": 12, "시작 시간": 9, "종료 시간": 9, "휴게(분)": 8,
    "일당(원)": 11, "지급": 8, "지급일": 12, "현장 주소": 32, "담당자 이름": 12, "담당자 번호": 15,
    "실제 고용 회사": 22, "사업자등록번호": 14, "게재 동의": 9, "번호 공개 동의": 9,
    "경력": 12, "이수증": 14, "준비물": 18, "숙소": 8, "식사": 8, "픽업": 8, "통화 가능 시간": 14,
}
# (칸 이름, 키, 너비, 묶음). 키가 None이면 사람이 적는 칸, FORMULA면 수식, 그 밖은 '현장 목록'에서 가져오는 값의 이름.
POST_COLS = (
    [
        ("순위", "순위", 6, G_AUTO),
        ("업체명", "회사(원청)", 24, G_AUTO),
        ("대표번호", "기업 전화번호", 15, G_AUTO),
        ("공사 이름", "현장명", 40, G_AUTO),
        ("회사 지역", "회사 지역", 9, G_AUTO),
        ("회사 시·군·구", "회사 시·군·구", 12, G_AUTO),
        ("현장 지역", "현장 지역", 9, G_AUTO),
        ("현장 시·군·구", "현장 시·군·구", 14, G_AUTO),
        ("회사·현장", "회사·현장", 20, G_AUTO),
    ]
    + [(name, None, _WIDTH[name], G_CALL) for name in PAPER[0][3]]
    + [(name, None, _WIDTH[name], G_MUST) for name in MUST_FIELDS]
    + [(name, None, _WIDTH[name], G_MORE) for name in MORE_FIELDS]
    + [
        ("확인 문자 문안", FORMULA, 60, G_SMS),
        ("문자 보낸 날", None, 12, G_SMS),
        ("동의 답 받은 날", None, 12, G_SMS),
        ("사업자 상태·명단", None, 12, G_SMS),
        (GO, FORMULA, 26, G_GO),
        ("외부 공고 원문", FORMULA, 70, G_GO),
        ("올린 곳", None, 16, G_TRACK),
        ("올린 날", None, 12, G_TRACK),
        ("마지막 확인한 날", None, 12, G_TRACK),
        ("다시 확인할 날", None, 12, G_TRACK),
        ("전화 온 횟수", None, 9, G_TRACK),
        ("실제 나온 사람 수", None, 9, G_TRACK),
        ("다시 확인", FORMULA, 18, G_TRACK),
        (C_BLANK, FORMULA, 14, G_CALC),
        (C_START, FORMULA, 9, G_CALC),
        (C_END, FORMULA, 9, G_CALC),
        (C_FLOOR, FORMULA, 11, G_CALC),
    ]
)
POST_NAMES = [name for name, _, _, _ in POST_COLS]
HUMAN_COLS = [name for name, key, _, _ in POST_COLS if key is None]
REQUIRED = [
    "직종", "인원", "팀 단위", "작업 시작일", "작업 종료일", "시작 시간", "종료 시간", "일당(원)", "지급",
    "현장 주소", "담당자 이름", "담당자 번호", "실제 고용 회사", "사업자등록번호",
]
DATE_COLS = {
    "통화일", "작업 시작일", "작업 종료일", "문자 보낸 날", "동의 답 받은 날",
    "올린 날", "마지막 확인한 날", "다시 확인할 날",
}
TEXT_COLS = {"시작 시간", "종료 시간", "담당자 번호", "사업자등록번호", "다시 전화할 때", "지급일"}
DROPDOWNS = {
    "통화 결과": RESULTS,
    "팀 단위": ["개인", "팀"],
    "지급": ["일급", "주급", "월급"],
    "게재 동의": ["예", "아니오"],
    "번호 공개 동의": ["예", "아니오"],
    "숙소": ["제공", "미제공"],
    "식사": ["제공", "미제공"],
    "픽업": ["제공", "미제공"],
    "사업자 상태·명단": [LISTS_OK, "미확인"],
    "올린 곳": ["관리자 외부 공고", "기업 웹"],
}
# 요약 시트의 칸. 공고 수만 따로 성과로 세지 않고 다섯 숫자를 한 줄에 함께 둔다.
SUMMARY_HEADS = [
    "주 (월요일부터)", "전화한 곳", "받은 곳", "컨택 성공", "공고로 올린 곳",
    "업체가 \"전화가 왔다\"고 답한 곳", "실제 나온 사람 수 (업체가 말한 수)",
]
SUMMARY_WEEKS = 8

_THIN = Side(style="thin", color="808080")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_TOP = Alignment(vertical="top", wrap_text=True)
_HUMAN_FILL = PatternFill("solid", fgColor="FDF2E9")
_FORMULA_FILL = PatternFill("solid", fgColor="E2EFDA")
_CALC_FILL = PatternFill("solid", fgColor="EDEDED")
_LATE_FILL = PatternFill(start_color="F8CBAD", end_color="F8CBAD", fill_type="solid")
PAPER_ROW_PT = 112
# 출력 양식의 칸: 번호, 회사 지역, 업체, PAPER의 칸들, 보기(지역 고르기 칸이 정하는 필터용 칸)
PAPER_LEFT = ["번호", "회사 지역", "업체 (미리 인쇄: 공공데이터)"]
PAPER_COLS = len(PAPER_LEFT) + len(PAPER) + 1
SHOW = "보기"
SHOWN = "O"
ALL = "전체"
REGION_CHOICES = [ALL] + calllist.REGION_ORDER + [calllist.REGION_OTHER]
PAPER_HEAD = len(SCRIPT) + 6  # 머리글 줄 번호: 제목 1 + 통화 문장 + 안내 3 + 지역 고르기 1 + 1
PAPER_PICK = f"$D${PAPER_HEAD - 1}"  # 지역 고르기 칸
PICK_HINT = (
    "◀ 여기서 지역을 고른 뒤 [데이터 > 다시 적용](Ctrl+Alt+L)을 누르면 회사가 그 지역에 있는 줄만 보인다. "
    "그대로 인쇄하면 그 지역만 인쇄된다. 머리글의 ▼ 단추로 '회사 지역'을 직접 골라도 된다."
)
REGION_SHEET_HINT = (
    "이 시트에는 회사 지역이 '{region}'인 업체만 있다(회사 주소 기준). 고르거나 누를 것 없이 이대로 인쇄한다(Ctrl+P). "
    "번호는 '공고 올리기' 시트의 순위와 같다."
)
GUIDE_SHEET = "시작하기"
REGION_HEADS = ["회사 지역", "업체 수 (줄 수)", "전화한 곳", "컨택 성공", "공고로 올린 곳"]
REGION_TABLE_ROW = 21  # 요약 시트에서 지역별 표의 머리글 줄


def _col(name):
    return get_column_letter(POST_NAMES.index(name) + 1)


def paper_facts(values):
    """출력 양식의 '업체' 칸에 미리 인쇄할 글. 공공데이터의 사실만 쓰고, 짐작한 값에는 표시를 붙인다."""
    place = str(values.get("근무 위치") or "")
    if place and "추정" not in place:
        place += " (통화에서 확인)"
    lines = [
        str(values.get("회사(원청)") or ""),
        f"☎ {values.get('기업 전화번호') or '(대표번호 없음: 회사 홈페이지에서 확인)'}",
        f"공사: {values.get('현장명') or ''}",
        f"현장 위치: {place or '(모름)'}",
        f"회사 소재지: {values.get('회사 지역')} {values.get('회사 시·군·구')}",
    ]
    relation = values.get("회사·현장")
    if relation in (calllist.REL_OUT, calllist.REL_IN):
        lines.append(f"※ {relation} (근무 위치는 현장 주소로)")
    trades = values.get("직종(추정)")
    if trades:
        lines.append(f"직종(추정): {trades}")
    return "\n".join(lines)


def region_sheet(name):
    """그 지역 업체만 모은 인쇄용 시트의 이름."""
    return f"통화용 {name}"


def region_counts(chosen):
    """{지역 이름: 줄 수}. 지역 이름은 여섯 지역과 '기타'이고 회사 주소 기준이다."""
    groups = [calllist.region_group(calllist.shown(lead)["회사 지역"]) for lead in chosen]
    return {name: groups.count(name) for name in REGION_CHOICES[1:]}


def _paper_sheet(ws, chosen, region=None):
    """A4 가로. 맨 위에 통화 문장, 그 아래 업체 한 곳이 한 줄. 머리글은 쪽마다 다시 인쇄된다.

    region을 주면 회사가 그 지역에 있는 줄만 넣는다(고르거나 누를 것 없이 그대로 인쇄하는 시트).
    번호는 어느 시트에서나 '공고 올리기'의 순위와 같다.
    """
    full = region is None
    last_col = PAPER_COLS if full else PAPER_COLS - 1  # 지역 시트에는 '보기' 칸이 없다
    numbered = [
        (number, lead) for number, lead in enumerate(chosen, 1)
        if full or calllist.region_group(calllist.shown(lead)["회사 지역"]) == region
    ]
    ws.sheet_properties.tabColor = "7F6000" if full else "ED7D31"
    widths = [4, 7, 30] + [width for _, width, _, _ in PAPER] + [4]
    for i, width in enumerate(widths[:last_col], 1):
        ws.column_dimensions[get_column_letter(i)].width = width

    def banner(row, text, height, bold=False, fill=None):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last_col)
        cell = ws.cell(row=row, column=1)
        cell.value = text
        cell.alignment = _TOP
        cell.font = Font(bold=bold, size=11 if bold else 9)
        if fill:
            cell.fill = PatternFill("solid", fgColor=fill)
        ws.row_dimensions[row].height = height

    where = "" if full else f" · 회사 지역 '{region}' {len(numbered)}곳"
    banner(1, f"직직직 통화용 양식{where}: 출력해서 전화하면서 체크한다 (컨택이 된 줄만 엑셀 '공고 올리기' 시트에 옮겨 적는다)", 18, bold=True)
    row = 2
    for title, text in SCRIPT:
        banner(row, f"[{title}] {text}", 26)
        row += 1
    banner(row, NOT_SAID, 14)
    banner(row + 1, LEGEND, 26, fill="FFF2CC")
    banner(row + 2, KEEP, 26, fill="FCE4D6")
    # 지역 고르기 줄: 왼쪽 이름, D칸의 선택 칸, 오른쪽 안내
    pick = row + 3
    assert pick + 1 == PAPER_HEAD
    if full:
        ws.merge_cells(start_row=pick, start_column=1, end_row=pick, end_column=3)
        label = ws.cell(row=pick, column=1)
        label.value = "지역 고르기 (회사 주소 기준) ▶"
        label.font = Font(bold=True, size=10)
        label.alignment = Alignment(horizontal="right", vertical="center")
        choice = ws.cell(row=pick, column=4)
        choice.value = ALL
        choice.font = Font(bold=True, size=11)
        choice.fill = PatternFill("solid", fgColor="FFFF00")
        choice.border = _BOX
        choice.alignment = Alignment(horizontal="center", vertical="center")
        rule = DataValidation(type="list", formula1='"' + ",".join(REGION_CHOICES) + '"')
        ws.add_data_validation(rule)
        rule.add(choice.coordinate)
        ws.merge_cells(start_row=pick, start_column=5, end_row=pick, end_column=PAPER_COLS)
        hint = ws.cell(row=pick, column=5)
        hint.value = PICK_HINT
        hint.font = Font(size=9)
        hint.alignment = _TOP
        ws.row_dimensions[pick].height = 26
    else:
        banner(pick, REGION_SHEET_HINT.format(region=region), 20, bold=True, fill="FFFF00")

    head = PAPER_HEAD
    heads = PAPER_LEFT + [name for name, _, _, _ in PAPER] + ([SHOW] if full else [])
    for i, name in enumerate(heads, 1):
        cell = calllist._head(ws, head, i, name, "7F6000" if i >= PAPER_COLS - 1 else "1F4E78")
        cell.border = _BOX
    ws.row_dimensions[head].height = 20

    listed = " ,".join(f'$B{{r}}="{name}"' for name in calllist.REGION_ORDER).replace(" ,", ",")
    for r, (number, lead) in enumerate(numbered, head + 1):
        values = calllist.shown(lead)
        cells = [number, values["회사 지역"], paper_facts(values)] + [text for _, _, text, _ in PAPER]
        for i, value in enumerate(cells, 1):
            cell = calllist._put(ws, r, i, value)
            cell.alignment = _TOP
            cell.border = _BOX
            cell.font = Font(size=9, bold=(i in (2, 3)))
        ws.row_dimensions[r].height = PAPER_ROW_PT
        if not full:
            continue
        # 보기 칸: 지역 고르기 칸에서 고른 지역의 줄에만 O가 뜬다. 이 칸에 필터가 걸려 있다.
        show = ws.cell(row=r, column=PAPER_COLS)
        show.value = (
            f'=IF({PAPER_PICK}="{ALL}","{SHOWN}",IF({PAPER_PICK}="{calllist.REGION_OTHER}",'
            f'IF(OR({listed.format(r=r)}),"","{SHOWN}"),IF($B{r}={PAPER_PICK},"{SHOWN}","")))'
        )
        show.border = _BOX
        show.font = Font(size=8, color="808080")
        show.alignment = Alignment(horizontal="center", vertical="top")
    if full:
        # 머리글에 자동 필터를 걸고, 보기 칸은 O인 줄만 보이게 해 둔다(지역을 고른 뒤 '다시 적용'을 누르면 적용된다).
        ws.auto_filter.ref = f"A{head}:{get_column_letter(PAPER_COLS)}{head + max(len(chosen), 1)}"
        ws.auto_filter.add_filter_column(PAPER_COLS - 1, [SHOWN])

    ws.page_setup.paperSize = 9  # A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_margins = PageMargins(left=0.3, right=0.3, top=0.35, bottom=0.5)
    ws.print_title_rows = f"{head}:{head}"
    # 인쇄 영역은 정하지 않는다. 정해 두면 LibreOffice가 숨긴 시트인데도 이 시트를 인쇄해 캡처가 바뀐다.
    ws.oddFooter.center.text = "담당자 이름·번호가 적힌 종이: 잠가서 보관, 옮겨 적은 뒤 파쇄 · &P / &N"
    ws.freeze_panes = ws.cell(row=head + 1, column=1)
    return head


def post_formulas(row):
    """'공고 올리기' 시트 그 줄의 수식을 {칸 이름: 수식}으로."""
    def r(name):
        return f"{_col(name)}{row}"

    def shown_as(name, fmt):
        return f'IF(ISNUMBER({r(name)}),TEXT({r(name)},"{fmt}"),{r(name)})'

    sep = '" / "'

    def piece(label, name):
        return f'IF({r(name)}="","",{sep}&"{label}: "&{r(name)})'

    result, blank, floor, pay, rest = r("통화 결과"), r(C_BLANK), r(C_FLOOR), r("일당(원)"), r("휴게(분)")
    sm, em, start, bizno = r(C_START), r(C_END), r("작업 시작일"), r("사업자등록번호")
    day = "yyyy-mm-dd"

    first_blank = '""'
    for name in reversed(REQUIRED):
        first_blank = f'IF({r(name)}="","{name}",{first_blank})'

    work = f'({em}-{sm}-IF(ISNUMBER({rest}),{rest},0))'
    hourly = calllist._hourly(f"YEAR({start})")
    checks = [
        (f'{result}<>"{CONTACTED}"', '"컨택 안 됨"'),
        (f'{blank}<>""', f'"빈칸: "&{blank}'),
        (f'LEN(SUBSTITUTE(TRIM({bizno}&""),"-",""))<>10', '"사업자등록번호 확인"'),
        (f'{r("게재 동의")}<>"예"', '"게재 동의 없음"'),
        (f'{r("번호 공개 동의")}<>"예"', '"번호 공개 동의 없음"'),
        (f'{floor}=""', '"작업일·시간 확인"'),
        (f"IF(ISNUMBER({pay}),{pay}<{floor},TRUE)", f'"최저임금 미달: "&TEXT({floor},"#,##0")&"원부터"'),
        (f'{r("문자 보낸 날")}=""', '"확인 문자 보내기"'),
        (f'{r("동의 답 받은 날")}=""', '"동의 답 기다리는 중"'),
        (f'{r("사업자 상태·명단")}<>"{LISTS_OK}"', '"사업자 상태·명단 확인"'),
    ]
    state = "".join(f"IF({cond},{text}," for cond, text in checks) + f'"{GO}"' + ")" * len(checks)

    terms = (
        f'"직종 "&{r("직종")}&", "&{r("인원")}&"명("&{r("팀 단위")}&"), 작업 "&{shown_as("작업 시작일", day)}'
        f'&"~"&{shown_as("작업 종료일", day)}&", "&{shown_as("시작 시간", "hh:mm")}&"~"&{shown_as("종료 시간", "hh:mm")}'
        f'&", 일당 "&{shown_as("일당(원)", "#,##0")}&"원("&{r("지급")}&" 지급), 현장 "&{r("현장 주소")}'
        f'&", 문의 "&{r("담당자 이름")}&" "&{r("담당자 번호")}'
    )
    sms = (
        f'=IF(OR({result}<>"{CONTACTED}",{blank}<>""),"","[직직직] "&{r("업체명")}'
        f'&" 담당자님, 통화에서 말씀하신 구인 조건입니다. "&{terms}'
        f'&". 이 내용 그대로 직직직 앱에 게시하고 성함과 번호를 함께 싣는 데 동의하시면 \'동의합니다\'라고 답해 주세요. '
        f'답을 받은 뒤 게시합니다. 내용이 다르면 알려 주세요.")'
    )
    text = (
        f'"회사: "&{r("실제 고용 회사")}&" (사업자등록번호 "&{bizno}&")"'
        f'&{piece("현장", "공사 이름")}&{piece("직종", "직종")}&{sep}&"모집 인원: "&{r("인원")}&"명"'
        f'&{piece("채용 유형", "팀 단위")}&{piece("근무지", "현장 주소")}'
        f'&{sep}&"작업일: "&{shown_as("작업 시작일", day)}&"~"&{shown_as("작업 종료일", day)}'
        f'&{sep}&"근무시간: "&{shown_as("시작 시간", "hh:mm")}&"~"&{shown_as("종료 시간", "hh:mm")}'
        f'&IF({rest}="","",", 휴게 "&{rest}&"분")'
        f'&{sep}&"임금: 일당 "&{shown_as("일당(원)", "#,##0")}&"원"&{piece("임금 지급", "지급")}'
        f'&IF({r("지급일")}="","",", 지급일 "&{r("지급일")})'
        f'&{piece("경력", "경력")}&{piece("이수증", "이수증")}&{piece("준비물", "준비물")}&{piece("숙소", "숙소")}'
        f'&{piece("식사", "식사")}&{piece("픽업", "픽업")}&{piece("통화 가능 시간", "통화 가능 시간")}'
        f'&{sep}&"문의: "&{r("담당자 이름")}&" "&{r("담당자 번호")}'
    )
    next_day = r("다시 확인할 날")
    return {
        "확인 문자 문안": sms,
        GO: f'=IF({result}="","",{state})',
        "외부 공고 원문": f'=IF({r(GO)}="{GO}",{text},"")',
        "다시 확인": f'=IF(AND(ISNUMBER({next_day}),{next_day}<TODAY()),"{OVERDUE}","")',
        C_BLANK: "=" + first_blank,
        C_START: calllist._minutes(r("시작 시간")),
        C_END: calllist._minutes(r("종료 시간")),
        C_FLOOR: (
            f'=IF(OR({sm}="",{em}="",NOT(ISNUMBER({start}))),"",IF({em}<={sm},"",'
            f'IFERROR(ROUNDUP({hourly}*(MIN({work},480)+1.5*MAX({work}-480,0))/60,0),"")))'
        ),
    }


def _post_sheet(ws, chosen):
    """1행은 묶음 이름, 2행은 칸 이름, 3행부터 업체 한 줄씩. 줄 순서는 출력 양식의 번호와 같다."""
    start = 1
    while start <= len(POST_COLS):
        group = POST_COLS[start - 1][3]
        end = start
        while end < len(POST_COLS) and POST_COLS[end][3] == group:
            end += 1
        calllist._head(ws, 1, start, group, _GROUP_COLOR[group])
        ws.merge_cells(start_row=1, start_column=start, end_row=1, end_column=end)
        start = end + 1
    for col, (name, _, width, group) in enumerate(POST_COLS, 1):
        calllist._head(ws, 2, col, name, _GROUP_COLOR[group])
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.row_dimensions[2].height = 32

    for r, lead in enumerate(chosen, 3):
        values = calllist.shown(lead)
        made = post_formulas(r)
        for col, (name, key, _, group) in enumerate(POST_COLS, 1):
            if key == "순위":
                calllist._put(ws, r, col, r - 2)
            elif key == FORMULA:
                cell = ws.cell(row=r, column=col)
                cell.value = made[name]
                cell.alignment = calllist._WRAP
                cell.fill = _CALC_FILL if group == G_CALC else _FORMULA_FILL
            elif key:
                value = values.get(key, "")
                if value not in ("", None):
                    calllist._put(ws, r, col, value)
            else:
                cell = ws.cell(row=r, column=col)
                cell.fill = _HUMAN_FILL
                cell.alignment = calllist._WRAP
                if name in DATE_COLS:
                    cell.number_format = "yyyy-mm-dd"
                elif name in TEXT_COLS:
                    cell.number_format = "@"
    last = max(len(chosen) + 2, 3)
    for name, choices in DROPDOWNS.items():
        rule = DataValidation(type="list", formula1='"' + ",".join(choices) + '"')
        ws.add_data_validation(rule)
        rule.add(f"{_col(name)}3:{_col(name)}{last}")
    # 다시 확인할 날이 지난 줄은 줄 전체를 붉게 칠한다.
    next_day = _col("다시 확인할 날")
    ws.conditional_formatting.add(
        f"A3:{get_column_letter(len(POST_COLS))}{last}",
        FormulaRule(formula=[f"AND(ISNUMBER(${next_day}3),${next_day}3<TODAY())"], fill=_LATE_FILL),
    )
    ws.freeze_panes = "E3"
    ws.auto_filter.ref = f"A2:{get_column_letter(len(POST_COLS))}{last}"
    calllist._print_setup(ws, "1:2")


def summary_formulas(row, week, last):
    """요약 시트 한 줄의 수식. week가 None이면 기간과 상관없는 전체 줄이다."""
    def rng(name):
        return f"'{POST_SHEET}'!${_col(name)}$3:${_col(name)}${last}"

    called, result, posted, checked = rng("통화일"), rng("통화 결과"), rng("올린 날"), rng("마지막 확인한 날")
    rang, came = rng("전화 온 횟수"), rng("실제 나온 사람 수")
    if week is None:
        answered = "+".join(f'COUNTIF({result},"{name}")' for name in RESULTS[1:])
        return [
            "전체 (기간과 상관없이)", f"=COUNT({called})", "=" + answered, f'=COUNTIF({result},"{CONTACTED}")',
            f"=COUNT({posted})", f'=COUNTIF({rang},">0")', f"=SUM({came})",
        ]

    def within(dates):
        return f'{dates},">="&$A{row},{dates},"<"&$A{row}+7'

    answered = "+".join(f'COUNTIFS({within(called)},{result},"{name}")' for name in RESULTS[1:])
    return [
        f"=TODAY()-WEEKDAY(TODAY(),2)+1-{7 * week}",
        f"=COUNTIFS({within(called)})",
        "=" + answered,
        f'=COUNTIFS({within(called)},{result},"{CONTACTED}")',
        f"=COUNTIFS({within(posted)})",
        f'=COUNTIFS({within(checked)},{rang},">0")',
        f"=SUMIFS({came},{within(checked)})",
    ]


SUMMARY_NOTES = [
    "주는 월요일부터 일요일까지다. 맨 위 줄이 이번 주이고 아래로 갈수록 지난 주다. 엑셀을 열 때마다 오늘 날짜로 다시 계산된다.",
    "전화한 곳·받은 곳·컨택 성공은 '공고 올리기'의 통화일, 공고로 올린 곳은 올린 날, 뒤의 두 칸은 마지막 확인한 날이 그 주에 든 줄을 센다.",
    "받은 곳 = 통화 결과가 거절, 다시 전화, 컨택 성공인 곳. 부재는 받지 않은 것으로 센다.",
    "공고 수만 따로 성과로 세지 않는다. 올린 공고에 실제로 전화가 왔는지, 사람이 나왔는지를 같은 줄에서 함께 본다.",
    "전화 온 횟수와 나온 사람 수는 업체가 말해 준 값이다. 직직직이 확인한 값이 아니다.",
]


def _summary_sheet(ws, rows):
    last = max(rows + 2, 3)
    ws.cell(row=1, column=1).value = "통화 결과 요약 (주 단위)"
    ws.cell(row=1, column=1).font = Font(bold=True, size=12)
    for col, name in enumerate(SUMMARY_HEADS, 1):
        calllist._head(ws, 3, col, name)
        ws.column_dimensions[get_column_letter(col)].width = 22 if col == 1 else 16
    ws.row_dimensions[3].height = 44
    lines = [(4 + i, i) for i in range(SUMMARY_WEEKS)] + [(4 + SUMMARY_WEEKS, None)]
    for row, week in lines:
        for col, value in enumerate(summary_formulas(row, week, last), 1):
            cell = ws.cell(row=row, column=col)
            cell.value = value
            cell.border = _BOX
            if col == 1 and week is not None:
                cell.number_format = "yyyy-mm-dd"
            if week is None:
                cell.font = Font(bold=True)
    for i, line in enumerate(SUMMARY_NOTES):
        ws.cell(row=6 + SUMMARY_WEEKS + i, column=1).value = line

    # 지역별 표: 회사 지역마다 업체 수, 전화한 곳, 컨택 성공, 공고로 올린 곳
    top = REGION_TABLE_ROW
    ws.cell(row=top - 1, column=1).value = "지역별 요약 (회사 주소 기준, 기간과 상관없이)"
    ws.cell(row=top - 1, column=1).font = Font(bold=True, size=12)
    for col, name in enumerate(REGION_HEADS, 1):
        calllist._head(ws, top, col, name)
    for i, line in enumerate(region_formulas(top, last), 1):
        for col, value in enumerate(line, 1):
            cell = ws.cell(row=top + i, column=col)
            cell.value = value
            cell.border = _BOX
            if i > len(calllist.REGION_ORDER):
                cell.font = Font(bold=(i == len(calllist.REGION_ORDER) + 2))
    ws.cell(row=top + len(calllist.REGION_ORDER) + 4, column=1).value = (
        f"'{calllist.REGION_OTHER}'는 위 여섯 지역이 아닌 곳과 회사 지역이 '{calllist.UNKNOWN}'인 줄이다. "
        "업체 수는 줄 수(현장 수)이고, 같은 회사의 현장이 여러 개면 여러 번 센다."
    )
    calllist._print_setup(ws, "3:3")


def region_formulas(top, last):
    """요약 시트의 지역별 표: 지역 여섯 줄, 기타 한 줄, 합계 한 줄."""
    def rng(name):
        return f"'{POST_SHEET}'!${_col(name)}$3:${_col(name)}${last}"

    region, called, result, posted = rng("회사 지역"), rng("통화일"), rng("통화 결과"), rng("올린 날")
    lines = []
    for name in calllist.REGION_ORDER:
        lines.append([
            name, f'=COUNTIF({region},"{name}")', f'=COUNTIFS({region},"{name}",{called},">0")',
            f'=COUNTIFS({region},"{name}",{result},"{CONTACTED}")', f'=COUNTIFS({region},"{name}",{posted},">0")',
        ])
    first, end, total = top + 1, top + len(calllist.REGION_ORDER), top + len(calllist.REGION_ORDER) + 2
    lines.append([calllist.REGION_OTHER] + [
        f"={letter}{total}-SUM({letter}{first}:{letter}{end})" for letter in "BCDE"
    ])
    lines.append([
        "합계", f"=COUNTA({rng('순위')})", f"=COUNT({called})", f'=COUNTIF({result},"{CONTACTED}")', f"=COUNT({posted})",
    ])
    return lines


GUIDE_TITLE = "직직직 통화 목록 · 시작하기"
GUIDE_LEAD = (
    "처음이면 이 시트만 읽으면 된다. 매크로도 설정도 없다. 밑줄 친 파란 글자를 누르면 그 시트로 간다."
)
# (순서 이름, 할 일, 바로 갈 시트 이름 또는 None)
GUIDE_STEPS = [
    ("② 인쇄한다", "지역 시트를 연 채로 Ctrl+P를 누르고 [인쇄]를 누른다. A4 가로에 맞춰져 있어서 설정을 바꾸지 않는다.", None),
    ("③ 전화한다", "종이 맨 위의 통화 문장을 읽으며 전화하고 □에 체크한다. ★ 칸은 꼭 묻고, 맨 오른쪽 칸은 여유가 있을 때만 묻는다.", None),
    ("④ 옮겨 적는다", "컨택이 된 줄만, 종이와 번호가 같은 줄에 옮겨 적는다. 주황색 칸만 적는다. 부재·거절이면 통화 결과와 통화일만 적는다.", POST_SHEET),
    ("⑤ 확인 문자", "'확인 문자 문안' 칸의 글을 복사해 담당자에게 문자를 보내고, \"동의합니다\" 답을 받은 날을 적는다.", POST_SHEET),
    ("⑥ 올린다", f"'{GO}' 칸에 '{GO}'이 뜬 줄만 올린다. 다른 글이 보이면 그 글이 막힌 이유다.", POST_SHEET),
    ("⑦ 결과를 본다", "전화한 곳, 컨택 성공, 올린 곳을 주마다, 지역마다 저절로 센다.", SUMMARY_SHEET),
]
# (칸 색, 뜻)
GUIDE_COLORS = [
    ("FDF2E9", "주황색 칸: 사람이 적는 칸"),
    ("E2EFDA", "연두색 칸: 저절로 계산되는 칸 (그냥 둔다)"),
    ("EDEDED", "회색 칸: 계산용 (건드리지 않는다)"),
    ("FFFF00", "노란색 칸: 목록에서 고르는 칸"),
]


def _guide_sheet(ws, total, counts):
    """맨 앞 시트. 엑셀을 처음 여는 사람이 이 시트만 보고 따라 할 수 있게 순서와 바로 가기를 둔다."""
    ws.sheet_properties.tabColor = "C00000"
    ws.sheet_view.showGridLines = False
    for letter, width in zip("ABCDE", (2, 18, 12, 30, 62)):
        ws.column_dimensions[letter].width = width
    side = Side(style="thin", color="BFBFBF")
    box = Border(left=side, right=side, top=side, bottom=side)
    middle = Alignment(vertical="center", wrap_text=True)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    def wide(row, text, height, size=10, bold=False, color="000000", fill=None):
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=5)
        cell = ws.cell(row=row, column=2)
        cell.value = text
        cell.font = Font(size=size, bold=bold, color=color)
        cell.alignment = middle
        if fill:
            cell.fill = PatternFill("solid", fgColor=fill)
        ws.row_dimensions[row].height = height
        return cell

    def link(cell, sheet, text):
        cell.value = text
        cell.hyperlink = Hyperlink(ref=cell.coordinate, location=f"'{sheet}'!A1", display=text)
        cell.font = Font(size=11, bold=True, color="0563C1", underline="single")

    def put(row, col, value, fill=None, bold=False, align=middle, size=10):
        cell = ws.cell(row=row, column=col)
        cell.value = value
        cell.font = Font(size=size, bold=bold)
        cell.alignment = align
        cell.border = box
        if fill:
            cell.fill = PatternFill("solid", fgColor=fill)
        return cell

    wide(1, GUIDE_TITLE, 46, size=20, bold=True, color="FFFFFF", fill="1F4E78")
    wide(2, GUIDE_LEAD, 30, size=11, fill="DDEBF7")

    wide(4, "① 전화할 지역의 시트를 연다 (회사 주소 기준, 경남부터)", 26, size=13, bold=True, fill="FCE4D6")
    for col, name in enumerate(["회사 지역", "업체 수", "인쇄용 시트 (누르면 열린다)", "설명"], 2):
        calllist._head(ws, 5, col, name).border = box
    ws.row_dimensions[5].height = 22
    row = 6
    for name, count in counts.items():
        home = name == calllist.HOME
        put(row, 2, name, fill="FFF2CC" if home else None, bold=True, align=center, size=12)
        put(row, 3, count, align=center, size=12, bold=home)
        target = put(row, 4, "이번 주에는 없다", align=center)
        if count:
            link(target, region_sheet(name), f"{region_sheet(name)} 열기 ▶")
        if home:
            note = "가장 먼저 전화한다."
        elif name == calllist.REGION_OTHER:
            note = f"위 여섯 지역이 아닌 곳과 회사 지역이 '{calllist.UNKNOWN}'인 곳."
        else:
            note = ""
        put(row, 5, note)
        ws.row_dimensions[row].height = 24
        row += 1
    put(row, 2, ALL, bold=True, align=center, size=12)
    put(row, 3, total, bold=True, align=center, size=12)
    link(put(row, 4, "", align=center), PRINT_SHEET, f"{PRINT_SHEET} 열기 ▶")
    put(row, 5, "모든 지역이 한 시트에 있다. 한 번에 다 인쇄할 때 쓴다.")
    ws.row_dimensions[row].height = 24

    row += 2
    wide(row, "②~⑦ 그다음에 할 일", 26, size=13, bold=True, fill="FCE4D6")
    row += 1
    for name, text, sheet in GUIDE_STEPS:
        put(row, 2, name, fill="DDEBF7", bold=True, align=center, size=12)
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=4)
        target = put(row, 3, "", align=center)
        ws.cell(row=row, column=4).border = box
        if sheet:
            link(target, sheet, f"{sheet} 열기 ▶")
        put(row, 5, text)
        ws.row_dimensions[row].height = 40
        row += 1

    row += 1
    wide(row, "칸의 색", 26, size=13, bold=True, fill="FCE4D6")
    row += 1
    for color, text in GUIDE_COLORS:
        put(row, 2, "", fill=color)
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=5)
        put(row, 3, text)
        ws.row_dimensions[row].height = 20
        row += 1

    row += 1
    wide(row, "꼭 지킬 것", 26, size=13, bold=True, fill="FCE4D6")
    for text in (
        KEEP,
        "통화에서 업체가 직접 말한 값만 적는다. 미리 인쇄된 '추정' 값을 그대로 옮겨 적지 않는다.",
        "담당자 이름·번호를 적은 엑셀은 GitHub에 올리지 않는다.",
        "이 엑셀은 매주 월요일 아침에 새로 만들어진다. 지난주에 적은 것은 넘어오지 않으므로 지난주 파일을 따로 보관한다.",
    ):
        row += 1
        wide(row, "· " + text, 32)
    row += 1
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=5)
    link(ws.cell(row=row, column=2), calllist.NOTES_SHEET, f"더 자세한 설명은 '{calllist.NOTES_SHEET}' 시트 ▶")
    ws.row_dimensions[row].height = 24

    ws.page_setup.paperSize = 9  # A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)


def add_sheets(wb, chosen):
    """엑셀에 통화용 시트들을 더하고 앞쪽에 세운다. 돌려주는 것: 출력 양식의 머리글 줄 번호.

    시트 순서: 시작하기 → 지역별 인쇄 시트 → 통화용(출력) → 공고 올리기 → 요약 → 그 밖의 시트.
    """
    before = list(wb.worksheets)
    counts = region_counts(chosen)
    guide = wb.create_sheet(GUIDE_SHEET)
    _guide_sheet(guide, len(chosen), counts)
    for name, count in counts.items():
        if count:
            _paper_sheet(wb.create_sheet(region_sheet(name)), chosen, region=name)
    head = _paper_sheet(wb.create_sheet(PRINT_SHEET), chosen)
    post = wb.create_sheet(POST_SHEET)
    post.sheet_properties.tabColor = "7030A0"
    _post_sheet(post, chosen)
    summary = wb.create_sheet(SUMMARY_SHEET)
    summary.sheet_properties.tabColor = "0B5394"
    _summary_sheet(summary, len(chosen))
    # 새로 만든 시트를 앞에 세우고, 파일을 열면 '시작하기'가 먼저 보이게 한다.
    wb._sheets = [ws for ws in wb._sheets if ws not in before] + before
    wb.active = 0
    for ws in wb.worksheets:
        ws.sheet_view.tabSelected = ws is guide
    return head


def notes():
    """'설명' 시트에 더할 글."""
    return [
        "",
        "통화용 양식 쓰는 순서 (2026-12-26 사용자 결정)",
        f"1. 엑셀을 내려받아 '{PRINT_SHEET}' 시트를 A4 가로로 출력한다. 맨 위에 통화 문장이 있고 업체 한 곳이 한 줄이다.",
        "2. 업체에 전화하면서 종이에 체크한다. ★ 칸(①~⑤)은 꼭 묻고, 맨 오른쪽 칸은 여유가 있을 때만 묻는다. 미리 인쇄된 값 중 '추정'이나 '확인'이 붙은 것은 통화에서 맞는지 확인한다.",
        f"3. 컨택이 된 줄만 '{POST_SHEET}' 시트의 같은 번호 줄에 옮겨 적는다. 칸의 순서가 종이의 순서와 같아서 보고 그대로 치면 된다. 부재·거절·다시 전화인 줄은 통화 결과와 통화일만 적는다.",
        "4. '확인 문자 문안' 칸의 글을 복사해 담당자에게 문자를 보내고 '문자 보낸 날'을 적는다. \"동의합니다\" 답을 받으면 '동의 답 받은 날'을 적는다. 문자는 사람이 보낸다.",
        "5. 국세청 사업자등록 상태와 체불사업주·산재 공표 명단을 보고 '사업자 상태·명단'을 '확인함'으로 바꾼다.",
        f"6. '{GO}' 칸에 '{GO}'이 뜬 줄만 올린다. 다른 글이 보이면 그 글이 막힌 이유다. 올릴 때는 '외부 공고 원문'을 관리자 웹의 외부 공고에 붙이거나, 기업 웹 등록 창에 값을 넣는다.",
        "7. 올린 뒤에는 올린 곳, 올린 날, 마지막 확인한 날, 다시 확인할 날, 업체가 말한 전화 온 횟수와 실제 나온 사람 수를 적는다. 다시 확인할 날이 지난 줄은 붉게 칠해지고 '다시 확인' 칸에 글이 뜬다.",
        f"8. '{SUMMARY_SHEET}' 시트가 전화한 곳, 받은 곳, 컨택 성공, 공고로 올린 곳, 전화가 왔다고 답한 곳을 주 단위로 센다. 그 아래 표는 회사 지역마다 업체 수, 전화한 곳, 컨택 성공, 공고로 올린 곳을 센다.",
        f"처음 쓰는 사람은 맨 앞의 '{GUIDE_SHEET}' 시트부터 본다. 지역마다 업체 수와 그 지역의 인쇄용 시트로 가는 바로 가기가 있다. 매크로는 쓰지 않는다(내려받은 엑셀의 매크로는 엑셀이 막기 때문이다).",
        f"지역별 인쇄: '{region_sheet(calllist.HOME)}'처럼 지역 이름이 붙은 시트에는 회사가 그 지역에 있는 업체만 들어 있다. 고르거나 누를 것 없이 그 시트를 열고 인쇄한다. 번호는 어느 시트에서나 '{POST_SHEET}'의 순위와 같다. 업체가 없는 지역은 시트가 없다.",
        f"한 시트에서 골라 인쇄하기: '{PRINT_SHEET}' 시트 위쪽의 노란 '지역 고르기' 칸에서 지역을 고르고 데이터 > 다시 적용(Ctrl+Alt+L)을 누른다. '{SHOW}' 칸에 {SHOWN}가 뜬 줄만 남고, 그대로 인쇄하면 그 지역만 인쇄된다. 다시 다 보려면 '{ALL}'를 고르고 다시 적용을 누른다.",
        KEEP,
        "통화 칸과 담당자 칸을 채운 엑셀은 GitHub에 올리지 않는다.",
        f"'{POST_SHEET}'의 최저임금 점검은 작업 시작일의 연도와 근무시간(휴게 제외, 8시간 초과분 1.5배)으로 계산한다. 야간 근무 가산은 계산하지 않으므로 06시 전이나 22시 뒤가 끼면 사람이 따로 본다.",
        f"기업 웹 등록 창의 모든 칸(이미지, 픽업 위치 등)까지 맞춰 올리려면 '{calllist.SHEET_TITLE}' 시트의 ①·②에도 적는다. 두 시트는 서로 값을 가져오지 않는다.",
    ]
