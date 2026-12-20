"""현장 목록: 리드를 사람이 볼 파일(엑셀, 표)로 만든다.

엑셀의 첫 시트 '현장 목록' 한 장에 다 모은다. 한 줄이 현장 하나다.
칸의 이름과 순서는 직직직 기업 웹(company.3jik.com)의 '새 프로젝트 등록'과
'새 모집공고 등록' 화면을 따른다(2026-12-20에 화면에서 확인).
색을 칠한 칸은 통화 후 사람이 채우고, 나머지는 공공데이터로 채운다.
'등록 점검' 칸은 필수 칸과 법 점검이 끝난 줄에만 '등록 가능'을 보여 준다.
"""
from datetime import date

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties

from . import config, region, select

SHEET_TITLE = "현장 목록"
TRADE_SHEET = "직종목록"
AUTO = "현장 정보 (공공데이터)"
CALL = "통화 기록"
PROJECT = "① 직직직 새 프로젝트 등록"
POST = "② 직직직 새 모집공고 등록 (통화 후 채움)"
CHECK = "③ 등록 전 점검"
REF = "참고"
_GROUP_COLOR = {
    AUTO: "1F4E78", CALL: "7F6000", PROJECT: "375623", POST: "C55A11", CHECK: "7030A0", REF: "595959",
}

CALL_STATES = ["전화 전", "통화함", "다시 걸기", "제외"]
CHECK_STATES = ["미확인", "확인됨", "등록함", "등록 안 함"]
CONSENT_STATES = ["미확인", "동의함"]
YESNO = ["제공", "미제공"]
READY = "등록 가능"

# 직직직 '새 모집공고 등록'의 세부 직종 목록(2026-12-20 화면). 화면이 바뀌면 여기만 고친다.
JJJ_TRADES = [
    "보통인부", "조공", "작업반장", "철근공", "형틀목공(거푸집)", "석공", "철골공", "비계공", "목수",
    "타일공", "도배공", "섀시공", "미장공", "유리공", "지붕&방수공", "건축도장공", "콘크리트공", "토공",
    "포장공", "터널굴착공", "교량가설공", "중장비운전원", "측량사", "배관공", "용접공", "배관용접공",
    "보온공", "도장공", "계측공", "기계설치공", "전기공", "전기용접공", "통신설비공", "소방설비공",
    "케이블포설공", "고압전기공", "전기계측공", "냉난방공", "공조설비공", "위생설비공", "보일러공",
    "덕트공", "조경공", "식재공", "조경석공", "잔디공", "수목관리사", "잠수부", "해양구조물공", "준설공",
    "방파제공", "궤도공", "신호공", "전차선공", "터널공", "발파공", "특수용접공", "고소작업원",
    "밀폐공간작업원", "해체공", "방사선비파괴검사원", "마루공", "상수도공", "하수도공", "정수시설공",
    "하수처리공", "관로매설공", "방음&방진공", "보링공", "시설물유지보수공", "환경설비공",
]
# labor.py가 짐작한 직종 이름을 직직직 세부 직종 이름으로 바꾼다. 여기 없는 이름은 그대로 쓴다.
_TO_JJJ = {
    "형틀목공": "형틀목공(거푸집)",
    "내선전공": "전기공",
    "통신내선공": "통신설비공",
    "방수공": "지붕&방수공",
    "할석공": "해체공",
}

# 사람이 고르는 칸의 선택지. 직직직 화면의 버튼과 같다.
DROPDOWNS = {
    "통화 상태": CALL_STATES,
    "업체 확인": CHECK_STATES,
    "게재 동의": CONSENT_STATES,
    "채용 유형": ["개인", "팀"],
    "임금 지급일시": ["일급", "주급", "월급"],
    "픽업서비스": YESNO,
    "식사": YESNO,
    "주차": ["무료", "유료", "불가"],
}

# (열 이름, 리드 키 또는 None, 너비, 묶음). None은 사람이 채우는 칸이다.
# ①과 ②의 칸은 직직직 화면의 입력 칸과 순서가 같다. 화면이 바뀌면 이 목록만 고친다.
# 담당자 이름·전화번호는 통화에서 들은 것을 사람이 적는 칸이다. 이 프로그램은 절대 채우지 않는다.
SHEET_COLS = [
    ("순위", "순위", 6, AUTO),
    ("회사(원청)", "원청", 26, AUTO),
    ("현장명", "현장명", 46, AUTO),
    ("근무 위치", "현장위치", 18, AUTO),
    ("규모(억원)", "규모", 10, AUTO),
    ("공종·업종", "공종업종", 20, AUTO),
    ("하루 인원(추정)", "하루인원", 10, AUTO),
    ("직종(추정)", "직직직직종", 30, AUTO),
    ("기업 전화번호", "기업전화", 16, AUTO),
    ("회사 주소", "회사주소", 34, AUTO),
    ("홈페이지", "홈페이지", 24, AUTO),
    ("통화 상태", None, 11, CALL),
    ("통화일", None, 12, CALL),
    ("업체 확인", None, 11, CALL),
    ("게재 동의", None, 11, CALL),
    ("프로젝트명", "현장명", 40, PROJECT),
    ("주소(도로명)", None, 30, PROJECT),
    ("상세주소", None, 16, PROJECT),
    ("시작일", "착공일", 12, PROJECT),
    ("종료일", "준공일", 12, PROJECT),
    ("프로젝트 설명", "프로젝트설명", 44, PROJECT),
    ("모집공고 제목", None, 30, POST),
    ("모집 시작", None, 12, POST),
    ("모집 마감", None, 12, POST),
    ("근무 시작시간", None, 11, POST),
    ("근무 종료시간", None, 11, POST),
    ("근무위치 주소", None, 30, POST),
    ("근무위치 상세주소", None, 16, POST),
    ("세부 직종", None, 16, POST),
    ("모집 인원", None, 10, POST),
    ("일급(원)", None, 11, POST),
    ("채용 유형", None, 10, POST),
    ("작업일", None, 22, POST),
    ("임금 지급일시", None, 11, POST),
    ("지급 기준일", None, 12, POST),
    ("픽업서비스", None, 11, POST),
    ("식사", None, 9, POST),
    ("주차", None, 9, POST),
    ("추가 사항", None, 34, POST),
    ("담당자 이름", None, 12, POST),
    ("담당자 전화번호", None, 16, POST),
    ("등록 점검", "점검", 22, CHECK),
    ("수요기관", "수요기관", 26, REF),
    ("계약구분", "계약구분", 10, REF),
    ("계약일", "날짜", 12, REF),
    ("출처", "출처", 11, REF),
]
SHEET_NAMES = [name for name, _, _, _ in SHEET_COLS]
HUMAN_DATE_COLS = {"통화일", "모집 시작", "모집 마감", "지급 기준일"}
# 글자 그대로 붙여 넣어야 하는 칸. 엑셀이 '07:00'을 시간으로, '010…'을 숫자로 바꾸지 않게 한다.
HUMAN_TEXT_COLS = {"근무 시작시간", "근무 종료시간", "담당자 전화번호"}
HUMAN_DEFAULTS = {"통화 상태": CALL_STATES[0], "업체 확인": CHECK_STATES[0], "게재 동의": CONSENT_STATES[0]}
FORM_COLS = [name for name, key, _, _ in SHEET_COLS if key is None]
# 직직직 화면에서 별표(필수)가 붙은 칸. 하나라도 비면 등록되지 않는다.
REQUIRED_COLS = [
    "프로젝트명", "주소(도로명)", "시작일", "종료일",
    "모집공고 제목", "근무 시작시간", "근무 종료시간", "근무위치 주소",
    "세부 직종", "모집 인원", "일급(원)", "채용 유형", "작업일", "임금 지급일시",
    "담당자 이름", "담당자 전화번호",
]

# 참고 시트('전체'): (열 이름, 리드 키, 너비)
FIELDS = [
    ("원청", "원청", 30),
    ("현장명", "현장명", 55),
    ("지역(추정)", "지역", 11),
    ("현장지역", "현장지역", 18),
    ("규모(억원)", "규모", 11),
    ("계약구분", "계약구분", 10),
    ("공종", "공종", 20),
    ("업종", "업종", 20),
    ("착공일", "착공일", 12),
    ("준공일", "준공일", 12),
    ("공사일수", "공사일수", 10),
    ("연인원(추정)", "연인원", 13),
    ("하루 인원(추정)", "하루인원", 13),
    ("필요 직종(추정)", "직종", 32),
    ("계약일", "날짜", 12),
    ("수요기관", "수요기관", 28),
    ("발주기관", "발주기관", 28),
    ("계약방법", "계약방법", 11),
]
COLS = ["순위"] + [name for name, _, _ in FIELDS] + ["출처"]
MD_COLS = [
    ("회사(원청)", "원청"), ("현장명", "현장명"), ("근무 위치", "현장위치"), ("규모(억원)", "규모"),
    ("착공일", "착공일"), ("준공일", "준공일"), ("하루 인원(추정)", "하루인원"),
    ("직종(추정)", "직직직직종"), ("기업 전화번호", "기업전화"),
]
DATE_KEYS = {"착공일", "준공일", "날짜"}

_WRAP = Alignment(vertical="center", wrap_text=True)
_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
_LINK = Font(color="0563C1", underline="single")
_HUMAN_FILL = PatternFill("solid", fgColor="FDF2E9")


def scope_name():
    """현장 목록에 남기는 지역을 말로."""
    return "전국" if config.REGION_ALL else "부울경(부산·울산·경남)"


def candidates(leads, today):
    """금액 범위 안의 리드를 그 안에서 다시 점수 매겨 돌려준다. 원본은 바꾸지 않는다."""
    in_range = [
        dict(x) for x in leads if config.CALL_MIN_WON <= x["규모"] <= config.CALL_MAX_WON
    ]
    return select.score(in_range, today=today)


def jjj_trades(text):
    """짐작한 직종(쉼표로 이은 글)을 직직직 세부 직종 이름으로 바꾼다. 목록에 없는 이름은 뺀다."""
    out = []
    for raw in str(text or "").split(","):
        name = _TO_JJJ.get(raw.strip(), raw.strip())
        if name in JJJ_TRADES and name not in out:
            out.append(name)
    return out


def project_note(lead):
    """직직직 '프로젝트 설명' 칸에 넣을 글. 공공데이터에 있는 사실만 쓴다.

    구인 업체가 누구인지 보이도록 시공 회사 이름을 맨 앞에 적는다.
    """
    parts = []
    if lead.get("원청"):
        parts.append(f"시공 {lead['원청']}")
    kind = _value(lead, "공종업종")
    if kind:
        parts.append(kind)
    if lead.get("수요기관"):
        parts.append(f"발주 {lead['수요기관']}")
    if lead.get("규모"):
        parts.append(f"계약금액 약 {round(lead['규모'] / 1e8, 1):g}억 원")
    parts.append("나라장터 공사계약 기준")
    return " · ".join(parts)


def _col(name):
    return get_column_letter(SHEET_NAMES.index(name) + 1)


def check_formula(row):
    """'등록 점검' 칸의 수식. 막힌 이유를 하나씩 보여 주고, 다 되면 '등록 가능'이 된다.

    업체 확인과 게재 동의가 끝났는지, 화면의 필수 칸이 다 찼는지, 일급이 최저임금 이상인지,
    주급·월급이면 지급 기준일이 있는지를 차례로 본다.
    """
    def ref(name):
        return f"{_col(name)}{row}"

    blanks = ",".join(f'{ref(name)}=""' for name in REQUIRED_COLS)
    return (
        f'=IF({ref("업체 확인")}<>"확인됨","업체 확인 전",'
        f'IF({ref("게재 동의")}<>"동의함","게재 동의 필요",'
        f'IF(OR({blanks}),"필수 칸 비어 있음",'
        f'IF({ref("일급(원)")}<{config.MIN_DAILY_WAGE},"일급 확인(최저임금)",'
        f'IF(AND({ref("임금 지급일시")}<>"일급",{ref("지급 기준일")}=""),"지급 기준일 필요",'
        f'"{READY}")))))'
    )


def _value(lead, key):
    if key == "규모":
        return round(lead["규모"] / 1e8, 1)
    if key == "현장위치":
        # 현장지역은 API 값이다. 없으면 현장명·기관 이름으로 짐작한 시도에 표시를 붙인다.
        if lead.get("현장지역"):
            return lead["현장지역"]
        guess = region.of(lead)
        return f"{guess}(추정)" if guess else ""
    if key == "지역":
        return region.of(lead)
    if key == "공종업종":
        parts = [lead.get("공종") or "", lead.get("업종") or ""]
        return " / ".join(p for p in dict.fromkeys(parts) if p)
    if key == "직직직직종":
        return ", ".join(jjj_trades(lead.get("직종")))
    if key == "프로젝트설명":
        return project_note(lead)
    return lead.get(key, "")


def _cell(value):
    return " ".join(str(value).split()).replace("|", "\\|")


def to_markdown(chosen, stamp):
    low, high = config.CALL_MIN_WON / 1e8, config.CALL_MAX_WON / 1e8
    header = ["순위"] + [name for name, _ in MD_COLS] + ["출처"]
    lines = [
        f"# 현장 목록 {stamp}",
        "",
        f"나라장터 최근 공사계약 중 {scope_name()}, {low:g}억~{high:g}억 원, 아직 준공하지 않은 현장 {len(chosen)}곳.",
        "인원과 직종은 추정이다. 근무시간·일급·담당자 같은 모집공고 칸은 엑셀에서 통화 후 채운다.",
        "",
        "| " + " | ".join(header) + " |",
        "|" + "---|" * len(header),
    ]
    for i, x in enumerate(chosen, 1):
        url = x.get("출처")
        link = f"[계약 보기](<{url}>)" if url else ""
        cells = [_cell(i)] + [_cell(_value(x, k)) for _, k in MD_COLS] + [link]
        lines.append("| " + " | ".join(cells) + " |")
    return "\n".join(lines) + "\n"


def _put(ws, row, col, value):
    """외부에서 온 글자가 수식으로 실행되지 않게 문자열로 넣는다."""
    cell = ws.cell(row=row, column=col)
    if isinstance(value, str):
        value = ILLEGAL_CHARACTERS_RE.sub("", value)
        cell.value = value
        if value.startswith("="):
            cell.data_type = "s"
    else:
        cell.value = value
    cell.alignment = _WRAP
    return cell


def _to_date(value):
    try:
        return date.fromisoformat(value)
    except (TypeError, ValueError):
        return value


def _head(ws, row, col, name, color="1F4E78"):
    cell = _put(ws, row, col, name)
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor=color)
    cell.alignment = _CENTER
    return cell


def _print_setup(ws, title_rows):
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_title_rows = title_rows


def _dropdown(ws, name, formula, last):
    letter = _col(name)
    rule = DataValidation(type="list", formula1=formula)
    ws.add_data_validation(rule)
    rule.add(f"{letter}3:{letter}{last}")


def _main_sheet(ws, chosen):
    """1행은 묶음 이름, 2행은 열 이름, 3행부터 현장 한 줄씩."""
    start = 1
    while start <= len(SHEET_COLS):
        group = SHEET_COLS[start - 1][3]
        end = start
        while end < len(SHEET_COLS) and SHEET_COLS[end][3] == group:
            end += 1
        _head(ws, 1, start, group, _GROUP_COLOR[group])
        ws.merge_cells(start_row=1, start_column=start, end_row=1, end_column=end)
        start = end + 1
    for col, (name, _, width, group) in enumerate(SHEET_COLS, 1):
        _head(ws, 2, col, name, _GROUP_COLOR[group])
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.row_dimensions[2].height = 32

    for r, lead in enumerate(chosen, 3):
        for col, (name, key, _, group) in enumerate(SHEET_COLS, 1):
            if key == "순위":
                _put(ws, r, col, r - 2)
            elif key == "점검":
                # 이 프로그램이 만든 수식이라 _put을 거치지 않고 수식으로 넣는다.
                cell = ws.cell(row=r, column=col)
                cell.value = check_formula(r)
                cell.alignment = _WRAP
            elif key == "출처":
                if lead.get("출처"):
                    link = _put(ws, r, col, "계약 보기")
                    link.hyperlink = lead["출처"]
                    link.font = _LINK
            elif key in DATE_KEYS:
                _put(ws, r, col, _to_date(lead.get(key, ""))).number_format = "yyyy-mm-dd"
            elif key:
                value = _value(lead, key)
                if value != "":
                    cell = _put(ws, r, col, value)
                    if key == "규모":
                        cell.number_format = "#,##0.0"
            else:
                cell = ws.cell(row=r, column=col)
                cell.fill = _HUMAN_FILL
                cell.alignment = _WRAP
                if name in HUMAN_DATE_COLS:
                    cell.number_format = "yyyy-mm-dd"
                elif name in HUMAN_TEXT_COLS:
                    cell.number_format = "@"
                elif name in HUMAN_DEFAULTS:
                    cell.value = HUMAN_DEFAULTS[name]
    if chosen:
        last = len(chosen) + 2
        for name, choices in DROPDOWNS.items():
            _dropdown(ws, name, '"' + ",".join(choices) + '"', last)
        # 세부 직종은 선택지가 많아 '직종목록' 시트를 가리킨다.
        _dropdown(ws, "세부 직종", f"='{TRADE_SHEET}'!$A$2:$A${len(JJJ_TRADES) + 1}", last)
    ws.freeze_panes = "D3"
    ws.auto_filter.ref = f"A2:{get_column_letter(len(SHEET_COLS))}{len(chosen) + 2}"
    _print_setup(ws, "1:2")


def _fill_sheet(ws, leads):
    for col, (name, width) in enumerate(zip(COLS, [7] + [w for _, _, w in FIELDS] + [12]), 1):
        _head(ws, 1, col, name)
        ws.column_dimensions[get_column_letter(col)].width = width
    link_col = len(FIELDS) + 2
    for r, lead in enumerate(leads, 2):
        _put(ws, r, 1, r - 1)
        for col, (_, key, _) in enumerate(FIELDS, 2):
            value = _value(lead, key)
            if key in DATE_KEYS:
                cell = _put(ws, r, col, _to_date(value))
                cell.number_format = "yyyy-mm-dd"
            else:
                cell = _put(ws, r, col, value)
                if key == "규모":
                    cell.number_format = "#,##0.0"
        url = lead.get("출처")
        if url:
            link = _put(ws, r, link_col, "계약 보기")
            link.hyperlink = url
            link.font = _LINK
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLS))}{len(leads) + 1}"
    _print_setup(ws, "1:1")


def _trade_sheet(ws):
    _head(ws, 1, 1, "직직직 세부 직종")
    ws.column_dimensions["A"].width = 24
    for r, name in enumerate(JJJ_TRADES, 2):
        _put(ws, r, 1, name)


def write_xlsx(path, chosen, everything):
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET_TITLE
    _main_sheet(ws, chosen)
    _fill_sheet(wb.create_sheet("전체(참고)"), everything)
    notes_ws = wb.create_sheet("설명")
    notes_ws.column_dimensions["A"].width = 120
    for r, line in enumerate(notes(), 1):
        _put(notes_ws, r, 1, line)
    _trade_sheet(wb.create_sheet(TRADE_SHEET))
    wb.save(path)


def notes():
    low, high = config.CALL_MIN_WON / 1e8, config.CALL_MAX_WON / 1e8
    return [
        f"'{SHEET_TITLE}' 시트 보는 법",
        "",
        "한 줄이 현장 하나다. 색을 칠한 칸은 통화 후 사람이 채우고, 나머지는 공공데이터로 채운 값이다.",
        "①과 ②의 칸은 직직직 기업 웹(company.3jik.com)의 입력 칸과 이름·순서가 같다. 왼쪽부터 차례로 복사해 붙이면 된다.",
        f"'등록 점검' 칸이 '{READY}'인 줄만 직직직에 올린다. 다른 글이 보이면 그 글이 막힌 이유다.",
        f"남긴 현장: {scope_name()}, {low:g}억~{high:g}억 원, 아직 준공하지 않았고 일용 인력이 드는 공사.",
        "뺀 계약: 준공일이 지난 것, 이름에 " + "·".join(config.NO_LABOR_WORDS) + "이 들어간 것. 빠진 계약은 '전체(참고)' 시트에 있다.",
        "",
        "① 새 프로젝트 등록 (프로젝트 관리 > 새 프로젝트)",
        "필수 칸: 프로젝트명, 주소, 시작일, 종료일. 상세주소와 프로젝트 설명은 선택이다.",
        "프로젝트명, 시작일, 종료일, 프로젝트 설명은 계약 정보로 미리 채웠다. 시작일은 착공일, 종료일은 준공일이다.",
        "주소는 직직직 화면에서 '주소 검색'으로 도로명주소를 골라야 한다. 공공데이터에는 시·군·구까지만 있어서 통화에서 현장 주소를 물어 적는다.",
        "",
        "② 새 모집공고 등록 (프로젝트 상세 > 새 모집공고)",
        "필수 칸: 모집공고 제목, 근무시간, 근무위치, 세부 직종, 모집 인원, 일급, 채용 유형, 작업일, 임금 지급일시, 담당자 정보.",
        "선택 칸: 현장 이미지(jpg·png, 10MB 이하. 업체가 주면 화면에서 올린다), 모집 시작·마감(비우면 즉시 시작, 상시 모집), 픽업서비스, 식사, 주차, 추가 사항.",
        "근무 시작·종료시간은 07:00처럼, 담당자 전화번호는 숫자만 적는다.",
        "세부 직종은 '직종목록' 시트의 이름 중에서 고른다. 직직직 화면의 선택지와 같다.",
        "직종이 여러 개면(화면의 '직종 추가') 그 현장 줄을 복사해 직종마다 한 줄씩 적는다. 프로젝트명과 모집공고 제목이 같은 줄은 공고 하나다.",
        "작업일은 화면의 달력에서 고르는 날짜다. 오늘부터 프로젝트 종료일까지만 고를 수 있다. '12/24~12/31 (일요일 제외)'처럼 적는다.",
        "임금 지급일시가 주급·월급이면 지급 기준일에 날짜 하나를 적는다. 주급은 그 날짜의 요일이 매주 지급 요일, 월급은 그 날짜의 일자가 매월 지급일이 된다. 일급은 매일 지급이라 비워 둔다.",
        "화면이 미리 넣어 주는 값(일급 82,560원(2026년 최저임금), 근무위치 = 프로젝트 주소, 담당자 = 로그인한 계정)은 업체가 말한 값으로 바꾼다.",
        "준비물은 화면에 따로 칸이 없으므로 '추가 사항'에 함께 적는다.",
        "",
        "공공데이터 칸이 어디서 왔는지",
        "출처: 공공데이터포털 조달청 나라장터 계약정보서비스(공사). 개인 이름과 개인 전화번호는 받지 않는다.",
        "근무 위치: 계약별 공사서비스정보의 공사현장지역. 값이 없으면 현장명의 지명(없으면 기관 이름)으로 짐작한 시도를 '(추정)'을 붙여 적는다.",
        "기업 전화번호, 회사 주소, 홈페이지: 회사 대표 정보다. 조달업체 기본정보 API나 회사 공식 홈페이지에서 확인한 값이며, 없으면 비어 있다.",
        "",
        "필요 인력은 공공 API에 없어서 아래처럼 계산한 추정이다.",
        f"연인원(추정) = 계약금액 ÷ 1.1 × 노무비율 {config.LABOR_RATE:.0%} ÷ 하루 평균 노임 {config.AVG_DAILY_WAGE:,}원",
        f"하루 인원(추정) = 연인원 ÷ (착공일~준공일 달력일수 × 작업일 비율 {config.WORKDAY_RATIO:.2f})",
        "직종(추정) = 공종·업종·현장명에 나오는 말로 짐작한 직종을 직직직 세부 직종 이름으로 적은 것.",
        "장기계속공사는 총 계약금액과 총 준공일로 계산하므로 이번 차수의 실제 인원과 다를 수 있다.",
        "",
        "올리기 전에 (법 점검)",
        "1. 업체가 통화에서 직접 말한 직종·인원·일급·작업일만 올린다. 추정값을 그대로 올리면 거짓 구인광고가 될 수 있다(직업안정법 제34조). '업체 확인'을 '확인됨'으로 바꾼다.",
        "2. 직직직 계정으로 대신 올려도 된다는 업체의 동의를 통화에서 받고 '게재 동의'를 '동의함'으로 바꾼다. 동의받은 날은 '통화일'이다.",
        "3. 담당자 이름·전화번호에는 구인 업체 담당자의 것을 적는다. 화면이 미리 넣는 직직직 계정의 이름·번호를 그대로 두지 않는다(직업안정법 시행령 제28조: 구인광고에는 구인자의 연락처를 적고 직업정보제공사업자의 연락처는 적지 않는다).",
        "4. 담당자 이름·전화번호는 본인이 공고에 실어도 된다고 한 것만 적는다(개인정보 보호법 제15조). 이 칸을 채운 파일은 GitHub에 올리지 않는다.",
        "5. 구인 업체 이름이 공고에 보여야 한다(같은 시행령 제28조). 프로젝트 설명 맨 앞의 '시공 ○○'을 지우지 말고, 추가 사항 첫 줄에도 '구인 업체: ○○'을 적는다.",
        f"6. 일급은 최저임금 이상이어야 한다(직업안정법 제25조). 점검 칸은 {config.MIN_DAILY_WAGE:,}원(시급 {config.MIN_HOURLY_WAGE:,}원 × 8시간)보다 적으면 막는다. 화면의 일급 기본값 82,560원은 2026년 값이라 2027년 작업일에는 쓸 수 없다.",
        "7. 제목과 추가 사항에 성별·나이·출신 지역·국적 같은 조건을 적지 않는다(남녀고용평등법 제7조, 고령자고용법 제4조의4, 고용정책기본법 제7조).",
        "8. 직직직은 공고를 싣기만 한다. 특정 구직자를 골라 업체에 소개하거나 취업을 추천하지 않는다(직업소개는 따로 등록이 필요하다).",
        "이 점검은 조문을 바탕으로 만든 것이고 법률 자문이 아니다. 처음 올리기 전에 노무사나 변호사의 확인을 받는다.",
    ]


def write(out_dir, stamp, chosen, everything):
    """GitHub에서 볼 표(md)와 엑셀 파일(xlsx)을 쓴다.

    chosen은 공고를 올릴 수 있는 현장, everything은 거르기 전 전체다.
    """
    out_dir.mkdir(parents=True, exist_ok=True)
    (out_dir / f"call_list_{stamp}.md").write_text(
        to_markdown(chosen, stamp), encoding="utf-8"
    )
    write_xlsx(out_dir / f"call_list_{stamp}.xlsx", chosen, everything)
