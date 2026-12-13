"""현장 목록: 리드를 사람이 볼 파일(엑셀, 표)로 만든다.

엑셀의 첫 시트 '현장 목록' 한 장에 다 모은다. 한 줄이 현장 하나다.
파란 칸은 공공데이터로 채운 값, 주황 칸은 통화 후 사람이 채우는 직직직 공고 양식이다.
"""
from datetime import date

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties

from . import config, select

SHEET_TITLE = "현장 목록"
AUTO, HUMAN, REF = "자동으로 채운 칸 (공공데이터)", "통화 후 사람이 채우는 칸 (직직직 공고 양식)", "참고"
_GROUP_COLOR = {AUTO: "1F4E78", HUMAN: "C55A11", REF: "595959"}

CALL_STATES = ["전화 전", "통화함", "다시 걸기", "제외"]
CHECK_STATES = ["미확인", "확인됨", "등록함", "등록 안 함"]
YESNO = ["제공", "미제공"]

# (열 이름, 리드 키 또는 None, 너비, 묶음). None은 사람이 채우는 칸이다.
# 주황 칸은 사용자가 알려 준 직직직 공고 양식(2026-12-13)을 따른다. 양식이 바뀌면 이 목록만 고친다.
# 담당자 이름·전화번호는 통화에서 들은 것을 사람이 적는 칸이다. 이 프로그램은 절대 채우지 않는다.
SHEET_COLS = [
    ("순위", "순위", 6, AUTO),
    ("회사(원청)", "원청", 26, AUTO),
    ("현장명", "현장명", 46, AUTO),
    ("근무 위치", "현장위치", 18, AUTO),
    ("규모(억원)", "규모", 10, AUTO),
    ("공종·업종", "공종업종", 20, AUTO),
    ("착공일", "착공일", 12, AUTO),
    ("준공일", "준공일", 12, AUTO),
    ("하루 인원(추정)", "하루인원", 10, AUTO),
    ("직종(추정)", "직종", 28, AUTO),
    ("기업 전화번호", "기업전화", 16, AUTO),
    ("회사 주소", "회사주소", 34, AUTO),
    ("홈페이지", "홈페이지", 24, AUTO),
    ("통화 상태", None, 11, HUMAN),
    ("통화일", None, 12, HUMAN),
    ("담당자 이름", None, 12, HUMAN),
    ("담당자 전화번호", None, 16, HUMAN),
    ("근무일 시작", None, 12, HUMAN),
    ("근무일 종료", None, 12, HUMAN),
    ("근무 시간", None, 13, HUMAN),
    ("모집 직종", None, 16, HUMAN),
    ("모집 인원", None, 10, HUMAN),
    ("일급(원)", None, 11, HUMAN),
    ("지급일", None, 12, HUMAN),
    ("픽업서비스", None, 11, HUMAN),
    ("식사", None, 9, HUMAN),
    ("주차", None, 9, HUMAN),
    ("준비물", None, 20, HUMAN),
    ("추가사항", None, 28, HUMAN),
    ("업체 확인", None, 11, HUMAN),
    ("수요기관", "수요기관", 26, REF),
    ("계약구분", "계약구분", 10, REF),
    ("계약일", "날짜", 12, REF),
    ("출처", "출처", 11, REF),
]
SHEET_NAMES = [name for name, _, _, _ in SHEET_COLS]
HUMAN_DATE_COLS = {"통화일", "근무일 시작", "근무일 종료", "지급일"}
YESNO_COLS = ["픽업서비스", "식사", "주차"]
FORM_COLS = [name for name, _, _, group in SHEET_COLS if group == HUMAN]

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
    ("직종(추정)", "직종"), ("기업 전화번호", "기업전화"),
]
DATE_KEYS = {"착공일", "준공일", "날짜"}

_WRAP = Alignment(vertical="center", wrap_text=True)
_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
_LINK = Font(color="0563C1", underline="single")
_HUMAN_FILL = PatternFill("solid", fgColor="FDF2E9")


def candidates(leads, today):
    """금액 범위 안의 리드를 그 안에서 다시 점수 매겨 돌려준다. 원본은 바꾸지 않는다."""
    in_range = [
        dict(x) for x in leads if config.CALL_MIN_WON <= x["규모"] <= config.CALL_MAX_WON
    ]
    return select.score(in_range, today=today)


def _value(lead, key):
    if key == "규모":
        return round(lead["규모"] / 1e8, 1)
    if key == "현장위치":
        # 현장지역은 API 값, 지역은 기관 이름으로 짐작한 값이라 표시를 붙인다.
        if lead.get("현장지역"):
            return lead["현장지역"]
        return f"{lead['지역']}(추정)" if lead.get("지역") else ""
    if key == "공종업종":
        parts = [lead.get("공종") or "", lead.get("업종") or ""]
        return " / ".join(p for p in dict.fromkeys(parts) if p)
    return lead.get(key, "")


def _cell(value):
    return " ".join(str(value).split()).replace("|", "\\|")


def to_markdown(chosen, stamp):
    low, high = config.CALL_MIN_WON / 1e8, config.CALL_MAX_WON / 1e8
    header = ["순위"] + [name for name, _ in MD_COLS] + ["출처"]
    lines = [
        f"# 현장 목록 {stamp}",
        "",
        f"나라장터 최근 공사계약 중 부울경, {low:g}억~{high:g}억 원, 아직 준공하지 않은 현장 {len(chosen)}곳.",
        "인원과 직종은 추정이다. 근무일·일급·담당자 같은 공고 칸은 엑셀에서 통화 후 채운다.",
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


def _dropdown(ws, name, choices, last):
    letter = get_column_letter(SHEET_NAMES.index(name) + 1)
    rule = DataValidation(type="list", formula1='"' + ",".join(choices) + '"')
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
                elif name == "통화 상태":
                    cell.value = CALL_STATES[0]
                elif name == "업체 확인":
                    cell.value = CHECK_STATES[0]
    if chosen:
        last = len(chosen) + 2
        _dropdown(ws, "통화 상태", CALL_STATES, last)
        _dropdown(ws, "업체 확인", CHECK_STATES, last)
        for name in YESNO_COLS:
            _dropdown(ws, name, YESNO, last)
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
    wb.save(path)


def notes():
    low, high = config.CALL_MIN_WON / 1e8, config.CALL_MAX_WON / 1e8
    return [
        f"'{SHEET_TITLE}' 시트 보는 법",
        "",
        "한 줄이 현장 하나다. 파란 칸은 공공데이터로 채운 값이고, 주황 칸은 통화 후 사람이 채우는 직직직 공고 양식이다.",
        f"남긴 현장: 부울경(부산·울산·경남), {low:g}억~{high:g}억 원, 아직 준공하지 않았고 일용 인력이 드는 공사.",
        "뺀 계약: 다른 지역, 준공일이 지난 것, 이름에 " + "·".join(config.NO_LABOR_WORDS) + "이 들어간 것. 빠진 계약은 '전체(참고)' 시트에 있다.",
        "",
        "파란 칸이 어디서 왔는지",
        "출처: 공공데이터포털 조달청 나라장터 계약정보서비스(공사). 개인 이름과 개인 전화번호는 받지 않는다.",
        "근무 위치: 계약별 공사서비스정보의 공사현장지역. 값이 없으면 기관 이름으로 짐작한 시도를 '(추정)'을 붙여 적는다. 실제 집합 장소는 통화에서 확인한다.",
        "기업 전화번호, 회사 주소, 홈페이지: 회사 대표 정보다. 조달업체 기본정보 API나 회사 공식 홈페이지에서 확인한 값이며, 없으면 비어 있다.",
        "",
        "필요 인력은 공공 API에 없어서 아래처럼 계산한 추정이다.",
        f"연인원(추정) = 계약금액 ÷ 1.1 × 노무비율 {config.LABOR_RATE:.0%} ÷ 하루 평균 노임 {config.AVG_DAILY_WAGE:,}원",
        f"하루 인원(추정) = 연인원 ÷ (착공일~준공일 달력일수 × 작업일 비율 {config.WORKDAY_RATIO:.2f})",
        "직종(추정) = 공종·업종·현장명에 나오는 말로 짐작한 직종.",
        "장기계속공사는 총 계약금액과 총 준공일로 계산하므로 이번 차수의 실제 인원과 다를 수 있다.",
        "",
        "주황 칸 채우는 법",
        "근무일, 근무 시간, 모집 직종과 인원, 일급, 지급일, 픽업·식사·주차, 준비물은 공공 데이터에 없다. 회사의 현장 담당자에게 물어야만 알 수 있다.",
        "직종이나 날짜마다 인원이 다르면 그 현장 줄을 복사해 직종·근무일을 나눠 적는다.",
        "담당자 이름·전화번호는 통화에서 들은 것만 적는다. 이 칸을 채운 파일은 GitHub에 올리지 않는다.",
        "'업체 확인'이 '확인됨'인 줄만 직직직에 올린다. 업체가 요청하지 않은 인원을 구인 글로 올리면 거짓 구인광고가 될 수 있다.",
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
